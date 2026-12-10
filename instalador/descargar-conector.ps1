# Descarga el conector de MariaDB/MySQL para .NET (MySqlConnector) desde NuGet,
# junto con las librerias que necesita (dependencias), y deja todas las DLL en la carpeta que se le pasa.
# Se ejecuta al instalar el servidor, o a mano: powershell -ExecutionPolicy Bypass -File descargar-conector.ps1
# Si no hay internet no detiene la instalacion: deja un archivo estado.txt con el motivo.
param([string]$Destino = "$env:ProgramData\ServidorPedidos\conector", [string]$Version = "2.3.7")

$ErrorActionPreference = "Stop"
$estado = Join-Path $Destino "estado.txt"
New-Item -ItemType Directory -Force -Path $Destino | Out-Null

function Version-Minima([string]$rango) {
    $v = $rango.Trim()
    if ($v -match '[\[\(]?\s*([0-9][^,\]\)]*)') { $v = $matches[1].Trim() }
    return $v
}

function Leer-Dependencias([string]$nuspec) {
    [xml]$x = $nuspec
    $res = @()
    $deps = $x.package.metadata.dependencies
    if ($null -eq $deps) { return ,$res }
    $grupos = @($deps.group)
    $sel = @($grupos | Where-Object { $_.targetFramework -match 'Framework|netstandard2\.0' })
    if ($sel.Count -eq 0) { $sel = $grupos }
    foreach ($g in $sel) { foreach ($d in @($g.dependency)) { if ($d) { $res += ,@([string]$d.id, [string]$d.version) } } }
    foreach ($d in @($deps.dependency)) { if ($d) { $res += ,@([string]$d.id, [string]$d.version) } }
    return ,$res
}

function Bajar-Paquete([string]$id, [string]$ver, [string]$ruta) {
    $url = "https://www.nuget.org/api/v2/package/" + $id + "/" + $ver
    for ($i = 1; $i -le 3; $i++) {
        try {
            Invoke-WebRequest -Uri $url -OutFile $ruta -UseBasicParsing -TimeoutSec 120
            $b = [IO.File]::ReadAllBytes($ruta)
            if ($b.Length -gt 4 -and $b[0] -eq 0x50 -and $b[1] -eq 0x4B) {
                # Abrir el zip completo: si la descarga se corto, aqui falla
                $prueba = [IO.Compression.ZipFile]::OpenRead($ruta)
                $prueba.Dispose()
                return
            }
            throw ("la descarga de " + $id + " " + $ver + " no es un paquete valido (la red o un proxy devolvio otra cosa)")
        } catch {
            if ($i -eq 3) { throw ("no pude bajar " + $id + " " + $ver + ": " + $_.Exception.Message) }
            Remove-Item -LiteralPath $ruta -Force -ErrorAction SilentlyContinue
            Start-Sleep -Seconds 2
        }
    }
}

function Texto-Entrada($entrada) {
    $r = New-Object IO.StreamReader($entrada.Open())
    try { return $r.ReadToEnd() } finally { $r.Close() }
}

function Extraer-Dlls($zip, [string]$carpeta) {
    $n = 0
    foreach ($e in @($zip.Entries | Where-Object { $_.FullName.StartsWith($carpeta) -and $_.FullName -like "*.dll" })) {
        $dest = Join-Path $Destino $e.Name
        [IO.Compression.ZipFileExtensions]::ExtractToFile($e, $dest, $true)
        $n++
    }
    return $n
}

function Elegir-Carpeta($zip) {
    $dlls = @($zip.Entries | Where-Object { $_.FullName -like "lib/*" -and $_.FullName -like "*.dll" })
    foreach ($o in @("lib/net462/", "lib/netstandard2.0/", "lib/net6.0/", "lib/net8.0/")) {
        if ($dlls | Where-Object { $_.FullName.StartsWith($o) }) { return $o }
    }
    return $null
}

try {
    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
    Add-Type -AssemblyName System.IO.Compression.FileSystem

    $tmp = Join-Path $env:TEMP ("mysqlconnector_" + [guid]::NewGuid().ToString("N"))
    New-Item -ItemType Directory -Force -Path $tmp | Out-Null

    # 1) MySqlConnector
    $pkg = Join-Path $tmp "MySqlConnector.nupkg"
    Bajar-Paquete "MySqlConnector" $Version $pkg
    $zip = [IO.Compression.ZipFile]::OpenRead($pkg)
    try {
        $carpeta = Elegir-Carpeta $zip
        if (-not $carpeta) { throw "No encuentro una version compatible de MySqlConnector en el paquete" }
        [void](Extraer-Dlls $zip $carpeta)
        $ns = $zip.Entries | Where-Object { $_.FullName -like "*.nuspec" -and $_.FullName -notmatch '/' } | Select-Object -First 1
        $pendientes = New-Object System.Collections.Queue
        if ($ns) { foreach ($d in (Leer-Dependencias (Texto-Entrada $ns))) { $pendientes.Enqueue($d) } }
    } finally { $zip.Dispose() }

    # 2) Dependencias (Microsoft.Extensions.Logging.Abstractions, etc.), recursivas.
    # Ademas, librerias de respaldo que el conector usa internamente en .NET Framework (System.Memory 4.0.1.2, etc.).
    foreach ($extra in @(
        @("System.Memory", "4.5.5"),
        @("System.Numerics.Vectors", "4.5.0"),
        @("System.Buffers", "4.5.1"),
        @("System.Runtime.CompilerServices.Unsafe", "6.0.0"),
        @("Microsoft.Bcl.AsyncInterfaces", "8.0.0"),
        @("System.Threading.Tasks.Extensions", "4.5.4"),
        @("Microsoft.Extensions.Logging.Abstractions", "8.0.2"),
        @("System.Diagnostics.DiagnosticSource", "8.0.1")
    )) { $pendientes.Enqueue($extra) }
    $vistos = @{ "mysqlconnector" = $true }
    $cuantas = 0
    while ($pendientes.Count -gt 0) {
        $d = $pendientes.Dequeue()
        $id = [string]$d[0]
        $ver = Version-Minima ([string]$d[1])
        if ($id -eq "" -or $ver -eq "") { continue }
        if ($vistos.ContainsKey($id.ToLower())) { continue }
        $vistos[$id.ToLower()] = $true

        $p = Join-Path $tmp ($id + ".nupkg")
        Bajar-Paquete $id $ver $p
        $z = [IO.Compression.ZipFile]::OpenRead($p)
        try {
            $ns2 = $z.Entries | Where-Object { $_.FullName -like "*.nuspec" -and $_.FullName -notmatch '/' } | Select-Object -First 1
            if ($ns2) { foreach ($hijo in (Leer-Dependencias (Texto-Entrada $ns2))) { $pendientes.Enqueue($hijo) } }
            $c2 = Elegir-Carpeta $z
            if ($c2) { $cuantas += (Extraer-Dlls $z $c2) }
        } finally { $z.Dispose() }
    }

    Remove-Item -Recurse -Force $tmp -ErrorAction SilentlyContinue
    if (-not (Test-Path (Join-Path $Destino "MySqlConnector.dll"))) { throw "No quedo MySqlConnector.dll" }
    ("OK " + $Version + " " + $carpeta + " + " + ($vistos.Count - 1) + " dependencias") | Set-Content -Path $estado -Encoding ASCII
} catch {
    ("ERROR: " + $_.Exception.Message) | Set-Content -Path $estado -Encoding ASCII
}
exit 0
