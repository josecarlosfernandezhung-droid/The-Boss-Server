<#
====================================================================
 SERVIDOR DE PEDIDOS - VERSION SIMPLE
====================================================================
 Flujo:
   1) El VENDEDOR (telefono) arma el pedido, COBRA al cliente y lo
      manda a la caja con el metodo de pago que uso.
   2) La CAJA (esta PC) solo APRUEBA y despacha (o rechaza).
   3) El stock sale de TU Excel y se va descontando con cada venta.

 Direcciones:
   Panel (PC)   : http://localhost:8081/            (pide usuario y clave)
   Vendedores   : http://<IP-de-esta-PC>:8081/vendedor

 Excel: se elige UNA vez en Ajustes (ruta + columnas SKU, Nombre,
 Precio y Stock). El servidor lo vigila: si cambias algo en el Excel
 se actualiza solo. Si cambias la cantidad de un producto, esa cifra
 es el nuevo punto de partida; mientras no la cambies, el servidor
 sigue descontando lo vendido. Formato: .xlsx

 Carpeta "datos": config.json, vendedores.json, usuarios.json,
 stock.json y pedidos\AAAA-MM.jsonl (una linea por cambio de pedido).
 Para respaldar todo, copia la carpeta "datos".

 Uso: doble clic en iniciar.bat (pide permisos de administrador).
====================================================================
#>

$global:puerto = 8081

# ------------------------------------------------------------------
# Carpetas
# ------------------------------------------------------------------
if ($global:TT_APPDIR) { $global:baseDir = [string]$global:TT_APPDIR }
elseif ($PSScriptRoot) { $global:baseDir = $PSScriptRoot }
else { $global:baseDir = (Get-Location).Path }
if (Test-Path -LiteralPath (Join-Path $global:baseDir "modo-instalado.txt")) {
    # Instalado con el instalador de Windows: los datos viven en ProgramData (se conservan al desinstalar/actualizar)
    $global:instalado = $true
    $global:datosDir = Join-Path ([Environment]::GetFolderPath("CommonApplicationData")) "ServidorPedidos\datos"
} else {
    $global:instalado = $false
    $global:datosDir = Join-Path $global:baseDir "datos"
}
$global:pedidosDir = Join-Path $global:datosDir "pedidos"
$global:movDir = Join-Path $global:datosDir "movimientos"
$global:histDir = Join-Path $global:datosDir "historial"
$global:actDir = Join-Path $global:datosDir "actividad"
$global:fotosDir = Join-Path $global:datosDir "fotos"
foreach ($d in @($global:datosDir, $global:pedidosDir, $global:movDir, $global:histDir, $global:fotosDir)) {
    if (-not (Test-Path -LiteralPath $d)) { New-Item -ItemType Directory -Path $d -Force | Out-Null }
}

Add-Type -AssemblyName System.Web.Extensions
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
$global:ser = New-Object System.Web.Script.Serialization.JavaScriptSerializer
$global:ser.MaxJsonLength = [int]::MaxValue
$global:ser.RecursionLimit = 100
$global:utf8 = New-Object System.Text.UTF8Encoding($false)
$global:ci = [System.Globalization.CultureInfo]::InvariantCulture

# ------------------------------------------------------------------
# Utilidades
# ------------------------------------------------------------------
function Pv($d, [string]$k) {
    if ($d -is [System.Collections.IDictionary]) { if ($d.Contains($k)) { return $d[$k] } }
    return $null
}
function A-Texto($v) { if ($null -eq $v) { return "" } return ([string]$v).Trim() }
function A-Num($v) {
    if ($null -eq $v) { return 0.0 }
    if (($v -is [double]) -or ($v -is [int]) -or ($v -is [long]) -or ($v -is [decimal])) { return [double]$v }
    $s = ([string]$v).Trim()
    if ($s -eq "") { return 0.0 }
    $d0 = 0.0
    if ([double]::TryParse($s, [System.Globalization.NumberStyles]::Float, $global:ci, [ref]$d0)) { return $d0 }
    $s = $s -replace '[^\d,\.\-]', ''
    if ($s -eq "") { return 0.0 }
    $c = $s.LastIndexOf(','); $p = $s.LastIndexOf('.')
    if ($c -ge 0 -and $p -ge 0) {
        if ($c -gt $p) { $s = $s.Replace('.', '').Replace(',', '.') } else { $s = $s.Replace(',', '') }
    } elseif ($c -ge 0) { $s = $s.Replace(',', '.') }
    $x = 0.0
    if ([double]::TryParse($s, [System.Globalization.NumberStyles]::Float, $global:ci, [ref]$x)) { return $x }
    return 0.0
}
function R2($x) { return [math]::Round([double]$x, 2, [System.MidpointRounding]::AwayFromZero) }
function A-Hash($o) {
    if ($o -is [System.Collections.IDictionary]) {
        $h = @{}
        foreach ($k in @($o.Keys)) { $h[[string]$k] = A-Hash $o[$k] }
        return $h
    }
    if (($o -is [System.Collections.IEnumerable]) -and -not ($o -is [string])) {
        $l = New-Object System.Collections.ArrayList
        foreach ($x in $o) { [void]$l.Add((A-Hash $x)) }
        return ,$l
    }
    return $o
}
# Serializador JSON propio. El de .NET falla ("referencia circular ... PSParameterizedProperty")
# cuando PowerShell envuelve listas/tablas creadas con New-Object. Este arma el texto a mano.
function Json-Texto([string]$s, $sb) {
    if ($s -notmatch '[\x00-\x1f"\\]') { [void]$sb.Append('"' + $s + '"'); return }
    [void]$sb.Append('"')
    foreach ($ch in $s.ToCharArray()) {
        $c = [int]$ch
        if ($c -eq 34) { [void]$sb.Append('\"') }
        elseif ($c -eq 92) { [void]$sb.Append('\\') }
        elseif ($c -eq 10) { [void]$sb.Append('\n') }
        elseif ($c -eq 13) { [void]$sb.Append('\r') }
        elseif ($c -eq 9) { [void]$sb.Append('\t') }
        elseif ($c -lt 32) { [void]$sb.Append(('\u{0:x4}' -f $c)) }
        else { [void]$sb.Append($ch) }
    }
    [void]$sb.Append('"')
}
function Json-Valor($o, $sb) {
    if ($null -eq $o) { [void]$sb.Append('null'); return }
    if ($o -is [string]) { Json-Texto ([string]$o) $sb; return }
    if ($o -is [char]) { Json-Texto ([string]$o) $sb; return }
    if ($o -is [bool]) { if ([bool]$o) { [void]$sb.Append('true') } else { [void]$sb.Append('false') }; return }
    if (($o -is [double]) -or ($o -is [single])) {
        $d = [double]$o
        if ([double]::IsNaN($d) -or [double]::IsInfinity($d)) { [void]$sb.Append('null') } else { [void]$sb.Append($d.ToString("R", $global:ci)) }
        return
    }
    if (($o -is [int]) -or ($o -is [long]) -or ($o -is [int16]) -or ($o -is [byte]) -or ($o -is [uint32]) -or ($o -is [uint64]) -or ($o -is [decimal])) {
        [void]$sb.Append([System.Convert]::ToString($o, $global:ci)); return
    }
    if ($o -is [System.Collections.IDictionary]) {
        [void]$sb.Append('{')
        $primero = $true
        foreach ($k in @($o.Keys)) {
            if (-not $primero) { [void]$sb.Append(',') }
            $primero = $false
            Json-Texto ([string]$k) $sb
            [void]$sb.Append(':')
            Json-Valor $o[$k] $sb
        }
        [void]$sb.Append('}')
        return
    }
    if ($o -is [System.Collections.IEnumerable]) {
        [void]$sb.Append('[')
        $primero = $true
        foreach ($x in $o) {
            if (-not $primero) { [void]$sb.Append(',') }
            $primero = $false
            Json-Valor $x $sb
        }
        [void]$sb.Append(']')
        return
    }
    Json-Texto ([string]$o) $sb
}
function A-Json($o) {
    $sb = New-Object System.Text.StringBuilder
    Json-Valor $o $sb
    return $sb.ToString()
}
function Leer-Json([string]$ruta) {
    foreach ($r in @($ruta, ($ruta + ".bak"))) {
        if (Test-Path -LiteralPath $r) {
            try {
                $t = [System.IO.File]::ReadAllText($r, $global:utf8)
                if ($t.Trim() -ne "") { return (A-Hash ($global:ser.DeserializeObject($t))) }
            } catch {}
        }
    }
    return $null
}
function Guardar-Json([string]$ruta, $obj) {
    $t = A-Json $obj
    $tmp = $ruta + ".tmp"
    [System.IO.File]::WriteAllText($tmp, $t, $global:utf8)
    if (Test-Path -LiteralPath $ruta) { try { Copy-Item -LiteralPath $ruta -Destination ($ruta + ".bak") -Force } catch {} }
    Move-Item -LiteralPath $tmp -Destination $ruta -Force
}
function Nuevo-Id { return ([guid]::NewGuid().ToString("N")).Substring(0, 8) }

# ------------------------------------------------------------------
# Estado en memoria
# ------------------------------------------------------------------
$global:cfgFile  = Join-Path $global:datosDir "config.json"
$global:vendFile = Join-Path $global:datosDir "vendedores.json"
$global:usuFile  = Join-Path $global:datosDir "usuarios.json"
$global:sesFile  = Join-Path $global:datosDir "sesiones.json"
$global:stkFile  = Join-Path $global:datosDir "stock.json"
$global:cierresFile = Join-Path $global:datosDir "cierres.json"
$global:fotosFile = Join-Path $global:datosDir "fotos.json"
$global:productosFile = Join-Path $global:datosDir "productos.json"
$global:cierresVendFile = Join-Path $global:datosDir "cierres-vendedor.json"
$global:aperturasFile = Join-Path $global:datosDir "aperturas-turno.json"
$global:overrides = @{}               # sku -> @{ nombre; precio } (editado desde el panel)
$global:cierresVend = New-Object System.Collections.ArrayList   # cierres de turno por vendedor

$global:config = $null
$global:vendedores = New-Object System.Collections.ArrayList
$global:usuarios = New-Object System.Collections.ArrayList
$global:sesiones = @{}
$global:stockEst = @{}                # sku -> @{ ex; base; vend }
$global:catalogo = New-Object System.Collections.ArrayList
$global:catIdx = @{}                  # sku -> producto
$global:catInfo = @{ cargado = $false; error = ""; hora = ""; cantidad = 0; archivo = ""; conStock = $false }
$global:verCat = 1
$global:pedidos = @{}                 # id -> pedido
$global:porDia = @{}                  # yyyy-MM-dd -> lista de pedidos
$global:porCid = @{}                  # cid -> pedido
$global:pendientes = @{}              # id -> pedido pendiente
$global:vendTotal = @{}               # sku -> cantidad aprobada (historico)
$global:ultimoId = 0
$global:movs = New-Object System.Collections.ArrayList   # entradas y mermas
$global:movTotal = @{}                # sku -> @{ ent; mer }
$global:cierres = @{}                 # dia -> datos del cierre
$global:fotos = @{}                   # sku -> version de la foto
$global:intentos = @{}                # ip -> @{ n; hasta }
$global:ips = @()

function Config-Defecto {
    $ms = New-Object System.Collections.ArrayList
    [void]$ms.Add(@{ nombre = "Efectivo"; recargo = 0.0; moneda = ""; efectivo = $true })
    [void]$ms.Add(@{ nombre = "Transferencia"; recargo = 100.0; moneda = ""; efectivo = $false })
    return @{
        negocio = "MI NEGOCIO"; pieTicket = "Gracias por su compra"; moneda = "CUP"
        excelRuta = ""; mapeo = @{ sku = ""; nombre = ""; precio = ""; stock = ""; grupo = ""; medida = ""; compra = "" }
        metodos = $ms; ocultarSinStock = $false
        monedas = (New-Object System.Collections.ArrayList)
        billetesBase = "5000,2000,1000,500,200,100,50,20,10,5,3,1"
        inicioHecho = $false
    }
}
function Normalizar-Billetes([string]$txt) {
    $l = New-Object System.Collections.ArrayList
    foreach ($p in ($txt -split '[,;\s]+')) {
        if ($p -eq "") { continue }
        $v = A-Num $p
        if ($v -gt 0 -and -not $l.Contains($v)) { [void]$l.Add($v) }
    }
    $o = @($l | Sort-Object -Descending)
    return (($o | ForEach-Object { ([double]$_).ToString("0.##", $global:ci) }) -join ",")
}
function Cargar-Config {
    $c = Config-Defecto
    $l = Leer-Json $global:cfgFile
    if ($l) {
        foreach ($k in @('negocio', 'pieTicket', 'moneda', 'excelRuta')) { $v = Pv $l $k; if ($null -ne $v) { $c[$k] = [string]$v } }
        $v = Pv $l 'ocultarSinStock'; if ($null -ne $v) { $c['ocultarSinStock'] = [bool]$v }
        # Instalaciones anteriores ya estaban en uso: no se les muestra el asistente de inicio.
        $v = Pv $l 'inicioHecho'; if ($null -ne $v) { $c['inicioHecho'] = [bool]$v } else { $c['inicioHecho'] = $true }
        $v = Pv $l 'billetesBase'; if ($null -ne $v -and ([string]$v).Trim() -ne "") { $c['billetesBase'] = Normalizar-Billetes ([string]$v) }
        $m = Pv $l 'mapeo'
        if ($m -is [System.Collections.IDictionary]) {
            foreach ($k in @('sku', 'nombre', 'precio', 'stock', 'grupo', 'medida', 'compra')) { $x = Pv $m $k; if ($null -ne $x) { $c['mapeo'][$k] = [string]$x } }
        }
        $ms = Pv $l 'metodos'
        if (($ms -is [System.Collections.IEnumerable]) -and -not ($ms -is [string])) {
            $nl = New-Object System.Collections.ArrayList
            foreach ($mm in $ms) {
                $n = A-Texto (Pv $mm 'nombre')
                if ($n -ne "") { [void]$nl.Add(@{ nombre = $n; recargo = (A-Num (Pv $mm 'recargo')); moneda = (A-Texto (Pv $mm 'moneda')).ToUpper(); efectivo = $(if ($null -ne (Pv $mm 'efectivo')) { [bool](Pv $mm 'efectivo') } else { $n -match 'efectivo|cash' }) }) }
            }
            if ($nl.Count -gt 0) { $c['metodos'] = $nl }
        }
        $mo = Pv $l 'monedas'
        if (($mo -is [System.Collections.IEnumerable]) -and -not ($mo -is [string])) {
            $ml = New-Object System.Collections.ArrayList
            foreach ($x in $mo) {
                $cd = (A-Texto (Pv $x 'codigo')).ToUpper()
                $tz = A-Num (Pv $x 'tasa')
                if ($cd -ne "" -and $tz -gt 0) { [void]$ml.Add(@{ codigo = $cd; tasa = $tz; billetes = (Normalizar-Billetes (A-Texto (Pv $x 'billetes'))) }) }
            }
            $c['monedas'] = $ml
        }
    }
    $global:config = $c
}
function Tasa-Moneda([string]$codigo) {
    if ([string]::IsNullOrWhiteSpace($codigo)) { return 1.0 }
    $cd = $codigo.Trim().ToUpper()
    if ($cd -eq ([string]$global:config['moneda']).Trim().ToUpper()) { return 1.0 }
    foreach ($m in $global:config['monedas']) {
        if (([string]$m['codigo']).ToUpper() -eq $cd) { $t = [double](A-Num $m['tasa']); if ($t -gt 0) { return $t } }
    }
    return 1.0
}
function Billetes-De([string]$codigo) {
    $cd = $codigo.Trim().ToUpper()
    $txt = ""
    if ($cd -eq ([string]$global:config['moneda']).Trim().ToUpper()) { $txt = [string]$global:config['billetesBase'] }
    else { foreach ($m in $global:config['monedas']) { if (([string]$m['codigo']).ToUpper() -eq $cd) { $txt = [string]$m['billetes'] } } }
    if ($txt -eq "") { if ($cd -eq "USD" -or $cd -eq "EUR" -or $cd -eq "MLC") { $txt = "100,50,20,10,5,2,1" } else { $txt = "100,50,20,10,5,1" } }
    $out = New-Object System.Collections.ArrayList
    foreach ($p in ($txt -split ',')) { if ($p -ne "") { [void]$out.Add([double](A-Num $p)) } }
    return ,$out
}
function Codigo-Metodo($met) {
    $c = A-Texto $met['moneda']
    if ($c -eq "") { return [string]$global:config['moneda'] }
    return $c
}
function Total-Base($p) {
    if ($p.ContainsKey('totalBase')) { return [double](A-Num $p['totalBase']) }
    return [double](A-Num $p['total'])
}
function Guardar-Config { Guardar-Json $global:cfgFile $global:config }

function Cargar-Lista([string]$ruta, $destino) {
    $destino.Clear()
    $l = Leer-Json $ruta
    $lista = Pv $l 'lista'
    if ($lista -is [System.Collections.IEnumerable]) { foreach ($x in $lista) { [void]$destino.Add($x) } }
}
function Guardar-Vendedores { Guardar-Json $global:vendFile @{ lista = $global:vendedores } }
function Guardar-Usuarios { Guardar-Json $global:usuFile @{ lista = $global:usuarios } }
function Guardar-Stock {
    if ($global:stockSucio.Count -eq 0) { return }
    $lista = @($global:stockSucio.Keys)
    try { DB-Guardar-Productos $lista; $global:stockSucio = @{} } catch { Write-Host (" Error guardando stock en la base: " + $_.Exception.Message) }
}
function Guardar-Sesiones { try { Guardar-Json $global:sesFile @{ tokens = $global:sesiones } } catch {} }

function Cargar-Stock {
    $global:stockEst = @{}
    $l = Leer-Json $global:stkFile
    $e = Pv $l 'est'
    if ($e -is [System.Collections.IDictionary]) {
        foreach ($k in @($e.Keys)) {
            $x = $e[$k]
            $global:stockEst[[string]$k] = @{ ex = (A-Num (Pv $x 'ex')); base = (A-Num (Pv $x 'base')); vend = (A-Num (Pv $x 'vend')); aj = (A-Num (Pv $x 'aj')) }
        }
    }
}
function Cargar-Sesiones {
    $global:sesiones = @{}
    $l = Leer-Json $global:sesFile
    $t = Pv $l 'tokens'
    if ($t -is [System.Collections.IDictionary]) {
        foreach ($k in @($t.Keys)) {
            $s = $t[$k]
            if ([long](A-Num (Pv $s 'exp')) -gt [DateTime]::Now.Ticks) { $global:sesiones[[string]$k] = $s }
        }
    }
}

# ------------------------------------------------------------------
# Lectura de Excel (.xlsx) sin depender de nada externo
# ------------------------------------------------------------------
function Texto-Entrada($zip, [string]$nombre) {
    $e = $zip.GetEntry($nombre)
    if ($null -eq $e) { return $null }
    $sr = New-Object System.IO.StreamReader($e.Open(), $global:utf8)
    try { return $sr.ReadToEnd() } finally { $sr.Dispose() }
}
function Col-Indice([string]$ref) {
    $n = 0
    foreach ($ch in $ref.ToCharArray()) {
        $c = [int]$ch
        if ($c -ge 65 -and $c -le 90) { $n = $n * 26 + ($c - 64) }
        elseif ($c -ge 97 -and $c -le 122) { $n = $n * 26 + ($c - 96) }
        else { break }
    }
    return ($n - 1)
}
function Col-Letra([int]$i) {
    $s = ""
    $i = $i + 1
    while ($i -gt 0) { $m = ($i - 1) % 26; $s = ([string][char](65 + $m)) + $s; $i = [int][math]::Floor(($i - 1) / 26) }
    return $s
}
function Elegir-Excel {
    # Abre la ventana de Windows para elegir el .xlsx (corre en un proceso STA aparte)
    $script = 'Add-Type -AssemblyName System.Windows.Forms; $d = New-Object System.Windows.Forms.OpenFileDialog; $d.Filter = "Excel (*.xlsx)|*.xlsx"; $d.Title = "Elegir el Excel de productos"; $d.CheckFileExists = $true; if ($d.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { [Console]::Out.Write($d.FileName) }'
    try {
        $out = & powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -Command $script 2>$null
        return ([string]($out -join "")).Trim()
    } catch { return "" }
}
function Leer-Excel([string]$ruta) {
    if (-not (Test-Path -LiteralPath $ruta)) { throw "No se encontro el archivo: $ruta" }
    $ext = [System.IO.Path]::GetExtension($ruta).ToLower()
    if ($ext -ne ".xlsx" -and $ext -ne ".xlsm") { throw "El archivo debe ser .xlsx. Si es .xls, abrelo en Excel y guardalo como .xlsx" }
    $fs = New-Object System.IO.FileStream($ruta, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
    $ms = New-Object System.IO.MemoryStream
    try { $fs.CopyTo($ms) } finally { $fs.Dispose() }
    $ms.Position = 0
    $zip = New-Object System.IO.Compression.ZipArchive($ms, [System.IO.Compression.ZipArchiveMode]::Read)
    try {
        $comp = New-Object System.Collections.ArrayList
        $txt = Texto-Entrada $zip "xl/sharedStrings.xml"
        if ($txt) {
            $d = New-Object System.Xml.XmlDocument
            $d.LoadXml($txt)
            foreach ($si in $d.SelectNodes("//*[local-name()='si']")) {
                $partes = New-Object System.Collections.ArrayList
                foreach ($t in $si.SelectNodes(".//*[local-name()='t']")) { [void]$partes.Add($t.InnerText) }
                [void]$comp.Add(($partes -join ""))
            }
        }
        $hojaPath = $null
        $wbTxt = Texto-Entrada $zip "xl/workbook.xml"
        $relTxt = Texto-Entrada $zip "xl/_rels/workbook.xml.rels"
        if ($wbTxt -and $relTxt) {
            $dw = New-Object System.Xml.XmlDocument; $dw.LoadXml($wbTxt)
            $dr = New-Object System.Xml.XmlDocument; $dr.LoadXml($relTxt)
            $sh = $dw.SelectSingleNode("//*[local-name()='sheet']")
            if ($sh) {
                $rid = $sh.GetAttribute("id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships")
                foreach ($rel in $dr.SelectNodes("//*[local-name()='Relationship']")) {
                    if ($rel.GetAttribute("Id") -eq $rid) {
                        $tg = $rel.GetAttribute("Target")
                        if ($tg.StartsWith("/")) { $hojaPath = $tg.TrimStart("/") } else { $hojaPath = "xl/" + $tg }
                    }
                }
            }
        }
        if ((-not $hojaPath) -or ($null -eq $zip.GetEntry($hojaPath))) { $hojaPath = "xl/worksheets/sheet1.xml" }
        $sx = Texto-Entrada $zip $hojaPath
        if (-not $sx) { throw "No se pudo leer la primera hoja del Excel." }
        $ds = New-Object System.Xml.XmlDocument
        $ds.LoadXml($sx)
        $filas = New-Object System.Collections.ArrayList
        foreach ($row in $ds.SelectNodes("//*[local-name()='row']")) {
            $celdas = @{}
            $max = -1
            $pos = 0
            foreach ($c in $row.ChildNodes) {
                if ($c.LocalName -ne "c") { continue }
                $ref = $c.GetAttribute("r")
                if ($ref) { $idx = Col-Indice $ref } else { $idx = $pos }
                if ($idx -lt 0) { continue }
                $pos = $idx + 1
                $tipo = $c.GetAttribute("t")
                $val = ""
                if ($tipo -eq "inlineStr") {
                    $partes = New-Object System.Collections.ArrayList
                    foreach ($t in $c.SelectNodes(".//*[local-name()='t']")) { [void]$partes.Add($t.InnerText) }
                    $val = ($partes -join "")
                } else {
                    $vTxt = $null
                    foreach ($ch in $c.ChildNodes) { if ($ch.LocalName -eq "v") { $vTxt = $ch.InnerText } }
                    if ($null -ne $vTxt) {
                        if ($tipo -eq "s") {
                            $i = [int]$vTxt
                            if ($i -ge 0 -and $i -lt $comp.Count) { $val = [string]$comp[$i] }
                        } else { $val = [string]$vTxt }
                    }
                }
                $celdas[$idx] = $val
                if ($idx -gt $max) { $max = $idx }
            }
            if ($max -lt 0) { continue }
            $arr = New-Object string[] ($max + 1)
            for ($k = 0; $k -le $max; $k++) { if ($celdas.ContainsKey($k)) { $arr[$k] = [string]$celdas[$k] } else { $arr[$k] = "" } }
            [void]$filas.Add($arr)
        }
        return @{ filas = $filas }
    } finally { $zip.Dispose() }
}
function Celda($f, [int]$i) { if ($i -lt 0 -or $i -ge $f.Length) { return "" } return [string]$f[$i] }
function Buscar-Columna($enc, [string]$nombre) {
    if ([string]::IsNullOrWhiteSpace($nombre)) { return -1 }
    $n = $nombre.Trim().ToLower()
    for ($i = 0; $i -lt $enc.Length; $i++) { if (([string]$enc[$i]).Trim().ToLower() -eq $n) { return $i } }
    return -1
}

# ------------------------------------------------------------------
# Catalogo + stock
# ------------------------------------------------------------------
# ------------------------------------------------------------------
# Catalogo: la fuente de verdad es la tabla productos de MariaDB.
# Cada fila (sku) guarda: b = datos del Excel, ov = ediciones del panel, e = stock.
# El Excel solo se importa (al guardar Ajustes, o la primera vez).
# Las lecturas siguen en memoria; cada cambio se escribe en la base.
# ------------------------------------------------------------------
$global:recsProd = @{}
$global:stockSucio = @{}
function DB-Abrir {
    if ($null -eq $global:dbCfg) { throw "La base de datos no esta configurada (Ajustes)." }
    Cargar-Conector
    $c = New-Object MySqlConnector.MySqlConnection (Cadena-BD ([string]$global:dbCfg['usuario']) ([string]$global:dbCfg['clave']) ([string]$global:dbCfg['bd']))
    $c.Open()
    return $c
}
function DB-Guardar-Productos($lista) {
    if ($null -eq $lista -or @($lista).Count -eq 0) { return }
    $c = DB-Abrir
    try {
        $tr = $c.BeginTransaction()
        $cmd = $c.CreateCommand()
        $cmd.Transaction = $tr
        $cmd.CommandText = "INSERT INTO productos (sku, datos) VALUES (@s, @d) ON DUPLICATE KEY UPDATE datos = @d"
        [void]$cmd.Parameters.Add("@s", [MySqlConnector.MySqlDbType]::VarChar, 64)
        [void]$cmd.Parameters.Add("@d", [MySqlConnector.MySqlDbType]::LongText)
        foreach ($sku in @($lista)) {
            $cmd.Parameters["@s"].Value = [string]$sku
            $cmd.Parameters["@d"].Value = (A-Json $global:recsProd[[string]$sku])
            [void]$cmd.ExecuteNonQuery()
        }
        $tr.Commit()
        $cmd.Dispose()
        $tr.Dispose()
    } finally { $c.Close(); $c.Dispose() }
}
function DB-Cargar-Productos {
    $recs = @{}
    $c = DB-Abrir
    try {
        $cmd = $c.CreateCommand()
        $cmd.CommandText = "SELECT sku, datos FROM productos"
        $rd = $cmd.ExecuteReader()
        while ($rd.Read()) {
            $sku = [string]$rd.GetString(0)
            $r = A-Hash ($global:ser.DeserializeObject([string]$rd.GetString(1)))
            if ($null -ne $r) { $recs[$sku] = $r }
        }
        $rd.Close()
        $cmd.Dispose()
    } finally { $c.Close(); $c.Dispose() }
    return $recs
}
function Armar-Catalogo {
    $lista = New-Object System.Collections.ArrayList
    $idx = @{}
    $global:overrides = @{}
    $global:stockEst = @{}
    $hayStock = $false
    $ordenados = @($global:recsProd.Keys | Where-Object { $null -ne $global:recsProd[$_]['b'] } | Sort-Object { [int](A-Num $global:recsProd[$_]['b']['ord']) })
    foreach ($sku in $ordenados) {
        $rec = $global:recsProd[$sku]
        $b = $rec['b']
        $p = @{ sku = [string]$sku; nombre = [string]$b['nombre']; precio = (R2 (A-Num $b['precio'])); grupo = [string]$b['grupo']; medida = [string]$b['medida']; compra = (R2 (A-Num $b['compra'])); barras = ""; descripcion = ""; oculto = $false; minimo = 0.0; vence = ""; stock = $null }
        $ov = $rec['ov']
        if ($null -ne $ov) {
            if (([string]$ov['nombre']).Trim() -ne "") { $p['nombre'] = ([string]$ov['nombre']).Trim() }
            if ($null -ne $ov['precio']) { $p['precio'] = R2 (A-Num $ov['precio']) }
            if ($null -ne $ov['grupo']) { $p['grupo'] = [string]$ov['grupo'] }
            if ($null -ne $ov['medida']) { $p['medida'] = [string]$ov['medida'] }
            if ($null -ne $ov['compra']) { $p['compra'] = R2 (A-Num $ov['compra']) }
            if ($null -ne $ov['barras']) { $p['barras'] = [string]$ov['barras'] }
            if ($null -ne $ov['descripcion']) { $p['descripcion'] = [string]$ov['descripcion'] }
            if ($null -ne $ov['oculto']) { $p['oculto'] = ([string]$ov['oculto'] -eq "1") }
            if ($null -ne $ov['minimo']) { $p['minimo'] = R2 (A-Num $ov['minimo']) }
            if ($null -ne $ov['vence']) { $p['vence'] = [string]$ov['vence'] }
            $global:overrides[[string]$sku] = $ov
        }
        if ([bool]$b['conStock']) {
            $hayStock = $true
            $e = $rec['e']
            if ($null -ne $e) { $global:stockEst[[string]$sku] = $e; $p['stock'] = Stock-De $e }
        }
        $idx[[string]$sku] = $p
        [void]$lista.Add($p)
    }
    $global:catalogo = $lista
    $global:catIdx = $idx
    $global:catInfo = @{ cargado = $true; error = ""; hora = (Get-Date).ToString("HH:mm:ss", $global:ci); cantidad = $lista.Count; archivo = [string]$global:config['excelRuta']; conStock = $hayStock }
    $global:verCat++
    return $global:catInfo
}
# Importa el Excel a la base (solo lo que dice el Excel; ediciones y stock se conservan)
function Cargar-Catalogo {
    $cfg = $global:config
    $m = $cfg['mapeo']
    try {
        if ([string]::IsNullOrWhiteSpace([string]$cfg['excelRuta'])) { throw "Falta elegir el archivo Excel (Ajustes)." }
        if ([string]::IsNullOrWhiteSpace([string]$m['sku']) -or [string]::IsNullOrWhiteSpace([string]$m['nombre']) -or [string]::IsNullOrWhiteSpace([string]$m['precio'])) {
            throw "Faltan elegir las columnas SKU, Nombre y Precio (Ajustes)."
        }
        $ex = Leer-Excel ([string]$cfg['excelRuta'])
        $filas = $ex['filas']
        if ($filas.Count -lt 1) { throw "El Excel esta vacio." }
        $enc = $filas[0]
        $iSku = Buscar-Columna $enc ([string]$m['sku'])
        $iNom = Buscar-Columna $enc ([string]$m['nombre'])
        $iPre = Buscar-Columna $enc ([string]$m['precio'])
        $iStk = Buscar-Columna $enc ([string]$m['stock'])
        $iGrp = Buscar-Columna $enc ([string]$m['grupo'])
        $iMed = Buscar-Columna $enc ([string]$m['medida'])
        $iCom = Buscar-Columna $enc ([string]$m['compra'])
        if ($iSku -lt 0) { throw "No encuentro la columna '$($m['sku'])' en la primera fila del Excel." }
        if ($iNom -lt 0) { throw "No encuentro la columna '$($m['nombre'])' en la primera fila del Excel." }
        if ($iPre -lt 0) { throw "No encuentro la columna '$($m['precio'])' en la primera fila del Excel." }
        $cambiados = New-Object System.Collections.ArrayList
        $vistos = @{}
        for ($r = 1; $r -lt $filas.Count; $r++) {
            $f = $filas[$r]
            $sku = (Celda $f $iSku).Trim()
            if ($sku -eq "") { continue }
            if ($vistos.ContainsKey($sku)) { continue }
            $vistos[$sku] = $true
            $nombre = (Celda $f $iNom).Trim()
            if ($nombre -eq "") { $nombre = $sku }
            $precioX = R2 (A-Num (Celda $f $iPre))
            $grupoX = ""; if ($iGrp -ge 0) { $grupoX = (Celda $f $iGrp).Trim() }
            $medidaX = ""; if ($iMed -ge 0) { $medidaX = (Celda $f $iMed).Trim() }
            $compraX = 0.0; if ($iCom -ge 0) { $compraX = R2 (A-Num (Celda $f $iCom)) }
            $q = 0.0; if ($iStk -ge 0) { $q = A-Num (Celda $f $iStk) }
            $rec = $global:recsProd[$sku]
            if ($null -eq $rec) {
                $rec = @{ b = $null; ov = $global:overrides[$sku]; e = $global:stockEst[$sku] }
                $global:recsProd[$sku] = $rec
            }
            $rec['b'] = @{ nombre = $nombre; precio = $precioX; grupo = $grupoX; medida = $medidaX; compra = $compraX; conStock = ($iStk -ge 0); ord = $r }
            if ($iStk -ge 0) {
                $e = $rec['e']
                if ($null -eq $e) {
                    $e = @{ ex = $q; base = $q; vend = 0.0; aj = 0.0 }
                    $rec['e'] = $e
                } elseif ([double]$e['ex'] -ne $q) {
                    $e['ex'] = $q; $e['base'] = $q; $e['vend'] = 0.0; $e['aj'] = 0.0
                }
            }
            [void]$cambiados.Add($sku)
        }
        # Productos que ya no estan en el Excel dejan de mostrarse (no se borran)
        foreach ($sku in @($global:recsProd.Keys)) {
            if (-not $vistos.ContainsKey([string]$sku) -and $null -ne $global:recsProd[$sku]['b']) {
                $global:recsProd[$sku]['b'] = $null
                [void]$cambiados.Add([string]$sku)
            }
        }
        DB-Guardar-Productos @($cambiados)
        $global:stockSucio = @{}
        return (Armar-Catalogo)
    } catch {
        $global:catInfo = @{ cargado = $false; error = [string]$_.Exception.Message; hora = ""; cantidad = 0; archivo = [string]$cfg['excelRuta']; conStock = $false }
        $global:verCat++
        return $global:catInfo
    }
}
# Arranque: lee el catalogo de la base. Si la tabla esta vacia y hay Excel, lo importa una vez.
function Cargar-Catalogo-BD {
    try {
        $global:recsProd = DB-Cargar-Productos
        if ($global:recsProd.Count -eq 0 -and -not [string]::IsNullOrWhiteSpace([string]$global:config['excelRuta'])) { return (Cargar-Catalogo) }
        return (Armar-Catalogo)
    } catch {
        $global:catInfo = @{ cargado = $false; error = [string]$_.Exception.Message; hora = ""; cantidad = 0; archivo = [string]$global:config['excelRuta']; conStock = $false }
        $global:verCat++
        return $global:catInfo
    }
}
function Stock-De($e) { return [math]::Round([double]$e['base'] - [double]$e['vend'] + [double]$e['aj'], 4) }
function Mover-Stock([string]$sku, [double]$cant) {
    $e = $global:stockEst[$sku]
    if ($null -eq $e) { return }
    $nv = [double]$e['vend'] + $cant
    if ($nv -lt 0) { $nv = 0.0 }
    $e['vend'] = $nv
    $global:stockSucio[$sku] = $true
    $p = $global:catIdx[$sku]
    if ($null -ne $p -and $null -ne $p['stock']) { $p['stock'] = Stock-De $e }
}

# Vigila el Excel: si cambia en disco, se vuelve a leer solo
$global:excelFirma = ""
$global:excelReintento = [DateTime]::MinValue
$global:ultimoErrExcel = ""
function Vigilar-Excel {
    $ruta = [string]$global:config['excelRuta']
    if ([string]::IsNullOrWhiteSpace($ruta)) { return }
    if ((Get-Date) -lt $global:excelReintento) { return }
    $firma = ""
    try {
        $fi = Get-Item -LiteralPath $ruta -ErrorAction Stop
        $firma = [string]$fi.LastWriteTimeUtc.Ticks + "|" + [string]$fi.Length
    } catch { return }
    if ($firma -eq $global:excelFirma) { return }
    $r = Cargar-Catalogo
    if ($r['cargado']) {
        $global:excelFirma = $firma
        $global:ultimoErrExcel = ""
        Write-Host (" Excel actualizado: {0} productos ({1})" -f $r['cantidad'], $r['hora'])
    } else {
        $global:excelReintento = (Get-Date).AddSeconds(10)
        if ($global:ultimoErrExcel -ne $r['error']) { $global:ultimoErrExcel = [string]$r['error']; Write-Host (" Aviso Excel: " + $r['error']) }
    }
}

# ------------------------------------------------------------------
# Pedidos
# ------------------------------------------------------------------
function Indexar-Pedido($p) {
    $id = [int](A-Num $p['id'])
    $global:pedidos[$id] = $p
    $dia = [string]$p['dia']
    if (-not $global:porDia.ContainsKey($dia)) { $global:porDia[$dia] = New-Object System.Collections.ArrayList }
    $found = $false
    $l = $global:porDia[$dia]
    for ($i = 0; $i -lt $l.Count; $i++) { if ([int](A-Num $l[$i]['id']) -eq $id) { $l[$i] = $p; $found = $true; break } }
    if (-not $found) { [void]$l.Add($p) }
    $cid = [string]$p['cid']
    if ($cid -ne "") { $global:porCid[$cid] = $p }
    if ([string]$p['estado'] -eq "pendiente") { $global:pendientes[$id] = $p } else { $global:pendientes.Remove($id) }
    if ($id -gt $global:ultimoId) { $global:ultimoId = $id }
}
# ------------------------------------------------------------------
# Persistencia en MariaDB: pedidos, movimientos, aperturas, cierres por vendedor y actividad.
# Si una tabla esta vacia y todavia hay archivos antiguos, se importan una sola vez.
# ------------------------------------------------------------------
$global:apGuardadas = @{}
$global:cvGuardadas = @{}
function Recortar19($v) { $t = [string]$v; if ($t.Length -gt 19) { return $t.Substring(0, 19) }; return $t }
function DB-Leer-Datos([string]$sql) {
    $out = New-Object System.Collections.ArrayList
    $c = DB-Abrir
    try {
        $cmd = $c.CreateCommand()
        $cmd.CommandText = $sql
        $rd = $cmd.ExecuteReader()
        while ($rd.Read()) { [void]$out.Add([string]$rd.GetString(0)) }
        $rd.Close()
        $cmd.Dispose()
    } finally { $c.Close(); $c.Dispose() }
    return ,$out
}
function DB-Leer-Hashes([string]$sql) {
    $out = New-Object System.Collections.ArrayList
    try {
        foreach ($t in (DB-Leer-Datos $sql)) {
            try { [void]$out.Add((A-Hash ($global:ser.DeserializeObject($t)))) } catch {}
        }
    } catch { Write-Host (" Error leyendo la base: " + $_.Exception.Message) }
    return ,$out
}
# Ejecuta el mismo INSERT para cada fila dentro de una sola transaccion
function DB-Lote([string]$sql, $filas) {
    $lista = @($filas)
    if ($lista.Count -eq 0) { return }
    $c = DB-Abrir
    try {
        $tr = $c.BeginTransaction()
        $cmd = $c.CreateCommand()
        $cmd.Transaction = $tr
        $cmd.CommandText = $sql
        foreach ($f in $lista) {
            $cmd.Parameters.Clear()
            foreach ($k in $f.Keys) { [void]$cmd.Parameters.AddWithValue($k, [string]$f[$k]) }
            [void]$cmd.ExecuteNonQuery()
        }
        $tr.Commit()
        $cmd.Dispose()
        $tr.Dispose()
    } finally { $c.Close(); $c.Dispose() }
}
function DB-Pedidos-Lote($lista) {
    $filas = @()
    foreach ($p in @($lista)) {
        $filas += ,@{ '@id' = [string][int](A-Num $p['id']); '@cid' = [string]$p['cid']; '@dia' = [string]$p['dia']; '@vid' = [string]$p['vendedorId']; '@est' = [string]$p['estado']; '@d' = (A-Json $p) }
    }
    DB-Lote "INSERT INTO pedidos (id, cid, dia, vendedor_id, estado, datos) VALUES (@id, @cid, @dia, @vid, @est, @d) ON DUPLICATE KEY UPDATE cid = @cid, dia = @dia, vendedor_id = @vid, estado = @est, datos = @d" $filas
}
function DB-Aperturas-Lote($lista) {
    $filas = @()
    foreach ($a in @($lista)) { $filas += ,@{ '@id' = [string]$a['id']; '@vid' = [string]$a['vendedorId']; '@h' = (Recortar19 $a['hora']); '@d' = (A-Json $a) } }
    DB-Lote "INSERT INTO aperturas (id, vendedor_id, hora, datos) VALUES (@id, @vid, @h, @d) ON DUPLICATE KEY UPDATE vendedor_id = @vid, hora = @h, datos = @d" $filas
}
function DB-CierresVend-Lote($lista) {
    $filas = @()
    foreach ($a in @($lista)) { $filas += ,@{ '@id' = [string]$a['id']; '@vid' = [string]$a['vendedorId']; '@h' = (Recortar19 $a['hora']); '@d' = (A-Json $a) } }
    DB-Lote "INSERT INTO cierres_vendedor (id, vendedor_id, hora, datos) VALUES (@id, @vid, @h, @d) ON DUPLICATE KEY UPDATE vendedor_id = @vid, hora = @h, datos = @d" $filas
}
# Movimientos y actividad solo se agregan (no se editan)
function DB-Insertar-Lote([string]$tabla, $lista) {
    $filas = @()
    foreach ($m in @($lista)) { $filas += ,@{ '@f' = (Recortar19 $m['fecha']); '@d' = (A-Json $m) } }
    if ($tabla -eq "movimientos") { $sql = "INSERT INTO movimientos (fecha, datos) VALUES (@f, @d)" } else { $sql = "INSERT INTO actividad (fecha, datos) VALUES (@f, @d)" }
    DB-Lote $sql $filas
}
function Leer-Lineas-Dir([string]$dir) {
    $out = New-Object System.Collections.ArrayList
    foreach ($a in @(Get-ChildItem -LiteralPath $dir -Filter "*.jsonl" -ErrorAction SilentlyContinue | Sort-Object Name)) {
        foreach ($linea in [System.IO.File]::ReadAllLines($a.FullName, $global:utf8)) {
            if ($linea.Trim() -eq "") { continue }
            try { [void]$out.Add((A-Hash ($global:ser.DeserializeObject($linea)))) } catch {}
        }
    }
    return ,$out
}
function Leer-Lista-Legacy([string]$ruta) {
    $out = New-Object System.Collections.ArrayList
    $l = Leer-Json $ruta
    $lista = Pv $l 'lista'
    if ($lista -is [System.Collections.IEnumerable]) { foreach ($x in $lista) { [void]$out.Add($x) } }
    return ,$out
}
function Guardar-LineaPedido($p) { DB-Pedidos-Lote @($p) }
function Cargar-Pedidos {
    $global:pedidos = @{}; $global:porDia = @{}; $global:porCid = @{}; $global:pendientes = @{}; $global:vendTotal = @{}; $global:ultimoId = 0
    $ult = @{}
    $lista = DB-Leer-Hashes "SELECT datos FROM pedidos ORDER BY id"
    if ($lista.Count -eq 0) {
        foreach ($p in (Leer-Lineas-Dir $global:pedidosDir)) { $ult[[int](A-Num $p['id'])] = $p }
        if ($ult.Count -gt 0) {
            try { DB-Pedidos-Lote @($ult.Values); Write-Host (" Pedidos importados a la base: {0}" -f $ult.Count) } catch { Write-Host (" Error importando pedidos: " + $_.Exception.Message) }
        }
    } else {
        foreach ($p in $lista) { $ult[[int](A-Num $p['id'])] = $p }
    }
    foreach ($id in @($ult.Keys | Sort-Object)) {
        $p = $ult[$id]
        if ([string]$p['vendedorId'] -eq "admin") { $p['vendedor'] = "Administradora" }
        Indexar-Pedido $p
        if ([string]$p['estado'] -eq "aprobado") { Sumar-Vendido $p }
    }
}
function Cargar-Movimientos {
    $global:movs = New-Object System.Collections.ArrayList
    $global:movTotal = @{}
    $lista = DB-Leer-Hashes "SELECT datos FROM movimientos ORDER BY id"
    if ($lista.Count -eq 0) {
        $viejos = Leer-Lineas-Dir $global:movDir
        if ($viejos.Count -gt 0) {
            try { DB-Insertar-Lote "movimientos" $viejos; Write-Host (" Movimientos importados a la base: {0}" -f $viejos.Count) } catch { Write-Host (" Error importando movimientos: " + $_.Exception.Message) }
            $lista = $viejos
        }
    }
    foreach ($m in $lista) { [void]$global:movs.Add($m); Sumar-Mov $m }
}
function Importar-Actividad-Legacy {
    $existe = DB-Leer-Datos "SELECT datos FROM actividad LIMIT 1"
    if ($existe.Count -eq 0) {
        $viejos = Leer-Lineas-Dir $global:actDir
        if ($viejos.Count -gt 0) { DB-Insertar-Lote "actividad" $viejos; Write-Host (" Actividad importada a la base: {0}" -f $viejos.Count) }
    }
}
function Cargar-CierresVend {
    $global:cierresVend = New-Object System.Collections.ArrayList
    $global:cvGuardadas = @{}
    $lista = DB-Leer-Hashes "SELECT datos FROM cierres_vendedor ORDER BY hora"
    $okDB = $true
    if ($lista.Count -eq 0) {
        $lista = Leer-Lista-Legacy $global:cierresVendFile
        if ($lista.Count -gt 0) { try { DB-CierresVend-Lote $lista } catch { $okDB = $false; Write-Host (" Error importando cierres: " + $_.Exception.Message) } }
    }
    foreach ($x in $lista) { [void]$global:cierresVend.Add($x); if ($okDB) { $global:cvGuardadas[[string]$x['id']] = $true } }
}
function Guardar-CierresVend {
    $nuevos = @()
    foreach ($x in @($global:cierresVend)) { if (-not $global:cvGuardadas.ContainsKey([string]$x['id'])) { $nuevos += ,$x } }
    if ($nuevos.Count -eq 0) { return }
    try { DB-CierresVend-Lote $nuevos; foreach ($x in $nuevos) { $global:cvGuardadas[[string]$x['id']] = $true } } catch { Write-Host (" Error guardando cierre: " + $_.Exception.Message) }
}
function Cargar-Aperturas {
    $global:aperturas = New-Object System.Collections.ArrayList
    $global:apGuardadas = @{}
    $lista = DB-Leer-Hashes "SELECT datos FROM aperturas ORDER BY hora"
    $okDB = $true
    if ($lista.Count -eq 0) {
        $lista = Leer-Lista-Legacy $global:aperturasFile
        if ($lista.Count -gt 0) { try { DB-Aperturas-Lote $lista } catch { $okDB = $false; Write-Host (" Error importando aperturas: " + $_.Exception.Message) } }
    }
    foreach ($x in $lista) { [void]$global:aperturas.Add($x); if ($okDB) { $global:apGuardadas[[string]$x['id']] = $true } }
}
function Guardar-Aperturas {
    $nuevas = @()
    foreach ($x in @($global:aperturas)) { if (-not $global:apGuardadas.ContainsKey([string]$x['id'])) { $nuevas += ,$x } }
    if ($nuevas.Count -eq 0) { return }
    try { DB-Aperturas-Lote $nuevas; foreach ($x in $nuevas) { $global:apGuardadas[[string]$x['id']] = $true } } catch { Write-Host (" Error guardando apertura: " + $_.Exception.Message) }
}
function Cargar-Persistencia {
    # Las tablas ya crean su indice "idx_fecha"; aqui solo se completa si una tabla antigua no lo tiene (sin duplicarlo).
    try { $ci = DB-Abrir; try { SQL-Exec $ci "CREATE INDEX IF NOT EXISTS idx_fecha ON actividad (fecha)"; SQL-Exec $ci "CREATE INDEX IF NOT EXISTS idx_fecha ON movimientos (fecha)" } finally { $ci.Close(); $ci.Dispose() } } catch { Write-Host (" No pude crear indices: " + $_.Exception.Message) }
    try { Cargar-Pedidos } catch { Write-Host (" Error cargando pedidos: " + $_.Exception.Message) }
    try { Importar-Actividad-Legacy } catch { Write-Host (" Error importando actividad: " + $_.Exception.Message) }
    try { Cargar-Movimientos } catch { Write-Host (" Error cargando movimientos: " + $_.Exception.Message) }
    try { Cargar-CierresVend } catch { Write-Host (" Error cargando cierres: " + $_.Exception.Message) }
    try { Cargar-Aperturas } catch { Write-Host (" Error cargando aperturas: " + $_.Exception.Message) }
}
function Leer-Actividad([string]$desde, [string]$hasta) {
    $r = Rango-Txt $desde $hasta
    $lista = DB-Leer-Hashes ("SELECT datos FROM actividad WHERE fecha >= '" + $r[0] + " 00:00:00' AND fecha <= '" + $r[1] + " 23:59:59' ORDER BY fecha DESC, id DESC LIMIT 500")
    return (A-Lista @($lista))
}
function Sumar-Vendido($p) {
    foreach ($it in $p['items']) {
        $sku = [string]$it['sku']
        $q = [double](A-Num $it['cant'])
        if ($global:vendTotal.ContainsKey($sku)) { $global:vendTotal[$sku] = [double]$global:vendTotal[$sku] + $q } else { $global:vendTotal[$sku] = $q }
    }
}
function Buscar-Metodo([string]$n) {
    $b = $n.Trim().ToLower()
    foreach ($m in $global:config['metodos']) { if (([string]$m['nombre']).ToLower() -eq $b) { return $m } }
    return $null
}
function Crear-Pedido($vend, $body, [bool]$aprobarYa = $false, $reemplaza = $null) {
    $cid = A-Texto (Pv $body 'cid')
    if ($null -eq $reemplaza -and $cid -ne "" -and $global:porCid.ContainsKey($cid)) { return @{ ok = $true; pedido = $global:porCid[$cid]; repetido = $true } }
    $met = Buscar-Metodo (A-Texto (Pv $body 'metodo'))
    if ($null -eq $met) { return @{ ok = $false; error = "Metodo de pago no valido." } }
    $itemsIn = Pv $body 'items'
    if (($null -eq $itemsIn) -or (@($itemsIn).Count -eq 0)) { return @{ ok = $false; error = "El pedido esta vacio." } }
    $cants = @{}
    $orden = New-Object System.Collections.ArrayList
    foreach ($it in @($itemsIn)) {
        $sku = A-Texto (Pv $it 'sku')
        $cant = A-Num (Pv $it 'cant')
        if ($sku -eq "" -or $cant -le 0) { continue }
        if (-not $cants.ContainsKey($sku)) { $cants[$sku] = 0.0; [void]$orden.Add($sku) }
        $cants[$sku] = [double]$cants[$sku] + $cant
    }
    if ($orden.Count -eq 0) { return @{ ok = $false; error = "El pedido esta vacio." } }
    $viejo = @{}
    if ($null -ne $reemplaza) { foreach ($it in @($reemplaza['items'])) { $viejo[[string]$it['sku']] = [double](A-Num $it['cant']) } }
    foreach ($sku in $orden) {
        $p = $global:catIdx[$sku]
        if ($null -eq $p) { return @{ ok = $false; error = "El producto $sku ya no esta en el catalogo." } }
        $dispo = $null
        if ($null -ne $p['stock']) { $dispo = [double]$p['stock']; if ($viejo.ContainsKey($sku)) { $dispo = $dispo + [double]$viejo[$sku] } }
        if ($null -ne $dispo -and [double]$cants[$sku] -gt $dispo) {
            $quedan = [math]::Max(0, $dispo)
            return @{ ok = $false; error = ("No alcanza el stock de {0}: quedan {1}." -f $p['nombre'], $quedan) }
        }
    }
    $recargo = [double]$met['recargo']
    $tasa = Tasa-Moneda ([string]$met['moneda'])
    $codigoM = Codigo-Metodo $met
    $itemsOut = New-Object System.Collections.ArrayList
    $total = 0.0
    foreach ($sku in $orden) {
        $p = $global:catIdx[$sku]
        $pf = R2 ([double]$p['precio'] * (1 + $recargo / 100.0) / $tasa)
        $cant = [double]$cants[$sku]
        $sub = R2 ($pf * $cant)
        $total = $total + $sub
        [void]$itemsOut.Add(@{ sku = $sku; nombre = [string]$p['nombre']; cant = $cant; precioBase = [double]$p['precio']; precio = $pf; subtotal = $sub })
    }
    $totalM = R2 $total
    $efectivo = [bool]$met['efectivo']
    $recibido = 0.0; $cambio = 0.0
    if ($efectivo) {
        $recibido = R2 (A-Num (Pv $body 'recibido'))
        if ($recibido -gt 0) {
            if ($recibido -lt $totalM) { return @{ ok = $false; error = ("El monto recibido no alcanza: falta {0}." -f (R2 ($totalM - $recibido))) } }
            $cambio = R2 ($recibido - $totalM)
        }
    }
    $nota = A-Texto (Pv $body 'nota'); if ($nota.Length -gt 200) { $nota = $nota.Substring(0, 200) }
    $cliente = A-Texto (Pv $body 'cliente'); if ($cliente.Length -gt 60) { $cliente = $cliente.Substring(0, 60) }
    $desglose = A-Texto (Pv $body 'desglose'); if ($desglose.Length -gt 160) { $desglose = $desglose.Substring(0, 160) }
    $ahora = Get-Date
    $idPed = 0; $cidPed = $cid; $vidPed = [string]$vend['id']; $vnomPed = [string]$vend['nombre']
    $fechaPed = $ahora.ToString("yyyy-MM-dd HH:mm:ss", $global:ci); $diaPed = $ahora.ToString("yyyy-MM-dd", $global:ci)
    if ($null -ne $reemplaza) { $idPed = [int](A-Num $reemplaza['id']); $cidPed = [string]$reemplaza['cid']; $vidPed = [string]$reemplaza['vendedorId']; $vnomPed = [string]$reemplaza['vendedor']; $fechaPed = [string]$reemplaza['fecha']; $diaPed = [string]$reemplaza['dia'] }
    else { $global:ultimoId = $global:ultimoId + 1; $idPed = $global:ultimoId }
    if ([string]$vidPed -eq "admin") { $vnomPed = "Administradora" }
    $estadoPed = "pendiente"; if ($aprobarYa) { $estadoPed = "aprobado" }
    $ped = @{
        id = $idPed; cid = $cidPed; vendedorId = $vidPed; vendedor = $vnomPed
        fecha = $fechaPed; dia = $diaPed
        metodo = [string]$met['nombre']; recargo = $recargo; moneda = $codigoM; tasa = $tasa; items = $itemsOut; total = (R2 $total); totalBase = (R2 ((R2 $total) * $tasa))
        estado = $estadoPed; motivo = ""; aprobadoPor = $(if ($aprobarYa) { $vnomPed } else { "" }); fechaAprobado = $(if ($aprobarYa) { $fechaPed } else { "" })
        editado = $(if ($null -ne $reemplaza) { $ahora.ToString("yyyy-MM-dd HH:mm:ss", $global:ci) } else { "" }); editadoPor = $(if ($null -ne $reemplaza) { [string]$vend['nombre'] } else { "" })
        efectivo = $efectivo; recibido = $recibido; cambio = $cambio; desglose = $desglose; nota = $nota; cliente = $cliente
    }
    if ($null -ne $reemplaza) { foreach ($it in @($reemplaza['items'])) { Mover-Stock ([string]$it['sku']) (-1.0 * [double](A-Num $it['cant'])) } }
    foreach ($sku in $orden) { Mover-Stock $sku ([double]$cants[$sku]) }
    Guardar-Stock
    Indexar-Pedido $ped
    Guardar-LineaPedido $ped
    if ($aprobarYa) { Sumar-Vendido $ped }
    $global:verCat++
    Write-Host (" Pedido #{0} de {1}: {2} ({3})" -f $ped['id'], $ped['vendedor'], $ped['total'], $ped['metodo'])
    return @{ ok = $true; pedido = $ped }
}
function Cerrar-Pedido($ped, [string]$estado, [string]$motivo, [string]$quien) {
    # estado: aprobado | rechazado | cancelado   (solo desde pendiente)
    if ([string]$ped['estado'] -ne "pendiente") { return $false }
    $ped['estado'] = $estado
    $ped['motivo'] = $motivo
    $ped['aprobadoPor'] = $quien
    $ped['fechaAprobado'] = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss", $global:ci)
    if ($estado -eq "aprobado") { Sumar-Vendido $ped }
    else {
        foreach ($it in $ped['items']) { Mover-Stock ([string]$it['sku']) (-1.0 * [double](A-Num $it['cant'])) }
        Guardar-Stock
        $global:verCat++
    }
    Indexar-Pedido $ped
    Guardar-LineaPedido $ped
    return $true
}

# ------------------------------------------------------------------
# Consultas / reportes
# ------------------------------------------------------------------
function Dias-Rango([string]$desde, [string]$hasta) {
    $hoy = (Get-Date).ToString("yyyy-MM-dd", $global:ci)
    if ([string]::IsNullOrWhiteSpace($desde)) { $desde = $hoy }
    if ([string]::IsNullOrWhiteSpace($hasta)) { $hasta = $hoy }
    $d1 = [DateTime]::Today; $d2 = [DateTime]::Today
    try { $d1 = [DateTime]::ParseExact($desde, "yyyy-MM-dd", $global:ci); $d2 = [DateTime]::ParseExact($hasta, "yyyy-MM-dd", $global:ci) } catch {}
    if ($d2 -lt $d1) { $t = $d1; $d1 = $d2; $d2 = $t }
    if (($d2 - $d1).TotalDays -gt 400) { $d1 = $d2.AddDays(-400) }
    $l = New-Object System.Collections.ArrayList
    for ($d = $d1; $d -le $d2; $d = $d.AddDays(1)) { [void]$l.Add($d.ToString("yyyy-MM-dd", $global:ci)) }
    return ,$l
}
function A-Lista($coleccion) {
    $l = New-Object System.Collections.ArrayList
    foreach ($x in $coleccion) { [void]$l.Add($x) }
    return ,$l
}
function Calcular-Resumen([string]$desde, [string]$hasta) {
    $dias = Dias-Rango $desde $hasta
    $tot = 0.0; $n = 0; $admN = 0; $admT = 0.0
    $pm = @{}; $pv = @{}; $pp = @{}
    foreach ($dia in $dias) {
        $lista = $global:porDia[$dia]
        if ($null -eq $lista) { continue }
        foreach ($p in $lista) {
            if ([string]$p['estado'] -ne "aprobado") { continue }
            $t = Total-Base $p
            $tc = [double](A-Num $p['total'])
            $tp = [double](A-Num $p['tasa']); if ($tp -le 0) { $tp = 1.0 }
            $tot = $tot + $t; $n = $n + 1
            $mn = [string]$p['metodo']
            if (-not $pm.ContainsKey($mn)) { $pm[$mn] = @{ metodo = $mn; moneda = [string]$p['moneda']; n = 0; total = 0.0; cobrado = 0.0 } }
            $x = $pm[$mn]; $x['n'] = [int]$x['n'] + 1; $x['total'] = [double]$x['total'] + $t; $x['cobrado'] = [double]$x['cobrado'] + $tc
            if ([string]$p['vendedorId'] -eq "admin") { $admN = $admN + 1; $admT = $admT + $t } else {
            $vn = [string]$p['vendedor']
            if (-not $pv.ContainsKey($vn)) { $pv[$vn] = @{ vendedor = $vn; vendedorId = [string]$p['vendedorId']; n = 0; total = 0.0 } }
            $x = $pv[$vn]; $x['n'] = [int]$x['n'] + 1; $x['total'] = [double]$x['total'] + $t
            }
            foreach ($it in $p['items']) {
                $sku = [string]$it['sku']
                if (-not $pp.ContainsKey($sku)) { $pp[$sku] = @{ sku = $sku; nombre = [string]$it['nombre']; cant = 0.0; monto = 0.0 } }
                $x = $pp[$sku]; $x['cant'] = [double]$x['cant'] + [double](A-Num $it['cant']); $x['monto'] = [double]$x['monto'] + ([double](A-Num $it['subtotal']) * $tp)
            }
        }
    }
    $pendN = 0; $pendT = 0.0
    foreach ($p in $global:pendientes.Values) { $pendN = $pendN + 1; $pendT = $pendT + (Total-Base $p) }
    $porMet = A-Lista (@($pm.Values) | Sort-Object -Property @{ Expression = { [double]$_['total'] }; Descending = $true })
    $porVen = A-Lista (@($pv.Values) | Sort-Object -Property @{ Expression = { [double]$_['total'] }; Descending = $true })
    $porPro = A-Lista (@($pp.Values) | Sort-Object -Property @{ Expression = { [double]$_['monto'] }; Descending = $true })
    return @{ ok = $true; monedaBase = [string]$global:config['moneda']; total = (R2 $tot); ventas = $n; adminN = $admN; adminTotal = (R2 $admT); pendN = $pendN; pendTotal = (R2 $pendT); porMetodo = $porMet; porVendedor = $porVen; porProducto = $porPro }
}
function Calcular-Inventario {
    $hoy = (Get-Date).ToString("yyyy-MM-dd", $global:ci)
    $vh = @{}
    $lista = $global:porDia[$hoy]
    if ($null -ne $lista) {
        foreach ($p in $lista) {
            if ([string]$p['estado'] -ne "aprobado") { continue }
            foreach ($it in $p['items']) {
                $sku = [string]$it['sku']
                if ($vh.ContainsKey($sku)) { $vh[$sku] = [double]$vh[$sku] + [double](A-Num $it['cant']) } else { $vh[$sku] = [double](A-Num $it['cant']) }
            }
        }
    }
    $out = New-Object System.Collections.ArrayList
    foreach ($p in $global:catalogo) {
        $sku = [string]$p['sku']
        $vt = 0.0; if ($global:vendTotal.ContainsKey($sku)) { $vt = [double]$global:vendTotal[$sku] }
        $vd = 0.0; if ($vh.ContainsKey($sku)) { $vd = [double]$vh[$sku] }
        $en = 0.0; $me = 0.0
        if ($global:movTotal.ContainsKey($sku)) { $en = [double]$global:movTotal[$sku]['ent']; $me = [double]$global:movTotal[$sku]['mer'] }
        [void]$out.Add(@{ sku = $sku; minimo = [double]$p['minimo']; vence = [string]$p['vence']; nombre = [string]$p['nombre']; precio = [double]$p['precio']; grupo = [string]$p['grupo']; medida = [string]$p['medida']; compra = [double]$p['compra']; barras = [string]$p['barras']; descripcion = [string]$p['descripcion']; oculto = [bool]$p['oculto']; stock = $p['stock']; vendHoy = $vd; vendTotal = $vt; ent = $en; mer = $me; foto = (Foto-Version $sku) })
    }
    return ,$out
}

# ------------------------------------------------------------------
# Ediciones de producto (nombre y precio de venta; se guardan aparte del Excel)
# ------------------------------------------------------------------
function Cargar-Overrides {
    $global:overrides = @{}
    $l = Leer-Json $global:productosFile
    $o = Pv $l 'productos'
    if ($o -is [System.Collections.IDictionary]) {
        foreach ($k in @($o.Keys)) { $global:overrides[[string]$k] = $o[$k] }
    }
}
function Guardar-Overrides { }

# ------------------------------------------------------------------
# Fotos de productos (una por producto, se asigna desde el panel)
# ------------------------------------------------------------------
function Cargar-Fotos {
    $global:fotos = @{}
    $l = Leer-Json $global:fotosFile
    $f = Pv $l 'fotos'
    if ($f -is [System.Collections.IDictionary]) { foreach ($k in @($f.Keys)) { $global:fotos[[string]$k] = [int](A-Num $f[$k]) } }
}
function Guardar-Fotos { Guardar-Json $global:fotosFile @{ fotos = $global:fotos } }
function Foto-Archivo([string]$sku) {
    $sha = [System.Security.Cryptography.SHA1]::Create()
    $h = $sha.ComputeHash($global:utf8.GetBytes($sku.ToLower()))
    return (Join-Path $global:fotosDir (([BitConverter]::ToString($h)).Replace("-", "").ToLower() + ".jpg"))
}
function Foto-Version([string]$sku) {
    if ($global:fotos.ContainsKey($sku)) { return [int]$global:fotos[$sku] }
    return 0
}

# ------------------------------------------------------------------
# Entradas y mermas
# ------------------------------------------------------------------
function Sumar-Mov($m) {
    $sku = [string]$m['sku']
    if (-not $global:movTotal.ContainsKey($sku)) { $global:movTotal[$sku] = @{ ent = 0.0; mer = 0.0 } }
    $x = $global:movTotal[$sku]
    $q = [double](A-Num $m['cant'])
    if ([string]$m['tipo'] -eq "entrada") { $x['ent'] = [double]$x['ent'] + $q } else { $x['mer'] = [double]$x['mer'] + $q }
}
function Registrar-Movimiento([string]$usuario, $b) {
    $sku = A-Texto (Pv $b 'sku')
    $tipo = (A-Texto (Pv $b 'tipo')).ToLower()
    $cant = A-Num (Pv $b 'cant')
    $nota = A-Texto (Pv $b 'nota')
    $p = $global:catIdx[$sku]
    if ($null -eq $p) { return @{ ok = $false; error = "Producto no encontrado en el catalogo." } }
    if ($tipo -ne "entrada" -and $tipo -ne "merma") { return @{ ok = $false; error = "Tipo no valido." } }
    if ($cant -le 0) { return @{ ok = $false; error = "La cantidad debe ser mayor que cero." } }
    $e = $global:stockEst[$sku]
    if ($null -eq $e -or $null -eq $p['stock']) { return @{ ok = $false; error = "El catalogo no lleva stock. Elige la columna de Stock en Ajustes." } }
    if ($tipo -eq "merma" -and $cant -gt [double]$p['stock']) {
        return @{ ok = $false; error = ("No se puede dar merma de {0}: solo hay {1} en stock." -f $cant, [double]$p['stock']) }
    }
    if ($tipo -eq "entrada") { $e['aj'] = [double]$e['aj'] + $cant } else { $e['aj'] = [double]$e['aj'] - $cant }
    $p['stock'] = Stock-De $e
    Guardar-Stock
    $ahora = Get-Date
    $m = @{
        id = ($global:movs.Count + 1); fecha = $ahora.ToString("yyyy-MM-dd HH:mm:ss", $global:ci); dia = $ahora.ToString("yyyy-MM-dd", $global:ci)
        tipo = $tipo; sku = $sku; nombre = [string]$p['nombre']; cant = $cant; nota = $nota; usuario = $usuario; stockDespues = [double]$p['stock']
    }
    [void]$global:movs.Add($m)
    Sumar-Mov $m
    try { DB-Insertar-Lote "movimientos" @($m) } catch { Write-Host (" Error guardando movimiento: " + $_.Exception.Message) }
    $global:verCat++
    Write-Host (" {0} de {1}: {2} (por {3})" -f $tipo.ToUpper(), $p['nombre'], $cant, $usuario)
    Registrar-Actividad $usuario ("movimiento " + $tipo) ([string]$p['nombre'] + " x " + [string]$cant)
    return @{ ok = $true; movimiento = $m; stock = [double]$p['stock'] }
}

# ------------------------------------------------------------------
# Cierre del dia: archiva los pedidos del dia (NO se borra nada)
# ------------------------------------------------------------------
function Cargar-Cierres {
    $global:cierres = @{}
    $l = Leer-Json $global:cierresFile
    $c = Pv $l 'cierres'
    if ($c -is [System.Collections.IDictionary]) { foreach ($k in @($c.Keys)) { $global:cierres[[string]$k] = $c[$k] } }
}
function Guardar-Cierres { Guardar-Json $global:cierresFile @{ cierres = $global:cierres } }
function Cerrar-Dia([string]$usuario) {
    if ($global:pendientes.Count -gt 0) {
        return @{ ok = $false; error = ("Hay {0} pedido(s) pendiente(s) por aprobar. Aprueba o rechaza todos antes de cerrar el dia." -f $global:pendientes.Count) }
    }
    $dia = (Get-Date).ToString("yyyy-MM-dd", $global:ci)
    $lista = $global:porDia[$dia]
    if ($null -eq $lista -or $lista.Count -eq 0) { return @{ ok = $false; error = "Hoy no hay pedidos para cerrar." } }
    $r = Calcular-Resumen $dia $dia
    $maxId = 0
    foreach ($p in $lista) { $i = [int](A-Num $p['id']); if ($i -gt $maxId) { $maxId = $i } }
    $hora = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss", $global:ci)
    $archivo = Join-Path $global:histDir ($dia + ".json")
    Guardar-Json $archivo @{ dia = $dia; cerrado = $hora; usuario = $usuario; resumen = $r; pedidos = $lista }
    $global:cierres[$dia] = @{ dia = $dia; hora = $hora; usuario = $usuario; hastaId = $maxId; total = $r['total']; ventas = $r['ventas']; porMetodo = $r['porMetodo'] }
    Guardar-Cierres
    Write-Host (" Dia {0} CERRADO por {1}: {2} ventas, total {3}" -f $dia, $usuario, $r['ventas'], $r['total'])
    Registrar-Actividad $usuario "cerro el dia" $dia
    return @{ ok = $true; cierre = $global:cierres[$dia] }
}

# ------------------------------------------------------------------
# Cierre de turno por vendedor: cuenta lo que el vendedor cobró desde su
# ultimo cierre, y guarda lo que contó (billetes) y declaró (otros metodos)
# ------------------------------------------------------------------
function Apertura-Vigente([string]$vid) {
    $ult = ""
    foreach ($c in $global:cierresVend) { if ([string]$c['vendedorId'] -eq $vid) { $h = [string]$c['hora']; if ([string]::CompareOrdinal($h, $ult) -gt 0) { $ult = $h } } }
    $ap = $null
    foreach ($a in $global:aperturas) {
        if ([string]$a['vendedorId'] -ne $vid) { continue }
        $h = [string]$a['hora']
        if (([string]::CompareOrdinal($h, $ult) -gt 0) -and ($null -eq $ap -or [string]::CompareOrdinal($h, [string]$ap['hora']) -gt 0)) { $ap = $a }
    }
    return $ap
}
function Abrir-Turno([string]$vid, [string]$vnombre, $body) {
    if ($null -ne (Apertura-Vigente $vid)) { return @{ ok = $false; error = "Tu turno ya esta abierto." } }
    $codBase = ([string]$global:config['moneda']).Trim().ToUpper()
    $billetes = @{}; $efe = 0.0
    $bd = Pv $body 'billetes'
    if ($bd -is [System.Collections.IDictionary]) {
        foreach ($k in @($bd.Keys)) {
            $den = A-Num $k; $cnt = [math]::Max(0, [int](A-Num $bd[$k]))
            if ($den -le 0 -or $cnt -le 0) { continue }
            $billetes[[string]$k] = $cnt
            $efe = $efe + ($den * $cnt)
        }
    }
    $otras = @{}
    $od = Pv $body 'otras'
    if ($od -is [System.Collections.IDictionary]) {
        foreach ($k in @($od.Keys)) {
            $cod = ([string]$k).Trim().ToUpper(); $v = R2 (A-Num $od[$k])
            if ($v -gt 0 -and $cod -ne $codBase -and $cod -ne "") { $otras[$cod] = $v }
        }
    }
    $ap = @{ id = (Nuevo-Id); vendedorId = $vid; vendedor = $vnombre; hora = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss", $global:ci); efectivoBase = (R2 $efe); billetes = $billetes; otras = $otras }
    [void]$global:aperturas.Add($ap)
    Guardar-Aperturas
    Registrar-Actividad $vnombre "abrio turno" ("efectivo inicial " + (R2 $efe) + " " + $codBase)
    return @{ ok = $true; apertura = $ap }
}
function Turno-De([string]$vid) {
    $ult = $null
    foreach ($c in $global:cierresVend) { if ([string]$c['vendedorId'] -eq $vid) { $ult = $c } }
    $hoy = (Get-Date).ToString("yyyy-MM-dd", $global:ci)
    $inicio = $hoy + " 00:00:00"
    if ($null -ne $ult) { $inicio = [string]$ult['hora'] }
    $ap = Apertura-Vigente $vid
    $abierto = ($null -ne $ap)
    $iniEfe = 0.0; $iniOtras = @{}
    if ($abierto) {
        $inicio = [string]$ap['hora']
        $iniEfe = [double](A-Num $ap['efectivoBase'])
        if ($ap['otras'] -is [System.Collections.IDictionary]) { foreach ($k in @($ap['otras'].Keys)) { $iniOtras[([string]$k).ToUpper()] = [double](A-Num $ap['otras'][$k]) } }
    }
    $pend = 0
    foreach ($p in $global:pendientes.Values) { if ([string]$p['vendedorId'] -eq $vid) { $pend++ } }
    $pm = @{}; $n = 0
    $diaIni = $inicio.Substring(0, 10)
    foreach ($dia in (Dias-Rango $diaIni $hoy)) {
        $l = $global:porDia[$dia]
        if ($null -eq $l) { continue }
        foreach ($p in $l) {
            if ([string]$p['vendedorId'] -ne $vid) { continue }
            if ([string]$p['estado'] -ne "aprobado") { continue }
            if ([string]::CompareOrdinal([string]$p['fecha'], $inicio) -lt 0) { continue }
            $n = $n + 1
            $mn = [string]$p['metodo']
            if (-not $pm.ContainsKey($mn)) { $pm[$mn] = @{ n = 0; sistema = 0.0 } }
            $pm[$mn]['n'] = [int]$pm[$mn]['n'] + 1
            $pm[$mn]['sistema'] = [double]$pm[$mn]['sistema'] + [double](A-Num $p['total'])
        }
    }
    $codBase = ([string]$global:config['moneda']).Trim().ToUpper()
    $filas = New-Object System.Collections.ArrayList
    foreach ($m in $global:config['metodos']) {
        $mn = [string]$m['nombre']
        $cod = ([string](Codigo-Metodo $m)).Trim().ToUpper()
        $s = 0.0; $k = 0
        if ($pm.ContainsKey($mn)) { $s = [double]$pm[$mn]['sistema']; $k = [int]$pm[$mn]['n'] }
        $ini = 0.0
        if ([bool]$m['efectivo']) { if ($cod -eq $codBase) { $ini = $iniEfe } elseif ($iniOtras.ContainsKey($cod)) { $ini = $iniOtras[$cod] } }
        [void]$filas.Add(@{ metodo = $mn; moneda = $cod; efectivo = [bool]$m['efectivo']; n = $k; sistema = (R2 $s); inicial = (R2 $ini); esperado = (R2 ($s + $ini)) })
    }
    return @{ inicio = $inicio; abierto = $abierto; efeInicial = (R2 $iniEfe); ventas = $n; pendientes = $pend; metodos = $filas }
}
function Cerrar-Turno([string]$vid, [string]$vnombre, $body) {
    $t = Turno-De $vid
    if (-not [bool]$t['abierto']) { return @{ ok = $false; error = "Tu turno no esta abierto. Abre un turno antes de cerrarlo." } }
    if ([int]$t['pendientes'] -gt 0) { return @{ ok = $false; error = "Tienes pedidos pendientes por cobrar o aprobar. Espera a que la caja los revise antes de cerrar el turno." } }
    $codBase = ([string]$global:config['moneda']).Trim().ToUpper()
    $billetes = @{}; $totEfe = 0.0
    $bd = Pv $body 'billetes'
    if ($bd -is [System.Collections.IDictionary]) {
        foreach ($k in @($bd.Keys)) {
            $den = A-Num $k; $cnt = [math]::Max(0, [int](A-Num $bd[$k]))
            if ($den -le 0 -or $cnt -le 0) { continue }
            $billetes[[string]$k] = $cnt
            $totEfe = $totEfe + ($den * $cnt)
        }
    }
    $dec = Pv $body 'declarado'
    $filas = New-Object System.Collections.ArrayList
    foreach ($m in $t['metodos']) {
        $cod = ([string]$m['moneda']).Trim().ToUpper()
        $sis = [double]$m['sistema']; $esp = [double]$m['esperado']
        $dec1 = $sis
        if ([bool]$m['efectivo']) {
            if ($cod -eq $codBase) { $dec1 = R2 $totEfe }
            elseif ($dec -is [System.Collections.IDictionary]) { $dec1 = R2 (A-Num $dec[[string]$m['metodo']]) }
            else { $dec1 = 0.0 }
        }
        [void]$filas.Add(@{ metodo = [string]$m['metodo']; moneda = $cod; efectivo = [bool]$m['efectivo']; sistema = (R2 $sis); inicial = (R2 ([double]$m['inicial'])); esperado = (R2 $esp); declarado = (R2 $dec1); diferencia = (R2 ($dec1 - $esp)) })
    }
    $cierre = @{ id = (Nuevo-Id); vendedorId = $vid; vendedor = $vnombre; inicio = [string]$t['inicio']; hora = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss", $global:ci); ventas = [int]$t['ventas']; efeInicial = (R2 ([double]$t['efeInicial'])); efectivoContado = (R2 $totEfe); billetes = $billetes; metodos = $filas }
    [void]$global:cierresVend.Add($cierre)
    Guardar-CierresVend
    Write-Host (" Turno de {0} CERRADO: {1} ventas" -f $vnombre, $t['ventas'])
    Registrar-Actividad $vnombre "cerro turno" ([string]$t['ventas'] + " ventas")
    return @{ ok = $true; cierre = $cierre }
}

# ------------------------------------------------------------------
# Exportar a .xlsx (inventario y ventas)
# ------------------------------------------------------------------
function Xml-Esc([string]$s) {
    if ($null -eq $s) { return "" }
    $s = [regex]::Replace($s, '[\x00-\x08\x0B\x0C\x0E-\x1F]', '')
    return [System.Security.SecurityElement]::Escape($s)
}
function Crear-Xlsx($encabezados, $filas) {
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>')
    $todas = New-Object System.Collections.ArrayList
    [void]$todas.Add($encabezados)
    foreach ($f in $filas) { [void]$todas.Add($f) }
    $r = 0
    foreach ($f in $todas) {
        $r = $r + 1
        [void]$sb.Append('<row r="' + $r + '">')
        $c = 0
        foreach ($v in $f) {
            $ref = (Col-Letra $c) + $r
            if ($null -eq $v) { }
            elseif (($v -is [double]) -or ($v -is [int]) -or ($v -is [long]) -or ($v -is [decimal])) {
                [void]$sb.Append('<c r="' + $ref + '"><v>' + ([double]$v).ToString("R", $global:ci) + '</v></c>')
            } else {
                [void]$sb.Append('<c r="' + $ref + '" t="inlineStr"><is><t xml:space="preserve">' + (Xml-Esc ([string]$v)) + '</t></is></c>')
            }
            $c = $c + 1
        }
        [void]$sb.Append('</row>')
    }
    [void]$sb.Append('</sheetData></worksheet>')
    $partes = @{
        '[Content_Types].xml' = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>'
        '_rels/.rels' = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'
        'xl/workbook.xml' = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Hoja1" sheetId="1" r:id="rId1"/></sheets></workbook>'
        'xl/_rels/workbook.xml.rels' = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>'
        'xl/worksheets/sheet1.xml' = $sb.ToString()
    }
    $ms = New-Object System.IO.MemoryStream
    $zip = New-Object System.IO.Compression.ZipArchive($ms, [System.IO.Compression.ZipArchiveMode]::Create, $true)
    foreach ($k in @('[Content_Types].xml', '_rels/.rels', 'xl/workbook.xml', 'xl/_rels/workbook.xml.rels', 'xl/worksheets/sheet1.xml')) {
        $e = $zip.CreateEntry($k)
        $s = $e.Open()
        $b = $global:utf8.GetBytes([string]$partes[$k])
        $s.Write($b, 0, $b.Length)
        $s.Dispose()
    }
    $zip.Dispose()
    return ,($ms.ToArray())
}

# ------------------------------------------------------------------
# Usuarios, claves y sesiones
# ------------------------------------------------------------------
function Hash-Clave([string]$clave, [string]$salB64) {
    $sal = [Convert]::FromBase64String($salB64)
    $kdf = New-Object System.Security.Cryptography.Rfc2898DeriveBytes($clave, $sal, 10000)
    return [Convert]::ToBase64String($kdf.GetBytes(32))
}
function Nueva-Sal {
    $b = New-Object byte[] 16
    $rng = New-Object System.Security.Cryptography.RNGCryptoServiceProvider
    $rng.GetBytes($b)
    return [Convert]::ToBase64String($b)
}
function Crear-Usuario([string]$usuario, [string]$clave) {
    $sal = Nueva-Sal
    [void]$global:usuarios.Add(@{ usuario = $usuario; sal = $sal; hash = (Hash-Clave $clave $sal) })
    Guardar-Usuarios
}
function Buscar-Usuario([string]$usuario) {
    foreach ($u in $global:usuarios) { if (([string]$u['usuario']).ToLower() -eq $usuario.Trim().ToLower()) { return $u } }
    return $null
}
function Nueva-Sesion([string]$tipo, [string]$id, [string]$nombre, [double]$horas) {
    $tok = ([guid]::NewGuid().ToString("N")) + ([guid]::NewGuid().ToString("N"))
    $global:sesiones[$tok] = @{ tipo = $tipo; id = $id; nombre = $nombre; exp = [long]([DateTime]::Now.AddHours($horas).Ticks) }
    Guardar-Sesiones
    return $tok
}
function Sesion-De($ctx) {
    $tok = [string]$ctx.Request.Headers["X-Token"]
    if ([string]::IsNullOrEmpty($tok)) { return $null }
    $s = $global:sesiones[$tok]
    if ($null -eq $s) { return $null }
    if ([long](A-Num $s['exp']) -lt [DateTime]::Now.Ticks) { $global:sesiones.Remove($tok); Guardar-Sesiones; return $null }
    if ([string]$s['tipo'] -eq "admin") {
        if ($null -eq (Buscar-Usuario ([string]$s['nombre']))) { return $null }
    } else {
        $v = Buscar-Vendedor ([string]$s['id'])
        if ($null -eq $v -or -not [bool]$v['activo']) { return $null }
    }
    return $s
}
function Buscar-Vendedor([string]$id) {
    foreach ($v in $global:vendedores) { if ([string]$v['id'] -eq $id) { return $v } }
    return $null
}
function Quitar-SesionesDe([string]$tipo, [string]$clave) {
    foreach ($k in @($global:sesiones.Keys)) {
        $s = $global:sesiones[$k]
        if ([string]$s['tipo'] -ne $tipo) { continue }
        if ($tipo -eq "admin" -and ([string]$s['nombre']).ToLower() -eq $clave.ToLower()) { $global:sesiones.Remove($k) }
        if ($tipo -eq "vend" -and [string]$s['id'] -eq $clave) { $global:sesiones.Remove($k) }
    }
    Guardar-Sesiones
}
function Bloqueado([string]$ip) {
    $x = $global:intentos[$ip]
    if ($null -eq $x) { return $false }
    if ((Get-Date) -gt $x['hasta']) { $global:intentos.Remove($ip); return $false }
    return ([int]$x['n'] -ge 6)
}
function Fallo-Login([string]$ip) {
    $x = $global:intentos[$ip]
    if ($null -eq $x) { $x = @{ n = 0; hasta = (Get-Date).AddMinutes(5) }; $global:intentos[$ip] = $x }
    $x['n'] = [int]$x['n'] + 1
    $x['hasta'] = (Get-Date).AddMinutes(5)
}

# ------------------------------------------------------------------
# Respuestas HTTP
# ------------------------------------------------------------------
function Enviar($ctx, [string]$cuerpo, [string]$tipo = "text/html; charset=utf-8", [int]$estado = 200) {
    Enviar-Bytes $ctx ($global:utf8.GetBytes($cuerpo)) $tipo $estado
}
function Enviar-Bytes($ctx, [byte[]]$bytes, [string]$tipo, [int]$estado = 200, [string]$nombreArchivo = "", [string]$cache = "no-store") {
    try {
        $r = $ctx.Response
        $r.StatusCode = $estado
        $r.ContentType = $tipo
        $r.AddHeader("Access-Control-Allow-Origin", "*")
        $r.AddHeader("Access-Control-Allow-Headers", "Content-Type, X-Token")
        $r.AddHeader("Access-Control-Allow-Methods", "GET, POST, OPTIONS")
        $r.AddHeader("Access-Control-Allow-Private-Network", "true")
        $r.AddHeader("Cache-Control", $cache)
        if ($nombreArchivo -ne "") { $r.AddHeader("Content-Disposition", ('attachment; filename="' + $nombreArchivo + '"')) }
        $ae = [string]$ctx.Request.Headers["Accept-Encoding"]
        if ($bytes.Length -gt 1400 -and $ae -match 'gzip' -and $nombreArchivo -eq "" -and $tipo -notlike "image/*") {
            $ms = New-Object System.IO.MemoryStream
            $gz = New-Object System.IO.Compression.GZipStream($ms, [System.IO.Compression.CompressionMode]::Compress, $true)
            $gz.Write($bytes, 0, $bytes.Length); $gz.Close()
            $bytes = $ms.ToArray()
            $r.AddHeader("Content-Encoding", "gzip")
        }
        $r.ContentLength64 = $bytes.Length
        if ($bytes.Length -gt 0) { $r.OutputStream.Write($bytes, 0, $bytes.Length) }
    } catch {
    } finally {
        try { $ctx.Response.OutputStream.Close() } catch {}
    }
}
function Json($ctx, $obj, [int]$estado = 200) {
    Enviar $ctx (A-Json $obj) "application/json; charset=utf-8" $estado
}
function Leer-Cuerpo($ctx) {
    $req = $ctx.Request
    if (-not $req.HasEntityBody) { return $null }
    if ($req.ContentLength64 -gt 2000000) { return $null }
    $sr = New-Object System.IO.StreamReader($req.InputStream, $global:utf8)
    try { $t = $sr.ReadToEnd() } finally { $sr.Dispose() }
    if ([string]::IsNullOrWhiteSpace($t)) { return $null }
    try { return (A-Hash ($global:ser.DeserializeObject($t))) } catch { return $null }
}
function No-Autorizado($ctx) { Json $ctx @{ ok = $false; error = "No autorizado"; auth = $true } 401 }
function Vista-Config {
    $c = $global:config
    $ms = New-Object System.Collections.ArrayList
    foreach ($m in $c['metodos']) { [void]$ms.Add(@{ nombre = [string]$m['nombre']; recargo = [double]$m['recargo']; moneda = [string]$m['moneda']; efectivo = [bool]$m['efectivo']; codigo = (Codigo-Metodo $m); tasa = (Tasa-Moneda ([string]$m['moneda'])) }) }
    $mon = New-Object System.Collections.ArrayList
    foreach ($x in $c['monedas']) { [void]$mon.Add(@{ codigo = [string]$x['codigo']; tasa = [double]$x['tasa']; billetes = [string]$x['billetes'] }) }
    return @{
        monedas = $mon
        billetesBase = [string]$c['billetesBase']
        negocio = [string]$c['negocio']; pieTicket = [string]$c['pieTicket']; moneda = [string]$c['moneda']
        excelRuta = [string]$c['excelRuta']; ocultarSinStock = [bool]$c['ocultarSinStock']; inicioHecho = [bool]$c['inicioHecho']; metodos = $ms
        mapeo = @{ sku = [string]$c['mapeo']['sku']; nombre = [string]$c['mapeo']['nombre']; precio = [string]$c['mapeo']['precio']; stock = [string]$c['mapeo']['stock']; grupo = [string]$c['mapeo']['grupo']; medida = [string]$c['mapeo']['medida']; compra = [string]$c['mapeo']['compra'] }
    }
}

# ------------------------------------------------------------------
# Licencia: prueba de 7 dias + licencia firmada
#  - La prueba empieza la primera vez que se abre el programa.
#  - La licencia la genera el autor con "generador_licencias.html" para el codigo de ESTA PC.
#  - Esto es un script de texto: la proteccion disuade el uso casual, no a un programador decidido.
# ------------------------------------------------------------------
$global:diasPrueba = 7
$global:licPubX = 'ULRDvk9m4CBLKn2vUq5Tzr3Ltl8n+VfwDWzAyxoaZYQ='
$global:licPubY = 'nkzDnk6P7kqnOyBdbwpB0rqkLzbalYsBWwJvpXWSaN8='
$global:licSecreto = '4087517fc72f05176cf0b6706831f32f08e65a04c88c6f08'
$global:licFile = Join-Path $global:datosDir "licencia.dat"
$global:licKeyFile = Join-Path $global:datosDir "licencia.txt"
$global:licReg = "HKCU:\Software\ServidorPedidos"
$global:licCache = $null
$global:licCacheHora = [DateTime]::MinValue

function Codigo-PC {
    $g = ""
    try { $g = [string](Get-ItemProperty -Path 'HKLM:\SOFTWARE\Microsoft\Cryptography' -Name MachineGuid -ErrorAction Stop).MachineGuid } catch {}
    if ($g -eq "") { $g = [string]$env:COMPUTERNAME + "|" + [string]$env:USERDOMAIN }
    $sha = [System.Security.Cryptography.SHA256]::Create()
    $h = $sha.ComputeHash($global:utf8.GetBytes("TOTO|" + $g.ToLower()))
    $hex = ([BitConverter]::ToString($h)).Replace("-", "")
    return ($hex.Substring(0, 4) + "-" + $hex.Substring(4, 4) + "-" + $hex.Substring(8, 4) + "-" + $hex.Substring(12, 4))
}
function Sello-Lic([string]$txt) {
    $h = [System.Security.Cryptography.HMACSHA256]::new($global:utf8.GetBytes($global:licSecreto))
    return [Convert]::ToBase64String($h.ComputeHash($global:utf8.GetBytes($txt)))
}
function B64Url([string]$s) {
    $x = $s.Replace('-', '+').Replace('_', '/')
    $r = $x.Length % 4
    if ($r -eq 2) { $x = $x + '==' } elseif ($r -eq 3) { $x = $x + '=' }
    return ,([Convert]::FromBase64String($x))
}
function Verificar-Firma([byte[]]$datos, [byte[]]$firma) {
    try {
        $x = [Convert]::FromBase64String($global:licPubX)
        $y = [Convert]::FromBase64String($global:licPubY)
        $blob = New-Object byte[] 72
        $blob[0] = 0x45; $blob[1] = 0x43; $blob[2] = 0x53; $blob[3] = 0x31   # "ECS1" = clave publica ECDSA P-256
        $blob[4] = 32
        [Array]::Copy($x, 0, $blob, 8, 32)
        [Array]::Copy($y, 0, $blob, 40, 32)
        $key = [System.Security.Cryptography.CngKey]::Import($blob, [System.Security.Cryptography.CngKeyBlobFormat]::EccPublicBlob)
        $ec = New-Object System.Security.Cryptography.ECDsaCng($key)
        $ec.HashAlgorithm = [System.Security.Cryptography.CngAlgorithm]::Sha256
        return [bool]$ec.VerifyData($datos, $firma)
    } catch { return $false }
}
function Fecha-Hoy { return (Get-Date).ToString("yyyy-MM-dd", $global:ci) }
function A-Fecha([string]$s) {
    try { return [DateTime]::ParseExact($s, "yyyy-MM-dd", $global:ci) } catch { return $null }
}
function Leer-InicioPrueba {
    $cod = Codigo-PC
    $r1 = $null; $r2 = $null
    $l = Leer-Json $global:licFile
    if ($l) {
        $ini = [string](Pv $l 'ini'); $ult = [string](Pv $l 'ult'); $se = [string](Pv $l 'sello')
        if ($se -ceq (Sello-Lic ($ini + "|" + $ult + "|" + $cod))) { $r1 = @{ ini = $ini; ult = $ult; mal = $false } }
        else { $r1 = @{ ini = "1999-01-01"; ult = "1999-01-01"; mal = $true } }
    }
    try {
        $rg = Get-ItemProperty -Path $global:licReg -ErrorAction Stop
        $ini = [string]$rg.Ini; $ult = [string]$rg.Ult; $se = [string]$rg.Sello
        if ($ini -ne "") {
            if ($se -ceq (Sello-Lic ($ini + "|" + $ult + "|" + $cod))) { $r2 = @{ ini = $ini; ult = $ult; mal = $false } }
            else { $r2 = @{ ini = "1999-01-01"; ult = "1999-01-01"; mal = $true } }
        }
    } catch {}
    if ($null -ne $r1 -and $null -ne $r2) {
        $ini = [string]$r1['ini']; if ([string]::CompareOrdinal([string]$r2['ini'], $ini) -lt 0) { $ini = [string]$r2['ini'] }
        $ult = [string]$r1['ult']; if ([string]::CompareOrdinal([string]$r2['ult'], $ult) -gt 0) { $ult = [string]$r2['ult'] }
        return @{ ini = $ini; ult = $ult; mal = ([bool]$r1['mal'] -or [bool]$r2['mal']) }
    }
    if ($null -ne $r1) { return $r1 }
    return $r2
}
function Guardar-InicioPrueba([string]$ini, [string]$ult) {
    $sello = Sello-Lic ($ini + "|" + $ult + "|" + (Codigo-PC))
    try { Guardar-Json $global:licFile @{ ini = $ini; ult = $ult; sello = $sello } } catch {}
    try {
        if (-not (Test-Path $global:licReg)) { New-Item -Path $global:licReg -Force | Out-Null }
        Set-ItemProperty -Path $global:licReg -Name Ini -Value $ini
        Set-ItemProperty -Path $global:licReg -Name Ult -Value $ult
        Set-ItemProperty -Path $global:licReg -Name Sello -Value $sello
    } catch {}
}
function Estado-Prueba {
    $hoy = Fecha-Hoy
    $s = Leer-InicioPrueba
    if ($null -eq $s) { Guardar-InicioPrueba $hoy $hoy; $s = @{ ini = $hoy; ult = $hoy; mal = $false } }
    $ini = [string]$s['ini']; $ult = [string]$s['ult']
    $dIni = A-Fecha $ini; $dHoy = A-Fecha $hoy; $dUlt = A-Fecha $ult
    if ($null -eq $dIni -or $null -eq $dUlt) { return @{ ok = $false; dias = 0; vence = ""; motivo = "Los datos de la prueba no son validos." } }
    if ([bool]$s['mal']) { return @{ ok = $false; dias = 0; vence = ""; motivo = "Los datos de la prueba fueron alterados." } }
    if ($dHoy -lt $dUlt.AddDays(-1)) { return @{ ok = $false; dias = 0; vence = ""; motivo = "La fecha de la PC esta atrasada. Corrigela para continuar." } }
    if ([string]::CompareOrdinal($hoy, $ult) -gt 0) { Guardar-InicioPrueba $ini $hoy }
    $usados = [int]($dHoy - $dIni).TotalDays
    $restan = [int]$global:diasPrueba - $usados
    $vence = $dIni.AddDays([int]$global:diasPrueba).ToString("yyyy-MM-dd", $global:ci)
    if ($restan -le 0) { return @{ ok = $false; dias = 0; vence = $vence; motivo = "La prueba de $($global:diasPrueba) dias termino el $vence." } }
    return @{ ok = $true; dias = $restan; vence = $vence; motivo = "" }
}
function Validar-Licencia([string]$clave) {
    $c = ([string]$clave) -replace '\s', ''
    $p = $c.Split('.')
    if ($p.Count -ne 3 -or $p[0] -ne 'TOTO1') { return @{ ok = $false; error = "La licencia no es valida (revisa que este completa)." } }
    $datos = $null; $firma = $null
    try { $datos = B64Url $p[1]; $firma = B64Url $p[2] } catch { return @{ ok = $false; error = "La licencia no es valida (texto danado)." } }
    if (-not (Verificar-Firma $datos $firma)) { return @{ ok = $false; error = "Firma no valida: esta licencia no la genero el autor del programa." } }
    $d = $null
    try { $d = A-Hash ($global:ser.DeserializeObject($global:utf8.GetString($datos))) } catch {}
    if ($null -eq $d) { return @{ ok = $false; error = "La licencia no se pudo leer." } }
    $id = (A-Texto (Pv $d 'id')).ToUpper()
    if ($id -ne '*' -and $id -ne (Codigo-PC)) { return @{ ok = $false; error = "Esta licencia es para otra PC (codigo $id)." } }
    $vence = A-Texto (Pv $d 'vence')
    if ($vence -ne "") {
        $dv = A-Fecha $vence
        if ($null -eq $dv) { return @{ ok = $false; error = "La fecha de la licencia no es valida." } }
        if ($dv.Date -lt (Get-Date).Date) { return @{ ok = $false; error = "La licencia vencio el $vence." } }
    }
    return @{ ok = $true; nombre = (A-Texto (Pv $d 'nombre')); vence = $vence }
}
function Estado-Licencia {
    $ahora = Get-Date
    if ($null -ne $global:licCache -and (($ahora - $global:licCacheHora).TotalSeconds -lt 5)) { return $global:licCache }
    $e = @{ abierta = $false; modo = "vencida"; dias = 0; vence = ""; idEquipo = (Codigo-PC); motivo = ""; nombre = "" }
    $k = ""
    if (Test-Path -LiteralPath $global:licKeyFile) { try { $k = [System.IO.File]::ReadAllText($global:licKeyFile, $global:utf8).Trim() } catch {} }
    if ($k -ne "") {
        $v = Validar-Licencia $k
        if ($v['ok']) {
            $e['abierta'] = $true; $e['modo'] = "licencia"; $e['vence'] = [string]$v['vence']; $e['nombre'] = [string]$v['nombre']
            if ($e['vence'] -ne "") { $dv = A-Fecha ([string]$e['vence']); if ($null -ne $dv) { $e['dias'] = [int]($dv.Date - $ahora.Date).TotalDays + 1 } } else { $e['dias'] = 99999 }
        } else { $e['motivo'] = [string]$v['error'] }
    }
    if (-not $e['abierta']) {
        $p = Estado-Prueba
        if ($p['ok']) {
            $e['abierta'] = $true; $e['modo'] = "prueba"; $e['dias'] = [int]$p['dias']; $e['vence'] = [string]$p['vence']; $e['motivo'] = ""
        } else {
            if ($e['motivo'] -eq "") { $e['motivo'] = [string]$p['motivo'] } else { $e['motivo'] = [string]$e['motivo'] + " " + [string]$p['motivo'] }
        }
    }
    $global:licCache = $e
    $global:licCacheHora = $ahora
    return $e
}
function Activar-Licencia([string]$clave) {
    $c = ([string]$clave) -replace '\s', ''
    if ($c -eq "") { return @{ ok = $false; error = "Pega tu licencia." } }
    $v = Validar-Licencia $c
    if (-not $v['ok']) { return $v }
    [System.IO.File]::WriteAllText($global:licKeyFile, $c, $global:utf8)
    $global:licCache = $null
    return @{ ok = $true; nombre = [string]$v['nombre']; vence = [string]$v['vence'] }
}
$global:conectorDir = "C:\ProgramData\ServidorPedidos\conector"
$global:dbFile = Join-Path $global:datosDir "db.json"
$global:dbCfg = $null
function Copiar-Conector-Incluido {
    $src = Join-Path $global:baseDir "conector"
    if (-not (Test-Path -LiteralPath $src)) { return }
    try {
        if (-not (Test-Path -LiteralPath $global:conectorDir)) { New-Item -ItemType Directory -Path $global:conectorDir -Force | Out-Null }
        foreach ($f in (Get-ChildItem -LiteralPath $src -Filter "*.dll")) {
            $dst = Join-Path $global:conectorDir $f.Name
            if (-not (Test-Path -LiteralPath $dst) -or (Get-Item -LiteralPath $dst).Length -ne $f.Length) { Copy-Item -LiteralPath $f.FullName -Destination $dst -Force }
        }
    } catch { Write-Host (" No pude copiar el conector incluido: " + $_.Exception.Message) }
}
function Cargar-DBCfg { $global:dbCfg = Leer-Json $global:dbFile }
function Conector-Listo { return (Test-Path -LiteralPath (Join-Path $global:conectorDir "MySqlConnector.dll")) }
$global:resolverConector = $false
function Cargar-Conector {
    if (-not (Conector-Listo)) { throw ("No encuentro MySqlConnector.dll en " + $global:conectorDir) }
    if (-not $global:resolverConector) {
        [System.AppDomain]::CurrentDomain.add_AssemblyResolve({
            param($origen, $args2)
            $nombre = (New-Object System.Reflection.AssemblyName $args2.Name).Name
            $ruta = Join-Path $global:conectorDir ($nombre + ".dll")
            if (Test-Path -LiteralPath $ruta) { return [System.Reflection.Assembly]::LoadFrom($ruta) }
            return $null
        })
        $global:resolverConector = $true
    }
    $yaCargado = [System.AppDomain]::CurrentDomain.GetAssemblies() | Where-Object { $_.GetName().Name -eq "MySqlConnector" }
    if ($null -eq $yaCargado) { Add-Type -Path (Join-Path $global:conectorDir "MySqlConnector.dll") }
}
function Cadena-BD([string]$usuario, [string]$clave, [string]$bd) {
    $b = New-Object MySqlConnector.MySqlConnectionStringBuilder
    $b.Server = "127.0.0.1"
    $b.Port = [uint32]3306
    $b.UserID = $usuario
    $b.Password = $clave
    $b.ConnectionTimeout = [uint32]5
    if ($bd -ne "") { $b.Database = $bd }
    return $b.ConnectionString
}
function SQL-Exec($con, [string]$sql) {
    $cmd = $con.CreateCommand()
    $cmd.CommandText = $sql
    try { [void]$cmd.ExecuteNonQuery() } finally { $cmd.Dispose() }
}
function SQL-Texto([string]$t) { return $t.Replace("\", "\\").Replace("'", "''") }
function Nombre-SQL-Ok([string]$n) { return ($n -match '^[A-Za-z0-9_]{1,32}$') }
function Configurar-BD($b) {
    $rootU = A-Texto (Pv $b 'adminUsuario')
    $rootP = [string](Pv $b 'adminClave')
    $bd = A-Texto (Pv $b 'bd')
    $appU = A-Texto (Pv $b 'usuario')
    $appP = [string](Pv $b 'clave')
    if (-not (Nombre-SQL-Ok $bd) -or -not (Nombre-SQL-Ok $appU)) {
        return @{ ok = $false; error = "El nombre de la base y del usuario solo pueden tener letras, numeros y guion bajo (maximo 32)." }
    }
    if ($appP.Length -lt 8) { return @{ ok = $false; error = "La contrasena del usuario de la aplicacion debe tener al menos 8 caracteres." } }
    if (-not (Conector-Listo)) { return @{ ok = $false; error = ("Falta el conector: pon MySqlConnector.dll en " + $global:conectorDir) } }
    try {
        Cargar-Conector
        $admin = New-Object MySqlConnector.MySqlConnection (Cadena-BD $rootU $rootP "")
        $admin.Open()
        SQL-Exec $admin ('CREATE DATABASE IF NOT EXISTS `' + $bd + '` CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci')
        $clavePS = SQL-Texto $appP
        foreach ($h in @("localhost", "127.0.0.1")) {
            SQL-Exec $admin ("CREATE USER IF NOT EXISTS '" + $appU + "'@'" + $h + "' IDENTIFIED BY '" + $clavePS + "'")
            SQL-Exec $admin ("ALTER USER '" + $appU + "'@'" + $h + "' IDENTIFIED BY '" + $clavePS + "'")
            SQL-Exec $admin ('GRANT ALL PRIVILEGES ON `' + $bd + '`.* TO ''' + $appU + '''@''' + $h + '''')
        }
        SQL-Exec $admin "FLUSH PRIVILEGES"
        $admin.Close()
        $admin.Dispose()

        $app = New-Object MySqlConnector.MySqlConnection (Cadena-BD $appU $appP $bd)
        $app.Open()
        $tablas = @(
            "CREATE TABLE IF NOT EXISTS pedidos (id INT PRIMARY KEY, cid VARCHAR(64) NOT NULL DEFAULT '', dia CHAR(10) NOT NULL DEFAULT '', vendedor_id VARCHAR(64) NOT NULL DEFAULT '', estado VARCHAR(20) NOT NULL DEFAULT '', datos LONGTEXT NOT NULL, INDEX idx_dia (dia), INDEX idx_cid (cid)) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4",
            "CREATE TABLE IF NOT EXISTS aperturas (id VARCHAR(40) PRIMARY KEY, vendedor_id VARCHAR(64) NOT NULL DEFAULT '', hora CHAR(19) NOT NULL DEFAULT '', datos LONGTEXT NOT NULL, INDEX idx_hora (hora)) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4",
            "CREATE TABLE IF NOT EXISTS cierres_vendedor (id VARCHAR(40) PRIMARY KEY, vendedor_id VARCHAR(64) NOT NULL DEFAULT '', hora CHAR(19) NOT NULL DEFAULT '', datos LONGTEXT NOT NULL, INDEX idx_hora (hora)) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4",
            "CREATE TABLE IF NOT EXISTS actividad (id BIGINT AUTO_INCREMENT PRIMARY KEY, fecha CHAR(19) NOT NULL DEFAULT '', datos LONGTEXT NOT NULL, INDEX idx_fecha (fecha)) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4",
            "CREATE TABLE IF NOT EXISTS movimientos (id BIGINT AUTO_INCREMENT PRIMARY KEY, fecha CHAR(19) NOT NULL DEFAULT '', datos LONGTEXT NOT NULL, INDEX idx_fecha (fecha)) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4",
            "CREATE TABLE IF NOT EXISTS productos (sku VARCHAR(64) PRIMARY KEY, datos LONGTEXT NOT NULL) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4"
        )
        foreach ($t in $tablas) { SQL-Exec $app $t }
        $app.Close()
        $app.Dispose()

        $cfg = @{ servidor = "127.0.0.1"; puerto = 3306; bd = $bd; usuario = $appU; clave = $appP }
        Guardar-Json $global:dbFile $cfg
        $global:dbCfg = $cfg
        return @{ ok = $true; mensaje = ("Base '" + $bd + "', usuario '" + $appU + "' y tablas listas.") }
    } catch {
        return @{ ok = $false; error = ("No se pudo configurar MariaDB: " + $_.Exception.Message) }
    }
}
function Estado-BD {
    $r = @{ conector = (Conector-Listo); configurada = ($null -ne $global:dbCfg); bd = ""; usuario = ""; conectada = $false; error = "" }
    if ($r['configurada']) {
        $r['bd'] = [string]$global:dbCfg['bd']
        $r['usuario'] = [string]$global:dbCfg['usuario']
        if ($r['conector']) {
            try {
                Cargar-Conector
                $c = New-Object MySqlConnector.MySqlConnection (Cadena-BD ([string]$global:dbCfg['usuario']) ([string]$global:dbCfg['clave']) ([string]$global:dbCfg['bd']))
                $c.Open()
                $c.Close()
                $c.Dispose()
                $r['conectada'] = $true
            } catch { $r['error'] = $_.Exception.Message }
        }
    }
    return $r
}
function Json-Licencia {
    $e = Estado-Licencia
    return @{ ok = $true; abierta = [bool]$e['abierta']; modo = [string]$e['modo']; dias = [int]$e['dias']; vence = [string]$e['vence']; idEquipo = [string]$e['idEquipo']; motivo = [string]$e['motivo']; nombre = [string]$e['nombre']; diasPrueba = [int]$global:diasPrueba }
}

# ------------------------------------------------------------------
# Atencion de peticiones
# ------------------------------------------------------------------
# ------------------------------------------------------------------
# Permisos por vendedor, alertas, caja por vendedor, devoluciones y registro de actividad
# ------------------------------------------------------------------
function Tiene-Permiso($vend, [string]$clave) {
    $pm = Pv $vend 'permisos'
    if ($pm -is [System.Collections.IDictionary]) { return [bool]$pm[$clave] }
    return $false
}
function Calcular-Alertas {
    $hoy = [DateTime]::ParseExact((Fecha-Hoy), "yyyy-MM-dd", $global:ci)
    $bajo = New-Object System.Collections.ArrayList
    $venc = New-Object System.Collections.ArrayList
    foreach ($p in $global:catalogo) {
        if ($null -ne $p['stock'] -and [double]$p['minimo'] -gt 0 -and [double]$p['stock'] -le [double]$p['minimo']) {
            [void]$bajo.Add(@{ sku = [string]$p['sku']; nombre = [string]$p['nombre']; stock = [double]$p['stock']; minimo = [double]$p['minimo'] })
        }
        $v = [string]$p['vence']
        if ($v -ne "") {
            $fv = $null
            try { $fv = [DateTime]::ParseExact($v, "yyyy-MM-dd", $global:ci) } catch {}
            if ($null -ne $fv) {
                $dias = [int][math]::Floor(($fv - $hoy).TotalDays)
                if ($dias -le 30) { [void]$venc.Add(@{ sku = [string]$p['sku']; nombre = [string]$p['nombre']; vence = $v; dias = $dias }) }
            }
        }
    }
    $sb = A-Lista (@($bajo) | Sort-Object -Property @{ Expression = { [double]$_['stock'] } })
    $sv = A-Lista (@($venc) | Sort-Object -Property @{ Expression = { [int]$_['dias'] } })
    return @{ stockBajo = $sb; vencen = $sv }
}
# Rango de fechas como texto yyyy-MM-dd (sin convertir a fecha): valida, pone hoy si falta y ordena
function Rango-Txt([string]$desde, [string]$hasta) {
    $d = [string]$desde; $h = [string]$hasta
    if ($d -notmatch '^\d{4}-\d{2}-\d{2}$') { $d = Fecha-Hoy }
    if ($h -notmatch '^\d{4}-\d{2}-\d{2}$') { $h = Fecha-Hoy }
    if ([string]::CompareOrdinal($d, $h) -gt 0) { $t = $d; $d = $h; $h = $t }
    return @($d, $h)
}
function Listar-Cierres([string]$desde, [string]$hasta) {
    $r = Rango-Txt $desde $hasta
    $out = New-Object System.Collections.ArrayList
    foreach ($c in $global:cierresVend) {
        $dia = ([string]$c['hora'])
        if ($dia.Length -gt 10) { $dia = $dia.Substring(0, 10) }
        if (([string]::CompareOrdinal($dia, $r[0]) -ge 0) -and ([string]::CompareOrdinal($dia, $r[1]) -le 0)) { [void]$out.Add($c) }
    }
    return (A-Lista (@($out) | Sort-Object -Property @{ Expression = { [string]$_['hora'] }; Descending = $true } | Select-Object -First 300))
}
function Calcular-Caja([string]$desde, [string]$hasta) {
    $filas = New-Object System.Collections.ArrayList
    foreach ($dia in (Dias-Rango $desde $hasta)) {
        $porV = @{}
        $lista = $global:porDia[$dia]
        if ($null -ne $lista) {
            foreach ($p in $lista) {
                if ([string]$p['estado'] -ne "aprobado") { continue }
                if ([string]$p['vendedorId'] -eq "admin") { continue }
                $vn = [string]$p['vendedor']
                if (-not $porV.ContainsKey($vn)) { $porV[$vn] = @{ ventas = 0; total = 0.0; metodos = @{}; diferencia = 0.0; cierres = 0 } }
                $x = $porV[$vn]
                $x['ventas'] = [int]$x['ventas'] + 1
                $x['total'] = [double]$x['total'] + (Total-Base $p)
                $mn = [string]$p['metodo']
                if (-not $x['metodos'].ContainsKey($mn)) { $x['metodos'][$mn] = @{ metodo = $mn; moneda = [string]$p['moneda']; cobrado = 0.0 } }
                $x['metodos'][$mn]['cobrado'] = [double]$x['metodos'][$mn]['cobrado'] + [double](A-Num $p['total'])
            }
        }
        foreach ($c in $global:cierresVend) {
            $hc = [string]$c['hora']
            if ($hc.Length -lt 10 -or $hc.Substring(0, 10) -ne $dia) { continue }
            $vn = [string]$c['vendedor']
            if (-not $porV.ContainsKey($vn)) { $porV[$vn] = @{ ventas = 0; total = 0.0; metodos = @{}; diferencia = 0.0; cierres = 0 } }
            $x = $porV[$vn]
            $x['cierres'] = [int]$x['cierres'] + 1
            foreach ($f in @($c['metodos'])) { $x['diferencia'] = [double]$x['diferencia'] + [double](A-Num $f['diferencia']) }
        }
        foreach ($k in @($porV.Keys | Sort-Object)) {
            $x = $porV[$k]
            $mets = New-Object System.Collections.ArrayList
            foreach ($mv in $x['metodos'].Values) { [void]$mets.Add(@{ metodo = [string]$mv['metodo']; moneda = [string]$mv['moneda']; cobrado = (R2 $mv['cobrado']) }) }
            [void]$filas.Add(@{ dia = $dia; vendedor = [string]$k; ventas = [int]$x['ventas']; total = (R2 $x['total']); metodos = $mets; cierres = [int]$x['cierres']; diferencia = (R2 $x['diferencia']) })
        }
    }
    return ,$filas
}
function Registrar-Actividad([string]$quien, [string]$accion, [string]$detalle) {
    try {
        if (-not (Test-Path -LiteralPath $global:actDir)) { New-Item -ItemType Directory -Path $global:actDir -Force | Out-Null }
        $ahora = Get-Date
        $m = @{ fecha = $ahora.ToString("yyyy-MM-dd HH:mm:ss", $global:ci); dia = $ahora.ToString("yyyy-MM-dd", $global:ci); quien = $quien; accion = $accion; detalle = $detalle }
        DB-Insertar-Lote "actividad" @($m)
    } catch {}
}

function Atender($ctx) {
    $req = $ctx.Request
    $ruta = $req.Url.AbsolutePath.ToLower().TrimEnd('/')
    if ($ruta -eq "") { $ruta = "/" }
    $verbo = $req.HttpMethod.ToUpper()
    $ip = ""
    try { $ip = $req.RemoteEndPoint.Address.ToString() } catch {}
    if ($verbo -eq "OPTIONS") { Enviar $ctx "" "text/plain" 204; return }

    # ---------- paginas ----------
    if ($ruta -eq "/" -or $ruta -eq "/index.html" -or $ruta -eq "/panel") { Enviar $ctx $global:htmlPanel; return }
    if ($ruta -eq "/vendedor") { Enviar $ctx $global:htmlVendedor; return }
    if ($ruta -eq "/favicon.ico") { Enviar $ctx "" "text/plain" 204; return }
    if ($ruta -eq "/sw.js") {
        Enviar $ctx 'self.addEventListener("fetch", function (e) { });' "application/javascript; charset=utf-8"
        return
    }
    if ($ruta -eq "/manifest.json") {
        Enviar $ctx '{"name":"Vendedor","short_name":"Vendedor","start_url":"/vendedor","scope":"/","display":"standalone","background_color":"#14425f","theme_color":"#14425f","icons":[{"src":"/icono.svg","sizes":"any","type":"image/svg+xml","purpose":"any"}]}' "application/manifest+json; charset=utf-8"
        return
    }
    if ($ruta -eq "/icono.svg") {
        Enviar $ctx '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 512 512"><rect width="512" height="512" rx="96" fill="#14425f"/><text x="256" y="360" font-family="Arial,sans-serif" font-size="300" font-weight="700" fill="#fff" text-anchor="middle">V</text></svg>' "image/svg+xml"
        return
    }
    if ($ruta -eq "/foto") {
        $skuF = [string]$req.QueryString["sku"]
        $arch = Foto-Archivo $skuF
        if ($skuF -ne "" -and $global:fotos.ContainsKey($skuF) -and (Test-Path -LiteralPath $arch)) {
            Enviar-Bytes $ctx ([System.IO.File]::ReadAllBytes($arch)) "image/jpeg" 200 "" "public, max-age=2592000"
        } else { Enviar $ctx "" "text/plain" 404 }
        return
    }

    # ---------- licencia (siempre disponible) ----------
    if ($ruta -eq "/api/licencia") { Json $ctx (Json-Licencia); return }
    if ($ruta -eq "/api/licencia/activar" -and $verbo -eq "POST") {
        $b = Leer-Cuerpo $ctx
        $r = Activar-Licencia ([string](Pv $b 'clave'))
        if ($r['ok']) { Write-Host " Licencia activada." }
        Json $ctx $r
        return
    }
    if ($ruta.StartsWith("/api/") -and $ruta -ne "/api/estado" -and $ruta -ne "/api/logout") {
        $licG = Estado-Licencia
        if (-not [bool]$licG['abierta']) {
            Json $ctx @{ ok = $false; licencia = $false; error = ("Licencia vencida. " + [string]$licG['motivo']) } 403
            return
        }
    }

    # ---------- publicas ----------
    if ($ruta -eq "/api/estado") {
        $urls = New-Object System.Collections.ArrayList
        foreach ($i in $global:ips) { [void]$urls.Add("http://" + $i + ":" + $global:puerto + "/vendedor") }
        $nomU = New-Object System.Collections.ArrayList
        foreach ($u in $global:usuarios) { [void]$nomU.Add([string]$u['usuario']) }
        Json $ctx @{ ok = $true; configurado = ($global:usuarios.Count -gt 0); usuarios = @($nomU); local = [bool]$req.IsLocal; negocio = [string]$global:config['negocio']; urls = $urls; licencia = (Json-Licencia) }
        return
    }
    if ($ruta -eq "/api/v/vendedores") {
        $l = New-Object System.Collections.ArrayList
        foreach ($v in $global:vendedores) { if ([bool]$v['activo']) { [void]$l.Add(@{ id = [string]$v['id']; nombre = [string]$v['nombre'] }) } }
        Json $ctx @{ ok = $true; negocio = [string]$global:config['negocio']; lista = $l }
        return
    }
    if ($ruta -eq "/api/setup" -and $verbo -eq "POST") {
        if ($global:usuarios.Count -gt 0) { Json $ctx @{ ok = $false; error = "Ya existe un usuario." }; return }
        if (-not $req.IsLocal) { Json $ctx @{ ok = $false; error = "El primer usuario solo se crea desde la PC del servidor." }; return }
        $b = Leer-Cuerpo $ctx
        $u = A-Texto (Pv $b 'usuario'); $c = [string](Pv $b 'clave')
        if ($u.Length -lt 3) { Json $ctx @{ ok = $false; error = "El usuario debe tener al menos 3 letras." }; return }
        if ($c.Length -lt 4) { Json $ctx @{ ok = $false; error = "La contrasena debe tener al menos 4 caracteres." }; return }
        Crear-Usuario $u $c
        $tok = Nueva-Sesion "admin" "" $u 12
        Json $ctx @{ ok = $true; token = $tok; usuario = $u }
        return
    }
    if ($ruta -eq "/api/login-admin" -and $verbo -eq "POST") {
        if (Bloqueado $ip) { Json $ctx @{ ok = $false; error = "Demasiados intentos. Espera 5 minutos." } 429; return }
        $b = Leer-Cuerpo $ctx
        $u = Buscar-Usuario (A-Texto (Pv $b 'usuario'))
        if ($null -eq $u -or (Hash-Clave ([string](Pv $b 'clave')) ([string]$u['sal'])) -ne [string]$u['hash']) {
            Fallo-Login $ip
            Json $ctx @{ ok = $false; error = "Usuario o contrasena incorrectos." }
            return
        }
        $global:intentos.Remove($ip)
        $tok = Nueva-Sesion "admin" "" ([string]$u['usuario']) 12
        Registrar-Actividad ([string]$u['usuario']) "entro" "panel de administracion"
        Json $ctx @{ ok = $true; token = $tok; usuario = [string]$u['usuario'] }
        return
    }
    if ($ruta -eq "/api/v/login" -and $verbo -eq "POST") {
        if (Bloqueado $ip) { Json $ctx @{ ok = $false; error = "Demasiados intentos. Espera 5 minutos." } 429; return }
        $b = Leer-Cuerpo $ctx
        $v = Buscar-Vendedor (A-Texto (Pv $b 'id'))
        if ($null -eq $v -or -not [bool]$v['activo'] -or (A-Texto $v['pin']) -ne (A-Texto (Pv $b 'pin'))) {
            Fallo-Login $ip
            Json $ctx @{ ok = $false; error = "PIN incorrecto." }
            return
        }
        $global:intentos.Remove($ip)
        $tok = Nueva-Sesion "vend" ([string]$v['id']) ([string]$v['nombre']) (24 * 30)
        Registrar-Actividad ([string]$v['nombre']) "entro" "app del vendedor"
        Json $ctx @{ ok = $true; token = $tok; nombre = [string]$v['nombre'] }
        return
    }
    if ($ruta -eq "/api/logout") {
        $tok = [string]$req.Headers["X-Token"]
        if ($tok -ne "" -and $global:sesiones.ContainsKey($tok)) { $global:sesiones.Remove($tok); Guardar-Sesiones }
        Json $ctx @{ ok = $true }
        return
    }

    # ---------- vendedor ----------
    if ($ruta.StartsWith("/api/v/")) {
        $s = Sesion-De $ctx
        if ($null -eq $s -or [string]$s['tipo'] -ne "vend") { No-Autorizado $ctx; return }
        $vend = Buscar-Vendedor ([string]$s['id'])
        if ($ruta -eq "/api/v/catalogo") {
            $vc = 0
            try { $vc = [int]$req.QueryString["v"] } catch {}
            if ($vc -eq $global:verCat) { Json $ctx @{ ok = $true; sinCambios = $true; v = $global:verCat }; return }
            $verCostos = Tiene-Permiso $vend 'costos'
            $ocultar = [bool]$global:config['ocultarSinStock']
            $prods = New-Object System.Collections.ArrayList
            foreach ($p in $global:catalogo) {
                if ($p['oculto']) { continue }
                if ($ocultar -and $null -ne $p['stock'] -and [double]$p['stock'] -le 0) { continue }
                $costoV = $null; if ($verCostos) { $costoV = [double]$p['compra'] }
                [void]$prods.Add(@($p['sku'], $p['nombre'], $p['precio'], $p['stock'], (Foto-Version ([string]$p['sku'])), [string]$p['grupo'], [string]$p['barras'], $costoV))
            }
            $bil = @{}
            $bil[[string]$global:config['moneda']] = (Billetes-De ([string]$global:config['moneda']))
            foreach ($mx in $global:config['monedas']) { $bil[[string]$mx['codigo']] = (Billetes-De ([string]$mx['codigo'])) }
            $vc2 = Vista-Config
            Json $ctx @{ ok = $true; v = $global:verCat; permisos = @{ costos = $verCostos; descuentos = (Tiene-Permiso $vend 'descuentos') }; negocio = [string]$global:config['negocio']; moneda = [string]$global:config['moneda']; monedas = $vc2['monedas']; billetes = $bil; metodos = $vc2['metodos']; productos = $prods; error = [string]$global:catInfo['error'] }
            return
        }
        if ($ruta -eq "/api/v/pedido" -and $verbo -eq "POST") {
            $b = Leer-Cuerpo $ctx
            if ($null -eq (Apertura-Vigente ([string]$s['id']))) { Json $ctx @{ ok = $false; turno = $false; error = "Abre tu turno antes de vender." }; return }
            Json $ctx (Crear-Pedido $vend $b)
            return
        }
        if ($ruta -eq "/api/v/abrir-turno" -and $verbo -eq "POST") {
            $b = Leer-Cuerpo $ctx
            Json $ctx (Abrir-Turno ([string]$s['id']) ([string]$s['nombre']) $b)
            return
        }
        if ($ruta -eq "/api/v/mis-ventas") {
            $dias = Dias-Rango ([string]$req.QueryString["desde"]) ([string]$req.QueryString["hasta"])
            $mv = New-Object System.Collections.ArrayList
            foreach ($d in $dias) {
                $l = $global:porDia[$d]
                if ($null -eq $l) { continue }
                foreach ($p in $l) { if ([string]$p['vendedorId'] -eq [string]$s['id']) { [void]$mv.Add($p) } }
            }
            $ordV = A-Lista (@($mv) | Sort-Object -Property @{ Expression = { [int](A-Num $_['id']) }; Descending = $true } | Select-Object -First 300)
            Json $ctx @{ ok = $true; lista = $ordV }
            return
        }
        if ($ruta -eq "/api/v/turno") {
            $t = Turno-De ([string]$s['id'])
            $ult = New-Object System.Collections.ArrayList
            foreach ($c in $global:cierresVend) { if ([string]$c['vendedorId'] -eq [string]$s['id']) { [void]$ult.Add($c) } }
            $ultimos = A-Lista (@($ult) | Select-Object -Last 5)
            Json $ctx @{ ok = $true; abierto = $t['abierto']; efeInicial = $t['efeInicial']; inicio = $t['inicio']; ventas = $t['ventas']; pendientes = $t['pendientes']; metodos = $t['metodos']; monedaBase = [string]$global:config['moneda']; billetes = (Billetes-De ([string]$global:config['moneda'])); ultimos = $ultimos }
            return
        }
        if ($ruta -eq "/api/v/cierre-turno" -and $verbo -eq "POST") {
            $b = Leer-Cuerpo $ctx
            Json $ctx (Cerrar-Turno ([string]$s['id']) ([string]$s['nombre']) $b)
            return
        }
        if ($ruta -eq "/api/v/mis-pedidos") {
            $hoy = (Get-Date).ToString("yyyy-MM-dd", $global:ci)
            $mios = New-Object System.Collections.ArrayList
            $vistos = @{}
            $l = $global:porDia[$hoy]
            if ($null -ne $l) { foreach ($p in $l) { if ([string]$p['vendedorId'] -eq [string]$s['id']) { [void]$mios.Add($p); $vistos[[int](A-Num $p['id'])] = $true } } }
            foreach ($p in $global:pendientes.Values) { if ([string]$p['vendedorId'] -eq [string]$s['id'] -and -not $vistos.ContainsKey([int](A-Num $p['id']))) { [void]$mios.Add($p) } }
            $ord = A-Lista (@($mios) | Sort-Object -Property @{ Expression = { [int](A-Num $_['id']) }; Descending = $true })
            $tt = Turno-De ([string]$s['id'])
            Json $ctx @{ ok = $true; lista = $ord; abierto = $tt['abierto']; resumen = $tt['metodos'] }
            return
        }
        if ($ruta -eq "/api/v/cancelar" -and $verbo -eq "POST") {
            $b = Leer-Cuerpo $ctx
            $id = [int](A-Num (Pv $b 'id'))
            $p = $global:pedidos[$id]
            if ($null -eq $p -or [string]$p['vendedorId'] -ne [string]$s['id']) { Json $ctx @{ ok = $false; error = "Pedido no encontrado." }; return }
            if (-not (Cerrar-Pedido $p "cancelado" "Anulado por el vendedor" ([string]$s['nombre']))) { Json $ctx @{ ok = $false; error = "Ese pedido ya fue atendido por la caja." }; return }
            Registrar-Actividad ([string]$s['nombre']) "anulo" ("pedido #" + $id)
            Json $ctx @{ ok = $true }
            return
        }
        if ($ruta -eq "/api/v/exportar") {
            $que = [string]$req.QueryString["que"]
            $hoyV = (Get-Date).ToString("yyyy-MM-dd", $global:ci)
            $filas = New-Object System.Collections.ArrayList
            if ($que -eq "stock") {
                foreach ($p in $global:catalogo) {
                    $st = $null; if ($null -ne $p['stock']) { $st = [double]$p['stock'] }
                    [void]$filas.Add(@([string]$p['sku'], [string]$p['nombre'], [double]$p['precio'], $st))
                }
                $bytes = Crear-Xlsx @("SKU", "Nombre", "Precio", "Stock") $filas
                Enviar-Bytes $ctx $bytes "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" 200 ("stock_" + $hoyV + ".xlsx")
                return
            }
            if ($que -eq "ventas") {
                $l = $global:porDia[$hoyV]
                if ($null -ne $l) {
                    foreach ($p in $l) {
                        if ([string]$p['vendedorId'] -ne [string]$s['id']) { continue }
                        foreach ($it in $p['items']) {
                            [void]$filas.Add(@([double](A-Num $p['id']), ([string]$p['fecha']).Substring(11, 5), [string]$p['metodo'], [string]$p['moneda'], [string]$p['estado'], [string]$it['sku'], [string]$it['nombre'], [double](A-Num $it['cant']), [double](A-Num $it['subtotal'])))
                        }
                    }
                }
                $bytes = Crear-Xlsx @("Pedido", "Hora", "Metodo", "Moneda", "Estado", "SKU", "Producto", "Cantidad", "Subtotal") $filas
                Enviar-Bytes $ctx $bytes "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" 200 ("mis_ventas_" + $hoyV + ".xlsx")
                return
            }
            Json $ctx @{ ok = $false; error = "Exportacion no valida." } 400
            return
        }
        Json $ctx @{ ok = $false; error = "No existe" } 404
        return
    }

    # ---------- panel (solo con usuario y clave) ----------
    if ($ruta.StartsWith("/api/a/")) {
        $s = Sesion-De $ctx
        if ($null -eq $s -or [string]$s['tipo'] -ne "admin") { No-Autorizado $ctx; return }
        $quien = [string]$s['nombre']
        $hoy = (Get-Date).ToString("yyyy-MM-dd", $global:ci)

        if ($ruta -eq "/api/a/pendientes") {
            $pend = A-Lista (@($global:pendientes.Values) | Sort-Object -Property @{ Expression = { [int](A-Num $_['id']) } })
            $rec = New-Object System.Collections.ArrayList
            $l = $global:porDia[$hoy]
            $hastaId = 0
            if ($global:cierres.ContainsKey($hoy)) { $hastaId = [int](A-Num $global:cierres[$hoy]['hastaId']) }
            if ($null -ne $l) {
                $ord = @($l | Where-Object { [string]$_['estado'] -ne "pendiente" -and [int](A-Num $_['id']) -gt $hastaId } | Sort-Object -Property @{ Expression = { [int](A-Num $_['id']) }; Descending = $true } | Select-Object -First 25)
                foreach ($p in $ord) { [void]$rec.Add($p) }
            }
            $cie = A-Lista (@($global:cierres.Values) | Sort-Object -Property @{ Expression = { [string]$_['dia'] }; Descending = $true } | Select-Object -First 10)
            Json $ctx @{ ok = $true; pendientes = $pend; recientes = $rec; cierres = $cie }
            return
        }
        if ($ruta -eq "/api/a/aprobar" -and $verbo -eq "POST") {
            $b = Leer-Cuerpo $ctx
            $p = $global:pedidos[[int](A-Num (Pv $b 'id'))]
            if ($null -eq $p) { Json $ctx @{ ok = $false; error = "Pedido no encontrado." }; return }
            if (-not (Cerrar-Pedido $p "aprobado" "" $quien)) { Json $ctx @{ ok = $false; error = "Ese pedido ya fue atendido (el vendedor pudo anularlo)." }; return }
            Write-Host (" Pedido #{0} APROBADO por {1}" -f $p['id'], $quien)
            Registrar-Actividad $quien "aprobo" ("pedido #" + $p['id'] + " de " + $p['vendedor'])
            Json $ctx @{ ok = $true; pedido = $p }
            return
        }
        if ($ruta -eq "/api/a/rechazar" -and $verbo -eq "POST") {
            $b = Leer-Cuerpo $ctx
            $p = $global:pedidos[[int](A-Num (Pv $b 'id'))]
            if ($null -eq $p) { Json $ctx @{ ok = $false; error = "Pedido no encontrado." }; return }
            if (-not (Cerrar-Pedido $p "rechazado" (A-Texto (Pv $b 'motivo')) $quien)) { Json $ctx @{ ok = $false; error = "Ese pedido ya fue atendido." }; return }
            Write-Host (" Pedido #{0} RECHAZADO por {1}" -f $p['id'], $quien)
            Registrar-Actividad $quien "rechazo" ("pedido #" + $p['id'] + " de " + $p['vendedor'] + ": " + (A-Texto (Pv $b 'motivo')))
            Json $ctx @{ ok = $true }
            return
        }
        if ($ruta -eq "/api/a/pedido-admin" -and $verbo -eq "POST") {
            $b = Leer-Cuerpo $ctx
            $r = Crear-Pedido @{ id = "admin"; nombre = $quien } $b $true
            if ($r['ok'] -eq $true -and -not [bool]$r['repetido']) { Registrar-Actividad $quien "armo pedido" ("pedido #" + $r['pedido']['id'] + " por " + $r['pedido']['total'] + " " + $r['pedido']['moneda']) }
            Json $ctx $r
            return
        }
        if ($ruta -eq "/api/a/editar-pedido" -and $verbo -eq "POST") {
            $b = Leer-Cuerpo $ctx
            $p = $global:pedidos[[int](A-Num (Pv $b 'id'))]
            if ($null -eq $p) { Json $ctx @{ ok = $false; error = "Pedido no encontrado." }; return }
            if ([string]$p['estado'] -ne "pendiente") { Json $ctx @{ ok = $false; error = "Ese pedido ya fue atendido; solo se editan los pendientes." }; return }
            $r = Crear-Pedido @{ id = [string]$p['vendedorId']; nombre = $quien } $b $false $p
            if ($r['ok'] -eq $true) { Registrar-Actividad $quien "edito pedido" ("pedido #" + $p['id'] + " de " + $p['vendedor']) }
            Json $ctx $r
            return
        }
        if ($ruta -eq "/api/a/ventas-vend") {
            $vid = [string]$req.QueryString["vid"]
            $dias = Dias-Rango ([string]$req.QueryString["desde"]) ([string]$req.QueryString["hasta"])
            $lst = New-Object System.Collections.ArrayList
            foreach ($d in $dias) { $l = $global:porDia[$d]; if ($null -eq $l) { continue }; foreach ($p in $l) { if ([string]$p['vendedorId'] -eq $vid) { [void]$lst.Add($p) } } }
            $ordV = A-Lista (@($lst) | Sort-Object -Property @{ Expression = { [int](A-Num $_['id']) }; Descending = $true } | Select-Object -First 400)
            Json $ctx @{ ok = $true; lista = $ordV }
            return
        }
        if ($ruta -eq "/api/a/cierres-turno") {
            Json $ctx @{ ok = $true; lista = (Listar-Cierres ([string]$req.QueryString["desde"]) ([string]$req.QueryString["hasta"])) }
            return
        }
        if ($ruta -eq "/api/a/caja") {
            Json $ctx @{ ok = $true; filas = (Calcular-Caja ([string]$req.QueryString["desde"]) ([string]$req.QueryString["hasta"])) }
            return
        }
        if ($ruta -eq "/api/a/actividad") {
            Json $ctx @{ ok = $true; lista = (Leer-Actividad ([string]$req.QueryString["desde"]) ([string]$req.QueryString["hasta"])) }
            return
        }
        if ($ruta -eq "/api/a/cerrar-dia" -and $verbo -eq "POST") {
            Json $ctx (Cerrar-Dia $quien)
            return
        }
        if ($ruta -eq "/api/a/foto" -and $verbo -eq "POST") {
            $b = Leer-Cuerpo $ctx
            $skuF = A-Texto (Pv $b 'sku')
            $data = [string](Pv $b 'data')
            if ($null -eq $global:catIdx[$skuF]) { Json $ctx @{ ok = $false; error = "Producto no encontrado." }; return }
            $i = $data.IndexOf("base64,")
            if ($i -lt 0) { Json $ctx @{ ok = $false; error = "Imagen no valida." }; return }
            $bytes = $null
            try { $bytes = [Convert]::FromBase64String($data.Substring($i + 7)) } catch {}
            if ($null -eq $bytes -or $bytes.Length -lt 100 -or $bytes.Length -gt 1500000 -or $bytes[0] -ne 255 -or $bytes[1] -ne 216) {
                Json $ctx @{ ok = $false; error = "La imagen no es valida o es muy grande." }; return
            }
            [System.IO.File]::WriteAllBytes((Foto-Archivo $skuF), $bytes)
            $global:fotos[$skuF] = (Foto-Version $skuF) + 1
            Guardar-Fotos
            $global:verCat++
            Json $ctx @{ ok = $true; version = $global:fotos[$skuF] }
            return
        }
        if ($ruta -eq "/api/a/foto-borrar" -and $verbo -eq "POST") {
            $b = Leer-Cuerpo $ctx
            $skuF = A-Texto (Pv $b 'sku')
            try { Remove-Item -LiteralPath (Foto-Archivo $skuF) -Force -ErrorAction SilentlyContinue } catch {}
            $global:fotos.Remove($skuF)
            Guardar-Fotos
            $global:verCat++
            Json $ctx @{ ok = $true }
            return
        }
        if ($ruta -eq "/api/a/producto" -and $verbo -eq "POST") {
            $b = Leer-Cuerpo $ctx
            $skuP = A-Texto (Pv $b 'sku')
            $prod = $global:catIdx[$skuP]
            if ($null -eq $prod) { Json $ctx @{ ok = $false; error = "Producto no encontrado." }; return }
            $nomP = A-Texto (Pv $b 'nombre')
            if ($nomP -eq "") { Json $ctx @{ ok = $false; error = "Escribe el nombre del producto." }; return }
            $prP = R2 (A-Num (Pv $b 'precio'))
            if ($prP -le 0) { Json $ctx @{ ok = $false; error = "El precio de venta debe ser mayor que cero." }; return }
            $comP = R2 (A-Num (Pv $b 'compra'))
            if ($comP -lt 0) { Json $ctx @{ ok = $false; error = "El precio de compra no puede ser negativo." }; return }
            $grpP = A-Texto (Pv $b 'grupo')
            $medP = A-Texto (Pv $b 'medida')
            $barP = A-Texto (Pv $b 'barras')
            $desP = A-Texto (Pv $b 'descripcion')
            $ocuP = "0"; if (([string](Pv $b 'oculto')).ToLower() -eq "true") { $ocuP = "1" }
            $minP = R2 (A-Num (Pv $b 'minimo')); if ($minP -lt 0) { $minP = 0.0 }
            $venP = A-Texto (Pv $b 'vence')
            if ($venP -ne "" -and $venP -notmatch '^\d{4}-\d{2}-\d{2}$') { Json $ctx @{ ok = $false; error = "La fecha de vencimiento debe ser AAAA-MM-DD." }; return }
            $ovNuevo = @{ nombre = $nomP; precio = $prP; compra = $comP; grupo = $grpP; medida = $medP; barras = $barP; descripcion = $desP; oculto = $ocuP; minimo = $minP; vence = $venP }
            if ($null -ne $global:recsProd[$skuP]) {
                # Primero se guarda en la base; si falla, la memoria queda como estaba.
                $ovAnterior = $global:recsProd[$skuP]['ov']
                $global:recsProd[$skuP]['ov'] = $ovNuevo
                try { DB-Guardar-Productos @($skuP) } catch {
                    $global:recsProd[$skuP]['ov'] = $ovAnterior
                    Json $ctx @{ ok = $false; error = ("No se pudo guardar en la base: " + $_.Exception.Message) }; return
                }
            }
            $global:overrides[$skuP] = $ovNuevo
            Registrar-Actividad $quien "edito producto" ($skuP + " " + $nomP)
            $prod['nombre'] = $nomP
            $prod['precio'] = $prP
            $prod['compra'] = $comP
            $prod['grupo'] = $grpP
            $prod['medida'] = $medP
            $prod['barras'] = $barP
            $prod['descripcion'] = $desP
            $prod['oculto'] = ($ocuP -eq "1")
            $prod['minimo'] = $minP
            $prod['vence'] = $venP
            $global:verCat++
            Json $ctx @{ ok = $true }
            return
        }
        if ($ruta -eq "/api/a/movimiento" -and $verbo -eq "POST") {
            $b = Leer-Cuerpo $ctx
            Json $ctx (Registrar-Movimiento $quien $b)
            return
        }
        if ($ruta -eq "/api/a/movimientos") {
            $dias = Dias-Rango ([string]$req.QueryString["desde"]) ([string]$req.QueryString["hasta"])
            $d1 = [string]$dias[0]; $d2 = [string]$dias[$dias.Count - 1]
            $tf = ([string]$req.QueryString["tipo"]).ToLower()
            $out = New-Object System.Collections.ArrayList
            $te = 0.0; $tm = 0.0
            for ($i = $global:movs.Count - 1; $i -ge 0; $i--) {
                $m = $global:movs[$i]
                $dm = [string]$m['dia']
                if ([string]::CompareOrdinal($dm, $d1) -lt 0 -or [string]::CompareOrdinal($dm, $d2) -gt 0) { continue }
                if ($tf -ne "" -and $tf -ne [string]$m['tipo']) { continue }
                if ([string]$m['tipo'] -eq "entrada") { $te = $te + [double](A-Num $m['cant']) } else { $tm = $tm + [double](A-Num $m['cant']) }
                if ($out.Count -lt 500) { [void]$out.Add($m) }
            }
            Json $ctx @{ ok = $true; lista = $out; totalEntradas = $te; totalMermas = $tm }
            return
        }
        if ($ruta -eq "/api/a/resumen") {
            $rs = Calcular-Resumen ([string]$req.QueryString["desde"]) ([string]$req.QueryString["hasta"])
            $rs['alertas'] = Calcular-Alertas
            Json $ctx $rs
            return
        }
        if ($ruta -eq "/api/a/inventario") {
            $fotoSum = 0
            foreach ($fv in $global:fotos.Values) { $fotoSum += [int]$fv }
            $fp = [string]$global:verCat + "|" + [string]$fotoSum
            $ahora = [DateTime]::UtcNow
            if ($null -eq $global:invCache -or $global:invFp -ne $fp -or ($ahora - $global:invCacheT).TotalSeconds -gt 30) {
                # Serializador propio (el de .NET falla con objetos de PowerShell). Se arma una sola vez y se guarda el texto
                $obj = @{ ok = $true; info = $global:catInfo; productos = (Calcular-Inventario) }
                $cuerpo = A-Json $obj
                $hash = (New-Object System.Security.Cryptography.SHA1Managed).ComputeHash($global:utf8.GetBytes($cuerpo))
                $global:invRev = [BitConverter]::ToString($hash)
                $global:invCache = '{"rev":"' + $global:invRev + '",' + $cuerpo.Substring(1)
                $global:invFp = $fp
                $global:invCacheT = $ahora
            }
            $cliente = [string]$req.QueryString["rev"]
            if ($cliente -ne '' -and $cliente -eq $global:invRev) {
                Json $ctx @{ ok = $true; same = $true; rev = $global:invRev }
                return
            }
            Enviar $ctx $global:invCache "application/json; charset=utf-8"
            return
        }
        if ($ruta -eq "/api/a/exportar") {
            $que = [string]$req.QueryString["que"]
            if ($que -eq "inventario") {
                $filas = New-Object System.Collections.ArrayList
                foreach ($p in (Calcular-Inventario)) {
                    $st = $null; if ($null -ne $p['stock']) { $st = [double]$p['stock'] }
                    [void]$filas.Add(@([string]$p['sku'], [string]$p['nombre'], [double]$p['precio'], $st, [double]$p['ent'], [double]$p['mer'], [double]$p['vendHoy'], [double]$p['vendTotal']))
                }
                $bytes = Crear-Xlsx @("SKU", "Nombre", "Precio", "Stock", "Entradas", "Merma", "Vendido hoy", "Vendido total") $filas
                Enviar-Bytes $ctx $bytes "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" 200 ("stock_actual_" + $hoy + ".xlsx")
                return
            }
            if ($que -eq "ventas") {
                $r = Calcular-Resumen ([string]$req.QueryString["desde"]) ([string]$req.QueryString["hasta"])
                $filas = New-Object System.Collections.ArrayList
                foreach ($p in $r['porProducto']) { [void]$filas.Add(@([string]$p['sku'], [string]$p['nombre'], [double]$p['cant'], (R2 $p['monto']))) }
                $bytes = Crear-Xlsx @("SKU", "Nombre", "Cantidad vendida", "Monto") $filas
                Enviar-Bytes $ctx $bytes "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" 200 ("ventas_por_producto.xlsx")
                return
            }
            Json $ctx @{ ok = $false; error = "Exportacion no valida." } 400
            return
        }
        if ($ruta -eq "/api/a/db/estado") {
            if ($null -eq $global:dbEstadoCache -or ((Get-Date) - $global:dbEstadoT).TotalSeconds -gt 20) {
                $global:dbEstadoCache = Estado-BD
                $global:dbEstadoT = Get-Date
            }
            Json $ctx $global:dbEstadoCache
            return
        }
        if ($ruta -eq "/api/a/db/configurar" -and $verbo -eq "POST") {
            $b = Leer-Cuerpo $ctx
            $r = Configurar-BD $b
            $global:dbEstadoCache = $null
            if ($r['ok'] -eq $true) { Registrar-Actividad $quien "configuro MariaDB" ([string]$global:dbCfg['bd']) }
            Json $ctx $r
            return
        }
        if ($ruta -eq "/api/a/config") {
            if ($verbo -eq "POST") {
                $b = Leer-Cuerpo $ctx
                # Se trabaja sobre una copia: si una validacion falla, la configuracion en memoria no cambia.
                $c = A-Hash ($global:ser.DeserializeObject((A-Json $global:config)))
                foreach ($k in @('negocio', 'pieTicket', 'moneda')) { $v = Pv $b $k; if ($null -ne $v) { $c[$k] = ([string]$v).Trim() } }
                if ([string]$c['moneda'] -eq "") { $c['moneda'] = "CUP" }
                $v = Pv $b 'billetesBase'; if ($null -ne $v) { $bn = Normalizar-Billetes ([string]$v); if ($bn -ne "") { $c['billetesBase'] = $bn } }
                $mo = Pv $b 'monedas'
                if ($null -ne $mo) {
                    $ml = New-Object System.Collections.ArrayList
                    $vm = @{}
                    foreach ($x in @($mo)) {
                        $cd = (A-Texto (Pv $x 'codigo')).ToUpper()
                        if ($cd -eq "") { continue }
                        if ($cd -eq ([string]$c['moneda']).ToUpper()) { Json $ctx @{ ok = $false; error = "$cd es la moneda base de los precios. Quitala de la lista de otras monedas." }; return }
                        if ($vm.ContainsKey($cd)) { Json $ctx @{ ok = $false; error = "La moneda $cd esta repetida." }; return }
                        $vm[$cd] = $true
                        $tz = A-Num (Pv $x 'tasa')
                        if ($tz -le 0) { Json $ctx @{ ok = $false; error = "Escribe la tasa de $cd (cuanto vale 1 $cd en $($c['moneda']))." }; return }
                        [void]$ml.Add(@{ codigo = $cd; tasa = $tz; billetes = (Normalizar-Billetes (A-Texto (Pv $x 'billetes'))) })
                    }
                    $c['monedas'] = $ml
                }
                $ms = Pv $b 'metodos'
                if ($null -ne $ms) {
                    $nl = New-Object System.Collections.ArrayList
                    $vistos = @{}
                    foreach ($mm in @($ms)) {
                        $n = A-Texto (Pv $mm 'nombre')
                        if ($n -eq "") { continue }
                        if ($vistos.ContainsKey($n.ToLower())) { Json $ctx @{ ok = $false; error = "El metodo '$n' esta repetido." }; return }
                        $vistos[$n.ToLower()] = $true
                        $rc = A-Num (Pv $mm 'recargo')
                        if ($rc -le -100 -or $rc -gt 1000) { Json $ctx @{ ok = $false; error = "El recargo de '$n' debe estar entre -99 y 1000." }; return }
                        $mn = (A-Texto (Pv $mm 'moneda')).ToUpper()
                        if ($mn -eq ([string]$c['moneda']).ToUpper()) { $mn = "" }
                        if ($mn -ne "") {
                            $existe = $false
                            foreach ($y in $c['monedas']) { if ([string]$y['codigo'] -eq $mn) { $existe = $true } }
                            if (-not $existe) { Json $ctx @{ ok = $false; error = "El metodo '$n' cobra en $mn, pero esa moneda no esta en la lista de otras monedas." }; return }
                        }
                        [void]$nl.Add(@{ nombre = $n; recargo = $rc; moneda = $mn; efectivo = [bool](Pv $mm 'efectivo') })
                    }
                    if ($nl.Count -eq 0) { Json $ctx @{ ok = $false; error = "Debe haber al menos un metodo de pago." }; return }
                    $c['metodos'] = $nl
                }
                $v = Pv $b 'ocultarSinStock'; if ($null -ne $v) { $c['ocultarSinStock'] = [bool]$v }
                $v = Pv $b 'inicioHecho'; if ($null -ne $v) { $c['inicioHecho'] = [bool]$v }
                $recargar = $false
                $v = Pv $b 'excelRuta'; if ($null -ne $v) { $c['excelRuta'] = (([string]$v).Trim()).Trim('"'); $recargar = $true }
                $m = Pv $b 'mapeo'
                if ($m -is [System.Collections.IDictionary]) {
                    foreach ($k in @('sku', 'nombre', 'precio', 'stock', 'grupo', 'medida', 'compra')) { $x = Pv $m $k; if ($null -ne $x) { $c['mapeo'][$k] = ([string]$x).Trim() } }
                    $recargar = $true
                }
                $global:config = $c
                Guardar-Config
                if ($recargar) {
                    $global:excelFirma = ""
                    [void](Cargar-Catalogo)
                    if ($global:catInfo['cargado']) {
                        try { $fi = Get-Item -LiteralPath ([string]$c['excelRuta']) -ErrorAction Stop; $global:excelFirma = [string]$fi.LastWriteTimeUtc.Ticks + "|" + [string]$fi.Length } catch {}
                    }
                }
                $global:verCat++
            }
            Json $ctx @{ ok = $true; config = (Vista-Config); info = $global:catInfo }
            return
        }
        if ($ruta -eq "/api/a/elegir-excel" -and $verbo -eq "POST") {
            $elegido = Elegir-Excel
            if ($elegido -eq "") { Json $ctx @{ ok = $false; error = "No se eligio ningun archivo." } } else { Json $ctx @{ ok = $true; ruta = $elegido } }
            return
        }
        if ($ruta -eq "/api/a/excel/encabezados" -and $verbo -eq "POST") {
            $b = Leer-Cuerpo $ctx
            try {
                $ex = Leer-Excel ((A-Texto (Pv $b 'ruta')).Trim('"'))
                if ($ex['filas'].Count -lt 1) { throw "El Excel esta vacio." }
                $enc = New-Object System.Collections.ArrayList
                foreach ($h in $ex['filas'][0]) { if (([string]$h).Trim() -ne "") { [void]$enc.Add(([string]$h).Trim()) } }
                Json $ctx @{ ok = $true; encabezados = $enc }
            } catch {
                Json $ctx @{ ok = $false; error = [string]$_.Exception.Message }
            }
            return
        }
        if ($ruta -eq "/api/a/vendedores") {
            $l = New-Object System.Collections.ArrayList
            foreach ($v in $global:vendedores) { [void]$l.Add(@{ id = [string]$v['id']; nombre = [string]$v['nombre']; pin = [string]$v['pin']; activo = [bool]$v['activo'] }) }
            Json $ctx @{ ok = $true; lista = $l }
            return
        }
        if ($ruta -eq "/api/a/vendedor" -and $verbo -eq "POST") {
            $b = Leer-Cuerpo $ctx
            $op = A-Texto (Pv $b 'op')
            if ($op -eq "add") {
                $n = A-Texto (Pv $b 'nombre'); $pin = A-Texto (Pv $b 'pin')
                if ($n -eq "") { Json $ctx @{ ok = $false; error = "Escribe el nombre." }; return }
                if ($pin -notmatch '^\d{4,8}$') { Json $ctx @{ ok = $false; error = "El PIN debe tener de 4 a 8 numeros." }; return }
                foreach ($v in $global:vendedores) { if (([string]$v['nombre']).ToLower() -eq $n.ToLower()) { Json $ctx @{ ok = $false; error = "Ya existe un vendedor con ese nombre." }; return } }
                [void]$global:vendedores.Add(@{ id = (Nuevo-Id); nombre = $n; pin = $pin; activo = $true; permisos = @{ costos = $false; descuentos = $false } })
                Guardar-Vendedores
                Json $ctx @{ ok = $true }
                return
            }
            $v = Buscar-Vendedor (A-Texto (Pv $b 'id'))
            if ($null -eq $v) { Json $ctx @{ ok = $false; error = "Vendedor no encontrado." }; return }
            if ($op -eq "pin") {
                $pin = A-Texto (Pv $b 'pin')
                if ($pin -notmatch '^\d{4,8}$') { Json $ctx @{ ok = $false; error = "El PIN debe tener de 4 a 8 numeros." }; return }
                $v['pin'] = $pin; Guardar-Vendedores; Quitar-SesionesDe "vend" ([string]$v['id'])
            } elseif ($op -eq "toggle") {
                $v['activo'] = -not [bool]$v['activo']; Guardar-Vendedores
                if (-not [bool]$v['activo']) { Quitar-SesionesDe "vend" ([string]$v['id']) }
            } elseif ($op -eq "permisos") {
                $pm = @{ costos = [bool](Pv $b 'costos'); descuentos = [bool](Pv $b 'descuentos') }
                $v['permisos'] = $pm; Guardar-Vendedores; $global:verCat++
                Registrar-Actividad $quien "permisos" ([string]$v['nombre'] + ": ver costos " + $pm['costos'] + ", descuentos " + $pm['descuentos'])
            } elseif ($op -eq "del") {
                $global:vendedores.Remove($v); Guardar-Vendedores; Quitar-SesionesDe "vend" ([string]$v['id'])
            } else { Json $ctx @{ ok = $false; error = "Operacion no valida." }; return }
            Json $ctx @{ ok = $true }
            return
        }
        if ($ruta -eq "/api/a/usuarios") {
            $l = New-Object System.Collections.ArrayList
            foreach ($u in $global:usuarios) { [void]$l.Add(@{ usuario = [string]$u['usuario'] }) }
            Json $ctx @{ ok = $true; lista = $l }
            return
        }
        if ($ruta -eq "/api/a/usuario" -and $verbo -eq "POST") {
            $b = Leer-Cuerpo $ctx
            $op = A-Texto (Pv $b 'op')
            $un = A-Texto (Pv $b 'usuario'); $cl = [string](Pv $b 'clave')
            if ($op -eq "add") {
                if ($un.Length -lt 3) { Json $ctx @{ ok = $false; error = "El usuario debe tener al menos 3 letras." }; return }
                if ($cl.Length -lt 4) { Json $ctx @{ ok = $false; error = "La contrasena debe tener al menos 4 caracteres." }; return }
                if ($null -ne (Buscar-Usuario $un)) { Json $ctx @{ ok = $false; error = "Ese usuario ya existe." }; return }
                Crear-Usuario $un $cl
            } else {
                $u = Buscar-Usuario $un
                if ($null -eq $u) { Json $ctx @{ ok = $false; error = "Usuario no encontrado." }; return }
                if ($op -eq "clave") {
                    if ($cl.Length -lt 4) { Json $ctx @{ ok = $false; error = "La contrasena debe tener al menos 4 caracteres." }; return }
                    $sal = Nueva-Sal; $u['sal'] = $sal; $u['hash'] = (Hash-Clave $cl $sal); Guardar-Usuarios
                    if ($un.ToLower() -ne $quien.ToLower()) { Quitar-SesionesDe "admin" ([string]$u['usuario']) }
                } elseif ($op -eq "del") {
                    if ($global:usuarios.Count -le 1) { Json $ctx @{ ok = $false; error = "No puedes borrar el ultimo usuario." }; return }
                    if ($un.ToLower() -eq $quien.ToLower()) { Json $ctx @{ ok = $false; error = "No puedes borrar tu propio usuario." }; return }
                    $global:usuarios.Remove($u); Guardar-Usuarios; Quitar-SesionesDe "admin" $un
                } else { Json $ctx @{ ok = $false; error = "Operacion no valida." }; return }
            }
            Json $ctx @{ ok = $true }
            return
        }
        Json $ctx @{ ok = $false; error = "No existe" } 404
        return
    }

    Json $ctx @{ ok = $false; error = "No existe" } 404
}

# ------------------------------------------------------------------
# Paginas (HTML incluido)
# ------------------------------------------------------------------
$global:htmlPanel = @'
<!DOCTYPE html>
<html lang="es"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<meta name="color-scheme" content="light dark">
<script>
document.addEventListener('focusin',function(e){ var t=e.target; if(t&&t.tagName==='INPUT'&&t.type!=='password'&&t.getAttribute('autocomplete')!=='off'){ t.setAttribute('autocomplete','off'); t.setAttribute('name','c'+Math.random().toString(36).slice(2,9)); } },true);
(function(){
  function modo(){ try{ return localStorage.getItem('tema')||'auto'; }catch(e){ return 'auto'; } }
  function aplicar(){
    var m=modo(), osc=(m==='oscuro')||(m==='auto'&&window.matchMedia&&window.matchMedia('(prefers-color-scheme: dark)').matches);
    document.documentElement.setAttribute('data-theme',osc?'dark':'light');
  }
  aplicar();
  try{ window.matchMedia('(prefers-color-scheme: dark)').addEventListener('change',aplicar); }catch(e){}
  window.__montarTema=function(){
    var sels=document.querySelectorAll('.temasel');
    for(var i=0;i<sels.length;i++){
      var s=sels[i]; if(s.getAttribute('data-ok')) continue; s.setAttribute('data-ok','1');
      s.innerHTML='<option value="auto">Tema: Auto</option><option value="claro">Tema: Claro</option><option value="oscuro">Tema: Oscuro</option>';
      s.value=modo();
      s.onchange=function(){ try{ localStorage.setItem('tema',this.value); }catch(e){} aplicar(); var o=document.querySelectorAll('.temasel'); for(var k=0;k<o.length;k++) o[k].value=this.value; };
    }
  };
})();
</script>
<title>Administradora</title>
<style>
:root{--bg:#eef1f5;--fg:#17212b;--card:#fff;--bd:#c3ccd6;--bd2:#e8ecf0;--mut:#5c6b7a;--btn:#dfe5ec;--th:#f5f7f9;--hov:#eef4fa;--acc:#14425f;
--gbg:#e6f4ea;--gfg:#1a7f4b;--wbg:#fff0d6;--wfg:#a65f00;--rbg:#fde7e5;--rfg:#b3261e;--ibg:#e3eefc;--ifg:#1a56b0;--pbg:#f3e6fb;--pfg:#7b2cbf;--ybg:#fff3cd;--yfg:#7a5a00;color-scheme:light}
[data-theme=dark]{--bg:#0f1720;--fg:#e6edf3;--card:#18222d;--bd:#2f3d4c;--bd2:#243140;--mut:#9fb0c0;--btn:#2a3846;--th:#1d2a37;--hov:#223245;--acc:#7cc4f0;
--gbg:#12301f;--gfg:#5fd38d;--wbg:#3a2a0b;--wfg:#f5b44a;--rbg:#3b1815;--rfg:#ff8a80;--ibg:#13294a;--ifg:#8ab8ff;--pbg:#2c1a40;--pfg:#d3a8ff;--ybg:#3a3210;--yfg:#f2d675;color-scheme:dark}
option{background:var(--card);color:var(--fg)}
textarea{font:inherit;padding:8px 10px;border:1px solid var(--bd);border-radius:8px;background:var(--card);color:var(--fg)}
.lic{font-size:12px;padding:3px 10px;border-radius:10px;background:rgba(255,255,255,.18);color:#fff;cursor:pointer;margin-right:8px}
.lic.lw{background:#e8a317;color:#222}.lic.lb{background:#c0392b}.lic:empty{display:none}
.temasel{padding:6px 8px;border-radius:8px;font-size:13px;background:var(--card);color:var(--fg);border:1px solid var(--bd)}
#top .temasel{background:rgba(255,255,255,.18);color:#fff;border:0;margin-right:6px}

*{box-sizing:border-box}
html,body{margin:0;height:100%;font-family:system-ui,Segoe UI,Roboto,sans-serif;background:var(--bg);color:var(--fg);font-size:15px}
button{font:inherit;cursor:pointer;border:0;border-radius:8px;padding:8px 14px;background:var(--btn);color:var(--fg)}
button:hover{filter:brightness(.96)}button:disabled{opacity:.5;cursor:default}
input,select{font:inherit;padding:8px 10px;border:1px solid var(--bd);border-radius:8px;background:var(--card);color:var(--fg)}
.hide{display:none!important}
.ok{background:#1a7f4b;color:#fff}.bad{background:#c0392b;color:#fff}.pri{background:#14425f;color:#fff}
/* login */
#auth{max-width:380px;margin:9vh auto;background:var(--card);padding:30px;border-radius:14px;box-shadow:0 4px 18px rgba(0,0,0,.1)}
#auth h1{margin:0 0 6px;font-size:24px}#auth p{margin:0 0 16px;color:var(--mut)}
#auth label{display:block;margin:12px 0 5px;font-weight:600;font-size:13px}#auth input{width:100%}
#auth .go{width:100%;margin-top:18px;padding:12px;font-weight:700}
#aerr{color:var(--rfg);margin-top:10px;min-height:18px;font-size:14px}
/* barra */
#top{background:#14425f;color:#fff;display:flex;align-items:center;gap:6px;padding:0 16px;height:54px;position:sticky;top:0;z-index:10}
#top .neg{font-weight:800;font-size:18px;margin-right:18px}
#top .tab{background:transparent;color:#cfe0ec;padding:16px 16px;border-radius:0;border-bottom:3px solid transparent;font-weight:600}
#top .tab.on{color:#fff;border-bottom-color:#fff}
@media (max-width:1150px){#top .usr{display:none}#top .neg{font-size:16px;margin-right:6px}#top .tab{padding:16px 10px}}
#top{overflow-x:auto;overflow-y:hidden}
#top .badge{background:#e8590c;color:#fff;border-radius:10px;padding:1px 8px;font-size:12px;margin-left:6px}
#top .badge:empty{display:none}
#top .sp{flex:1}#top .usr{font-size:13px;color:#cfe0ec}
#top .out{background:rgba(255,255,255,.15);color:#fff;margin-left:10px}
main{padding:18px 20px 40px;max-width:1300px;margin:0 auto}
h2{margin:0 0 12px;font-size:19px}h3{margin:20px 0 8px;font-size:16px}
.card{background:var(--card);border-radius:12px;padding:16px;box-shadow:0 1px 3px rgba(0,0,0,.07)}
.grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(330px,1fr));gap:14px}
.kpis{display:grid;grid-template-columns:repeat(auto-fit,minmax(200px,1fr));gap:14px;margin-bottom:6px}
.kpi .l{color:var(--mut);font-size:13px}.kpi .v{font-size:28px;font-weight:800;margin-top:4px}
.kpi.main .v{color:var(--gfg);font-size:34px}
table{border-collapse:collapse;width:100%;background:var(--card)}
th,td{padding:7px 10px;text-align:left;border-bottom:1px solid var(--bd2);font-size:14px}
th{background:var(--th);font-size:12px;text-transform:uppercase;color:var(--mut);position:sticky;top:0;z-index:2;box-shadow:0 1px 0 var(--bd)}
td{vertical-align:middle}
.tw table{border-collapse:separate;border-spacing:0}
td.n,th.n{text-align:right;font-variant-numeric:tabular-nums}
.tw{background:var(--card);border-radius:12px;overflow:auto;box-shadow:0 1px 3px rgba(0,0,0,.07)}
.pill{padding:2px 10px;border-radius:10px;font-size:12px;font-weight:700;display:inline-block}
.pill.pendiente{background:var(--wbg);color:var(--wfg)}.pill.aprobado{background:var(--gbg);color:var(--gfg)}
.pill.rechazado,.pill.cancelado{background:var(--rbg);color:var(--rfg)}
.pill.m0{background:var(--gbg);color:var(--gfg)}.pill.m1{background:var(--ibg);color:var(--ifg)}.pill.m2{background:var(--pbg);color:var(--pfg)}
.ped .h{display:flex;justify-content:space-between;align-items:center;font-weight:700;margin-bottom:6px}
.ped .s{color:var(--mut);font-size:13px;margin-bottom:8px}
.ped table{margin:6px 0}.ped table td{border:0;padding:3px 4px}
.ped .tt{display:flex;justify-content:space-between;font-size:22px;font-weight:800;margin:10px 0}
.ped .acc{display:flex;gap:8px}.ped .acc button{flex:1;padding:12px;font-weight:700}
.bar{display:flex;gap:8px;align-items:center;flex-wrap:wrap;margin-bottom:14px}
.vacio{text-align:center;color:var(--mut);padding:50px 10px;background:var(--card);border-radius:12px}
.warn{background:var(--ybg);color:var(--yfg);padding:10px 14px;border-radius:10px;margin-bottom:12px}
.errb{background:var(--rbg);color:var(--rfg);padding:10px 14px;border-radius:10px;margin-bottom:12px}
.f{display:grid;grid-template-columns:200px 1fr;gap:8px 12px;align-items:center;margin:8px 0}
.f input,.f select{width:100%}
.th{width:42px;height:42px;object-fit:cover;border-radius:6px;vertical-align:middle;background:var(--btn)}
.sm{padding:4px 9px;font-size:13px}
.res{border:1px solid var(--bd);border-radius:8px;background:var(--card);max-height:220px;overflow:auto;margin-top:4px}
.res div{padding:8px 10px;cursor:pointer;border-bottom:1px solid var(--bd2)}.res div:hover{background:var(--hov)}
.pill.entrada{background:var(--gbg);color:var(--gfg)}.pill.merma{background:var(--rbg);color:var(--rfg)}
.sec{margin-bottom:16px}.muted{color:var(--mut);font-size:13px}
#toast{position:fixed;right:20px;bottom:20px;z-index:50}
#toast div{background:#222;color:#fff;padding:11px 16px;border-radius:10px;margin-top:8px;box-shadow:0 4px 14px rgba(0,0,0,.3)}
#toast .okk{background:#1a7f4b}#toast .bd{background:#c0392b}
/* ===== Presentacion moderna (solo estilos; no cambia el comportamiento) ===== */
:root{--radio:14px;--sombra:0 1px 2px rgba(16,24,40,.06),0 4px 14px rgba(16,24,40,.06);--sombra2:0 10px 30px rgba(16,24,40,.18)}
html,body{background:var(--bg);-webkit-font-smoothing:antialiased}
body{background:linear-gradient(180deg,var(--bg) 0%,var(--bg) 100%)}
#top{background:linear-gradient(120deg,#0f3550 0%,#14425f 60%,#1b5a80 100%);box-shadow:0 2px 10px rgba(10,30,50,.25);height:58px}
#top .neg{letter-spacing:.2px}
#top .tab{transition:color .15s,border-color .15s;font-size:14px;letter-spacing:.2px}
#top .tab:hover{color:#fff}
#top .out{border-radius:999px;padding:6px 14px;transition:background .15s}
#top .out:hover{background:rgba(255,255,255,.28)}
#top .lic{border-radius:999px;font-weight:600}
main{padding:22px 22px 48px}
h2{font-size:20px;font-weight:750;letter-spacing:-.2px}
h3{font-size:15px;font-weight:700;letter-spacing:.1px}
.card,.tw,.vacio{border-radius:var(--radio);box-shadow:var(--sombra);border:1px solid var(--bd2)}
.card{transition:box-shadow .2s}
.card:hover{box-shadow:var(--sombra),0 8px 22px rgba(16,24,40,.08)}
.kpis{gap:16px}
.kpis .card{position:relative;overflow:hidden}
.kpis .card::before{content:"";position:absolute;left:0;top:0;bottom:0;width:4px;background:var(--acc);opacity:.7}
.kpi.main .card::before{background:var(--gfg)}
.kpi .l{text-transform:uppercase;letter-spacing:.6px;font-size:11.5px;font-weight:700}
.kpi .v{font-variant-numeric:tabular-nums;letter-spacing:-.4px}
button{border-radius:10px;font-weight:600;transition:filter .15s,transform .05s,box-shadow .15s}
button:hover{filter:brightness(.97);box-shadow:0 1px 2px rgba(0,0,0,.08)}
button:active:not(:disabled){transform:translateY(1px)}
button.ok{background:linear-gradient(180deg,#22a062,#1a7f4b);color:#fff;box-shadow:0 2px 6px rgba(26,127,75,.25)}
button.pri{background:linear-gradient(180deg,#1d5a80,#14425f);color:#fff;box-shadow:0 2px 6px rgba(20,66,95,.25)}
button.bad{background:linear-gradient(180deg,#d9483b,#c0392b);color:#fff}
input,select,textarea{border-radius:10px;border:1px solid var(--bd);transition:border-color .15s,box-shadow .15s;outline:none}
input:focus,select:focus,textarea:focus{border-color:var(--acc);box-shadow:0 0 0 3px rgba(20,66,95,.15)}
[data-theme=dark] input:focus,[data-theme=dark] select:focus,[data-theme=dark] textarea:focus{box-shadow:0 0 0 3px rgba(124,196,240,.2)}
th{letter-spacing:.5px;font-weight:700}
tbody tr:nth-child(even) td{background:color-mix(in srgb,var(--th) 55%,transparent)}
tbody tr:hover td{background:var(--hov)}
.tw{overflow:auto}
td,th{padding:9px 12px}
.pill{border-radius:999px;padding:3px 11px;letter-spacing:.2px}
.warn,.errb{border-radius:var(--radio)}
.bar{gap:10px}
#toast div{border-radius:12px;font-weight:600;font-size:14px}
#auth{border-radius:18px;box-shadow:var(--sombra2);border:1px solid var(--bd2)}
#auth h1{font-weight:800;letter-spacing:-.3px}
#auth .go{border-radius:12px;font-size:15px}
.lic{transition:filter .15s}
@media (max-width:760px){main{padding:14px 12px 40px}.kpis{grid-template-columns:1fr 1fr}.grid{grid-template-columns:1fr}}
</style></head><body>

<div id="auth" class="hide"></div>

<div id="app" class="hide">
  <div id="top">
    <span class="neg" id="neg">Caja</span>
    <button class="tab on" data-t="caja">Administradora <span class="badge" id="bcaja"></span></button>
    <button class="tab" data-t="resumen">Resumen</button>
    <button class="tab" data-t="inventario">Inventario</button>
    <button class="tab" data-t="movs">Movimientos</button>
    <button class="tab" data-t="ajustes">Ajustes</button>
    <button class="tab" data-t="ayuda">Ayuda</button>
    <span class="sp"></span><span class="lic" id="lic" title="Licencia"></span><select class="temasel"></select><span class="usr" id="usr"></span><button class="out" id="logout">Salir</button>
  </div>
  <main>
    <div id="v-caja"></div>
    <div id="v-resumen" class="hide"></div>
    <div id="v-inventario" class="hide"></div>
    <div id="v-movs" class="hide"></div>
    <div id="v-ajustes" class="hide"></div>
    <div id="v-ayuda" class="hide"></div>
  </main>
</div>
<input type="file" id="ffile" accept="image/*" class="hide">
<div id="pedit" class="hide" style="position:fixed;inset:0;background:rgba(0,0,0,.5);z-index:30;display:flex;align-items:center;justify-content:center;padding:14px;overflow:auto">
  <div class="card" style="width:min(780px,96vw);max-height:94vh;overflow:auto">
    <h2>Editar producto</h2><div class="muted" id="pedit-sku"></div>
    <div style="display:flex;gap:16px;flex-wrap:wrap;align-items:flex-start;margin-top:10px">
      <div style="width:170px;text-align:center"><img id="pedit-img" alt="" style="width:170px;height:170px;object-fit:cover;border-radius:10px;background:var(--btn)"><div style="margin-top:8px"><button class="sm" id="pedit-foto">Cambiar foto</button> <button class="sm" id="pedit-fq">Quitar</button></div></div>
      <div style="flex:1;min-width:300px;display:grid;grid-template-columns:1fr 1fr;gap:10px 14px">
        <label class="muted" style="grid-column:1/3">Mercancía<input id="pedit-nom" style="width:100%"></label>
        <label class="muted">Grupo<input id="pedit-grp" list="pedit-grps" style="width:100%"><datalist id="pedit-grps"></datalist></label>
        <label class="muted">Medida<input id="pedit-med" style="width:100%"></label>
        <label class="muted">Código de barras o alias<input id="pedit-bar" style="width:100%" placeholder="Para buscarlo en el vendedor"></label>
        <label class="muted">Stock actual (se cambia con Entrada / merma)<input id="pedit-stk" disabled style="width:100%"></label>
        <label class="muted">Precio de compra<input id="pedit-com" type="number" step="any" style="width:100%"></label>
        <label class="muted">Precio de venta<input id="pedit-pre" type="number" step="any" style="width:100%"></label>
        <label class="muted">Stock mínimo (avisa en Resumen)<input id="pedit-min" type="number" step="any" style="width:100%"></label>
        <label class="muted">Vence (opcional)<input id="pedit-vence" type="date" style="width:100%"></label>
        <div class="muted" id="pedit-pct" style="grid-column:1/3"></div>
        <label class="muted" style="grid-column:1/3">Descripción<textarea id="pedit-des" rows="3" style="width:100%"></textarea></label>
        <label style="grid-column:1/3;display:flex;gap:8px;align-items:center"><input type="checkbox" id="pedit-vis" style="width:auto"> Visible para los vendedores</label>
      </div>
    </div>
    <div class="bar" style="justify-content:flex-end;margin:16px 0 0"><button id="pedit-cancel">Cancelar</button><button class="ok" id="pedit-ok">Guardar</button></div>
  </div>
</div>
<div id="wiz" class="hide" style="position:fixed;inset:0;background:rgba(0,0,0,.55);z-index:40;display:flex;align-items:center;justify-content:center;padding:14px;overflow:auto"></div>
<div id="toast"></div>

<script>
document.addEventListener('focusin',function(e){ var t=e.target; if(t&&t.tagName==='INPUT'&&t.type!=='password'&&t.getAttribute('autocomplete')!=='off'){ t.setAttribute('autocomplete','off'); t.setAttribute('name','c'+Math.random().toString(36).slice(2,9)); } },true);
(function(){
'use strict';
/* Comportamiento de aplicacion: sin seleccion de texto ni menu contextual (salvo en campos de escribir) */
(function(){
  var st=document.createElement('style');
  st.textContent='html,body{-webkit-user-select:none;user-select:none}input,textarea,select,table,table *,.tw,.tw *{-webkit-user-select:text;user-select:text}';
  document.head.appendChild(st);
  function campo(t){ return !!(t && t.closest && t.closest('input,textarea,select,table,.tw')); }
  document.addEventListener('contextmenu',function(e){ if(!campo(e.target)) e.preventDefault(); });
  document.addEventListener('selectstart',function(e){ if(!campo(e.target)) e.preventDefault(); });
})();
function $(s,r){ return (r||document).querySelector(s); }
function esc(s){ return String(s==null?'':s).replace(/[&<>"']/g,function(c){return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c];}); }
function fmt(n){ return Number(n||0).toLocaleString('en-US',{maximumFractionDigits:2}); }
function fq(x){ return String(Math.round(Number(x||0)*100)/100); }
function pad(n){ return (n<10?'0':'')+n; }
function ymd(d){ return d.getFullYear()+'-'+pad(d.getMonth()+1)+'-'+pad(d.getDate()); }
function norm(s){ return String(s||'').toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g,''); }

var TOKEN = localStorage.getItem('p_token')||'';
var INFO = {}, CFG = null, USER = localStorage.getItem('p_user')||'';
var tab='caja', timers=[], maxPend=-1, AC=null;
var MON='';

function toast(m,k){ var d=document.createElement('div'); d.className=k||''; d.textContent=m; $('#toast').appendChild(d); setTimeout(function(){ if(d.parentNode) d.parentNode.removeChild(d); },3500); }
function api(path,body){
  var o={method:body===undefined?'GET':'POST',headers:{'X-Token':TOKEN}};
  if(body!==undefined){ o.headers['Content-Type']='application/json'; o.body=JSON.stringify(body); }
  return fetch(path,o).then(function(r){
    return r.text().then(function(t){
      var j=null; try{ j=JSON.parse(t); }catch(e){}
      if(r.status===403 && j && j.licencia===false){ cerrar(''); throw new Error(j.error||'Licencia vencida'); }
      if(r.status===401){ cerrar('Tu sesion vencio. Entra de nuevo.'); throw new Error('Sesion vencida'); }
      if(!j) throw new Error('Respuesta invalida ('+r.status+')');
      return j;
    });
  },function(){ throw new Error('Sin conexion con el servidor'); });
}
function beep(){
  try{
    AC=AC||new (window.AudioContext||window.webkitAudioContext)();
    [0,0.28].forEach(function(t){ var o=AC.createOscillator(),g=AC.createGain(); o.connect(g); g.connect(AC.destination); o.frequency.value=880; g.gain.value=0.25; o.start(AC.currentTime+t); o.stop(AC.currentTime+t+0.2); });
  }catch(e){}
}

/* ============ acceso ============ */
function opcUsuarios(j){ return (j.usuarios||[]).map(function(n){ return '<option value="'+esc(n)+'"'+(n===USER?' selected':'')+'>'+esc(n)+'</option>'; }).join(''); }
function authView(){
  $('#app').classList.add('hide'); var a=$('#auth'); a.classList.remove('hide');
  fetch('/api/estado').then(function(r){return r.json();}).then(function(j){
    INFO=j;
    if(j.licencia && !j.licencia.abierta){ licenciaView(j.licencia); return; }
    var nota=(j.licencia&&j.licencia.modo==='prueba')?'<div class="warn" style="margin:0 0 12px">Versión de prueba: quedan '+j.licencia.dias+(j.licencia.dias===1?' día':' días')+'</div>':'';
    if(!j.configurado){
      if(!j.local){ a.innerHTML='<h1>Servidor sin configurar</h1><p>Abre este panel desde la PC donde corre el servidor para crear el primer usuario.</p>'; return; }
      a.innerHTML='<h1>Crear usuario</h1><p>Es la primera vez. Crea el usuario con el que se entra al panel.</p>'+nota+
        '<label>Usuario</label><input id="au" autocomplete="off"><label>Contraseña</label><input id="ap" type="password"><label>Repite la contraseña</label><input id="ap2" type="password">'+
        '<button class="go ok" id="ago">Crear y entrar</button><div id="aerr"></div><div style="margin-top:16px;text-align:center"><select class="temasel"></select></div>';
      __montarTema();
      $('#ago').onclick=function(){
        if($('#ap').value!==$('#ap2').value){ $('#aerr').textContent='Las contraseñas no coinciden.'; return; }
        postAuth('/api/setup',{usuario:$('#au').value,clave:$('#ap').value});
      };
      $('#ap2').addEventListener('keydown',function(e){ if(e.key==='Enter') $('#ago').click(); });
    } else {
      a.innerHTML='<h1>'+esc(j.negocio||'Caja')+'</h1><p>Entra con tu usuario y contraseña</p>'+nota+
        '<label>Usuario</label><select id="au">'+opcUsuarios(j)+'</select><label>Contraseña</label><input id="ap" type="password" autocomplete="current-password">'+
        '<button class="go pri" id="ago">Entrar</button><div id="aerr"></div><div style="margin-top:16px;text-align:center"><select class="temasel"></select></div>';
      __montarTema();
      $('#ago').onclick=function(){ postAuth('/api/login-admin',{usuario:$('#au').value,clave:$('#ap').value}); };
      $('#ap').addEventListener('keydown',function(e){ if(e.key==='Enter') $('#ago').click(); });
      setTimeout(function(){ $('#ap').focus(); },50);
    }
  }).catch(function(){ a.innerHTML='<h1>Sin conexión</h1><p>No se pudo hablar con el servidor.</p>'; });
}
function licenciaView(l){
  var a=$('#auth'); a.classList.remove('hide'); $('#app').classList.add('hide');
  a.innerHTML='<h1>Licencia</h1><p>'+esc(l.motivo||'La prueba terminó.')+'</p>'+
    '<label>Código de esta PC</label><div style="font-family:Consolas,monospace;font-size:17px;font-weight:700">'+esc(l.idEquipo)+'</div>'+
    '<div class="muted" style="margin-top:4px">Envía este código a quien te vendió el programa para recibir tu licencia.</div>'+
    '<label>Pega aquí tu licencia</label><textarea id="lk" rows="4" style="width:100%;font-family:Consolas,monospace;font-size:12px"></textarea>'+
    '<button class="go ok" id="lgo">Activar</button><div id="aerr"></div><div style="margin-top:16px;text-align:center"><select class="temasel"></select></div>';
  __montarTema();
  $('#lgo').onclick=function(){
    $('#aerr').textContent='...';
    fetch('/api/licencia/activar',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({clave:$('#lk').value})})
    .then(function(r){return r.json();}).then(function(j){ if(!j.ok){ $('#aerr').textContent=j.error||'Licencia no válida'; return; } authView(); })
    .catch(function(){ $('#aerr').textContent='Sin conexión con el servidor.'; });
  };
}
function postAuth(path,body){
  $('#aerr').textContent='...';
  fetch(path,{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(body)}).then(function(r){return r.json();}).then(function(j){
    if(!j.ok){ $('#aerr').textContent=j.error||'No se pudo entrar'; return; }
    TOKEN=j.token; USER=j.usuario; localStorage.setItem('p_token',TOKEN); localStorage.setItem('p_user',USER);
    entrar();
  }).catch(function(){ $('#aerr').textContent='Sin conexión con el servidor.'; });
}
function cerrar(msg){
  timers.forEach(clearInterval); timers=[];
  TOKEN=''; localStorage.removeItem('p_token'); maxPend=-1;
  authView(); if(msg) setTimeout(function(){ var e=$('#aerr'); if(e) e.textContent=msg; },300);
}
function refrescarLic(){
  fetch('/api/licencia').then(function(r){return r.json();}).then(function(l){
    var e=$('#lic'); if(!e) return;
    if(l.modo==='licencia'){ e.textContent='Licencia'+(l.vence?' hasta '+l.vence:''); e.className='lic'; }
    else if(l.modo==='prueba'){ e.textContent='Prueba: '+l.dias+(l.dias===1?' día':' días'); e.className='lic '+(l.dias<=2?'lb':'lw'); }
    else { e.textContent='Licencia vencida'; e.className='lic lb'; }
  }).catch(function(){});
}
$('#lic').onclick=function(){ mostrar('ajustes'); };
__montarTema();
$('#logout').onclick=function(){ api('/api/logout',{}).catch(function(){}); cerrar(''); };

function entrar(){
  $('#auth').classList.add('hide'); $('#app').classList.remove('hide');
  $('#usr').textContent=USER; $('#neg').textContent=INFO.negocio||'Caja'; refrescarLic();
  api('/api/a/config').then(function(j){ CFG=j; MON=j.config.moneda||''; $('#neg').textContent=j.config.negocio||'Caja'; if(CFG.config.inicioHecho===false) asistente(0); });
  mostrar('caja');
  timers.forEach(clearInterval);
  timers=[ setInterval(pollPend,3000), setInterval(function(){ if(tab==='inventario') cargarInv(); if(tab==='resumen' && !VVOPEN) cargarRes(); },10000) ];
}
Array.prototype.forEach.call(document.querySelectorAll('#top .tab'),function(b){ b.onclick=function(){ mostrar(b.getAttribute('data-t')); }; });
function mostrar(t){
  tab=t;
  Array.prototype.forEach.call(document.querySelectorAll('#top .tab'),function(b){ b.classList.toggle('on',b.getAttribute('data-t')===t); });
  ['caja','resumen','inventario','movs','ajustes','ayuda'].forEach(function(x){ $('#v-'+x).classList.toggle('hide',x!==t); });
  if(t==='caja'){ cajaSig=''; pollPend(); } if(t==='resumen') vistaRes(); if(t==='inventario') vistaInv(); if(t==='movs') vistaMovs(); if(t==='ajustes') vistaAjustes(); if(t==='ayuda') vistaAyuda();
}

/* ============ ASISTENTE DE INICIO ============ */
var WZ={paso:0, vend:[], heads:[], map:null, excel:undefined};
function asistente(p){
  if(p!==undefined) WZ.paso=p;
  var c=CFG.config, m=c.mapeo||{}, n=WZ.paso, pasos=4, h='';
  var hs=WZ.heads.length?WZ.heads:[m.sku,m.nombre,m.precio,m.stock].filter(Boolean);
  var mm=WZ.map||{sku:m.sku,nombre:m.nombre,precio:m.precio,stock:m.stock};
  var ruta=(WZ.excel!==undefined)?WZ.excel:(c.excelRuta||'');
  h+='<div class="card" style="width:min(640px,96vw);max-height:92vh;overflow:auto">';
  h+='<div class="muted">Configuración inicial · paso '+(n+1)+' de '+pasos+'</div>';
  if(n===0){
    h+='<h2>Bienvenido</h2><p class="muted">En unos minutos el programa queda listo para vender. Todo se puede cambiar después en Ajustes, y el manual está en la pestaña Ayuda.</p>'+
      '<div class="f"><label>Nombre del negocio</label><input id="wz-neg" value="'+esc(c.negocio)+'"></div>'+
      '<div class="f"><label>Moneda de los precios</label><input id="wz-mon" value="'+esc(c.moneda)+'" placeholder="CUP" style="max-width:160px"></div>';
  } else if(n===1){
    h+='<h2>Catálogo de productos</h2><p class="muted">Elige el Excel con tus productos. Su primera fila debe tener los títulos de las columnas. Si todavía no lo tienes, pulsa Saltar y lo configuras después en Ajustes.</p>'+
      '<div class="f"><label>Archivo .xlsx</label><div style="display:flex;gap:8px;flex-wrap:wrap"><input id="wz-x" style="flex:1;min-width:200px" value="'+esc(ruta)+'" placeholder="C:\\Catalogo\\catalogo.xlsx"><button id="wz-pick">Elegir…</button></div></div>'+
      '<div style="margin:8px 0"><button id="wz-leer">Leer columnas</button></div>'+
      '<div class="f"><label>Columna código / SKU</label><select id="wz-s">'+opts(mm.sku,hs)+'</select></div>'+
      '<div class="f"><label>Columna nombre</label><select id="wz-n">'+opts(mm.nombre,hs)+'</select></div>'+
      '<div class="f"><label>Columna precio</label><select id="wz-p">'+opts(mm.precio,hs)+'</select></div>'+
      '<div class="f"><label>Columna stock (opcional)</label><select id="wz-k">'+opts(mm.stock,hs)+'</select></div>';
  } else if(n===2){
    h+='<h2>Vendedores</h2><p class="muted">Cada vendedor entra desde su teléfono con su nombre y un PIN de 4 a 8 números. Puedes agregarlos ahora o después.</p>'+
      '<div class="bar"><input id="wz-vn" placeholder="Nombre"><input id="wz-vp" placeholder="PIN" inputmode="numeric"><button class="ok" id="wz-vadd">Agregar</button></div>'+
      '<div class="muted" style="margin-top:8px">Agregados en este paso: '+(WZ.vend.length?WZ.vend.map(function(x){return esc(x);}).join(', '):'ninguno')+'</div>';
  } else {
    h+='<h2>Listo</h2><p class="muted">La configuración básica está lista. Desde los teléfonos de los vendedores abre:</p>'+
      '<div style="margin:6px 0">'+(INFO.urls&&INFO.urls.length?INFO.urls.map(function(u){return '<div><b>'+esc(u)+'</b></div>';}).join(''):'<div class="muted">(no se detectó la IP de la PC)</div>')+'</div>'+
      '<p class="muted">Los pasos para usar cada función están en la pestaña Ayuda.</p>';
  }
  h+='<div class="bar" style="justify-content:space-between;margin-top:18px"><div>'+(n>0?'<button id="wz-atras">Atrás</button>':'')+'</div>'+
     '<div style="display:flex;gap:8px"><button id="wz-saltar">Saltar y terminar</button>'+
     (n<pasos-1?'<button class="pri" id="wz-sig">Siguiente</button>':'<button class="ok" id="wz-fin">Terminar</button>')+'</div></div>';
  h+='</div>';
  $('#wiz').innerHTML=h;
  $('#wiz').classList.remove('hide');
}
function wzGuardar(body,cb){
  api('/api/a/config',body).then(function(j){
    if(!j.ok){ toast(j.error||'No se pudo guardar','bd'); return; }
    CFG=j; MON=j.config.moneda||'';
    if(j.info&&j.info.error) toast('Guardado, pero el Excel dio error: '+j.info.error,'bd');
    cb(j);
  }).catch(function(e){ toast(e.message,'bd'); });
}
$('#wiz').addEventListener('click',function(e){
  var b=e.target.closest('button'); if(!b) return;
  if(b.id==='wz-atras'){ asistente(WZ.paso-1); return; }
  if(b.id==='wz-sig'){
    if(WZ.paso===0){
      var neg=$('#wz-neg').value.trim(), mon=$('#wz-mon').value.trim()||'CUP';
      wzGuardar({negocio:neg||'MI NEGOCIO',moneda:mon},function(){ asistente(1); });
    } else if(WZ.paso===1){
      var ruta=$('#wz-x').value.trim();
      if(!ruta){ asistente(2); return; }
      WZ.excel=ruta;
      wzGuardar({excelRuta:ruta,mapeo:{sku:$('#wz-s').value,nombre:$('#wz-n').value,precio:$('#wz-p').value,stock:$('#wz-k').value,grupo:'',medida:'',compra:''}},function(j){
        if(!j.info.cargado){ toast('Revisa que las columnas estén bien elegidas','bd'); return; }
        toast('Excel cargado: '+j.info.cantidad+' productos','okk');
        asistente(2);
      });
    } else { asistente(WZ.paso+1); }
    return;
  }
  if(b.id==='wz-pick'){
    toast('Elige el archivo en la ventana que se abrió en la PC','okk');
    api('/api/a/elegir-excel',{}).then(function(j){ if(j.ok){ WZ.excel=j.ruta; $('#wz-x').value=j.ruta; } else toast(j.error||'No se eligió archivo','bd'); }).catch(function(er){ toast(er.message,'bd'); });
    return;
  }
  if(b.id==='wz-leer'){
    WZ.excel=$('#wz-x').value.trim();
    WZ.map={sku:$('#wz-s').value,nombre:$('#wz-n').value,precio:$('#wz-p').value,stock:$('#wz-k').value};
    api('/api/a/excel/encabezados',{ruta:WZ.excel}).then(function(j){
      if(!j.ok){ toast(j.error||'No se pudo leer','bd'); return; }
      WZ.heads=j.encabezados; asistente();
    }).catch(function(er){ toast(er.message,'bd'); });
    return;
  }
  if(b.id==='wz-vadd'){
    var nv=$('#wz-vn').value.trim(), pv=$('#wz-vp').value.trim();
    api('/api/a/vendedor',{op:'add',nombre:nv,pin:pv}).then(function(j){
      if(!j.ok){ toast(j.error||'No se pudo agregar','bd'); return; }
      WZ.vend.push(nv); toast('Vendedor agregado','okk'); asistente();
    }).catch(function(er){ toast(er.message,'bd'); });
    return;
  }
  if(b.id==='wz-saltar' || b.id==='wz-fin'){
    var fin=(b.id==='wz-fin');
    api('/api/a/config',{inicioHecho:true}).then(function(j){
      if(!j.ok){ toast(j.error||'Error','bd'); return; }
      CFG=j; MON=j.config.moneda||''; $('#neg').textContent=j.config.negocio||'Caja';
      $('#wiz').classList.add('hide'); WZ={paso:0,vend:[],heads:[],map:null,excel:undefined};
      if(fin) toast('Listo. Ya puedes empezar','okk');
      mostrar('caja');
    }).catch(function(er){ toast(er.message,'bd'); });
    return;
  }
});

/* ============ AYUDA ============ */
var AYUDA=[
  ['Primera vez','<ol><li>Al abrir el panel por primera vez aparece el <b>asistente de inicio</b>: pone el nombre del negocio, la moneda, el Excel del catálogo y los vendedores.</li><li>Puedes saltarlo y configurar todo en <b>Ajustes</b>.</li><li>Para volver a verlo, usa el botón <b>Ver asistente de inicio</b> al final de esta página.</li></ol>'],
  ['Caja (Administradora)','<ul><li>Los pedidos de los vendedores llegan en tiempo real y suena un aviso.</li><li><b>Aprobar y despachar</b> confirma el pedido y descuenta el stock.</li><li><b>Rechazar</b> pide un motivo y no descuenta nada.</li><li><b>Editar</b> cambia cantidades o productos de un pedido que todavía está pendiente.</li><li><b>Armar pedido</b> crea una venta directa desde la PC. Escribe el código o el nombre del producto, y la cantidad después (por ejemplo <b>1234 3</b>), y pulsa Enter.</li><li><b>Ticket</b> reimprime el ticket de un pedido reciente.</li><li><b>Cerrar el día</b> guarda el cierre con el total vendido.</li></ul>'],
  ['Resumen','<ul><li>Elige el período de fechas para ver ventas, totales y métodos de pago.</li><li><b>Ver</b> en cada vendedor muestra sus ventas del período.</li><li>La tabla de <b>cierres de turno</b> muestra el efectivo contado, los billetes y la diferencia de cada vendedor. Pulsa un cierre para ver el detalle.</li><li>Las <b>alertas</b> avisan de productos con stock bajo o próximos a vencer.</li><li>Puedes descargar el resultado en Excel.</li></ul>'],
  ['Inventario','<ul><li>Busca un producto por nombre, código o código de barras.</li><li><b>Editar</b> cambia nombre, precio de venta, precio de compra, grupo, stock mínimo, fecha de vencimiento, descripción, si es visible para los vendedores y la foto.</li><li><b>Entrada / merma</b> suma mercancía que llegó o resta la que se dañó o perdió. Cada movimiento queda registrado.</li><li><b>Descargar Excel con stock actual</b> genera la lista completa para tu control.</li></ul>'],
  ['Movimientos','<ul><li>Muestra las entradas y las mermas por período, con sus totales.</li><li>Puedes filtrar por tipo para ver solo entradas o solo mermas.</li></ul>'],
  ['Ajustes','<ul><li><b>Excel del catálogo:</b> pulsa Elegir archivo, después Leer columnas, elige qué columna es cada cosa y pulsa Guardar y cargar Excel.</li><li><b>Monedas y métodos de pago:</b> define las monedas extra con su valor frente a la moneda base, los métodos de pago con su recargo y en qué moneda se cobran.</li><li><b>Vendedores:</b> agrega vendedores con su PIN, activa o desactiva cuentas, cambia PIN y permisos (ver costos, descuentos).</li><li><b>Usuarios de esta PC:</b> las personas que entran al panel. No puedes borrar tu propio usuario.</li><li><b>Base de datos (MariaDB):</b> sección opcional para guardar los datos en la base de datos.</li><li><b>Licencia:</b> aquí se pega la licencia para dejar de ver el aviso de prueba.</li></ul>'],
  ['Vendedor (en el teléfono)','<ul><li>Entra con la dirección que aparece en Ajustes › Vendedores y tu PIN.</li><li>Primero abre tu turno indicando el efectivo con el que empiezas.</li><li>Para vender, escribe el código o el nombre del producto, y después la cantidad (por ejemplo <b>1234 3</b>). Luego pulsa Enviar pedido.</li><li>Los pedidos pendientes se pueden anular mientras la caja no los haya atendido.</li><li>Para terminar, cierra tu turno contando los billetes. El resultado queda en el Resumen de la administradora.</li></ul>'],
  ['Licencia y prueba','<ul><li>El programa funciona gratis durante la prueba de 7 días desde la primera vez que se abre.</li><li>Para activarlo de forma permanente, envía el <b>código de esta PC</b> (que aparece en la pantalla de licencia) a quien te vendió el programa, y pega la licencia que te devuelvan en Ajustes.</li></ul>']
];
function vistaAyuda(){
  var h='<h2>Ayuda</h2><div class="muted" style="margin-bottom:12px">Pasos para hacer cada cosa en el programa.</div><div class="grid">';
  AYUDA.forEach(function(x){ h+='<div class="card"><h3 style="margin-top:0">'+esc(x[0])+'</h3>'+x[1]+'</div>'; });
  h+='</div><div style="margin-top:16px"><button class="pri" data-wiz="1">Ver asistente de inicio</button></div>';
  $('#v-ayuda').innerHTML=h;
}
$('#v-ayuda').addEventListener('click',function(e){
  if(e.target.closest('[data-wiz]')) asistente(0);
});

/* ============ CAJA ============ */
var PEND=[], REC=[], CIE=[], cajaSig='';
function pollPend(){
  if(!TOKEN) return;
  api('/api/a/pendientes').then(function(j){
    if(!j.ok) return;
    PEND=j.pendientes; REC=j.recientes; CIE=j.cierres||[];
    var mx=0; PEND.forEach(function(p){ if(p.id>mx) mx=p.id; });
    if(maxPend>=0 && mx>maxPend){ beep(); toast('Nuevo pedido en caja','okk'); }
    maxPend=Math.max(maxPend,mx);
    $('#bcaja').textContent=PEND.length?String(PEND.length):'';
    document.title=(PEND.length?'('+PEND.length+') ':'')+'Administradora';
    var sig=JSON.stringify([PEND.map(function(x){return x.id;}),REC.map(function(x){return x.id+x.estado;}),CIE.map(function(x){return x.dia+x.hora;})]);
    if(tab==='caja' && sig!==cajaSig){ cajaSig=sig; vistaCaja(); }
  }).catch(function(){});
}
function metClass(n){ var i=0; if(CFG&&CFG.config) CFG.config.metodos.forEach(function(m,k){ if(m.nombre===n) i=k; }); return 'm'+Math.min(i,2); }
function vistaCaja(){
  var h='';
  if(!PEND.length) h+='<div class="vacio">No hay pedidos pendientes por aprobar</div>';
  else {
    h+='<h2>Por aprobar ('+PEND.length+')</h2><div class="grid">';
    PEND.forEach(function(p){
      var li=p.items.map(function(i){ return '<tr><td class="n">'+fq(i.cant)+' ×</td><td>'+esc(i.nombre)+'</td><td class="n">'+fmt(i.subtotal)+'</td></tr>'; }).join('');
      var extra='';
      if(p.cliente) extra+='<div class="s">Cliente: <b>'+esc(p.cliente)+'</b></div>';
      if(p.nota) extra+='<div class="s">Nota: '+esc(p.nota)+'</div>';
      if(p.recibido>0) extra+='<div class="s">Recibido: <b>'+fmt(p.recibido)+' '+esc(p.moneda||MON)+'</b> · Cambio: <b>'+fmt(p.cambio)+'</b>'+(p.desglose?' <span class="muted">('+esc(p.desglose)+')</span>':'')+'</div>';
      h+='<div class="card ped"><div class="h"><span>#'+p.id+' · '+esc(p.fecha.slice(11,16))+' · '+esc(p.vendedor)+'</span><span class="pill '+metClass(p.metodo)+'">'+esc(p.metodo)+'</span>'+'</div>'+
         '<table>'+li+'</table>'+extra+'<div class="tt"><span>Total cobrado</span><span>'+fmt(p.total)+' '+esc(p.moneda||MON)+'</span></div>'+(p.tasa&&p.tasa!==1?'<div class="muted" style="margin:-6px 0 8px;text-align:right">≈ '+fmt(p.totalBase)+' '+esc(MON)+' (tasa '+fq(p.tasa)+')</div>':'')+
         '<div class="acc"><button class="ok" data-ap="'+p.id+'">Aprobar y despachar</button><button data-ed="'+p.id+'">Editar</button><button data-det="'+p.id+'">Ver</button><button class="bad" data-rz="'+p.id+'">Rechazar</button></div></div>';
    });
    h+='</div>';
  }
  h+='<div class="bar" style="margin-top:20px"><h3 style="margin:0">Últimos de hoy</h3><span style="flex:1"></span><button data-nuevo="1">Armar pedido</button> <button class="pri" data-cd="1">Cerrar el día</button></div>';
  if(!REC.length) h+='<div class="muted">Todavía nada.</div>';
  else {
    h+='<div class="tw"><table><tr><th>#</th><th>Hora</th><th>Vendedor</th><th>Método</th><th class="n">Total</th><th>Estado</th><th></th></tr>';
    REC.forEach(function(p){ h+='<tr><td>'+p.id+'</td><td>'+esc(p.fecha.slice(11,16))+'</td><td>'+esc(p.vendedor)+'</td><td>'+esc(p.metodo)+'</td><td class="n">'+fmt(p.total)+' '+esc(p.moneda||MON)+'</td><td><span class="pill '+esc(p.estado)+'">'+esc(p.estado)+'</span>'+(p.motivo?' <span class="muted">'+esc(p.motivo)+'</span>':'')+'</td><td>'+(p.estado==='aprobado'?'<button data-pr="'+p.id+'">Ticket</button> ':'')+'<button data-det="'+p.id+'">Ver</button></td></tr>'; });
    h+='</table></div>';
  }
  if(CIE.length){
    h+='<h3>Cierres anteriores</h3><div class="tw"><table><tr><th>Día</th><th>Cerrado</th><th>Por</th><th class="n">Ventas</th><th class="n">Total</th><th>Entró por método</th></tr>';
    CIE.forEach(function(c){ h+='<tr><td>'+esc(c.dia)+'</td><td>'+esc(String(c.hora).slice(11,16))+'</td><td>'+esc(c.usuario)+'</td><td class="n">'+c.ventas+'</td><td class="n"><b>'+fmt(c.total)+'</b></td><td>'+(c.porMetodo||[]).map(function(m){return esc(m.metodo)+': '+fmt(m.cobrado!=null?m.cobrado:m.total)+' '+esc(m.moneda||MON);}).join(' · ')+'</td></tr>'; });
    h+='</table></div><div class="muted" style="margin-top:6px">Los pedidos cerrados quedan archivados en la carpeta datos\\historial; no se borra nada y siguen contando en Resumen.</div>';
  }
  $('#v-caja').innerHTML=h;
}
$('#v-caja').addEventListener('click',function(e){
  var b=e.target.closest('button'); if(!b) return;
  var ap=b.getAttribute('data-ap'), rz=b.getAttribute('data-rz'), pr=b.getAttribute('data-pr');
  if(b.getAttribute('data-cd')){
    if(!confirm('¿Cerrar el día? Los pedidos de hoy se archivan (no se borran) y la lista de la caja queda limpia.')) return;
    api('/api/a/cerrar-dia',{}).then(function(j){
      if(!j.ok){ toast(j.error||'No se pudo cerrar','bd'); return; }
      var c=j.cierre; alert('Día '+c.dia+' cerrado.\nVentas: '+c.ventas+'\nTotal: '+fmt(c.total)+' '+MON+'\n'+(c.porMetodo||[]).map(function(m){return m.metodo+': '+fmt(m.cobrado!=null?m.cobrado:m.total)+' '+(m.moneda||MON);}).join('\n'));
      cajaSig=''; pollPend();
    }).catch(function(er){ toast(er.message,'bd'); });
    return;
  }
  if(b.getAttribute('data-nuevo')!==null){ abrirPedido(null,'nuevo'); return; }
  if(b.getAttribute('data-ed')!==null){ var pe=null; PEND.forEach(function(x){ if(String(x.id)===b.getAttribute('data-ed')) pe=x; }); if(pe) abrirPedido(pe,'editar'); return; }
  if(b.getAttribute('data-det')!==null){ var pd=null; PEND.concat(REC).forEach(function(x){ if(!pd && String(x.id)===b.getAttribute('data-det')) pd=x; }); if(pd) abrirPedido(pd,'ver'); return; }
  if(ap){ b.disabled=true; api('/api/a/aprobar',{id:parseInt(ap,10)}).then(function(j){ if(j.ok){ toast('Pedido #'+ap+' aprobado','okk'); } else { toast(j.error||'No se pudo aprobar','bd'); } pollPend(); }).catch(function(er){ toast(er.message,'bd'); b.disabled=false; }); }
  if(rz){ var m=prompt('Motivo del rechazo (opcional):'); if(m===null) return; b.disabled=true; api('/api/a/rechazar',{id:parseInt(rz,10),motivo:m}).then(function(j){ if(j.ok) toast('Pedido #'+rz+' rechazado. Stock devuelto.'); else toast(j.error||'Error','bd'); pollPend(); }).catch(function(er){ toast(er.message,'bd'); b.disabled=false; }); }
  if(pr){ var p=null; REC.forEach(function(x){ if(String(x.id)===pr) p=x; }); if(p) ticket(p); }
});
function ticket(p){
  var c=(CFG&&CFG.config)||{};
  var li=p.items.map(function(i){ return '<tr><td>'+fq(i.cant)+' x '+esc(i.nombre)+'</td><td style="text-align:right">'+fmt(i.subtotal)+'</td></tr>'; }).join('');
  var html='<html><head><meta charset="utf-8"><style>@page{margin:0}body{font-family:monospace;font-size:12px;width:58mm;margin:0;padding:3mm}h1{font-size:15px;text-align:center;margin:0 0 4px}.c{text-align:center}table{width:100%;border-collapse:collapse}td{padding:1px 0;vertical-align:top}hr{border:0;border-top:1px dashed #000}</style></head><body>'+
    '<h1>'+esc(c.negocio||'')+'</h1><div class="c">Pedido #'+p.id+'<br>'+esc(p.fecha)+'<br>Vendedor: '+esc(p.vendedor)+(p.cliente?'<br>Cliente: '+esc(p.cliente):'')+'</div><hr><table>'+li+'</table><hr>'+
    '<table><tr><td><b>TOTAL ('+esc(p.metodo)+')</b></td><td style="text-align:right"><b>'+fmt(p.total)+' '+esc(p.moneda||c.moneda||'')+'</b></td></tr></table><hr><div class="c">'+esc(c.pieTicket||'')+'</div></body></html>';
  var f=document.createElement('iframe'); f.style.cssText='position:fixed;right:0;bottom:0;width:0;height:0;border:0'; document.body.appendChild(f);
  f.contentDocument.open(); f.contentDocument.write(html); f.contentDocument.close();
  setTimeout(function(){ try{ f.contentWindow.focus(); f.contentWindow.print(); }catch(e){} setTimeout(function(){ document.body.removeChild(f); },3000); },300);
}

/* ============ PEDIDOS (armar, editar, ver) ============ */
var PM=null, VVLIST=[], VVOPEN=null;
function metObj(n){ var r=null; ((CFG&&CFG.config&&CFG.config.metodos)||[]).forEach(function(m){ if(m.nombre===n) r=m; }); return r; }
function tasaCod(cod){
  var b=(CFG&&CFG.config&&CFG.config.moneda)||MON, t=1;
  if(!cod || String(cod).toUpperCase()===String(b).toUpperCase()) return 1;
  ((CFG&&CFG.config&&CFG.config.monedas)||[]).forEach(function(m){ if(String(m.codigo).toUpperCase()===String(cod).toUpperCase() && Number(m.tasa)>0) t=Number(m.tasa); });
  return t;
}
function invLista(){ return api('/api/a/inventario').then(function(j){ if(j.ok){ INV=j; INVREV=j.rev||''; } return INV; }); }
function abrirPedido(p,modo){
  var mets=(CFG&&CFG.config&&CFG.config.metodos)||[];
  PM={modo:modo, ped:p, items:{}, metodo:(p&&p.metodo)||(mets[0]&&mets[0].nombre)||'', recibido:(p&&p.recibido)||0, cliente:(p&&p.cliente)||'', nota:(p&&p.nota)||'', cid:'adm-'+Date.now()+'-'+Math.random().toString(36).slice(2,8)};
  if(p && modo!=='nuevo'){ (p.items||[]).forEach(function(i){ PM.items[i.sku]={nombre:i.nombre, cant:Number(i.cant)||0, base:Number(i.precioBase)||0}; }); }
  var m=$('#pmod');
  if(!m){ m=document.createElement('div'); m.id='pmod'; m.style.cssText='position:fixed;inset:0;background:rgba(0,0,0,.5);z-index:40;display:flex;align-items:center;justify-content:center;padding:14px;overflow:auto'; document.body.appendChild(m); m.addEventListener('click',pmClick); }
  m.classList.remove('hide');
  pmRender();
  if(modo!=='ver' && !INV) invLista().then(pmRender);
}
function pmCerrar(){ var m=$('#pmod'); if(m) m.classList.add('hide'); PM=null; }
function pmLeer(){
  if(!PM || !$('#pmod')) return;
  document.querySelectorAll('[data-pmc]').forEach(function(inp){ var k=inp.getAttribute('data-pmc'); if(PM.items[k]) PM.items[k].cant=Math.max(0,parseFloat(String(inp.value).replace(',','.'))||0); });
  if($('#pmmet')) PM.metodo=$('#pmmet').value;
  if($('#pmrec')) PM.recibido=parseFloat(String($('#pmrec').value).replace(',','.'))||0;
  if($('#pmcli')) PM.cliente=$('#pmcli').value;
  if($('#pmnota')) PM.nota=$('#pmnota').value;
}
function pmRender(){
  var m=$('#pmod'); if(!m||!PM) return;
  var p=PM.ped, ver=(PM.modo==='ver');
  var mets=(CFG&&CFG.config&&CFG.config.metodos)||[];
  var mo=metObj(PM.metodo)||{}, mon=mo.moneda||MON, tasa=tasaCod(mo.moneda), rec=(Number(mo.recargo)||0)/100;
  var filas='', tot=0;
  Object.keys(PM.items).forEach(function(sku){
    var it=PM.items[sku];
    var pf=Math.round(it.base*(1+rec)/tasa*100)/100, sub=Math.round(pf*it.cant*100)/100; tot+=sub;
    filas+='<tr><td>'+esc(it.nombre)+'<div class="muted" style="font-size:12px">'+esc(sku)+'</div></td><td class="n">'+(ver?fq(it.cant):'<input type="number" min="0" step="any" value="'+fq(it.cant)+'" data-pmc="'+esc(sku)+'" style="width:90px;text-align:right">')+'</td><td class="n">'+fmt(pf)+'</td><td class="n"><b>'+fmt(sub)+'</b></td>'+(ver?'':'<td><button data-pmx="'+esc(sku)+'">Quitar</button></td>')+'</tr>';
  });
  if(ver && p){ tot=p.total; mon=p.moneda||mon; }
  var titulo=PM.modo==='nuevo'?'Armar pedido (a tu nombre)':(ver?'Pedido #'+(p?p.id:''):'Editar pedido #'+(p?p.id:''));
  var h='<div class="card" style="width:min(760px,100%);max-height:92vh;overflow:auto;margin:auto">'+
    '<div class="bar" style="justify-content:space-between"><h3 style="margin:0">'+esc(titulo)+'</h3><button data-pmx-cerrar="1">Cerrar</button></div>';
  if(ver && p) h+='<div class="muted">'+esc(String(p.fecha))+' · Vendedor: <b>'+esc(p.vendedor)+'</b> · <span class="pill '+esc(p.estado)+'">'+esc(p.estado)+'</span>'+(p.aprobadoPor?' · por '+esc(p.aprobadoPor):'')+(p.motivo?' · '+esc(p.motivo):'')+(p.editado?' · editado '+esc(String(p.editado).slice(11,16))+' por '+esc(p.editadoPor):'')+'</div>';
  if(!ver) h+='<div class="bar" style="margin-top:10px"><input id="pmq" placeholder="Buscar por nombre o código · Enter agrega · código cantidad" style="flex:1"></div><div id="pmres" style="margin-top:6px"></div>';
  h+='<div class="tw" style="margin-top:8px"><table><tr><th>Producto</th><th class="n">Cant.</th><th class="n">Precio '+esc(mon)+'</th><th class="n">Subtotal</th>'+(ver?'':'<th></th>')+'</tr>'+(filas||'<tr><td colspan="5" class="muted">Sin productos</td></tr>')+'</table></div>';
  h+='<div class="bar" style="margin-top:10px;flex-wrap:wrap"><label>Método <select id="pmmet"'+(ver?' disabled':'')+'>'+mets.map(function(x){ return '<option value="'+esc(x.nombre)+'"'+(x.nombre===PM.metodo?' selected':'')+'>'+esc(x.nombre)+'</option>'; }).join('')+'</select></label>'+
    (mo.efectivo && !ver?'<label>Recibido <input id="pmrec" type="number" min="0" step="any" value="'+fq(PM.recibido||0)+'" style="width:120px;text-align:right"></label>':'')+
    (ver && p && p.recibido>0?'<span>Recibido: <b>'+fmt(p.recibido)+'</b> · Cambio: <b>'+fmt(p.cambio)+'</b></span>':'')+'</div>';
  h+='<div class="bar" style="margin-top:8px"><input id="pmcli" placeholder="Cliente (opcional)" value="'+esc(PM.cliente||'')+'"'+(ver?' disabled':'')+' style="flex:1"><input id="pmnota" placeholder="Nota (opcional)" value="'+esc(PM.nota||'')+'"'+(ver?' disabled':'')+' style="flex:1"></div>';
  h+='<div class="bar" style="margin-top:10px;justify-content:space-between"><b>'+(ver?'Total':'Total (el servidor lo recalcula al guardar)')+'</b><b style="font-size:20px">'+fmt(tot)+' '+esc(mon)+'</b></div>';
  if(!ver) h+='<div class="bar" style="justify-content:flex-end;margin-top:10px"><button data-pmx-cerrar="1">Cancelar</button><button class="pri" data-pmok="1">'+(PM.modo==='nuevo'?'Confirmar pedido (aprobado)':'Guardar cambios')+'</button></div>';
  h+='</div>';
  m.innerHTML=h;
  var q=$('#pmq'); if(q){ q.oninput=function(){ pmBuscar(this.value); }; q.onkeydown=function(e){ if(e.key==='Enter'){ e.preventDefault(); pmAgregarTexto(this.value); } }; }
  var sm=$('#pmmet'); if(sm) sm.onchange=function(){ pmLeer(); pmRender(); };
}
function pmResolver(t){
  t=norm(t).trim(); if(!t||!INV) return null;
  var exacto=INV.productos.filter(function(p){ return norm(p.sku)===t; });
  if(exacto.length===1) return exacto[0];
  var w=t.split(/\s+/);
  var r=INV.productos.filter(function(p){ var h=norm(p.sku+' '+p.nombre); return w.every(function(x){ return h.indexOf(x)>=0; }); });
  return r.length===1?r[0]:null;
}
function pmAgregarTexto(v){
  if(!INV){ invLista().then(function(){ pmAgregarTexto(v); }); return; }
  var s=String(v||'').trim(); if(!s) return;
  var cant=1, pr=null, m=s.match(/^(\d+(?:[.,]\d+)?)\s*\*\s*(.*)$/);
  if(m){ cant=parseFloat(m[1].replace(',','.'))||1; s=m[2].trim(); }
  var mm=s.match(/^(.+?)\s+(\d+(?:[.,]\d+)?)$/), ml2=s.match(/^(\d+(?:[.,]\d+)?)\s+(.+)$/);
  if(mm && pmResolver(mm[1])){ pr=pmResolver(mm[1]); cant=parseFloat(mm[2].replace(',','.'))||1; }
  else if(ml2 && pmResolver(ml2[2])){ pr=pmResolver(ml2[2]); cant=parseFloat(ml2[1].replace(',','.'))||1; }
  else pr=pmResolver(s);
  if(!pr){ toast('No encontré "'+s+'"','warn'); return; }
  pmLeer();
  if(!PM.items[pr.sku]) PM.items[pr.sku]={nombre:pr.nombre, cant:0, base:Number(pr.precio)||0};
  PM.items[pr.sku].cant=Math.round(((PM.items[pr.sku].cant||0)+cant)*100)/100;
  pmRender();
  var q=$('#pmq'); if(q){ q.value=''; q.focus(); }
  var r=$('#pmres'); if(r) r.innerHTML='';
}
function pmBuscar(v){
  var r=$('#pmres'); if(!r) return;
  var q=norm(v); if(!q){ r.innerHTML=''; return; }
  if(!INV){ invLista().then(function(){ pmBuscar(v); }); return; }
  var h='', n=0;
  INV.productos.forEach(function(p){ if(n<8 && norm(p.sku+' '+p.nombre).indexOf(q)>=0){ n++; h+='<button data-pmadd="'+esc(p.sku)+'" style="margin:2px">'+esc(p.nombre)+' · '+fmt(p.precio)+'</button> '; } });
  r.innerHTML=h||'<span class="muted">Sin resultados</span>';
}
function pmClick(e){
  if(e.target && e.target.id==='pmod'){ pmCerrar(); return; }
  var t=e.target.closest?e.target.closest('button'):null; if(!t||!PM) return;
  if(t.hasAttribute('data-pmx-cerrar')){ pmCerrar(); return; }
  if(t.hasAttribute('data-pmx')){ pmLeer(); delete PM.items[t.getAttribute('data-pmx')]; pmRender(); return; }
  if(t.hasAttribute('data-pmadd')){
    pmLeer();
    var sku=t.getAttribute('data-pmadd'), pr=prodPorSku(sku); if(!pr) return;
    if(!PM.items[sku]) PM.items[sku]={nombre:pr.nombre, cant:0, base:Number(pr.precio)||0};
    PM.items[sku].cant=(PM.items[sku].cant||0)+1;
    pmRender(); return;
  }
  if(t.hasAttribute('data-pmok')){ pmGuardar(); return; }
}
function pmGuardar(){
  pmLeer();
  var items=[]; Object.keys(PM.items).forEach(function(sku){ if(PM.items[sku].cant>0) items.push({sku:sku, cant:PM.items[sku].cant}); });
  if(!items.length){ toast('El pedido está vacío','warn'); return; }
  var mo=metObj(PM.metodo)||{};
  var body={metodo:PM.metodo, items:items, cliente:PM.cliente||'', nota:PM.nota||''};
  if(mo.efectivo) body.recibido=PM.recibido||0;
  var url='/api/a/editar-pedido';
  if(PM.modo==='nuevo'){ url='/api/a/pedido-admin'; body.cid=PM.cid; } else { body.id=PM.ped.id; }
  api(url,body).then(function(j){
    if(!j.ok){ toast(j.error||'No se pudo guardar','bd'); return; }
    toast(PM.modo==='nuevo'?'Pedido #'+j.pedido.id+' confirmado':'Pedido #'+PM.ped.id+' actualizado','okk');
    pmCerrar(); cajaSig=''; pollPend(); if(tab==='resumen') vistaRes();
  }).catch(function(e){ toast(e.message,'bd'); });
}
function verVentasVend(vid,nom){
  VVOPEN={vid:vid,nom:nom};
  api('/api/a/ventas-vend?vid='+encodeURIComponent(vid)+'&desde='+RDESDE+'&hasta='+RHASTA).then(function(j){
    VVLIST=j.lista||[];
    var rows=VVLIST.map(function(p){ return '<tr><td>'+p.id+'</td><td>'+esc(String(p.fecha).slice(11,16))+'</td><td>'+esc(p.metodo)+'</td><td class="n">'+fmt(p.total)+' '+esc(p.moneda||MON)+'</td><td><span class="pill '+esc(p.estado)+'">'+esc(p.estado)+'</span></td><td><button data-det="'+p.id+'">Ver</button></td></tr>'; }).join('');
    $('#vvdet').innerHTML='<h3>Ventas de '+esc(nom)+' · '+esc(RDESDE)+(RHASTA!==RDESDE?' a '+esc(RHASTA):'')+'</h3><div class="tw" style="max-height:420px"><table><tr><th>#</th><th>Hora</th><th>Método</th><th class="n">Total</th><th>Estado</th><th></th></tr>'+(rows||'<tr><td colspan="6" class="muted">Sin ventas en el período</td></tr>')+'</table></div>';
  }).catch(function(e){ toast(e.message,'bd'); });
}

/* ============ RESUMEN ============ */
var RES=null, RDESDE='', RHASTA='', RPRE='hoy', RQ='';
var RCAJA=[], RACT=[];
function rango(pre){
  var d=new Date(), h=ymd(d);
  if(pre==='hoy') return [h,h];
  if(pre==='ayer'){ var a=new Date(d.getTime()-86400000); return [ymd(a),ymd(a)]; }
  if(pre==='7'){ return [ymd(new Date(d.getTime()-6*86400000)),h]; }
  if(pre==='mes'){ return [d.getFullYear()+'-'+pad(d.getMonth()+1)+'-01',h]; }
  return [RDESDE||h,RHASTA||h];
}
var CIERRES=[], CIEOPEN=null;
function vistaRes(){
  VVOPEN=null;
  if(!RDESDE){ var r=rango('hoy'); RDESDE=r[0]; RHASTA=r[1]; }
  var h='<div class="bar"><b>Período:</b>'+
    [['hoy','Hoy'],['ayer','Ayer'],['7','Últimos 7 días'],['mes','Este mes']].map(function(x){ return '<button data-pre="'+x[0]+'" class="'+(RPRE===x[0]?'pri':'')+'">'+x[1]+'</button>'; }).join('')+
    '<span>Desde</span><input type="date" id="rd" value="'+RDESDE+'"><span>hasta</span><input type="date" id="rh" value="'+RHASTA+'"><button id="rok" class="'+(RPRE==='x'?'pri':'')+'">Ver</button>'+
    '<span class="sp" style="flex:1"></span><button id="rexp">Descargar Excel (por producto)</button></div><div id="rbody"><div class="muted">Cargando...</div></div>';
  $('#v-resumen').innerHTML=h; cargarRes();
}
$('#v-resumen').addEventListener('click',function(e){
  var cr=e.target.closest('tr[data-cie]'); if(cr){ mostrarCierre(cr.getAttribute('data-cie')); return; }
  var b=e.target.closest('button'); if(!b) return;
  if(b.getAttribute('data-vv')!==null){ verVentasVend(b.getAttribute('data-vv'),b.getAttribute('data-vn')); return; }
  if(b.getAttribute('data-det')!==null){ var dp=null; VVLIST.forEach(function(x){ if(String(x.id)===b.getAttribute('data-det')) dp=x; }); if(dp) abrirPedido(dp,'ver'); return; }
  var pre=b.getAttribute('data-pre');
  if(pre){ RPRE=pre; var r=rango(pre); RDESDE=r[0]; RHASTA=r[1]; vistaRes(); }
  if(b.id==='rok'){ RPRE='x'; RDESDE=$('#rd').value; RHASTA=$('#rh').value; vistaRes(); }
  if(b.id==='rexp'){ bajar('/api/a/exportar?que=ventas&desde='+RDESDE+'&hasta='+RHASTA,'ventas_'+RDESDE+'_a_'+RHASTA+'.xlsx'); }
});
function cargarRes(){
  var q='?desde='+RDESDE+'&hasta='+RHASTA;
  Promise.all([api('/api/a/resumen'+q),api('/api/a/caja'+q),api('/api/a/actividad'+q).catch(function(){ return {lista:[]}; }),api('/api/a/cierres-turno'+q).catch(function(){ return {lista:[]}; })]).then(function(r){ if(r[0].ok){ RES=r[0]; RCAJA=r[1].filas||[]; RACT=r[2].lista||[]; CIERRES=r[3].lista||[]; pintarRes(); } }).catch(function(){});
}
function alertasHtml(){
  var a=(RES&&RES.alertas)||{stockBajo:[],vencen:[]};
  if(!a.stockBajo.length && !a.vencen.length) return '';
  var h='<div class="card" style="border-left:4px solid #f59e0b;margin-bottom:12px"><h3 style="margin:0 0 6px">Alertas</h3>';
  if(a.stockBajo.length) h+='<div><b>Stock bajo:</b> '+a.stockBajo.map(function(p){ return esc(p.nombre)+' ('+fq(p.stock)+' de mínimo '+fq(p.minimo)+')'; }).join(' · ')+'</div>';
  if(a.vencen.length) h+='<div style="margin-top:4px"><b>Vencen:</b> '+a.vencen.map(function(p){ return esc(p.nombre)+' ('+(p.dias<0?'vencido '+esc(p.vence):'en '+p.dias+' días, '+esc(p.vence))+')'; }).join(' · ')+'</div>';
  return h+'</div>';
}
function pintarRes(){
  var j=RES, b=$('#rbody'); if(!b) return;
  var h=alertasHtml()+'<div class="kpis"><div class="card kpi main"><div class="l">Total vendido (aprobado)</div><div class="v">'+fmt(j.total)+' '+esc(MON)+'</div></div>'+
    '<div class="card kpi"><div class="l">Ventas aprobadas</div><div class="v">'+j.ventas+'</div></div>'+
    '<div class="card kpi"><div class="l">Pendientes por aprobar</div><div class="v">'+j.pendN+'</div><div class="muted">'+fmt(j.pendTotal)+' '+esc(MON)+'</div></div></div>';
  if(j.adminN) h+='<p class="muted">Armados por la administradora (no cuentan como vendedor): '+j.adminN+' pedidos · '+fmt(j.adminTotal)+' '+esc(MON)+'</p>';
  h+='<div class="grid" style="grid-template-columns:repeat(auto-fit,minmax(360px,1fr))"><div><h3>Cuánto entró por método de pago</h3><div class="tw"><table><tr><th>Método</th><th class="n">Ventas</th><th class="n">Cobrado</th><th class="n">Equivale a '+esc(MON)+'</th></tr>'+
    (j.porMetodo.map(function(m){ var mo=m.moneda||MON; return '<tr><td>'+esc(m.metodo)+'</td><td class="n">'+m.n+'</td><td class="n"><b>'+fmt(m.cobrado!=null?m.cobrado:m.total)+' '+esc(mo)+'</b></td><td class="n">'+(mo!==MON?fmt(m.total)+' '+esc(MON):'—')+'</td></tr>'; }).join('')||'<tr><td colspan="4" class="muted">Sin ventas</td></tr>')+'</table></div></div>'+
    '<div><h3>Por vendedor</h3><div class="tw"><table><tr><th>Vendedor</th><th class="n">Ventas</th><th class="n">Total</th><th></th></tr>'+
    (j.porVendedor.map(function(m){ return '<tr><td>'+esc(m.vendedor)+'</td><td class="n">'+m.n+'</td><td class="n"><b>'+fmt(m.total)+'</b></td><td><button data-vv="'+esc(m.vendedorId||'')+'" data-vn="'+esc(m.vendedor)+'">Ver ventas</button></td></tr>'; }).join('')||'<tr><td colspan="4" class="muted">Sin ventas</td></tr>')+'</table></div></div></div>';
  h+='<h3>Caja por vendedor y día</h3><div class="tw"><table><tr><th>Día</th><th>Vendedor</th><th class="n">Ventas</th><th class="n">Total</th><th>Cobrado por método</th><th class="n">Cierres</th><th class="n">Diferencia</th></tr>'+
    (RCAJA.map(function(c){ return '<tr><td>'+esc(c.dia)+'</td><td>'+esc(c.vendedor)+'</td><td class="n">'+c.ventas+'</td><td class="n"><b>'+fmt(c.total)+'</b></td><td>'+c.metodos.map(function(m){ return esc(m.metodo)+': '+fmt(m.cobrado)+' '+esc(m.moneda||MON); }).join(' · ')+'</td><td class="n">'+c.cierres+'</td><td class="n" style="'+(c.diferencia<0?'color:var(--rfg)':'')+'">'+fmt(c.diferencia)+'</td></tr>'; }).join('')||'<tr><td colspan="7" class="muted">Sin ventas en el período</td></tr>')+'</table></div>';
  h+='<h3>Cierres de turno</h3><p class="muted">Toca un cierre para ver el detalle.</p><div class="tw" style="max-height:360px"><table><tr><th>Fecha y hora</th><th>Vendedor</th><th class="n">Efectivo contado</th><th>Cuadre</th></tr>'+
    (CIERRES.map(function(c){ var cuadra=(c.metodos||[]).every(function(m){ return Number(m.diferencia||0)===0; }); return '<tr data-cie="'+esc(c.id)+'" style="cursor:pointer"><td>'+esc(String(c.hora).slice(0,16))+'</td><td>'+esc(c.vendedor)+'</td><td class="n">'+fmt(c.efectivoContado)+'</td><td>'+(cuadra?'Cuadra':'Hay diferencia')+'</td></tr>'; }).join('')||'<tr><td colspan="4" class="muted">Sin cierres en este período</td></tr>')+'</table></div><div id="ciedet"></div>';
  h+='<div id="vvdet"></div>';
  h+='<h3>Actividad</h3><div class="tw" style="max-height:360px"><table><tr><th>Fecha</th><th>Quién</th><th>Acción</th><th>Detalle</th></tr>'+
    (RACT.map(function(a){ return '<tr><td>'+esc(String(a.fecha).slice(0,16))+'</td><td>'+esc(a.quien)+'</td><td>'+esc(a.accion)+'</td><td>'+esc(a.detalle)+'</td></tr>'; }).join('')||'<tr><td colspan="4" class="muted">Sin actividad</td></tr>')+'</table></div>';
  h+='<h3>Vendido por producto</h3><div class="bar"><input id="rq" placeholder="Buscar producto..." value="'+esc(RQ)+'" style="width:280px"></div><div class="tw" style="max-height:520px"><table id="rtab"></table></div>';
  b.innerHTML=h; $('#rq').addEventListener('input',function(){ RQ=this.value; pintarTabRes(); }); pintarTabRes(); pintarCierreDet();
}
function mostrarCierre(id){ CIEOPEN = (String(CIEOPEN)===String(id)) ? null : id; pintarCierreDet(); }
function pintarCierreDet(){
  var box=$('#ciedet'); if(!box) return;
  var c=null; CIERRES.forEach(function(x){ if(String(x.id)===String(CIEOPEN)) c=x; });
  if(!c){ box.innerHTML=''; return; }
  var bil=c.billetes||{};
  var bh=Object.keys(bil).map(function(k){ return '<div>'+esc(k)+' × '+esc(bil[k])+'</div>'; }).join('')||'<div class="muted">Sin billetes contados</div>';
  var mh=(c.metodos||[]).map(function(m){ return '<tr><td>'+esc(m.metodo)+' '+esc(m.moneda||'')+'</td><td class="n">'+fmt(m.esperado)+'</td><td class="n">'+fmt(m.declarado)+'</td><td class="n">'+(Number(m.diferencia||0)===0?'Cuadra':fmt(m.diferencia))+'</td></tr>'; }).join('');
  box.innerHTML='<div class="card" style="margin-top:10px"><h3>Cierre de '+esc(c.vendedor)+' · '+esc(String(c.hora).slice(0,16))+'</h3><p class="muted">Turno desde '+esc(String(c.inicio).slice(0,16))+' · Efectivo inicial: '+fmt(c.efeInicial)+' · Ventas: '+esc(c.ventas)+'</p><div class="grid" style="grid-template-columns:repeat(auto-fit,minmax(260px,1fr))"><div><h3>Billetes contados</h3>'+bh+'</div><div><h3>Por método de pago</h3><div class="tw"><table><tr><th>Método</th><th class="n">Esperado</th><th class="n">Declarado</th><th class="n">Diferencia</th></tr>'+mh+'</table></div></div></div></div>';
}
function pintarTabRes(){
  var q=norm(RQ), h='<tr><th>SKU</th><th>Producto</th><th class="n">Cantidad vendida</th><th class="n">Monto</th></tr>', n=0;
  RES.porProducto.forEach(function(p){ if(q && norm(p.sku+' '+p.nombre).indexOf(q)<0) return; n++; h+='<tr><td>'+esc(p.sku)+'</td><td>'+esc(p.nombre)+'</td><td class="n">'+fq(p.cant)+'</td><td class="n">'+fmt(p.monto)+'</td></tr>'; });
  if(!n) h+='<tr><td colspan="4" class="muted">Sin resultados</td></tr>';
  $('#rtab').innerHTML=h;
}
function bajar(url,nombre){
  fetch(url,{headers:{'X-Token':TOKEN}}).then(function(r){ if(!r.ok) throw new Error('No se pudo generar el archivo'); return r.blob(); }).then(function(bl){
    var a=document.createElement('a'); a.href=URL.createObjectURL(bl); a.download=nombre; document.body.appendChild(a); a.click(); setTimeout(function(){ URL.revokeObjectURL(a.href); a.remove(); },1500);
  }).catch(function(e){ toast(e.message,'bd'); });
}

/* ============ INVENTARIO ============ */
var INV=null, IQ='', IF='todos', INV_LIM=200, INVSIG='';
function vistaInv(){
  $('#v-inventario').innerHTML='<div id="ibar"></div><div class="bar"><input id="iq" placeholder="Buscar por nombre o SKU..." value="'+esc(IQ)+'" style="width:300px">'+
    '<select id="ifl"><option value="todos">Todos</option><option value="con">Con stock</option><option value="bajo">Stock bajo (≤ 5)</option><option value="sin">Sin stock</option><option value="vend">Con ventas</option></select>'+
    '<span style="flex:1"></span><button id="iexp">Descargar Excel con stock actual</button></div><div class="tw" style="max-height:calc(100vh - 230px)"><table id="itab"></table></div><div class="muted" id="icnt"></div>';
  $('#ifl').value=IF;
  $('#iq').addEventListener('input',function(){ IQ=this.value; INV_LIM=200; pintarInv(); });
  $('#ifl').addEventListener('change',function(){ IF=this.value; INV_LIM=200; pintarInv(); });
  $('#iexp').onclick=function(){ bajar('/api/a/exportar?que=inventario','stock_actual_'+ymd(new Date())+'.xlsx'); };
  INVREV=''; cargarInv();
}
var INVREV='';
function cargarInv(){ api('/api/a/inventario?rev='+encodeURIComponent(INVREV)).then(function(j){ if(!j.ok||j.same) return; INV=j; INVREV=j.rev||''; if(tab==='inventario') pintarInv(); }).catch(function(){}); }
function pintarInv(){
  if(!INV||!$('#itab')) return;
  var i=INV.info, hb='';
  if(i.error) hb='<div class="errb"><b>No se pudo leer el Excel:</b> '+esc(i.error)+' <button data-go="ajustes">Ir a Ajustes</button></div>';
  else if(!i.cargado) hb='<div class="warn">Todavía no hay Excel configurado. <button data-go="ajustes">Configurar</button></div>';
  else hb='<div class="muted" style="margin-bottom:8px">'+esc(i.archivo)+' · '+i.cantidad+' productos · leído a las '+esc(i.hora)+(i.conStock?'':' · <b>sin columna de stock: se vende sin límite</b>')+'</div>';
  $('#ibar').innerHTML=hb;
  var q=norm(IQ), h='<tr><th>Grupo</th><th>Código</th><th>Mercancía</th><th>Medida</th><th class="n">Cantidad</th><th class="n">Precio de compra</th><th class="n">Precio de venta</th><th class="n">Porcentaje de costo</th><th></th></tr>', n=0, tot=0;
  INV.productos.forEach(function(p){
    if(q && norm(p.sku+' '+p.nombre).indexOf(q)<0) return;
    if(IF==='con' && !(p.stock===null||p.stock>0)) return;
    if(IF==='bajo' && !(p.stock!==null && p.stock>0 && p.stock<=5)) return;
    if(IF==='sin' && !(p.stock!==null && p.stock<=0)) return;
    if(IF==='vend' && !(p.vendTotal>0)) return;
    tot++; if(n>=INV_LIM) return; n++;
    var c=p.stock===null?'':(p.stock<=0?'color:#c0392b;font-weight:700':(p.stock<=5?'color:#a65f00;font-weight:700':''));
    var pc=(p.precio>0&&p.compra>0)?fq(Math.round(p.compra/p.precio*10000)/100)+' %':'—';
    h+='<tr><td>'+esc(p.grupo||'')+'</td><td>'+esc(p.sku)+'</td><td>'+esc(p.nombre)+(p.oculto?' <span class="muted">(oculto para vendedores)</span>':'')+'</td><td>'+esc(p.medida||'')+'</td><td class="n" style="'+c+'">'+(p.stock===null?'—':fq(p.stock))+'</td><td class="n">'+fmt(p.compra)+'</td><td class="n">'+fmt(p.precio)+'</td><td class="n">'+pc+'</td><td style="white-space:nowrap"><button class="sm" data-edit="'+esc(p.sku)+'">Editar</button> <button class="sm" data-mov="'+esc(p.sku)+'">Entrada / merma</button></td></tr>';
  });
  if(!tot) h+='<tr><td colspan="9" class="muted">Sin resultados</td></tr>';
  $('#itab').innerHTML=h; $('#icnt').innerHTML=tot>n?('Mostrando '+n+' de '+tot+' <button class="sm" id="imas">Mostrar más ('+Math.min(300,tot-n)+')</button> <span class="muted">o usa el buscador</span>'):(tot+' productos');
}
document.addEventListener('click',function(e){ var g=e.target.getAttribute&&e.target.getAttribute('data-go'); if(g) mostrar(g); });
document.addEventListener('change',function(e){
  var t=e.target; if(!t||!t.getAttribute) return;
  var pc=t.getAttribute('data-pc'), pd=t.getAttribute('data-pd'); if(!pc&&!pd) return;
  var row=t.closest('tr'); if(!row) return;
  var c=row.querySelector('[data-pc]'), d=row.querySelector('[data-pd]');
  opv({op:'permisos',id:pc||pd,costos:!!(c&&c.checked),descuentos:!!(d&&d.checked)});
});
var FOTO_SKU='';
$('#v-inventario').addEventListener('click',function(e){
  var b=e.target.closest('button'); if(!b) return;
  if(b.id==='imas'){ INV_LIM+=300; pintarInv(); return; }
  var ed=b.getAttribute('data-edit'), m=b.getAttribute('data-mov');
  if(ed) abrirEdit(ed);
  if(m){ MSKU=m; mostrar('movs'); }
});
function redimensionar(file,max,q,cb){
  var img=new Image(), url=URL.createObjectURL(file);
  img.onload=function(){
    var s=Math.min(1,max/Math.max(img.width,img.height)), c=document.createElement('canvas');
    c.width=Math.max(1,Math.round(img.width*s)); c.height=Math.max(1,Math.round(img.height*s));
    var x=c.getContext('2d'); x.fillStyle='#fff'; x.fillRect(0,0,c.width,c.height); x.drawImage(img,0,0,c.width,c.height);
    URL.revokeObjectURL(url); cb(c.toDataURL('image/jpeg',q));
  };
  img.onerror=function(){ toast('No se pudo leer esa imagen','bd'); };
  img.src=url;
}
$('#ffile').addEventListener('change',function(){
  var file=this.files&&this.files[0]; if(!file||!FOTO_SKU) return;
  var sku=FOTO_SKU;
  redimensionar(file,640,0.82,function(d){
    api('/api/a/foto',{sku:sku,data:d}).then(function(j){ if(j.ok){ toast('Foto guardada','okk'); if(PEDIT_SKU===sku){ $('#pedit-img').src='/foto?sku='+encodeURIComponent(sku)+'&v='+j.version; $('#pedit-img').style.display=''; } cargarInv(); } else toast(j.error||'No se pudo guardar','bd'); }).catch(function(er){ toast(er.message,'bd'); });
  });
});

/* ============ EDITAR PRODUCTO (nombre, precio de venta y foto) ============ */
var PEDIT_SKU='';
function numEd(id){ return parseFloat(String($(id).value).replace(',','.'))||0; }
function pctEdit(){
  var c=numEd('#pedit-com'), v=numEd('#pedit-pre');
  $('#pedit-pct').textContent='% de costo: '+((v>0&&c>0)?fq(Math.round(c/v*10000)/100)+' %':'—')+' · Ganancia por unidad: '+fmt(Math.round((v-c)*100)/100);
}
$('#pedit-com').addEventListener('input',pctEdit);
$('#pedit-pre').addEventListener('input',pctEdit);
function abrirEdit(sku){
  var p=prodPorSku(sku); if(!p) return;
  PEDIT_SKU=sku; $('#pedit-sku').textContent='Código: '+sku;
  $('#pedit-nom').value=p.nombre||''; $('#pedit-grp').value=p.grupo||''; $('#pedit-med').value=p.medida||''; $('#pedit-bar').value=p.barras||'';
  $('#pedit-stk').value=(p.stock===null)?'Sin control de stock':fq(p.stock);
  $('#pedit-com').value=p.compra||0; $('#pedit-pre').value=p.precio||0; $('#pedit-des').value=p.descripcion||''; $('#pedit-vis').checked=!p.oculto; $('#pedit-min').value=p.minimo||0; $('#pedit-vence').value=p.vence||'';
  var gs={}; if(INV&&INV.productos) INV.productos.forEach(function(x){ if(x.grupo) gs[x.grupo]=1; });
  $('#pedit-grps').innerHTML=Object.keys(gs).sort().map(function(g){ return '<option value="'+esc(g)+'">'; }).join('');
  pctEdit();
  var im=$('#pedit-img'); im.src=p.foto>0?'/foto?sku='+encodeURIComponent(sku)+'&v='+p.foto:''; im.style.display=p.foto>0?'':'none';
  $('#pedit').classList.remove('hide');
}
function cerrarEdit(){ $('#pedit').classList.add('hide'); PEDIT_SKU=''; }
$('#pedit-cancel').onclick=cerrarEdit;
$('#pedit-ok').onclick=function(){
  api('/api/a/producto',{sku:PEDIT_SKU,nombre:$('#pedit-nom').value,precio:numEd('#pedit-pre'),compra:numEd('#pedit-com'),grupo:$('#pedit-grp').value,medida:$('#pedit-med').value,barras:$('#pedit-bar').value,descripcion:$('#pedit-des').value,oculto:!$('#pedit-vis').checked,minimo:numEd('#pedit-min'),vence:$('#pedit-vence').value}).then(function(j){
    if(!j.ok){ toast(j.error||'No se pudo guardar','bd'); return; }
    toast('Producto guardado','okk'); cerrarEdit(); cargarInv();
  }).catch(function(er){ toast(er.message,'bd'); });
};
$('#pedit-foto').onclick=function(){ FOTO_SKU=PEDIT_SKU; var inp=$('#ffile'); inp.value=''; inp.click(); };
$('#pedit-fq').onclick=function(){
  if(!PEDIT_SKU||!confirm('¿Quitar la foto de este producto?')) return;
  api('/api/a/foto-borrar',{sku:PEDIT_SKU}).then(function(){ toast('Foto quitada'); $('#pedit-img').style.display='none'; cargarInv(); }).catch(function(er){ toast(er.message,'bd'); });
};

/* ============ MOVIMIENTOS (entradas y mermas) ============ */
var MSKU='', MPRE='hoy', MDESDE='', MHASTA='', MTIPO='', MDATA=null;
function prodPorSku(s){ var r=null; if(INV) INV.productos.forEach(function(p){ if(p.sku===s) r=p; }); return r; }
function vistaMovs(){
  if(!MDESDE){ var r=rango('hoy'); MDESDE=r[0]; MHASTA=r[1]; }
  $('#v-movs').innerHTML='<div class="card sec"><h2>Registrar entrada o merma</h2>'+
    '<div class="muted" style="margin-bottom:8px"><b>Entrada</b> suma al stock (llegó mercancía). <b>Merma</b> resta (se rompió, venció, se perdió). Todo queda guardado con fecha, usuario y nota.</div>'+
    '<div class="f"><label>Producto</label><div><input id="mq" placeholder="Escribe nombre o SKU..." autocomplete="off"><div id="mres"></div></div></div>'+
    '<div class="f"><label>Seleccionado</label><div id="msel" class="muted">Ninguno</div></div>'+
    '<div class="f"><label>Tipo</label><select id="mt"><option value="entrada">Entrada (llegó mercancía)</option><option value="merma">Merma (rota, vencida, perdida)</option></select></div>'+
    '<div class="f"><label>Cantidad</label><input id="mc" type="number" min="0" step="any" style="max-width:160px"></div>'+
    '<div class="f"><label>Nota (opcional)</label><input id="mn" placeholder="Ej: compra a proveedor, se rompió en el almacén..."></div>'+
    '<button class="ok" id="mreg">Registrar</button></div><div id="mlist"></div>';
  $('#mq').addEventListener('input',function(){ buscarMov(this.value); });
  $('#mreg').onclick=registrarMov;
  if(!INV){ api('/api/a/inventario').then(function(j){ if(j.ok){ INV=j; selMov(MSKU); } }); } else selMov(MSKU);
  cargarMovs();
}
function selMov(s){
  MSKU=s||''; var p=MSKU?prodPorSku(MSKU):null, el=$('#msel'); if(!el) return;
  if(!p){ el.innerHTML='Ninguno'; return; }
  el.innerHTML='<b>'+esc(p.nombre)+'</b> ('+esc(p.sku)+') · Stock actual: <b>'+(p.stock===null?'sin control de stock':fq(p.stock))+'</b>';
}
function buscarMov(v){
  var q=norm(v), out=[], r=$('#mres'); if(!INV||!q){ r.innerHTML=''; return; }
  for(var i=0;i<INV.productos.length&&out.length<8;i++){ var p=INV.productos[i]; if(norm(p.sku+' '+p.nombre).indexOf(q)>=0) out.push(p); }
  r.innerHTML=out.length?'<div class="res">'+out.map(function(p){ return '<div data-ms="'+esc(p.sku)+'">'+esc(p.nombre)+' <span class="muted">'+esc(p.sku)+' · stock '+(p.stock===null?'—':fq(p.stock))+'</span></div>'; }).join('')+'</div>':'<div class="muted">Sin resultados</div>';
}
$('#v-movs').addEventListener('click',function(e){
  var d=e.target.closest('[data-ms]');
  if(d){ selMov(d.getAttribute('data-ms')); $('#mres').innerHTML=''; $('#mq').value=''; $('#mc').focus(); return; }
  var b=e.target.closest('button'); if(!b) return;
  var pre=b.getAttribute('data-mp');
  if(pre){ MPRE=pre; var r=rango(pre); MDESDE=r[0]; MHASTA=r[1]; cargarMovs(); }
});
function registrarMov(){
  if(!MSKU){ toast('Primero elige un producto','bd'); return; }
  var cant=parseFloat($('#mc').value);
  if(!(cant>0)){ toast('Escribe la cantidad','bd'); return; }
  var tipo=$('#mt').value;
  var p=prodPorSku(MSKU);
  if(!confirm((tipo==='entrada'?'Entrada de ':'Merma de ')+cant+' × '+(p?p.nombre:MSKU)+'?')) return;
  api('/api/a/movimiento',{sku:MSKU,tipo:tipo,cant:cant,nota:$('#mn').value}).then(function(j){
    if(!j.ok){ toast(j.error||'No se pudo registrar','bd'); return; }
    toast((tipo==='entrada'?'Entrada':'Merma')+' registrada. Stock ahora: '+fq(j.stock),'okk');
    $('#mc').value=''; $('#mn').value='';
    api('/api/a/inventario').then(function(x){ if(x.ok){ INV=x; selMov(MSKU); } });
    cargarMovs();
  }).catch(function(er){ toast(er.message,'bd'); });
}
function cargarMovs(){
  api('/api/a/movimientos?desde='+MDESDE+'&hasta='+MHASTA+'&tipo='+MTIPO).then(function(j){ if(j.ok){ MDATA=j; pintarMovs(); } }).catch(function(){});
}
function pintarMovs(){
  var el=$('#mlist'); if(!el||!MDATA) return;
  var h='<div class="bar"><b>Período:</b>'+[['hoy','Hoy'],['7','Últimos 7 días'],['mes','Este mes']].map(function(x){ return '<button data-mp="'+x[0]+'" class="'+(MPRE===x[0]?'pri':'')+'">'+x[1]+'</button>'; }).join('')+
    '<select id="mft"><option value="">Entradas y mermas</option><option value="entrada">Solo entradas</option><option value="merma">Solo mermas</option></select>'+
    '<span class="muted">Entradas: <b>'+fq(MDATA.totalEntradas)+'</b> · Mermas: <b>'+fq(MDATA.totalMermas)+'</b> (unidades)</span></div>'+
    '<div class="tw"><table><tr><th>Fecha</th><th>Tipo</th><th>SKU</th><th>Producto</th><th class="n">Cantidad</th><th class="n">Stock quedó</th><th>Nota</th><th>Usuario</th></tr>'+
    (MDATA.lista.map(function(m){ return '<tr><td>'+esc(m.fecha.slice(0,16))+'</td><td><span class="pill '+esc(m.tipo)+'">'+esc(m.tipo)+'</span></td><td>'+esc(m.sku)+'</td><td>'+esc(m.nombre)+'</td><td class="n">'+fq(m.cant)+'</td><td class="n">'+fq(m.stockDespues)+'</td><td>'+esc(m.nota)+'</td><td>'+esc(m.usuario)+'</td></tr>'; }).join('')||'<tr><td colspan="8" class="muted">Sin movimientos en este período</td></tr>')+'</table></div>';
  el.innerHTML=h; $('#mft').value=MTIPO; $('#mft').onchange=function(){ MTIPO=this.value; cargarMovs(); };
}

/* ============ AJUSTES ============ */
function vistaAjustes(){
  $('#v-ajustes').innerHTML='<div class="muted">Cargando...</div>';
  Promise.all([api('/api/a/config'),api('/api/a/vendedores'),api('/api/a/usuarios'),api('/api/licencia')]).then(function(r){ CFG=r[0]; MON=CFG.config.moneda||''; pintarAjustes(r[1].lista,r[2].lista,r[3]); }).catch(function(e){ $('#v-ajustes').innerHTML='<div class="errb">'+esc(e.message)+'</div>'; });
}
function opts(sel,heads){
  var h='<option value="">— elegir —</option>', seen=false;
  heads.forEach(function(x){ if(x===sel) seen=true; h+='<option value="'+esc(x)+'"'+(x===sel?' selected':'')+'>'+esc(x)+'</option>'; });
  if(sel && !seen) h+='<option value="'+esc(sel)+'" selected>'+esc(sel)+'</option>';
  return h;
}
function pintarAjustes(vend,usu,lic){
  var c=CFG.config, m=c.mapeo, info=CFG.info, heads=[c.mapeo.sku,c.mapeo.nombre,c.mapeo.precio,c.mapeo.stock,c.mapeo.grupo,c.mapeo.medida,c.mapeo.compra].filter(Boolean);
  var h='';
  h+='<div class="card sec"><h2>Excel del catálogo y stock</h2>'+
    (info.error?'<div class="errb">'+esc(info.error)+'</div>':(info.cargado?'<div class="muted" style="margin-bottom:6px">Leído: '+info.cantidad+' productos a las '+esc(info.hora)+'. Si cambias algo en el Excel (precio, nombre o cantidad) se actualiza solo.</div>':''))+
    '<div class="f"><label>Ruta del archivo .xlsx</label><div style="display:flex;gap:8px"><input id="cx" value="'+esc(c.excelRuta)+'" placeholder="C:\\Catalogo\\catalogo.xlsx"><button id="cpick">Elegir archivo…</button><button id="cleer">Leer columnas</button></div></div>'+
    '<div class="f"><label>Columna SKU / código</label><select id="cs">'+opts(m.sku,heads)+'</select></div>'+
    '<div class="f"><label>Columna Nombre</label><select id="cn">'+opts(m.nombre,heads)+'</select></div>'+
    '<div class="f"><label>Columna Precio</label><select id="cp">'+opts(m.precio,heads)+'</select></div>'+
    '<div class="f"><label>Columna Stock (opcional)</label><select id="ck">'+opts(m.stock,heads)+'</select></div>'+
    '<div class="f"><label>Columna Grupo (opcional)</label><select id="cg">'+opts(m.grupo,heads)+'</select></div>'+
    '<div class="f"><label>Columna Medida (opcional)</label><select id="cm">'+opts(m.medida,heads)+'</select></div>'+
    '<div class="f"><label>Columna Precio de compra (opcional)</label><select id="cc">'+opts(m.compra,heads)+'</select></div>'+
    '<div class="muted">La primera fila del Excel debe ser el encabezado. Si no eliges columna de stock, se vende sin límite. Cuando TÚ cambias la cantidad en el Excel, esa cifra pasa a ser el nuevo punto de partida; mientras no la cambies, el servidor va descontando las ventas.</div>'+
    '<div style="margin-top:10px"><button class="pri" id="cguardar">Guardar y cargar Excel</button></div></div>';
  var base=c.moneda||'';
  h+='<div class="card sec"><h2>Cobro, monedas y métodos de pago</h2>'+
    '<div class="f"><label>Moneda de los precios del Excel</label><input id="cmon" value="'+esc(base)+'" style="max-width:160px" placeholder="CUP"></div>'+
    '<div class="f"><label>Billetes de '+esc(base)+'</label><input id="cbb" value="'+esc(c.billetesBase||'')+'" placeholder="5000,2000,1000,500,200,100,50,20,10,5,3,1"></div>'+
    '<h3 style="margin-top:14px">Otras monedas (USD, EUR, ZELLE...)</h3>'+
    '<div class="muted" style="margin-bottom:6px">En "Vale" escribe cuánto vale <b>1</b> de esa moneda en <b>'+esc(base)+'</b> (ej.: USD vale 400 → 1 USD = 400 '+esc(base)+'). El vendedor verá el total también convertido a estas monedas. Si tus precios del Excel ya están en USD, pon USD arriba como moneda de los precios y agrega aquí '+esc(base||'CUP')+' con su valor (ej. 0.0025).</div>'+
    '<table id="ctab"><tr><th>Moneda</th><th class="n">Vale (en '+esc(base)+')</th><th>Billetes (opcional)</th><th></th></tr>'+(c.monedas||[]).map(function(x){ return crow(x.codigo,x.tasa,x.billetes); }).join('')+'</table>'+
    '<div style="margin:8px 0"><button id="cadd">+ Agregar moneda</button></div>'+
    '<h3>Métodos de pago</h3><div class="muted" style="margin-bottom:6px">El recargo se suma al precio del Excel (Transferencia 100% = el doble; en negativo es descuento). "Cobra en" es la moneda en que el vendedor recibe el dinero (vacío = '+esc(base)+'). Marca "Billetes" en los métodos de efectivo: piden lo recibido, calculan el cambio y abren el contador de billetes.</div>'+
    '<table id="mtab"><tr><th>Método</th><th class="n">Recargo %</th><th>Cobra en</th><th>Billetes</th><th></th></tr>'+c.metodos.map(function(x){ return mrow(x.nombre,x.recargo,x.moneda,x.efectivo); }).join('')+'</table>'+
    '<div style="margin:8px 0"><button id="madd">+ Agregar método</button></div>'+
    '<div class="f"><label>Ocultar sin stock a vendedores</label><input type="checkbox" id="coc" '+(c.ocultarSinStock?'checked':'')+' style="width:20px;height:20px"></div>'+
    '<div class="f"><label>Nombre del negocio</label><input id="cneg" value="'+esc(c.negocio)+'"></div>'+
    '<div class="f"><label>Mensaje al pie del ticket</label><input id="cpie" value="'+esc(c.pieTicket)+'"></div>'+
    '<div style="margin-top:10px"><button class="pri" id="ccobro">Guardar</button></div></div>';
  h+='<div class="card sec"><h2>Vendedores (usuarios del teléfono)</h2><table><tr><th>Nombre</th><th>PIN</th><th>Activo</th><th>Permisos</th><th></th></tr>'+
    (vend.map(function(v){ return '<tr><td>'+esc(v.nombre)+'</td><td>'+esc(v.pin)+'</td><td>'+(v.activo?'Sí':'No')+'</td><td><label class="muted"><input type="checkbox" data-pc="'+esc(v.id)+'"'+((v.permisos&&v.permisos.costos)?' checked':'')+' style="width:auto"> Ver costos</label> <label class="muted"><input type="checkbox" data-pd="'+esc(v.id)+'"'+((v.permisos&&v.permisos.descuentos)?' checked':'')+' style="width:auto"> Descuentos</label></td><td><button data-vp="'+esc(v.id)+'">Cambiar PIN</button> <button data-vt="'+esc(v.id)+'">'+(v.activo?'Desactivar':'Activar')+'</button> <button class="bad" data-vd="'+esc(v.id)+'">Borrar</button></td></tr>'; }).join('')||'<tr><td colspan="4" class="muted">Todavía no hay vendedores</td></tr>')+'</table>'+
    '<div class="bar" style="margin-top:12px"><input id="vn" placeholder="Nombre del vendedor"><input id="vpin" placeholder="PIN (4-8 números)" inputmode="numeric"><button class="ok" id="vadd">Agregar vendedor</button></div>'+
    '<div class="muted">Los vendedores entran desde el teléfono en: '+(INFO.urls&&INFO.urls.length?INFO.urls.map(function(u){return '<b>'+esc(u)+'</b>';}).join(' o '):'(no se detectó la IP de la PC)')+'</div></div>';
  h+='<div class="card sec"><h2>Usuarios de esta PC (panel)</h2><table><tr><th>Usuario</th><th></th></tr>'+
    usu.map(function(u){ return '<tr><td>'+esc(u.usuario)+'</td><td><button data-up="'+esc(u.usuario)+'">Cambiar contraseña</button> '+(usu.length>1&&u.usuario.toLowerCase()!==USER.toLowerCase()?'<button class="bad" data-ud="'+esc(u.usuario)+'">Borrar</button>':'')+'</td></tr>'; }).join('')+'</table>'+
    '<div class="bar" style="margin-top:12px"><input id="un" placeholder="Usuario nuevo"><input id="uc" type="password" placeholder="Contraseña"><button class="ok" id="uadd">Agregar usuario</button></div></div>';
  h+='<div id="dbcard"></div>';
  h+=licCard(lic);
  $('#v-ajustes').innerHTML=h;
  cargarDB();
}
function mrow(n,r,mon,efe){ return '<tr><td><input class="mn" value="'+esc(n||'')+'"></td><td class="n"><input class="mr" type="number" step="any" value="'+fq(r||0)+'" style="width:100px;text-align:right"></td><td><input class="mm" value="'+esc(mon||'')+'" placeholder="'+esc((CFG&&CFG.config&&CFG.config.moneda)||'')+'" style="width:90px"></td><td style="text-align:center"><input class="me" type="checkbox" '+(efe?'checked':'')+' style="width:20px;height:20px"></td><td><button class="mdel">Quitar</button></td></tr>'; }
function crow(cod,tasa,bil){ return '<tr><td><input class="cc" value="'+esc(cod||'')+'" style="width:90px" placeholder="USD"></td><td class="n"><input class="ct" type="number" min="0" step="any" value="'+(tasa?fq(tasa):'')+'" style="width:110px;text-align:right"></td><td><input class="cb" value="'+esc(bil||'')+'" placeholder="100,50,20,10,5,1" style="width:100%"></td><td><button class="cdel">Quitar</button></td></tr>'; }
function licTexto(l){
  if(l.modo==='licencia') return 'Licencia activa'+(l.nombre?' · '+esc(l.nombre):'')+(l.vence?' · vence el '+esc(l.vence):' · sin vencimiento');
  if(l.modo==='prueba') return 'Versión de prueba: quedan <b>'+l.dias+'</b> '+(l.dias===1?'día':'días')+' (termina el '+esc(l.vence)+')';
  return '<span style="color:var(--rfg)">Vencida.</span> '+esc(l.motivo||'');
}
function dbCard(d){
  var est=d.conectada?'<span style="color:#1e8e3e">Conectada a MariaDB</span>':(d.configurada?'<span style="color:var(--rfg)">Configurada pero no conecta: '+esc(d.error||'revisa que el servicio de MariaDB esté corriendo')+'</span>':'Sin configurar');
  var falta=d.conector?'':' · <span style="color:var(--rfg)">Falta MySqlConnector.dll en C:\\ProgramData\\ServidorPedidos\\conector</span>';
  return '<div class="card sec" id="dbcard"><h2>Base de datos (MariaDB)</h2><div class="f"><label>Estado</label><div>'+est+falta+'</div></div>'+
    '<div class="f"><label>Usuario administrador de MariaDB</label><input id="dbau" value="root"></div>'+
    '<div class="f"><label>Contraseña del administrador</label><input id="dbac" type="password" placeholder="Solo se usa para crear todo; no se guarda"></div>'+
    '<div class="f"><label>Nombre de la base</label><input id="dbbd" value="'+esc(d.bd||'totodb')+'"></div>'+
    '<div class="f"><label>Usuario de la aplicación</label><input id="dbu" value="'+esc(d.usuario||'totoapp')+'"></div>'+
    '<div class="f"><label>Contraseña de la aplicación (mínimo 8)</label><input id="dbp" type="password"></div>'+
    '<button class="pri" id="dbcrear">Crear base, usuario y tablas</button></div>';
}
function cargarDB(){
  api('/api/a/db/estado').then(function(d){ var c=$('#dbcard'); if(c) c.outerHTML=dbCard(d); }).catch(function(er){ toast(er.message,'bd'); });
}
function licCard(l){
  return '<div class="card sec"><h2>Licencia</h2><div class="f"><label>Estado</label><div>'+licTexto(l)+'</div></div>'+
    '<div class="f"><label>Código de esta PC</label><div><b style="font-family:Consolas,monospace;font-size:16px">'+esc(l.idEquipo)+'</b> <button class="sm" id="copcod" data-c="'+esc(l.idEquipo)+'">Copiar</button></div></div>'+
    '<div class="f"><label>Pegar licencia</label><textarea id="lkey" rows="3" style="width:100%;font-family:Consolas,monospace;font-size:12px" placeholder="TOTO1...."></textarea></div>'+
    '<button class="pri" id="lact">Activar licencia</button></div>';
}
$('#v-ajustes').addEventListener('click',function(e){
  var b=e.target.closest('button'); if(!b) return;
  var id=b.id;
  if(id==='cpick'){
    toast('Elige el archivo en la ventana que se abrió en la PC','okk');
    api('/api/a/elegir-excel',{}).then(function(j){ if(j.ok){ $('#cx').value=j.ruta; toast('Archivo elegido. Ahora pulsa Leer columnas','okk'); } else toast(j.error||'No se eligió archivo','bd'); }).catch(function(er){ toast(er.message,'bd'); });
    return;
  }
  if(id==='cleer'){
    api('/api/a/excel/encabezados',{ruta:$('#cx').value}).then(function(j){
      if(!j.ok){ toast(j.error||'No se pudo leer','bd'); return; }
      ['cs','cn','cp','ck','cg','cm','cc'].forEach(function(k){ var cur=$('#'+k).value; $('#'+k).innerHTML=opts(cur,j.encabezados); });
      toast('Columnas leídas: elige cuál es cada una','okk');
    }).catch(function(er){ toast(er.message,'bd'); });
  }
  if(id==='cguardar'){
    api('/api/a/config',{excelRuta:$('#cx').value,mapeo:{sku:$('#cs').value,nombre:$('#cn').value,precio:$('#cp').value,stock:$('#ck').value,grupo:$('#cg').value,medida:$('#cm').value,compra:$('#cc').value}}).then(function(j){
      if(!j.ok){ toast(j.error||'Error','bd'); return; }
      if(j.info.error) toast('Guardado, pero: '+j.info.error,'bd'); else toast('Excel cargado: '+j.info.cantidad+' productos','okk');
      vistaAjustes();
    }).catch(function(er){ toast(er.message,'bd'); });
  }
  if(id==='cadd'){ var t2=document.createElement('tbody'); t2.innerHTML=crow('','',''); $('#ctab').appendChild(t2.firstChild); }
  if(id==='madd'){ var t=document.createElement('tbody'); t.innerHTML=mrow('',0,'',false); $('#mtab').appendChild(t.firstChild); }
  if(b.classList.contains('mdel')||b.classList.contains('cdel')){ b.closest('tr').remove(); }
  if(id==='ccobro'){
    var ms=[], mo=[];
    Array.prototype.forEach.call(document.querySelectorAll('#mtab tr'),function(tr){ var n=tr.querySelector('.mn'); if(n&&n.value.trim()) ms.push({nombre:n.value.trim(),recargo:parseFloat(tr.querySelector('.mr').value)||0,moneda:tr.querySelector('.mm').value.trim(),efectivo:tr.querySelector('.me').checked}); });
    Array.prototype.forEach.call(document.querySelectorAll('#ctab tr'),function(tr){ var c1=tr.querySelector('.cc'); if(c1&&c1.value.trim()) mo.push({codigo:c1.value.trim(),tasa:parseFloat(tr.querySelector('.ct').value)||0,billetes:tr.querySelector('.cb').value}); });
    api('/api/a/config',{metodos:ms,monedas:mo,moneda:$('#cmon').value,billetesBase:$('#cbb').value,ocultarSinStock:$('#coc').checked,negocio:$('#cneg').value,pieTicket:$('#cpie').value}).then(function(j){
      if(!j.ok){ toast(j.error||'Error','bd'); return; } toast('Guardado','okk'); $('#neg').textContent=$('#cneg').value; vistaAjustes();
    }).catch(function(er){ toast(er.message,'bd'); });
  }
  if(id==='dbcrear'){
    api('/api/a/db/configurar',{adminUsuario:$('#dbau').value, adminClave:$('#dbac').value, bd:$('#dbbd').value, usuario:$('#dbu').value, clave:$('#dbp').value}).then(function(j){
      if(!j.ok){ toast(j.error||'No se pudo configurar','bd'); return; }
      toast(j.mensaje||'Listo','okk'); $('#dbac').value=''; $('#dbp').value=''; cargarDB();
    }).catch(function(er){ toast(er.message,'bd'); });
    return;
  }
  if(id==='lact'){
    fetch('/api/licencia/activar',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({clave:$('#lkey').value})})
    .then(function(r){return r.json();}).then(function(j){ if(!j.ok){ toast(j.error||'Licencia no válida','bd'); return; } toast('Licencia activada','okk'); refrescarLic(); vistaAjustes(); })
    .catch(function(){ toast('Sin conexión','bd'); });
  }
  if(id==='copcod'){ var cc=b.getAttribute('data-c'); try{ navigator.clipboard.writeText(cc).then(function(){ toast('Código copiado','okk'); }); }catch(e){ toast(cc); } }
  if(id==='vadd') opv({op:'add',nombre:$('#vn').value,pin:$('#vpin').value});
  if(b.getAttribute('data-vp')){ var p=prompt('PIN nuevo (4-8 números):'); if(p) opv({op:'pin',id:b.getAttribute('data-vp'),pin:p}); }
  if(b.getAttribute('data-vt')) opv({op:'toggle',id:b.getAttribute('data-vt')});
  if(b.getAttribute('data-vd')){ if(confirm('¿Borrar este vendedor? Sus ventas anteriores se conservan.')) opv({op:'del',id:b.getAttribute('data-vd')}); }
  if(id==='uadd') opu({op:'add',usuario:$('#un').value,clave:$('#uc').value});
  if(b.getAttribute('data-up')){ var c=prompt('Contraseña nueva para '+b.getAttribute('data-up')+':'); if(c) opu({op:'clave',usuario:b.getAttribute('data-up'),clave:c}); }
  if(b.getAttribute('data-ud')){ if(confirm('¿Borrar este usuario?')) opu({op:'del',usuario:b.getAttribute('data-ud')}); }
});
function opv(body){ api('/api/a/vendedor',body).then(function(j){ if(!j.ok) toast(j.error||'Error','bd'); else toast('Listo','okk'); vistaAjustes(); }).catch(function(e){ toast(e.message,'bd'); }); }
function opu(body){ api('/api/a/usuario',body).then(function(j){ if(!j.ok) toast(j.error||'Error','bd'); else toast('Listo','okk'); vistaAjustes(); }).catch(function(e){ toast(e.message,'bd'); }); }

/* ============ inicio ============ */
fetch('/api/estado').then(function(r){return r.json();}).then(function(j){ INFO=j; if(TOKEN) entrar(); else authView(); }).catch(function(){ authView(); });
})();
</script></body></html>
'@

$global:htmlVendedor = @'
<!DOCTYPE html>
<html lang="es"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1,maximum-scale=1,user-scalable=no">
<meta name="theme-color" content="#1e2a3d">
<meta name="color-scheme" content="light dark">
<link rel="manifest" href="/manifest.json">
<meta name="apple-mobile-web-app-title" content="Vendedor">
<meta name="application-name" content="Vendedor">
<script>
document.addEventListener('focusin',function(e){ var t=e.target; if(t&&t.tagName==='INPUT'&&t.type!=='password'&&t.getAttribute('autocomplete')!=='off'){ t.setAttribute('autocomplete','off'); t.setAttribute('name','c'+Math.random().toString(36).slice(2,9)); } },true);
(function(){
  function modo(){ try{ return localStorage.getItem('tema')||'auto'; }catch(e){ return 'auto'; } }
  function aplicar(){
    var m=modo(), osc=(m==='oscuro')||(m==='auto'&&window.matchMedia&&window.matchMedia('(prefers-color-scheme: dark)').matches);
    document.documentElement.setAttribute('data-theme',osc?'dark':'light');
  }
  aplicar();
  try{ window.matchMedia('(prefers-color-scheme: dark)').addEventListener('change',aplicar); }catch(e){}
  window.__montarTema=function(){
    var sels=document.querySelectorAll('.temasel');
    for(var i=0;i<sels.length;i++){
      var s=sels[i]; if(s.getAttribute('data-ok')) continue; s.setAttribute('data-ok','1');
      s.innerHTML='<option value="auto">Tema: Auto</option><option value="claro">Tema: Claro</option><option value="oscuro">Tema: Oscuro</option>';
      s.value=modo();
      s.onchange=function(){ try{ localStorage.setItem('tema',this.value); }catch(e){} aplicar(); var o=document.querySelectorAll('.temasel'); for(var k=0;k<o.length;k++) o[k].value=this.value; };
    }
  };
})();
</script>
<title>Vendedor</title>
<style>
:root{--bg:#0b1220;--panel:#101a2c;--card:#152238;--card2:#1a2a45;--bd:#26385a;--fg:#e8eef8;--mut:#8ea2c2;--acc:#2f7cf6;--acc2:#1f63d6;--btn:#1d2d4a;--gbg:rgba(34,197,94,.16);--gfg:#4ade80;--rbg:rgba(239,68,68,.16);--rfg:#f87171;--wbg:rgba(245,158,11,.16);--wfg:#fbbf24;color-scheme:dark}
[data-theme=light]{--bg:#eef3fa;--panel:#ffffff;--card:#ffffff;--card2:#f3f7fd;--bd:#d8e2f0;--fg:#0f1d33;--mut:#5b6f8f;--acc:#2563eb;--acc2:#1d4ed8;--btn:#e5ecf7;--gbg:#dcfce7;--gfg:#15803d;--rbg:#fee2e2;--rfg:#b91c1c;--wbg:#fef3c7;--wfg:#92400e;color-scheme:light}
*{box-sizing:border-box;-webkit-tap-highlight-color:transparent}
html,body{margin:0;min-height:100%;font-family:system-ui,-apple-system,Segoe UI,Roboto,sans-serif;background:var(--bg);color:var(--fg);font-size:15px}
button{font:inherit;cursor:pointer;border:0;border-radius:10px;padding:9px 14px;background:var(--btn);color:var(--fg)}
button:active{filter:brightness(.92)}button:disabled{opacity:.5}
input,select{font:inherit;width:100%;padding:11px 12px;border:1px solid var(--bd);border-radius:10px;background:var(--card2);color:var(--fg)}
option{background:var(--card);color:var(--fg)}
.hide{display:none!important}
.mut,.muted{color:var(--mut)}
.sm{font-size:13px}
#login,#conectar{max-width:400px;margin:0 auto;padding:36px 20px}
#login h1,#conectar h1{margin:0 0 4px;font-size:26px}
#login p,#conectar p{margin:0 0 22px;color:var(--mut)}
#login label{display:block;margin:14px 0 6px;font-weight:600;font-size:14px}
.big{width:100%;padding:15px;background:var(--acc);color:#fff;font-weight:700;font-size:17px;border-radius:12px}
.big:hover{background:var(--acc2)}
.err{color:var(--rfg);margin-top:12px;min-height:20px;font-size:14px}
header.top{position:sticky;top:0;z-index:5;background:var(--panel);border-bottom:1px solid var(--bd);display:flex;align-items:center;justify-content:space-between;gap:10px;padding:10px 14px}
.brand{font-size:18px;font-weight:800;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;max-width:40%}
.brand span{color:var(--acc)}
.onl{display:flex;align-items:center;gap:7px;background:var(--gbg);color:var(--gfg);border-radius:20px;padding:6px 12px;font-weight:600;font-size:13px;white-space:nowrap}
#dot{width:8px;height:8px;border-radius:50%;background:#22c55e;display:inline-block}
#dot.off{background:#ef4444}
.who{font-weight:700;font-size:14px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;max-width:120px}
.acts{display:flex;gap:6px}
.acts button{padding:8px 12px}
#banner{background:var(--wbg);color:var(--wfg);padding:9px 14px;font-size:14px;display:none}
#banner button{margin-left:8px;padding:4px 10px}
.cols{padding:12px}
.colA,.colB{min-width:0}
.card{background:var(--card);border:1px solid var(--bd);border-radius:16px;padding:14px;margin-bottom:12px}
.card h3{margin:0 0 10px;font-size:13px;letter-spacing:.05em;text-transform:uppercase;color:var(--mut);display:flex;justify-content:space-between;align-items:center}
.tkh{display:flex;justify-content:space-between;align-items:center;margin:0 0 10px;font-size:17px;font-weight:800}
.mh{font-size:12px;color:var(--mut);text-transform:uppercase;letter-spacing:.05em;margin:4px 0 6px}
.chips{display:flex;gap:8px;flex-wrap:wrap}
.chip{padding:8px 13px;border-radius:20px;background:var(--btn);border:1px solid transparent;font-weight:600;font-size:14px}
.chip.on{background:var(--acc);color:#fff}
.srch{position:relative;margin-bottom:10px}
.srch .ico{position:absolute;left:12px;top:50%;transform:translateY(-50%);color:var(--mut);font-size:18px;pointer-events:none}
.srch input{padding-left:38px;border-radius:12px}
.cat .chips{margin:8px 0 10px}
.rec{margin:4px 0 8px}
.rec .chips{margin-top:6px}
.pgrid{display:grid;grid-template-columns:repeat(auto-fill,minmax(140px,1fr));gap:12px}
.pcard{position:relative;background:var(--card2);border:1px solid var(--bd);border-radius:14px;padding:10px;display:flex;flex-direction:column;gap:6px;cursor:pointer;user-select:none}
.pcard.agot{opacity:.55;cursor:default}
.pimg{height:112px;border-radius:10px;background:#fff;display:flex;align-items:center;justify-content:center;overflow:hidden}
.pimg img{width:100%;height:100%;object-fit:contain}
.ph{font-size:38px;font-weight:800;color:var(--acc)}
.pimg .ph{color:#8aa0c0}
.pn{font-weight:700;font-size:14px;line-height:1.2;min-height:34px}
.pb{display:flex;justify-content:space-between;align-items:center}
.pr{font-weight:800;font-size:17px;color:var(--acc)}
.addb{width:36px;height:36px;padding:0;font-size:22px;font-weight:700;border-radius:50%;background:var(--acc);color:#fff}
.disp{font-size:12px;color:var(--mut)}
.disp.low{color:var(--rfg);font-weight:600}
.vacio{text-align:center;color:var(--mut);padding:22px 8px}
.li{display:flex;align-items:center;gap:10px;padding:10px 0;border-bottom:1px solid var(--bd)}
.li .t{flex:1;min-width:0}
.li .n{font-weight:700;font-size:14px;line-height:1.2}
.li .t small{color:var(--mut)}
.th{width:50px;height:50px;object-fit:cover;border-radius:10px;flex:none;background:#fff}
.th.ph{display:flex;align-items:center;justify-content:center;font-size:22px}
.step{display:flex;align-items:center;gap:6px}
.step button{width:32px;height:32px;padding:0;font-size:18px;font-weight:700;border-radius:8px}
.step span{min-width:22px;text-align:center;font-weight:700}
.step .qty{width:58px;text-align:center;padding:6px 4px}
.lt{font-weight:800;min-width:72px;text-align:right}
.totl{display:flex;justify-content:space-between;align-items:baseline;margin:14px 0 12px;font-size:15px;color:var(--mut)}
.totl b{font-size:30px;color:var(--fg);font-weight:800}
.row2{display:flex;gap:8px;margin-top:8px}
.row2 button{flex:1;padding:11px;font-weight:600}
.okb{background:var(--acc)!important;color:#fff!important}
.tcobrar{font-size:30px;font-weight:800;margin:6px 0 2px}
.eq{color:var(--mut);font-size:14px;margin-bottom:8px}
.lbl{display:block;font-weight:600;font-size:13px;color:var(--mut);margin:12px 0 6px}
.rowf{display:flex;gap:8px}
.rowf input{flex:1}
.rowf button{flex:none;padding:0 14px;font-size:20px}
.pos{color:var(--gfg);font-weight:700}
.neg{color:var(--rfg);font-weight:700}
#cambio{margin:8px 0 2px;font-size:17px}
.ped{border-bottom:1px solid var(--bd);padding:12px 0}
.ped:last-child{border-bottom:0}
.ped .h{display:flex;justify-content:space-between;align-items:center;font-weight:700}
.ped .s{font-size:14px;color:var(--mut);margin:3px 0 4px}
.ped ul{margin:6px 0;padding-left:18px;font-size:14px}
.pill{padding:2px 10px;border-radius:10px;font-size:12px;font-weight:700}
.pill.pendiente{background:var(--wbg);color:var(--wfg)}
.pill.aprobado{background:var(--gbg);color:var(--gfg)}
.pill.rechazado,.pill.cancelado{background:var(--rbg);color:var(--rfg)}
.pill.cola{background:var(--btn)}
.ped .mot{color:var(--rfg);font-size:14px}
.ped .x{margin-top:6px;padding:7px 12px;background:var(--rbg);color:var(--rfg);font-size:14px}
#hmis{cursor:pointer}
.warn{background:var(--wbg);color:var(--wfg);padding:10px 12px;border-radius:10px;margin-bottom:10px}
#cartbar{position:fixed;left:0;right:0;bottom:0;background:var(--panel);border-top:1px solid var(--bd);color:var(--fg);padding:12px 16px;display:flex;align-items:center;justify-content:space-between;gap:10px;z-index:6;cursor:pointer}
#cartbar .l{font-size:14px;color:var(--mut)}
#cartbar .r{text-align:right;font-size:22px;font-weight:800;color:var(--acc)}
#cartbar .r small{display:block;font-size:12px;font-weight:400;color:var(--mut)}
#sheet{position:fixed;inset:0;background:rgba(0,0,0,.6);z-index:20;display:flex;align-items:flex-end;justify-content:center}
#sheet .box{background:var(--panel);border:1px solid var(--bd);width:100%;max-width:560px;max-height:92%;overflow:auto;border-radius:20px 20px 0 0;padding:16px 16px 22px}
#sheet h2{margin:0 0 8px;font-size:20px}
@media (min-width:600px){#sheet{align-items:center}#sheet .box{border-radius:20px}}
.bl{display:flex;align-items:center;gap:10px;padding:8px 0;border-bottom:1px solid var(--bd)}
.bl .den{width:84px;font-size:18px;font-weight:800}
.bl .step{flex:1}
.totbig{display:flex;justify-content:space-between;font-size:20px;font-weight:800;margin:14px 0 4px}
table{width:100%;border-collapse:collapse}
th,td{padding:7px 6px;text-align:left;border-bottom:1px solid var(--bd);font-size:14px}
th{color:var(--mut);font-size:12px;text-transform:uppercase}
td.n,th.n{text-align:right}
#zoom{position:fixed;inset:0;background:rgba(0,0,0,.85);z-index:40;display:flex;align-items:center;justify-content:center}
#zoom img{max-width:94%;max-height:90%;border-radius:12px;background:#fff}
#toast{position:fixed;left:50%;transform:translateX(-50%);bottom:96px;z-index:50;max-width:92%}
#toast div{background:#1f2a3d;color:#fff;padding:11px 16px;border-radius:12px;margin-top:8px;font-size:15px;box-shadow:0 4px 14px rgba(0,0,0,.35)}
#toast .ok{background:#15803d}
#toast .bad{background:#b91c1c}
#toast .warn{background:#a16207}
#ticket-print{display:none}
@media print{
  @page{size:80mm auto;margin:3mm}
  body *{visibility:hidden}
  #ticket-print,#ticket-print *{visibility:visible}
  #ticket-print{display:block;position:absolute;left:0;top:0;width:72mm;font:12px/1.35 monospace;color:#000;background:#fff}
  #ticket-print hr{border:0;border-top:1px dashed #000;margin:4px 0}
  #ticket-print .tp-c{text-align:center}
}
#sheet .box.wide{width:min(900px,96vw);max-width:96vw;max-height:94vh;min-width:360px;min-height:260px;resize:both;overflow:auto}
#bpan{margin-top:12px;border:1px solid var(--bd);border-radius:12px;padding:10px 12px;background:var(--card2)}
#bpan .bh{display:flex;justify-content:space-between;align-items:baseline;gap:8px;margin-bottom:4px;flex-wrap:wrap}
#bpan .bl{padding:6px 0}
#bpan .totbig{font-size:17px;margin:10px 0 2px}
.split{display:block;cursor:col-resize;touch-action:none;position:relative;align-self:stretch;min-height:200px}
.split::after{content:'';position:absolute;left:4px;top:0;bottom:0;width:2px;border-radius:2px;background:var(--bd)}
.split:hover::after,.split.on::after{background:var(--acc);width:3px;left:3.5px}
#mis{max-height:280px;overflow:auto;padding-right:4px}
@media (max-width:899px){.split{display:none}.acts button{padding:7px 9px;font-size:13px}}
.bh{display:flex;justify-content:space-between;align-items:baseline;gap:8px;margin-bottom:4px;flex-wrap:wrap}
.cobroWrap{display:grid;grid-template-columns:1fr 1fr;gap:16px;align-items:start}
.cobroL,.cobroR{min-width:0}
#sheet .box.wide{max-width:900px}
.cobroR{background:var(--card2);border:1px solid var(--bd);border-radius:12px;padding:10px 12px}
.cnt .grid2{display:grid;grid-template-columns:1fr 1fr;gap:2px 12px}
.cnt .bl{padding:4px 0;gap:6px}
.cnt .bl .den{width:56px;font-size:15px}
.cnt .step button{width:28px;height:28px;font-size:15px;padding:0}
.cnt .step span{min-width:20px;font-size:14px;text-align:center}
.cnt .sb{font-size:12px;color:var(--mut);min-width:44px;text-align:right}
.cnt .totbig{font-size:16px;margin:8px 0 2px}
.cnt .row2{margin-top:6px}
.dos{display:grid;grid-template-columns:1fr 1fr;gap:16px;align-items:start;margin-top:6px}
.dos h3{margin:0 0 6px;font-size:13px;color:var(--mut);text-transform:uppercase;letter-spacing:.05em}
.li.sel{background:var(--card2);border-radius:10px;box-shadow:inset 3px 0 0 var(--acc);padding-left:8px}
.pcard.hl{outline:3px solid var(--acc);outline-offset:-1px}
@media (max-width:599px){.cobroWrap,.dos{grid-template-columns:1fr}}
#cobroM,#misM{display:none}
.srchrow .srch{flex:1;margin:0}
.metsel{margin:4px 0 8px}
.mt{margin-top:10px}
#cobroM h3{margin:0 0 8px;font-size:13px;color:var(--mut);text-transform:uppercase;letter-spacing:.05em}
#mas{position:relative}
#mas.alerta::after{content:'';position:absolute;top:5px;right:5px;width:10px;height:10px;border-radius:50%;background:#ef4444}
@media (max-width:899px){
  .cols{display:flex;flex-direction:column;padding:10px 10px 96px;gap:12px}
  .colA,.colB{display:contents}
  #cBuscar{order:1}
  #cPedido{order:2}
  #cPedido #cobrarBtn,#cPedido .row2{display:none}
  #cobroM{display:block;order:3}
  #misM{display:block;order:4}
  .solo-pc{display:none!important}
}
@media (max-width:899px){
  .cols{display:flex;flex-direction:column;padding:12px 12px 110px}
  .colB{order:1}
  .colA{order:2}
}
@media (min-width:900px){
  .cols{display:grid;grid-template-columns:var(--cA,380px) 10px minmax(0,1fr);gap:0;align-items:start;padding:16px 16px 30px;max-width:1500px;margin:0 auto}
  .colA{position:sticky;top:72px;max-height:calc(100vh - 88px);overflow:auto}
  #cartbar{display:none}
  #toast{bottom:24px}
  .pgrid{grid-template-columns:repeat(auto-fill,minmax(165px,1fr))}
}
/* ===== capa moderna (v18) ===== */
html,body{background:radial-gradient(1200px 600px at 10% -10%,rgba(47,124,246,.16),transparent 60%),radial-gradient(900px 500px at 110% 0%,rgba(34,197,94,.08),transparent 60%),var(--bg);background-attachment:fixed}
[data-theme=light] html,[data-theme=light] body{background:radial-gradient(1200px 600px at 10% -10%,rgba(37,99,235,.10),transparent 60%),var(--bg)}
::-webkit-scrollbar{width:10px;height:10px}
::-webkit-scrollbar-thumb{background:var(--bd);border-radius:10px;border:2px solid transparent;background-clip:padding-box}
::-webkit-scrollbar-track{background:transparent}
button{transition:transform .08s ease,background .15s ease,box-shadow .15s ease,filter .15s ease;box-shadow:0 1px 0 rgba(255,255,255,.04) inset}
button:hover:not(:disabled){background:color-mix(in srgb,var(--btn) 80%,var(--acc) 20%)}
button:active:not(:disabled){transform:scale(.97)}
input:focus,select:focus,textarea:focus{outline:none;border-color:var(--acc);box-shadow:0 0 0 3px color-mix(in srgb,var(--acc) 25%,transparent)}
input,select{transition:border-color .15s ease,box-shadow .15s ease}
header.top{background:color-mix(in srgb,var(--panel) 82%,transparent);backdrop-filter:blur(14px);-webkit-backdrop-filter:blur(14px);border-bottom:1px solid color-mix(in srgb,var(--bd) 70%,transparent);box-shadow:0 8px 24px -16px rgba(0,0,0,.5)}
.brand{display:flex;align-items:center;gap:8px;font-size:19px;letter-spacing:-.01em}
.brand::before{content:'';width:30px;height:30px;flex:none;border-radius:9px;background:linear-gradient(135deg,var(--acc),#7c3aed);box-shadow:0 6px 16px -6px var(--acc)}
.onl{box-shadow:0 0 0 1px color-mix(in srgb,var(--gfg) 25%,transparent) inset}
#dot{box-shadow:0 0 0 4px color-mix(in srgb,#22c55e 22%,transparent)}
.acts button{background:transparent;border:1px solid var(--bd);font-weight:600}
.acts button:hover:not(:disabled){background:var(--btn);border-color:var(--acc)}
.card{background:linear-gradient(180deg,color-mix(in srgb,var(--card) 96%,#fff 4%),var(--card));border-radius:18px;box-shadow:0 14px 40px -24px rgba(0,0,0,.6),0 1px 0 rgba(255,255,255,.03) inset;padding:16px}
.card h3{font-size:12px;letter-spacing:.08em}
.chip{background:var(--card2);border:1px solid var(--bd);padding:8px 14px}
.chip:hover{border-color:var(--acc)}
.chip.on{background:linear-gradient(135deg,var(--acc),var(--acc2));color:#fff;border-color:transparent;box-shadow:0 8px 18px -10px var(--acc)}
.srch input{background:var(--card2);border-color:var(--bd);padding-top:13px;padding-bottom:13px;font-size:15px}
.pgrid{grid-template-columns:repeat(auto-fill,minmax(150px,1fr));gap:14px}
.pcard{background:linear-gradient(180deg,var(--card2),color-mix(in srgb,var(--card2) 88%,#000 12%));border-radius:16px;padding:10px 10px 12px;transition:transform .15s ease,border-color .15s ease,box-shadow .15s ease}
.pcard:not(.agot):hover{transform:translateY(-2px);border-color:color-mix(in srgb,var(--acc) 60%,var(--bd));box-shadow:0 14px 26px -18px rgba(47,124,246,.7)}
.pcard:not(.agot):active{transform:translateY(0) scale(.98)}
.pimg{height:118px;border-radius:12px;background:#fff;box-shadow:0 1px 0 rgba(0,0,0,.06) inset}
.pn{font-size:14px;font-weight:600;color:var(--fg);min-height:36px;display:-webkit-box;-webkit-line-clamp:2;-webkit-box-orient:vertical;overflow:hidden}
.pr{font-size:16px;font-weight:800;color:var(--fg)}
.addb{background:linear-gradient(135deg,var(--acc),var(--acc2));box-shadow:0 8px 16px -8px var(--acc);width:34px;height:34px;font-size:20px}
.addb:hover:not(:disabled){background:linear-gradient(135deg,var(--acc2),var(--acc2))}
.disp{font-size:11.5px}
.li{border-bottom:1px dashed color-mix(in srgb,var(--bd) 80%,transparent);border-radius:10px;padding:10px 6px;margin:0 -6px;transition:background .15s ease}
.li:hover{background:color-mix(in srgb,var(--card2) 70%,transparent)}
.th{border-radius:12px;box-shadow:0 1px 0 rgba(0,0,0,.08)}
.step button{background:var(--card2);border:1px solid var(--bd)}
.step .qty{background:var(--card2)}
.lt{font-size:15px;color:var(--fg)}
.totl b{font-size:34px;letter-spacing:-.02em;background:linear-gradient(135deg,var(--fg),var(--acc));-webkit-background-clip:text;background-clip:text;color:transparent}
.big{background:linear-gradient(135deg,var(--acc),var(--acc2));box-shadow:0 14px 26px -14px var(--acc);border-radius:14px;letter-spacing:.01em}
.big:hover:not(:disabled){filter:brightness(1.06)}
.okb{background:linear-gradient(135deg,var(--acc),var(--acc2))!important;box-shadow:0 10px 22px -12px var(--acc)}
.tcobrar{font-size:34px;letter-spacing:-.02em}
.vacio{padding:28px 10px;border:1px dashed var(--bd);border-radius:14px}
#banner{border-radius:12px;margin:10px 12px 0;box-shadow:0 8px 20px -16px rgba(0,0,0,.5)}
.err{background:var(--rbg);border-radius:10px;padding:8px 10px}
@media (max-width:480px){.brand{max-width:none}.acts button{padding:7px 9px;font-size:14px}}

.m-only{display:none}
.lineM{display:contents}
@media (max-width:899px){
  .m-only{display:inline-flex}
  header.top{display:grid;grid-template-columns:1fr auto;grid-template-rows:auto auto;gap:6px 10px;align-items:center;justify-content:stretch}
  header.top .brand{grid-column:1;grid-row:1;max-width:none;font-size:18px;line-height:1.2;padding:0;white-space:normal}
  .brand .pos{display:none}
  .brand::before{display:none}
  #negTop::after{content:' – Tomar Pedido';font-weight:700}
  .lineM{grid-column:1;grid-row:2;display:flex;align-items:center;gap:8px;color:var(--mut)}
  .onl{background:transparent;padding:0;color:var(--mut)}
  .onl span:last-child{display:none}
  #dot{width:10px;height:10px;box-shadow:none}
  .who{max-width:none;font-weight:500;color:var(--mut);font-size:14px}
  .who::before{content:'Vendedor: '}
  #mref{width:34px;height:34px;padding:0;border-radius:50%;font-size:16px}
  .acts{display:none!important}
  .mobI{grid-column:2;grid-row:1 / span 2;display:flex;gap:8px;align-items:center}
  .ibtn{width:42px;height:42px;padding:0;font-size:18px;border-radius:12px;display:inline-flex;align-items:center;justify-content:center;background:var(--btn)}
  .ajb{width:auto;padding:0 12px;font-size:14px;font-weight:700;position:relative;white-space:nowrap}
  .ajb.alerta::after{content:'';position:absolute;top:-3px;right:-3px;width:11px;height:11px;border-radius:50%;background:#ef4444;border:2px solid var(--panel)}
  #split,#grupos,#recientes{display:none!important}
  .srch .ico{display:none}
  .srch input{padding-left:14px}
  #cPedido .tkh span:first-child{font-size:0}
  #cPedido .tkh span:first-child::after{content:'Pedido actual';font-size:15px;font-weight:700;color:var(--mut);text-transform:uppercase;letter-spacing:.06em}
  #cPedido .tkh #tkn{display:none}
  #cPedido .tkh{margin-bottom:4px}
  #cPedido .vacio,#cPedido #items:empty+.totl{font-size:15px}
  #cobroM h3,#misM h3{font-size:12px;letter-spacing:.08em;text-transform:uppercase;color:var(--mut)}
  #cobroM .tcobrar{font-size:17px;font-weight:700}
  #cobroM .eq:empty{display:none}
  #cartbar{box-shadow:0 -10px 24px -14px rgba(0,0,0,.6)}
}
@media (prefers-reduced-motion:reduce){*{transition:none!important;animation:none!important}}
</style></head><body>
<div id="login" class="hide">
  <h1 id="lneg">Vendedor</h1><p>Entra con tu usuario y tu PIN</p>
  <label>Usuario</label><select id="lvend"></select>
  <label>PIN</label><input id="lpin" type="password" inputmode="numeric" autocomplete="off" placeholder="PIN">
  <button class="big" id="lbtn">Entrar</button>
  <div class="err" id="lerr"></div>
  <div id="lsrv" class="hide" style="margin-top:14px;text-align:center"><a href="#" id="lcamb">Cambiar servidor</a></div>
  <div style="margin-top:18px;text-align:center"><select class="temasel" style="width:auto"></select></div>
</div>

<div id="conectar" class="hide">
  <h1>Vendedor</h1>
  <p>Conecta con la PC de la administradora. Escribe su IP, la que sale en la ventana del servidor (ej: 192.168.1.10:8081).</p>
  <input id="cinp" placeholder="192.168.1.10:8081" autocomplete="off" inputmode="url">
  <button class="big" id="cbtn2">Conectar</button>
  <div class="err" id="cerr"></div>
</div>

<div id="main" class="hide">
  <header class="top">
    <div class="brand"><span class="pos">POS </span><span id="negTop">Vendedor</span></div>
    <div class="lineM"><div class="onl"><span id="dot"></span><span id="tlab">Turno abierto</span></div>
    <div class="who" id="who"></div>
    <button id="mref" class="ibtn m-only" title="Actualizar">↻</button></div>
    <div class="acts"><button id="vbtn" class="solo-pc" data-a="ventas" title="F4">Mis ventas</button><button class="solo-pc" data-a="turno" title="F7">Cierre de turno</button><button id="mas" class="solo-pc">Más</button><button id="salir" class="solo-pc">Salir</button></div>
    <div class="mobI m-only"><button id="mtema" class="ibtn" title="Tema">🌙</button><button id="mavis" class="ibtn" title="Pedidos de hoy">🔔</button><button id="mset" class="ibtn ajb" title="Más opciones">⚙ Ajustes</button></div>
  </header>
  <div id="banner"></div>
  <div class="cols">
    <section class="colA">
      <div class="card" id="cPedido">
        <div class="tkh"><span>Ticket de venta</span><span class="sm mut" id="tkn"></span></div>
        <div id="items"></div>
        <div class="totl" id="totl"></div>
        <button class="big" id="cobrarBtn">Cobrar (F9)</button>
        <div class="row2"><button id="borrBtn">Borrador (F6)</button><button id="borrListBtn">Borradores (Ctrl+F6)</button></div>
      </div>
      <div id="cobroM" class="card"></div>
      <div class="card" id="misM"><h3 id="hmis"><span id="tmis">Mis pedidos de hoy</span><span id="fl">▾</span></h3><div id="mis" class="hide"></div></div>
    </section>
    <div class="split" id="split" title="Arrastra para cambiar el ancho. Doble toque para restablecer"></div>
    <section class="colB">
      <div class="card cat" id="cBuscar">
        <div class="srchrow"><div class="srch"><span class="ico">⌕</span><input id="q" placeholder="Código o nombre · Enter agrega · código cantidad o cantidad código · ↓ elegir" autocomplete="off"></div></div>
        <div class="chips" id="grupos"></div>
        <div id="recientes" class="rec"></div>
        <div id="lista"></div>
      </div>
    </section>
  </div>
  <div id="cartbar"><div class="l">Total del pedido</div><div class="r"><span id="ctot">0</span><small id="ceq"></small></div></div>
</div>
<div id="sheet" class="hide"><div class="box" id="sbox"></div></div>
<div id="zoom" class="hide"><img id="zimg" alt=""></div>
<div id="ticket-print"></div>
<div id="toast"></div>

<script>
document.addEventListener('focusin',function(e){ var t=e.target; if(t&&t.tagName==='INPUT'&&t.type!=='password'&&t.getAttribute('autocomplete')!=='off'){ t.setAttribute('autocomplete','off'); t.setAttribute('name','c'+Math.random().toString(36).slice(2,9)); } },true);
(function(){
'use strict';
var LS = window.localStorage;
var CAPN = window.Capacitor;
var IS_APP = !!(CAPN && (typeof CAPN.isNativePlatform==='function' ? CAPN.isNativePlatform() : CAPN.platform==='android'));
/* Dentro de la APK la pantalla vive en el telefono (http://localhost) y habla con la PC por su IP */
var NEEDS_SRV = IS_APP && location.hostname==='localhost' && !location.port;
function getBase(){ return NEEDS_SRV ? (LS.getItem('v_srv')||'') : ''; }
function U(p){ return getBase()+p; }
function pluginNativo(n){
  var c=window.Capacitor; if(!c) return null;
  try{
    if(typeof c.isPluginAvailable==='function' && !c.isPluginAvailable(n)) return null;
    if(c.Plugins && c.Plugins[n]) return c.Plugins[n];
    if(typeof c.registerPlugin==='function') return c.registerPlugin(n);
  }catch(e){}
  return null;
}
function $(s){ return document.querySelector(s); }
function esc(s){ return String(s==null?'':s).replace(/[&<>"']/g,function(c){return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c];}); }
function jget(k,d){ try{ var v=JSON.parse(LS.getItem(k)); return v==null?d:v; }catch(e){ return d; } }
function jset(k,v){ try{ LS.setItem(k,JSON.stringify(v)); }catch(e){} }
function uid(){ return Date.now().toString(36)+Math.random().toString(36).slice(2,10)+Math.random().toString(36).slice(2,6); }
function r2(x){ return Math.round((x+1e-9)*100)/100; }
function fmt(n){ return Number(n||0).toLocaleString('en-US',{maximumFractionDigits:2}); }
function fq(x){ return String(Math.round(x*100)/100); }
function norm(s){ return String(s||'').toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g,''); }

var S = { token: LS.getItem('v_token')||'', id: LS.getItem('v_id')||'', nombre: LS.getItem('v_nombre')||'' };
var CAT=[], IDX={}, CATV=0, METODOS=[], MONEDA='', MONEDAS=[], BILLETES={}, NEG='', PERM={};
var metodo = LS.getItem('v_metodo')||'';
var cart = jget('v_cart',{});
var cola = jget('v_cola',[]);
var reci = jget('v_reci',[]);
var MIS = [], ultEst = null, online=true, flushing=false, avisoLicT=0, desglose='', bc={};
var RECIB = '', BORR = jget('v_borr', []), COBRO_OPEN = false, BACK = null, TURNO = null;

function toast(msg,kind){
  var d=document.createElement('div'); d.className=kind||''; d.textContent=msg;
  $('#toast').appendChild(d); setTimeout(function(){ if(d.parentNode) d.parentNode.removeChild(d); },3500);
  if(kind==='ok'||kind==='bad'){ try{ if(navigator.vibrate) navigator.vibrate(kind==='ok'?80:[120,80,120]); }catch(e){} }
}
function api(path, opt){
  opt = opt || {};
  var h = {'X-Token': S.token};
  var o = {method: opt.method||'GET', headers: h};
  if(opt.body!==undefined){ h['Content-Type']='application/json'; o.body=JSON.stringify(opt.body); }
  return fetch(U(path),o).then(function(r){
    return r.text().then(function(t){
      var j=null; try{ j=JSON.parse(t); }catch(e){}
      if(r.status===403 && j && j.licencia===false){ var e0=new Error(j.error||'Licencia vencida'); e0.lic=true; throw e0; }
      if(r.status===401){ var e1=new Error('Sesion vencida'); e1.auth=true; throw e1; }
      if(r.status>=500){ var e2=new Error((j&&j.error)||'Error del servidor'); e2.retry=true; throw e2; }
      if(!j){ var e3=new Error('Respuesta invalida'); e3.retry=true; throw e3; }
      if(!r.ok){ throw new Error(j.error||('Error '+r.status)); }
      return j;
    });
  },function(){ var e=new Error('Sin conexion'); e.net=true; e.retry=true; throw e; });
}
function avisoLic(msg){ if(Date.now()-avisoLicT>60000){ avisoLicT=Date.now(); toast(msg,'bad'); } }

/* ---------------- login ---------------- */
function showLogin(msg){
  $('#main').classList.add('hide'); $('#conectar').classList.add('hide'); $('#login').classList.remove('hide');
  $('#lsrv').classList.toggle('hide',!NEEDS_SRV);
  $('#lerr').textContent = msg||'';
  fetch(U('/api/v/vendedores')).then(function(r){return r.json();}).then(function(j){
    if(j.ok===false){ $('#lerr').textContent=j.error||'No disponible'; }
    $('#lneg').textContent = j.negocio || 'Vendedor';
    var s=$('#lvend'); s.innerHTML='';
    (j.lista||[]).forEach(function(v){ var o=document.createElement('option'); o.value=v.id; o.textContent=v.nombre; s.appendChild(o); });
    if(S.id) s.value=S.id;
    if(j.ok!==false && !(j.lista||[]).length) $('#lerr').textContent='No hay vendedores creados. Pide que los creen en la PC.';
  }).catch(function(){ $('#lerr').textContent='No se pudo conectar con la PC. Revisa el WiFi.'; });
}
$('#lbtn').onclick=function(){
  var id=$('#lvend').value, pin=$('#lpin').value;
  if(!id||!pin){ $('#lerr').textContent='Elige tu usuario y escribe el PIN.'; return; }
  $('#lerr').textContent='Entrando...';
  fetch(U('/api/v/login'),{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({id:id,pin:pin})})
  .then(function(r){return r.json();}).then(function(j){
    if(!j.ok){ $('#lerr').textContent=j.error||'No se pudo entrar'; return; }
    S={token:j.token,id:id,nombre:j.nombre};
    LS.setItem('v_token',S.token); LS.setItem('v_id',S.id); LS.setItem('v_nombre',S.nombre);
    $('#lpin').value=''; iniciar();
  }).catch(function(){ $('#lerr').textContent='Sin conexion con la PC.'; });
};
$('#lpin').addEventListener('keydown',function(e){ if(e.key==='Enter') $('#lbtn').click(); });
function salir(msg){ S={token:'',id:S.id,nombre:''}; LS.removeItem('v_token'); LS.removeItem('v_nombre'); showLogin(msg); }
$('#salir').onclick=function(){
  if(cola.length && !confirm('Hay pedidos sin enviar. Si sales se quedan guardados hasta que vuelvas a entrar. ¿Salir?')) return;
  api('/api/logout',{method:'POST',body:{}}).catch(function(){}); salir('');
};

/* ---------------- catalogo y monedas ---------------- */
function met(){
  for(var i=0;i<METODOS.length;i++) if(METODOS[i].nombre===metodo) return METODOS[i];
  return METODOS[0]||{nombre:'',recargo:0,codigo:MONEDA,tasa:1,efectivo:false};
}
function tasaM(){ return met().tasa||1; }
function codM(){ return met().codigo||MONEDA; }
function pf(p){ return r2(p.precio*(1+met().recargo/100)/tasaM()); }
function pollCat(){
  return api('/api/v/catalogo?v='+CATV).then(function(j){
    online=true;
    if(!j.sinCambios){
      CATV=j.v; PERM=j.permisos||{}; METODOS=j.metodos||[]; MONEDA=j.moneda||''; MONEDAS=j.monedas||[]; BILLETES=j.billetes||{}; NEG=j.negocio||''; var nt=$('#negTop'); if(nt) nt.textContent=NEG||'Vendedor';
      if(!METODOS.some(function(m){return m.nombre===metodo;})) metodo=(METODOS[0]||{}).nombre||'';
      CAT=(j.productos||[]).map(function(a){ return {sku:a[0],nombre:a[1],precio:a[2],stock:a[3],foto:a[4]||0,grupo:a[5]||'',barras:a[6]||'',costo:a[7],k:norm(a[0]+' '+a[1]+' '+(a[6]||''))}; });
      IDX={}; CAT.forEach(function(p){ IDX[p.sku]=p; });
      var ch=false; Object.keys(cart).forEach(function(s){
        if(!IDX[s]){ delete cart[s]; ch=true; }
        else if(IDX[s].stock!==null && cart[s]>IDX[s].stock){ cart[s]=Math.max(0,IDX[s].stock); if(cart[s]<=0) delete cart[s]; ch=true; }
      });
      if(ch) saveCart();
      renderTodo();
    }
  }).catch(function(e){
    if(e.auth) return salir('Tu sesion vencio. Entra de nuevo.');
    if(e.lic){ avisoLic(e.message); return; }
    online=false;
  }).then(dot);
}
function dot(){ $('#dot').className = online?'':'off'; pintarEstadoTurno(); }
function pintarEstadoTurno(){ var l=$('#tlab'); if(l) l.textContent = (typeof RES_ABIERTO!=='undefined' && RES_ABIERTO===false) ? 'Turno cerrado' : 'Turno abierto'; }
function saveCart(){ jset('v_cart',cart); }
function saveCola(){ jset('v_cola',cola); }

/* ---------------- pantalla ---------------- */
function renderTodo(){ renderMets(); renderLista(); renderItems(); renderCobro(); renderBar(); if(!CM_OK && METODOS.length) montarCobroM(); }
function renderMets(){
  var sel=$('#metsel'); if(sel){ sel.innerHTML=METODOS.map(function(m){ return '<option value="'+esc(m.nombre)+'">'+esc(m.nombre)+(m.recargo>0?' (+'+fq(m.recargo)+'%)':(m.recargo<0?' ('+fq(m.recargo)+'%)':''))+'</option>'; }).join(''); sel.value=metodo; }
  var el=$('#mets'); if(!el) return;
  var h=''; METODOS.forEach(function(m){
    h+='<button class="chip'+(m.nombre===metodo?' on':'')+'" data-m="'+esc(m.nombre)+'">'+esc(m.nombre)+(m.codigo&&m.codigo!==MONEDA?' · '+esc(m.codigo):'')+(m.recargo>0?' (+'+fq(m.recargo)+'%)':(m.recargo<0?' ('+fq(m.recargo)+'%)':''))+'</button>';
  });
  el.innerHTML=h;
}
/* ---------------- movil: botones del encabezado ---------------- */
if($('#mref')) $('#mref').onclick=function(){ if(typeof pollCat==='function') pollCat(); if(typeof pollMis==='function') pollMis(); };
if($('#mavis')) $('#mavis').onclick=function(){ $('#mis').classList.remove('hide'); $('#fl').textContent='▴'; var c=$('#misM'); if(c&&c.scrollIntoView) c.scrollIntoView({behavior:'smooth',block:'start'}); };
if($('#mset')) $('#mset').onclick=function(){ $('#mas').click(); };
if($('#mtema')) $('#mtema').onclick=function(){ var osc=document.documentElement.getAttribute('data-theme')==='dark'; try{ localStorage.setItem('tema',osc?'claro':'oscuro'); }catch(e){} document.documentElement.setAttribute('data-theme',osc?'light':'dark'); };
if(window.matchMedia('(max-width:899px)').matches && $('#q')) $('#q').placeholder='Nombre o SKU';

/* ---------------- movil: cobro, billetes y envio dentro de la pantalla (sin ventana) ---------------- */
var MOB=window.matchMedia('(max-width:899px)'), CM_OK=false;
function montarCobroM(){
  var box=$('#cobroM'); if(!box) return;
  if(!MOB.matches){ box.innerHTML=''; CM_OK=false; return; }
  if(!METODOS.length) return;
  var nota=$('#nota')?$('#nota').value:'', cli=$('#cliente')?$('#cliente').value:'';
  var efe=!!met().efectivo;
  box.innerHTML='<h3>Cobro</h3>'+
    '<select id="metsel" class="metsel"></select>'+
    '<div class="tcobrar" id="tcobrar"></div><div class="eq" id="eq"></div>'+
    ((efe)?'<div class="rowf"><input id="recib" type="number" inputmode="decimal" step="any" placeholder="Monto recibido" value="'+esc(RECIB)+'"><button id="bill" title="Mostrar u ocultar el desglose de billetes" style="font-size:18px">💵</button></div>'+
         '<div id="cambio"></div><div id="bpan" class="cnt'+(LS.getItem('v_bill_ver')==='1'?'':' hide')+'"></div>':'')+
    '<input id="nota" class="mt" placeholder="Nota para la caja (opcional)" autocomplete="off">'+
    '<input id="cliente" class="mt" placeholder="Nombre del cliente (opcional)" autocomplete="off">'+
    '<button class="big mt" id="enviarM">Enviar pedido</button>';
  $('#cliente').value=cli; $('#nota').value=nota;
  CM_OK=true;
  renderMets();
  var ri=$('#recib'); if(ri) ri.addEventListener('input',function(){ RECIB=this.value; desglose=''; renderCambio(); });
  if(efe){ renderBilletes(); }
  renderCobro();
}
MOB.addListener(function(){ CM_OK=false; montarCobroM(); });
document.addEventListener('change',function(e){
  if(!e.target || e.target.id!=='metsel') return;
  metodo=e.target.value; LS.setItem('v_metodo',metodo); RECIB=''; desglose='';
  montarCobroM(); renderItems(); renderBar();
});
document.addEventListener('click',function(e){
  var t=e.target.closest?e.target.closest('button'):null; if(!t || !t.closest('#cobroM')) return;
  if(t.id==='enviarM'){ enviar(); return; }
  if(t.id==='exacto'){ RECIB=String(totales().t||''); var r=$('#recib'); if(r) r.value=RECIB; desglose=''; renderCambio(); return; }
  if(t.id==='bill'){ toggleVerBilletes(); return; }
  var bp=t.getAttribute('data-bp'), bm=t.getAttribute('data-bm');
  if(bp!==null){ bc[bp]=(bc[bp]||0)+1; renderBilletes(); alCambiarContador(); return; }
  if(bm!==null){ if(bc[bm]>0) bc[bm]-=1; if(!bc[bm]) delete bc[bm]; renderBilletes(); alCambiarContador(); return; }
  if(t.id==='bclr'){ bc={}; renderBilletes(); alCambiarContador(); return; }
});
document.addEventListener('input',function(e){
  if(e.target.getAttribute && e.target.getAttribute('data-bn')!==null && e.target.closest('#cobroM')) cambiarCuenta(e.target);
});

function buscar(q){
  var out=[];
  for(var i=0;i<CAT.length && out.length<60;i++){
    var p=CAT[i], ok=true;
    for(var k=0;k<q.length;k++){ if(p.k.indexOf(q[k])<0){ ok=false; break; } }
    if(ok) out.push(p);
  }
  return out;
}
var GRP='';
function gruposDe(){ var g={}; CAT.forEach(function(p){ if(p.grupo) g[p.grupo]=1; }); return Object.keys(g).sort(); }
function renderGrupos(){
  var gs=gruposDe(), el=$('#grupos'); if(!el) return;
  if(!gs.length){ el.innerHTML=''; return; }
  el.innerHTML='<button class="chip'+(GRP===''?' on':'')+'" data-grp="">Todos</button>'+gs.map(function(g){ return '<button class="chip'+(GRP===g?' on':'')+'" data-grp="'+esc(g)+'">'+esc(g)+'</button>'; }).join('');
}
function cardHtml(p){
  var agot=(p.stock!==null && p.stock<=0), low=(p.stock!==null && p.stock>0 && p.stock<=3);
  var src=U('/foto?sku='+encodeURIComponent(p.sku)+'&v='+p.foto);
  var img=p.foto>0?'<img loading="lazy" data-z="'+src+'" src="'+src+'">':'<span class="ph">'+esc((p.nombre||'?').charAt(0).toUpperCase())+'</span>';
  var accion=agot?'<span class="disp low">Agotado</span>':'<button class="addb" data-a="add" data-s="'+esc(p.sku)+'">+</button>';
  return '<div class="pcard'+(agot?' agot':'')+'"'+(agot?'':' data-a="add" data-s="'+esc(p.sku)+'"')+'>'+
    '<div class="pimg">'+img+'</div><div class="pn">'+esc(p.nombre)+'</div>'+
    '<div class="pb"><span class="pr">'+fmt(pf(p))+'</span>'+accion+'</div>'+
    (PERM.costos&&p.costo!=null?'<div class="disp">Costo: '+fmt(p.costo)+'</div>':'')+
    (p.stock===null?'':'<div class="disp'+(low?' low':'')+'">'+(low?'⚠ ':'')+'Disp: '+fq(p.stock)+'</div>')+'</div>';
}
var CMODO='cobro', LINEA=-1, HIL=-1, VIS=[];
function parseQ(t){ var s=String(t||'').trim(), m=s.match(/^(\d+(?:[.,]\d+)?)\s*\*\s*(.*)$/); return m?{cant:(parseFloat(m[1].replace(',','.'))||1),q:m[2].trim()}:{cant:1,q:s}; }
function marcarHil(){
  var sku=VIS[HIL];
  document.querySelectorAll('#lista .pcard').forEach(function(c){ c.classList.toggle('hl', !!sku && c.getAttribute('data-s')===sku); });
  var c=document.querySelector('#lista .pcard.hl'); if(c&&c.scrollIntoView) c.scrollIntoView({block:'nearest'});
}
function renderLista(){
  var raw=norm(parseQ($('#q').value).q).split(/\s+/).filter(Boolean);
  if(window.matchMedia('(max-width:899px)').matches && !raw.length){ $('#lista').innerHTML=''; VIS=[]; HIL=-1; $('#recientes').classList.add('hide'); $('#grupos').innerHTML=''; return; }
  var vis=reci.filter(function(s){return IDX[s];}).slice(0,4);
  var rc=$('#recientes');
  rc.classList.toggle('hide', raw.length>0 || !vis.length);
  rc.innerHTML=vis.length?'<div class="mut sm">Agregados hace poco</div><div class="chips">'+vis.map(function(s){ var p=IDX[s]; return '<button class="chip" data-a="add" data-s="'+esc(s)+'">'+esc(p.nombre)+' · '+fmt(pf(p))+'</button>'; }).join('')+'</div>':'';
  renderGrupos();
  if(!CAT.length){ VIS=[]; $('#lista').innerHTML='<div class="vacio">Cargando catálogo...</div>'; return; }
  var base=raw.length?buscar(raw):CAT.filter(function(p){ return !GRP || p.grupo===GRP; });
  if(raw.length && GRP) base=base.filter(function(p){ return p.grupo===GRP; });
  if(!base.length){ VIS=[]; HIL=-1; $('#lista').innerHTML='<div class="vacio">No se encontró nada</div>'; return; }
  var mostrar=raw.length?base:base.slice(0,120);
  VIS=mostrar.filter(function(p){ return !(p.stock!==null && p.stock<=0); }).map(function(p){ return p.sku; });
  if(HIL>=VIS.length) HIL=VIS.length-1;
  $('#lista').innerHTML='<div class="pgrid">'+mostrar.map(cardHtml).join('')+'</div>'+((!raw.length && base.length>120)?'<div class="mut sm" style="margin-top:8px">Mostrando 120 de '+base.length+'. Escribe para buscar.</div>':'');
  marcarHil();
}
var qT=null;
$('#q').addEventListener('input',function(){ HIL=-1; clearTimeout(qT); qT=setTimeout(renderLista,120); });
$('#q').addEventListener('keydown',function(e){
  var hay=$('#q').value.trim()!=='';
  if((e.key==='ArrowDown'||e.key==='ArrowUp') && hay){
    e.preventDefault();
    if(!VIS.length) return;
    HIL = e.key==='ArrowDown' ? Math.min(VIS.length-1, HIL+1) : Math.max(0, HIL-1);
    marcarHil(); return;
  }
  if(e.key==='Escape'){ if(hay){ e.preventDefault(); $('#q').value=''; HIL=-1; renderLista(); } return; }
  if(e.key!=='Enter') return;
  e.preventDefault();
  var pq=parseQ($('#q').value), v=pq.q, p=null;
  if(HIL>=0 && VIS[HIL]) p=IDX[VIS[HIL]];
  else if(v && !IDX[v]){
    var mq=v.match(/^(.+?)\s+(\d+(?:[.,]\d+)?)$/);
    if(mq){ var pr1=resolverUno(mq[1].trim()); if(pr1){ p=pr1; pq={cant:parseFloat(mq[2].replace(',','.'))||1}; v=mq[1].trim(); } }
    if(!p){ var ml=v.match(/^(\d+(?:[.,]\d+)?)\s+(.+)$/); if(ml){ var pr2=resolverUno(ml[2].trim()); if(pr2){ p=pr2; pq={cant:parseFloat(ml[1].replace(',','.'))||1}; v=ml[2].trim(); } } }
  }
  if(p){}
  else if(v){
    p=IDX[v]||null;
    if(!p){
      var res=buscar(norm(v).split(/\s+/).filter(Boolean));
      if(res.length===1) p=res[0];
      else if(res.length>1){ toast(res.length+' coincidencias: usa la flecha ↓ para elegir','warn'); return; }
    }
  }
  if(!p){ if(v) toast('No encontré "'+v+'"','warn'); return; }
  addItem(p.sku,pq.cant);
  $('#q').value=''; HIL=-1; renderLista(); toast('Agregado: '+p.nombre,'ok');
});
function resolverUno(t){
  if(IDX[t]) return IDX[t];
  var r=buscar(norm(t).split(/\s+/).filter(Boolean));
  return r.length===1?r[0]:null;
}
function addItem(sku,d){
  var p=IDX[sku]; if(!p) return;
  var c=Math.round(((cart[sku]||0)+d)*100)/100;
  if(c<=0){ delete cart[sku]; }
  else {
    if(p.stock!==null && c>p.stock){ toast('Solo quedan '+fq(Math.max(0,p.stock))+' de este producto','warn'); c=Math.max(0,p.stock); }
    if(c<=0) delete cart[sku]; else cart[sku]=c;
  }
  if(d>0 && cart[sku]){ reci=reci.filter(function(s){return s!==sku;}); reci.unshift(sku); reci=reci.slice(0,6); jset('v_reci',reci); }
  saveCart(); renderItems(); renderCobro(); renderBar();
  if(d>0 && $('#q').value.trim()===''){ renderLista(); }
}
function totales(){ var t=0,n=0; Object.keys(cart).forEach(function(s){ var p=IDX[s]; if(!p) return; t+=r2(pf(p)*cart[s]); n+=1; }); return {t:r2(t),n:n}; }
function equivalentes(t){
  var base=t*tasaM(), cod=codM(), out=[];
  [{codigo:MONEDA,tasa:1}].concat(MONEDAS).forEach(function(c){ if(c.codigo===cod||!c.tasa) return; out.push('≈ '+fmt(r2(base/c.tasa))+' '+c.codigo); });
  return out;
}
function lineasSkus(){ return Object.keys(cart).filter(function(s){return IDX[s];}); }
function lineaSel(){ var ls=lineasSkus(); return (LINEA>=0&&LINEA<ls.length)?ls[LINEA]:null; }
function moverLinea(d){
  var ls=lineasSkus(); if(!ls.length){ LINEA=-1; return; }
  if(LINEA<0) LINEA = d>0 ? 0 : ls.length-1; else LINEA=Math.max(0,Math.min(ls.length-1,LINEA+d));
  renderItems();
  var el=document.querySelector('#items .li.sel'); if(el&&el.scrollIntoView) el.scrollIntoView({block:'nearest'});
}
function renderItems(){
  var skus=lineasSkus(), h='';
  if(LINEA>=skus.length) LINEA=skus.length-1;
  var tk=$('#tkn'); if(tk) tk.textContent=skus.length?(skus.length+(skus.length===1?' producto':' productos')):'';
  if(!skus.length){ LINEA=-1; $('#items').innerHTML='<div class="vacio">Ticket vacío. Toca un producto o escribe su código.</div>'; $('#totl').innerHTML=''; return; }
  skus.forEach(function(s,i){
    var p=IDX[s];
    var img=p.foto>0?'<img class="th" src="'+U('/foto?sku='+encodeURIComponent(s)+'&v='+p.foto)+'">':'<span class="th ph">'+esc((p.nombre||'?').charAt(0).toUpperCase())+'</span>';
    h+='<div class="li'+(i===LINEA?' sel':'')+'">'+img+'<div class="t"><div class="n">'+esc(p.nombre)+'</div><small>'+fmt(pf(p))+' '+esc(codM())+' c/u</small></div>'+
       '<div class="step"><button data-a="sub" data-s="'+esc(s)+'">−</button><input class="qty" type="number" inputmode="decimal" step="any" min="0" value="'+fq(cart[s])+'" data-q="'+esc(s)+'"><button class="add" data-a="add" data-s="'+esc(s)+'">+</button></div>'+
       '<div class="lt">'+fmt(r2(pf(p)*cart[s]))+' </div></div>';
  });
  $('#items').innerHTML=h;
  $('#totl').innerHTML='<span>Total</span><b>'+fmt(totales().t)+' '+esc(codM())+'</b>';
}
function renderCobro(){
  var el=$('#tcobrar'); if(!el) return;
  var x=totales();
  el.innerHTML='Total a cobrar: <b>'+fmt(x.t)+' '+esc(codM())+'</b>';
  var aviso='';
  if(codM()===MONEDA && (MONEDAS||[]).some(function(c){ return String(c.codigo).toUpperCase()===String(met().nombre).toUpperCase(); }))
    aviso='<div class="mut" style="font-size:13px;color:#f5b041">Este método cobra en '+esc(MONEDA)+'. Para cobrar en '+esc(met().nombre)+' la administradora debe poner "Cobra en" = '+esc(met().nombre)+' en Ajustes.</div>';
  $('#eq').innerHTML=(x.t>0?esc(equivalentes(x.t).join(' · ')):'')+aviso;
  if($('#cambio')) renderCambio();
}
function recibidoNum(){ var v=parseFloat(String(RECIB).replace(',','.')); return isNaN(v)?0:v; }
function darCambio(d){
  var dens=(BILLETES[codM()]||[]).slice().sort(function(a,b){return b-a;}), r=Math.round(d*100), partes=[];
  dens.forEach(function(b){ var bb=Math.round(b*100); if(bb<=0) return; var n=Math.floor(r/bb); if(n>0){ partes.push(n+'×'+fq(b)); r-=n*bb; } });
  if(r>0) partes.push('resto '+fmt(r/100));
  return partes.length?'<div class="mut" style="font-size:14px">Dar: '+partes.join(' + ')+'</div>':'';
}
function renderCambio(){
  var el=$('#cambio'); if(!el) return;
  var v=recibidoNum(), x=totales();
  if(!(v>0)){ el.innerHTML=''; return; }
  var d=r2(v-x.t);
  if(d<0) el.innerHTML='<span class="neg">Falta: '+fmt(-d)+' '+esc(codM())+'</span>';
  else el.innerHTML='<span class="pos">Cambio a devolver: <b>'+fmt(d)+' '+esc(codM())+'</b></span>'+darCambio(d);
}
function renderBar(){
  var x=totales();
  $('#ctot').textContent=fmt(x.t)+' '+codM();
  $('#ceq').textContent=x.t>0?equivalentes(x.t).join(' · '):'';
}
$('#cobrarBtn').onclick=function(){ abrirCobro(); };
$('#borrBtn').onclick=function(){ guardarBorrador(); };
$('#borrListBtn').onclick=function(){ abrirBorradores(); };
$('#cartbar').onclick=function(){ var el=($('#cobroM')&&$('#cobroM').firstChild)?$('#cobroM'):$('#cPedido'); if(el&&el.scrollIntoView) el.scrollIntoView({behavior:'smooth',block:'start'}); };

document.addEventListener('click',function(e){
  var t=e.target, g=function(a){ return t.getAttribute&&t.getAttribute(a); };
  var z=g('data-z'); if(z){ $('#zimg').src=z; $('#zoom').classList.remove('hide'); return; }
  if(t.id==='zoom'||t.id==='zimg'){ $('#zoom').classList.add('hide'); return; }
  var gr=t.closest?t.closest('[data-grp]'):null; if(gr){ GRP=gr.getAttribute('data-grp')||''; renderLista(); return; }
  var bm=t.closest?t.closest('[data-m]'):null;
  if(bm){ metodo=bm.getAttribute('data-m'); LS.setItem('v_metodo',metodo); RECIB=''; desglose=''; renderTodo(); if(COBRO_OPEN) abrirCobro(); return; }
  var b=t.closest?t.closest('[data-a]'):null; if(!b) return;
  var a=b.getAttribute('data-a'), s=b.getAttribute('data-s');
  if(a==='add') addItem(s,1); else if(a==='sub') addItem(s,-1);
  else if(a==='anular') anular(parseInt(s,10));
  else if(a==='ventas') abrirVentas();
  else if(a==='turno') abrirTurno();
});
document.addEventListener('change',function(e){
  var s=e.target.getAttribute&&e.target.getAttribute('data-q'); if(s===null||s===undefined) return;
  var p=IDX[s]; if(!p) return;
  var v=parseFloat(String(e.target.value).replace(',','.'));
  if(isNaN(v)||v<=0){ delete cart[s]; }
  else { if(p.stock!==null && v>p.stock){ toast('Solo quedan '+fq(Math.max(0,p.stock)),'warn'); v=Math.max(0,p.stock); } if(v<=0) delete cart[s]; else cart[s]=Math.round(v*100)/100; }
  saveCart(); renderItems(); renderCobro(); renderBar();
});

/* ---------------- billetes por denominacion ---------------- */
/* El cuadro de cobro y el de cierre se pueden agrandar o achicar; el tamaño que dejas queda guardado */
function abrirSheet(ancho){
  var b=$('#sbox'), t=ancho?jget('v_caja_tam',null):null, vis=LS.getItem('v_bill_ver')!=='0';
  b.classList.toggle('wide',!!ancho);
  b.style.width=(t&&t.w)?t.w+'px':''; b.style.height=(t&&t.h&&vis)?t.h+'px':'';
  $('#sheet').classList.remove('hide');
}
var CAJA_RES=false;
$('#sbox').addEventListener('pointerdown',function(e){
  var b=this; if(!b.classList.contains('wide')) return;
  var r=b.getBoundingClientRect(); CAJA_RES=(e.clientX>r.right-24 && e.clientY>r.bottom-24);
});
document.addEventListener('pointerup',function(){
  if(!CAJA_RES) return; CAJA_RES=false;
  var b=$('#sbox'), vis=LS.getItem('v_bill_ver')!=='0', prev=jget('v_caja_tam',{}) || {};
  jset('v_caja_tam',{w:b.offsetWidth,h:vis?b.offsetHeight:(prev.h||0)});
  b.style.width=b.offsetWidth+'px'; if(vis) b.style.height=b.offsetHeight+'px';
});
/* Comprobante para la impresora (en la PC se imprime desde el navegador) */
function imprimirComprobante(d){
  var el=$('#ticket-print'); if(!el) return;
  el.innerHTML='<div class="tp-c"><b>'+esc(NEG||'')+'</b></div>'+
    '<div>'+esc(new Date().toLocaleString('es-CU'))+'</div>'+
    '<div>Vendedor: '+esc(d.vend||'')+'</div>'+(d.cliente?'<div>Cliente: '+esc(d.cliente)+'</div>':'')+
    '<hr>'+d.items.map(function(i){ return '<div>'+fq(i.cant)+' x '+esc(i.nombre)+'<span style="float:right">'+fmt(i.sub)+'</span></div>'; }).join('')+
    '<hr><div><b>Total<span style="float:right">'+fmt(d.total)+' '+esc(d.moneda)+'</span></b></div>'+
    '<div>Pago: '+esc(d.metodo)+'</div>'+
    (d.recibido>0?'<div>Recibido<span style="float:right">'+fmt(d.recibido)+'</span></div><div>Cambio<span style="float:right">'+fmt(r2(d.recibido-d.total))+'</span></div>':'')+
    '<div class="tp-c" style="margin-top:6px">¡Gracias por su compra!</div>';
  window.print();
}
function toggleVerBilletes(){
  var p=$('#bpan'); if(!p) return;
  var oculto=p.classList.toggle('hide');
  LS.setItem('v_bill_ver', oculto?'0':'1');
  var b=$('#sbox'), t=jget('v_caja_tam',null);
  b.style.height=(!oculto && t && t.h)?t.h+'px':'';
}
function cambiarCuenta(inp){
  var d=inp.getAttribute('data-bn'), n=Math.max(0,Math.floor(parseFloat(String(inp.value).replace(',','.'))||0));
  if(n>0) bc[d]=n; else delete bc[d];
  var fila=inp.closest('.bl'); if(fila){ var sb=fila.querySelector('.sb'); if(sb) sb.textContent=n?fmt(n*parseFloat(d)):''; }
  var te=$('#tbtot'); if(te) te.textContent=fmt(totalBilletes());
  alCambiarContador();
}
function cerrarSheet(){
  $('#sheet').classList.add('hide'); COBRO_OPEN=false; BACK=null; CMODO='cobro';
  if(window.innerWidth>=900) setTimeout(function(){ var q=$('#q'); if(q&&q.focus) q.focus(); },30);
}
$('#sheet').addEventListener('click',function(e){ if(e.target.id==='sheet') cerrarSheet(); });
/* El contador de billetes se abre DENTRO del cartel de cobro, debajo del cambio (sin ventana nueva) */
function toggleBilletes(){
  var p=$('#bpan'); if(!p) return;
  if(!p.classList.contains('hide')){ p.classList.add('hide'); return; }
  if(!(BILLETES[codM()]||[]).length){ toast('No hay billetes configurados para '+codM(),'warn'); return; }
  bc={}; renderBilletes(); p.classList.remove('hide');
}
function monedaCnt(){ return (CMODO==='turno'||CMODO==='apertura') ? ((TURNO&&TURNO.monedaBase)||MONEDA) : codM(); }
function densOrden(){ return (BILLETES[monedaCnt()]||[]).slice().sort(function(a,b){return b-a;}); }
function totalBilletes(){ var t=0; Object.keys(bc).forEach(function(k){ t+=parseFloat(k)*bc[k]; }); return r2(t); }
function textoDesglose(){ var p=[]; densOrden().forEach(function(d){ if(bc[d]) p.push(bc[d]+'×'+fq(d)); }); return p.join(' + '); }
function renderBilletes(){
  var el=(CMODO==='turno'||CMODO==='apertura')?$('#tbil'):$('#bpan'); if(!el) return;
  var dens=densOrden(), tot=totalBilletes();
  if(!dens.length){ el.innerHTML='<div class="muted">No hay billetes configurados para '+esc(monedaCnt())+'</div>'; return; }
  var h='<div class="bh"><b>Billetes · '+esc(monedaCnt())+'</b><span class="mut sm">+ / − por billete</span></div><div class="grid2">';
  dens.forEach(function(d){
    var n=bc[d]||0;
    h+='<div class="bl"><div class="den">'+fq(d)+'</div><div class="step"><button data-bm="'+d+'">−</button><input class="cin" type="number" inputmode="numeric" min="0" step="1" value="'+n+'" data-bn="'+d+'" title="Cantidad de billetes de '+fq(d)+'"><button class="add" data-bp="'+d+'">+</button></div><div class="sb">'+(n?fmt(n*d):'')+'</div></div>';
  });
  h+='</div><div class="totbig"><span>'+(CMODO==='turno'?'Total efectivo contado':'Total recibido')+'</span><span id="tbtot">'+fmt(tot)+'</span></div>'+
     '<div class="row2"><button id="bclr">Limpiar</button></div>';
  el.innerHTML=h;
}
/* En el cobro, lo que cuentan los billetes pasa solo al campo "Dinero que entrega el cliente" */
function alCambiarContador(){
  if(CMODO==='apertura') return;
  if(CMODO==='turno'||CMODO==='apertura'){ if(CMODO==='turno') pintarDiferenciasTurno(); return; }
  var tot=totalBilletes();
  RECIB=tot>0?String(tot):'';
  desglose=tot>0?textoDesglose():'';
  var ri=$('#recib'); if(ri) ri.value=RECIB;
  renderCambio();
}
$('#sbox').addEventListener('click',function(e){
  var t=e.target, bp=t.getAttribute('data-bp'), bm=t.getAttribute('data-bm');
  if(bp!==null){ bc[bp]=(bc[bp]||0)+1; renderBilletes(); alCambiarContador(); return; }
  if(bm!==null){ if(bc[bm]>0) bc[bm]-=1; if(!bc[bm]) delete bc[bm]; renderBilletes(); alCambiarContador(); return; }
  if(t.id==='bclr'){ bc={}; renderBilletes(); alCambiarContador(); return; }
  if(t.id==='bok'){
    var tot=totalBilletes();
    if(tot>0){ RECIB=String(tot); desglose=textoDesglose(); } 
    var ri0=$('#recib'); if(ri0) ri0.value=RECIB;
    var bp0=$('#bpan'); if(bp0) bp0.classList.add('hide');
    renderCambio();
    return;
  }
});

/* ---------------- envio con cola ---------------- */
function enviar(){
  var items=Object.keys(cart).filter(function(s){return IDX[s];}).map(function(s){ return {sku:s,cant:cart[s]}; });
  if(!items.length){ toast('Agrega productos al pedido','warn'); return; }
  var x=totales(), m=met(), recibido=0, dg='';
  if(m.efectivo){
    var rv=recibidoNum();
    if(rv>0){ if(r2(rv)<x.t){ toast('El monto recibido no alcanza: falta '+fmt(r2(x.t-rv)),'bad'); return; } recibido=r2(rv); dg=desglose; }
  }
  var nEl=$('#nota'), cEl=$('#cliente');
  cola.push({cid:uid(),metodo:m.nombre,items:items,recibido:recibido,desglose:dg,nota:nEl?nEl.value.trim():'',cliente:cEl?cEl.value.trim():'',ts:Date.now()}); saveCola();
  var ck=$('#imprimir');
  if(ck && ck.checked){
    imprimirComprobante({vend:S.nombre, cliente:cEl?cEl.value.trim():'', metodo:m.nombre, moneda:codM(), total:x.t, recibido:recibido,
      items:items.map(function(i){ var p=IDX[i.sku]; return {cant:i.cant, nombre:p?p.nombre:i.sku, sub:p?r2(pf(p)*i.cant):0}; })});
  }
  cart={}; saveCart(); RECIB=''; desglose=''; cerrarSheet();
  renderItems(); renderCobro(); renderBar(); renderBanner(); montarCobroM();
  flushCola();
}
/* ---------------- cartel de cobro (F9 o boton Cobrar) ---------------- */
function abrirCobro(){
  if(!totales().n){ toast('Agrega productos al ticket','warn'); return; }
  var m=met(), efe=!!m.efectivo;
  CMODO='cobro';
  var izq='<h2>Cobrar · '+esc(m.nombre)+'</h2>'+
    '<div class="lbl">Método de pago</div><div class="chips" id="mets"></div>'+
    '<div class="tcobrar" id="tcobrar"></div><div class="eq" id="eq"></div>'+
    (efe?'<label class="lbl" id="lrec">Dinero que entrega el cliente ('+esc(codM())+')</label>'+
      '<div class="rowf"><input id="recib" type="number" inputmode="decimal" step="any" placeholder="0" value="'+esc(RECIB)+'"><button id="exacto" title="Monto exacto" style="font-size:15px">Exacto</button><button id="bill" title="Mostrar u ocultar el desglose de billetes" style="font-size:18px">💵</button></div>'+
      '<div id="cambio"></div>'
     :'<div class="mut" style="margin-top:10px">Cobro sin efectivo: se cobra el total exacto.</div>')+
    '<label class="lbl" style="display:flex;align-items:center;gap:8px;margin-top:12px;cursor:pointer"><input type="checkbox" id="imprimir" style="width:auto"'+(LS.getItem('v_imprimir')==='1'?' checked':'')+'> Imprimir comprobante</label>'+
    '<label class="lbl">Cliente (opcional, sale en el ticket)</label><input id="cliente" placeholder="Nombre del cliente" autocomplete="off">'+
    '<label class="lbl">Nota para la administradora (opcional)</label><input id="nota" placeholder="Nota (opcional)" autocomplete="off">'+
    '<div class="row2"><button id="cancelc">Cancelar</button><button class="okb" id="aceptarc">Aceptar (Enter)</button></div>';
  var der=efe?'<div class="cobroR cnt'+(LS.getItem('v_bill_ver')==='0'?' hide':'')+'" id="bpan"></div>':'';
  $('#sbox').innerHTML='<div class="cobroWrap"><div class="cobroL">'+izq+'</div>'+der+'</div>';
  COBRO_OPEN=true; BACK=null; abrirSheet(true);
  renderMets();
  var ck=$('#imprimir'); if(ck) ck.addEventListener('change',function(){ LS.setItem('v_imprimir',this.checked?'1':'0'); });
  var ri=$('#recib');
  if(ri) ri.addEventListener('input',function(){ RECIB=this.value; desglose=''; renderCambio(); });
  if(efe){ bc={}; renderBilletes(); }
  renderCobro();
  setTimeout(function(){ var f=ri||$('#aceptarc'); if(f&&f.focus) f.focus(); },50);
}
$('#sbox').addEventListener('click',function(e){
  var t=e.target.closest?e.target.closest('button'):null; if(!t) return;
  if(t.id==='aceptarc'){ enviar(); return; }
  if(t.id==='bill'){ toggleVerBilletes(); return; }
  if(t.id==='cancelc'){ cerrarSheet(); return; }
  if(t.id==='exacto'){ RECIB=String(totales().t||''); var ri=$('#recib'); if(ri) ri.value=RECIB; desglose=''; renderCambio(); return; }
  if(t.getAttribute('data-do')){ abrirDraft(t.getAttribute('data-do')); return; }
  if(t.getAttribute('data-dd')){ BORR=BORR.filter(function(x){ return x.id!==t.getAttribute('data-dd'); }); saveBorr(); abrirBorradores(); return; }
  if(t.id==='vbuscar'){ cargarVentas(); return; }
  if(t.id==='tguardar'){ guardarTurno(); return; }
  if(t.id==='aguardar'){ guardarApertura(); return; }
});
$('#sbox').addEventListener('input',function(e){
  if(e.target.getAttribute && e.target.getAttribute('data-bn')!==null){ cambiarCuenta(e.target); return; }
  if(e.target.getAttribute && (e.target.getAttribute('data-tb')!==null || e.target.getAttribute('data-td')!==null)) pintarDiferenciasTurno();
});
document.addEventListener('keydown',function(e){
  if(!S.token) return;
  var abierto=!$('#sheet').classList.contains('hide');
  var t=e.target||{}, enQ=(t.id==='q'), enCampo=(t.tagName==='INPUT'||t.tagName==='TEXTAREA'||t.tagName==='SELECT');
  if(e.key==='Escape'&&abierto){ cerrarSheet(); return; }
  if(e.key==='F9'){ e.preventDefault(); if(!abierto){ if(totales().n) abrirCobro(); else toast('Agrega productos al ticket','warn'); } return; }
  if(e.key==='F6'){ e.preventDefault(); if(abierto) return; if(e.ctrlKey) abrirBorradores(); else guardarBorrador(); return; }
  if(e.key==='F2'){ e.preventDefault(); if(!abierto){ var q=$('#q'); q.focus(); q.select(); } return; }
  if(e.key==='F4'){ e.preventDefault(); if(!abierto) abrirVentas(); return; }
  if(e.key==='F7'){ e.preventDefault(); if(!abierto) abrirTurno(); return; }
  if(e.key==='Enter'&&abierto&&COBRO_OPEN&&(t.id==='recib'||t.id==='nota'||t.id==='cliente')){ e.preventDefault(); enviar(); return; }
  if(abierto || e.defaultPrevented) return;
  /* Sin ventana abierta: si se escribe en un campo, no se tocan las teclas */
  if(enCampo && !(enQ && t.value==='')) return;
  if(e.key==='ArrowDown'){ e.preventDefault(); moverLinea(1); return; }
  if(e.key==='ArrowUp'){ e.preventDefault(); moverLinea(-1); return; }
  var sel=lineaSel();
  if(!sel) return;
  if(e.key==='+'||e.key==='Add'){ e.preventDefault(); addItem(sel,1); return; }
  if(e.key==='-'||e.key==='Subtract'){ e.preventDefault(); addItem(sel,-1); return; }
  if(e.key==='Delete'){ e.preventDefault(); delete cart[sel]; saveCart(); renderItems(); renderCobro(); renderBar(); renderLista(); return; }
});

/* ---------------- borradores (F6 guarda, Ctrl+F6 abre) ---------------- */
function saveBorr(){ jset('v_borr',BORR); }
function guardarBorrador(){
  if(!Object.keys(cart).length){ toast('El ticket está vacío','warn'); return; }
  BORR.unshift({id:uid(),ts:Date.now(),cart:cart}); saveBorr();
  cart={}; saveCart(); renderItems(); renderCobro(); renderBar(); renderLista();
  toast('Borrador guardado. Ctrl+F6 lo abre','ok');
}
function abrirBorradores(){
  var h='<h2>Borradores</h2>';
  if(!BORR.length){ h+='<div class="vacio">No hay borradores guardados</div>'; }
  else {
    h+='<div class="mut" style="font-size:14px;margin-bottom:6px">Al abrir un borrador sus productos pasan al ticket.</div>';
    BORR.forEach(function(d){
      var skus=Object.keys(d.cart).filter(function(s){return IDX[s];}), tt=0;
      skus.forEach(function(s){ tt+=r2(pf(IDX[s])*d.cart[s]); });
      var hora=new Date(d.ts).toTimeString().slice(0,5);
      h+='<div class="li"><div class="t">'+hora+' · '+skus.length+' producto(s)<small>'+fmt(r2(tt))+' '+esc(codM())+' · '+esc(skus.slice(0,3).map(function(s){return IDX[s].nombre;}).join(', '))+'</small></div>'+
         '<button class="sm" data-do="'+esc(d.id)+'">Abrir</button> <button class="sm" style="background:var(--rbg);color:var(--rfg)" data-dd="'+esc(d.id)+'">Borrar</button></div>';
    });
  }
  h+='<div class="row2"><button id="cancelc">Cerrar</button></div>';
  $('#sbox').innerHTML=h; COBRO_OPEN=false; BACK=null; abrirSheet();
}
function abrirDraft(id){
  var d=null; BORR.forEach(function(x){ if(x.id===id) d=x; });
  if(!d) return;
  Object.keys(d.cart).forEach(function(s){ addItem(s,d.cart[s]); });
  BORR=BORR.filter(function(x){ return x.id!==id; }); saveBorr();
  cerrarSheet(); toast('Borrador abierto','ok');
}

/* ---------------- mis ventas (con detalle de productos) ---------------- */
function abrirVentas(){
  $('#sbox').innerHTML='<h2>Mis ventas</h2><div class="bar"><input type="date" id="vdd" value="'+fechaHoy()+'"><span class="mut">hasta</span><input type="date" id="vdh" value="'+fechaHoy()+'"><button id="vbuscar" class="pri">Ver</button></div>'+
    '<div id="vlist"><div class="muted">Cargando...</div></div><div class="row2"><button id="cancelc">Cerrar</button></div>';
  COBRO_OPEN=false; BACK=null; abrirSheet(); cargarVentas();
}
function cargarVentas(){
  var d1=$('#vdd').value||fechaHoy(), d2=$('#vdh').value||d1;
  api('/api/v/mis-ventas?desde='+d1+'&hasta='+d2).then(function(j){
    var el=$('#vlist'); if(!el) return;
    var n=0, h='';
    (j.lista||[]).forEach(function(p){
      if(p.estado==='aprobado') n++;
      h+='<div class="ped"><div class="h"><span>#'+p.id+' · '+esc(String(p.fecha).slice(0,16))+'</span><span class="pill '+esc(p.estado)+'">'+esc(p.estado)+'</span></div>'+
         '<div class="s">'+esc(p.metodo)+' · <b>'+fmt(p.total)+' '+esc(p.moneda||MONEDA)+'</b>'+(p.cliente?' · '+esc(p.cliente):'')+'</div><ul>'+
         (p.items||[]).map(function(i){ return '<li>'+fq(i.cant)+' x '+esc(i.nombre)+' = '+fmt(i.subtotal)+'</li>'; }).join('')+'</ul>'+
         (p.motivo?'<div class="mot">'+esc(p.motivo)+'</div>':'')+(p.estado==='pendiente'?'<button class="x" data-a="anular" data-s="'+p.id+'">Anular pedido</button>':'')+'</div>';
    });
    el.innerHTML=(h||'<div class="vacio">No hay ventas en ese período</div>')+(h?'<div class="totbig"><span>Ventas aprobadas</span><span>'+n+'</span></div>':'');
  }).catch(function(e){ toast(e.message,'bad'); });
}

/* ---------------- cierre de turno por vendedor ---------------- */
function abrirTurno(){
  $('#sbox').innerHTML='<h2>Cierre de turno</h2><div class="muted">Cargando...</div>';
  COBRO_OPEN=false; BACK=null; CMODO='turno'; abrirSheet(true);
  api('/api/v/turno').then(function(j){ TURNO=j; pintarTurno(); }).catch(function(e){ toast(e.message,'bad'); cerrarSheet(); });
}
function pintarTurno(){
  var j=TURNO, base=j.monedaBase||MONEDA, ult=j.ultimos||[];
  CMODO='turno'; bc={};
  var h='<h2>Cierre de turno</h2><div class="muted" style="margin-bottom:6px">Desde: '+esc(String(j.inicio).slice(0,16))+' · Ventas aprobadas: <b>'+j.ventas+'</b>'+(j.efeInicial?' · Efectivo inicial: <b>'+fmt(j.efeInicial)+' '+esc(base)+'</b>':'')+'</div>';
  if(j.pendientes>0) h+='<div class="warn">Tienes '+j.pendientes+' pedido(s) pendiente(s). No se puede cerrar el turno hasta que la caja los revise.</div>';
  h+='<div class="dos"><div><div id="tbil" class="cnt"></div></div><div><h3>Por método de pago</h3>'+
     '<div class="muted" style="font-size:13px;margin-bottom:6px">Escribe lo que declaras por cada método. El efectivo en '+esc(base)+' sale de los billetes.</div>';
  h+='<table><tr><th>Método</th><th class="n">Esperado</th><th class="n">Declarado</th><th class="n">Dif.</th></tr>';
  j.metodos.forEach(function(m,i){
    var auto=isAutoEfe(m,base)||!m.efectivo;
    h+='<tr><td>'+esc(m.metodo)+' <span class="muted">'+esc(m.moneda)+'</span></td><td class="n">'+fmt(m.esperado)+'</td><td class="n">'+
       (auto?'<span id="td-'+i+'">'+(m.efectivo?'0':fmt(m.sistema))+'</span>':'<input type="number" min="0" step="any" placeholder="0" data-td="'+i+'" style="width:100px;text-align:right">')+
       '</td><td class="n" id="tdif-'+i+'">—</td></tr>';
  });
  h+='</table></div></div>';
  h+='<div class="row2"><button id="cancelc">Cerrar</button><button class="okb" id="tguardar">Guardar cierre</button></div>';
  h+='<details style="margin-top:8px"><summary class="mut sm">Cierres anteriores ('+ult.length+')</summary>'+
     (ult.length?ult.slice().reverse().map(function(c){ return '<div class="mut" style="font-size:14px;margin-top:4px">'+esc(String(c.hora).slice(0,16))+' · '+c.ventas+' venta(s) · efectivo contado '+fmt(c.efectivoContado)+'</div>'; }).join(''):'<div class="muted">Todavía no hay cierres</div>')+'</details>';
  $('#sbox').innerHTML=h; renderBilletes(); pintarDiferenciasTurno();
}
function isAutoEfe(m,base){ return !!m.efectivo && String(m.moneda).toUpperCase()===String(base).toUpperCase(); }
function pintarDiferenciasTurno(){
  if(!TURNO) return;
  var base=TURNO.monedaBase||MONEDA, tot=totalBilletes();
  var te=$('#tbtot'); if(te) te.textContent=fmt(tot);
  TURNO.metodos.forEach(function(m,i){
    var dec=0;
    if(isAutoEfe(m,base)){ dec=tot; var sp=$('#td-'+i); if(sp) sp.textContent=fmt(tot); }
    else if(!m.efectivo){ dec=m.sistema; }
    else { var inp=document.querySelector('[data-td="'+i+'"]'); dec=inp?(parseFloat(String(inp.value).replace(',','.'))||0):0; }
    var df=r2(dec-m.esperado), el=$('#tdif-'+i);
    if(el) el.innerHTML=(df===0?'<span>0</span>':'<span class="'+(df<0?'neg':'pos')+'">'+fmt(df)+'</span>');
  });
}
function guardarTurno(){
  if(!TURNO) return;
  if(TURNO.pendientes>0){ toast('Hay pedidos pendientes por revisar','warn'); return; }
  var bil={}, dec={};
  Object.keys(bc).forEach(function(k){ if(bc[k]>0) bil[k]=bc[k]; });
  TURNO.metodos.forEach(function(m,i){
    if(!m.efectivo){ dec[m.metodo]=m.sistema; return; }
    if(isAutoEfe(m,TURNO.monedaBase||MONEDA)) return;
    var inp=document.querySelector('[data-td="'+i+'"]');
    dec[m.metodo]=inp?(parseFloat(String(inp.value).replace(',','.'))||0):0;
  });
  if(!confirm('¿Guardar el cierre de turno? Las ventas que sigan después empiezan un turno nuevo.')) return;
  api('/api/v/cierre-turno',{method:'POST',body:{billetes:bil,declarado:dec}}).then(function(j){
    if(!j.ok){ toast(j.error||'No se pudo cerrar el turno','bad'); return; }
    var msg=j.cierre.metodos.map(function(m){ return m.metodo+': '+(m.diferencia===0?'cuadra':'dif. '+fmt(m.diferencia)); }).join(' · ');
    TURNO=null; cerrarSheet(); toast('Turno cerrado · '+msg,'ok'); setTimeout(pedirApertura,300);
  }).catch(function(e){ toast(e.message,'bad'); });
}
function restaurar(ped){
  ped.items.forEach(function(i){ if(IDX[i.sku]) cart[i.sku]=Math.round(((cart[i.sku]||0)+i.cant)*100)/100; });
  saveCart(); renderItems(); renderCobro(); renderBar();
}
function flushCola(){
  if(flushing) return Promise.resolve(); flushing=true;
  function paso(){
    if(!cola.length) return Promise.resolve();
    var ped=cola[0];
    return api('/api/v/pedido',{method:'POST',body:ped}).then(function(j){
      if(j.turno===false){ RES_ABIERTO=false; pintarEstadoTurno(); renderBanner(); toast('Tu turno está cerrado. Abre turno para enviar los pedidos en cola.','warn'); if(!AP_SHOWN){ AP_SHOWN=true; pedirApertura(); } return; }
      cola.shift(); saveCola();
      if(j.ok){ toast('Pedido #'+j.pedido.id+' enviado a la administradora','ok'); }
      else { restaurar(ped); alert(j.error||'No se pudo enviar el pedido.\nLo que armaste volvió al pedido actual.'); }
      return paso();
    },function(e){
      if(e.auth) return;
      if(e.lic){ avisoLic(e.message); return; }
      if(e.retry) return;
      cola.shift(); saveCola(); restaurar(ped); alert('No se pudo enviar: '+e.message+'\nLo que armaste volvió al pedido actual.');
      return paso();
    });
  }
  return paso().then(function(){ flushing=false; renderBanner(); pollMis(); },function(){ flushing=false; renderBanner(); });
}
function renderBanner(){
  var b=$('#banner');
  if(cola.length){ var txt=(RES_ABIERTO===false)?' — guardados, abre tu turno para enviarlos':' — se envían solos al volver la conexión'; b.style.display='block'; b.innerHTML='⏳ '+cola.length+(cola.length===1?' pedido en cola':' pedidos en cola')+txt+' <button id="breint">Reintentar</button>'; $('#breint').onclick=function(){ AP_SHOWN=false; flushCola(); }; }
  else b.style.display='none';
}

/* ---------------- mis pedidos ---------------- */
function pollMis(){
  return api('/api/v/mis-pedidos').then(function(j){
    online=true; MIS=j.lista||[]; RESUMEN=j.resumen||[]; RES_ABIERTO=(j.abierto!==false);
    if(RES_ABIERTO!==false) AP_SHOWN=false;
    if(RES_ABIERTO===false && !AP_SHOWN && $('#sheet').classList.contains('hide')){ AP_SHOWN=true; pedirApertura(); }
    var nuevo={}; MIS.forEach(function(p){ nuevo[p.id]=p.estado; });
    if(ultEst){ MIS.forEach(function(p){
      if(ultEst[p.id]==='pendiente' && p.estado==='aprobado'){ toast('Pedido #'+p.id+' APROBADO ✓','ok'); notificar('Pedido #'+p.id+' aprobado','La administradora lo aprobó y despachó'); }
      else if(ultEst[p.id]==='pendiente' && p.estado==='rechazado'){ toast('Pedido #'+p.id+' RECHAZADO'+(p.motivo?': '+p.motivo:''),'bad'); notificar('Pedido #'+p.id+' rechazado',p.motivo||'La administradora lo rechazó'); }
    }); }
    ultEst=nuevo; renderMis();
  }).catch(function(e){ if(e.auth) salir('Tu sesion vencio. Entra de nuevo.'); else if(e.lic){ avisoLic(e.message); } else online=false; }).then(dot);
}
function renderMis(){
  var np=MIS.filter(function(p){return p.estado==='pendiente';}).length;
  var vb=$('#vbtn'); if(vb) vb.textContent='Mis ventas'+(np?' · '+np+' pend.':'');
  var mas=$('#mas'); if(mas) mas.classList.toggle('alerta', np>0 || cola.length>0);
  var ms=$('#mset'); if(ms) ms.classList.toggle('alerta', np>0 || cola.length>0);
  var tm=$('#tmis'); if(tm) tm.innerHTML='<span>Mis pedidos de hoy'+(np?' ('+np+' pendiente'+(np>1?'s':'')+')':'')+'</span>'+resumenHoy();
  var mi=$('#mis'); if(!mi) return;
  var h='';
  cola.forEach(function(c){ h+='<div class="ped"><div class="h"><span>En cola (sin enviar)</span><span class="pill cola">cola</span></div><div class="s">'+esc(c.metodo)+' · '+c.items.length+' producto(s)</div></div>'; });
  MIS.forEach(function(p){
    var li=(p.items||[]).map(function(i){ return '<li>'+fq(i.cant)+' x '+esc(i.nombre)+'</li>'; }).join('');
    h+='<div class="ped"><div class="h"><span>#'+p.id+' · '+esc(String(p.fecha).slice(11,16))+'</span><span class="pill '+esc(p.estado)+'">'+esc(p.estado)+'</span></div>'+
       '<div class="s">'+esc(p.metodo)+' · <b>'+fmt(p.total)+' '+esc(p.moneda||MONEDA)+'</b>'+(p.cliente?' · '+esc(p.cliente):'')+'</div><ul>'+li+'</ul>'+
       (p.motivo?'<div class="mot">'+esc(p.motivo)+'</div>':'')+
       (p.estado==='pendiente'?'<button class="x" data-a="anular" data-s="'+p.id+'">Anular pedido</button>':'')+'</div>';
  });
  mi.innerHTML=h||'<div class="vacio">Todavía no hay pedidos hoy</div>';
}
var hm=$('#hmis'); if(hm) hm.onclick=function(){ var m=$('#mis'); m.classList.toggle('hide'); $('#fl').textContent=m.classList.contains('hide')?'▾':'▴'; };
function anular(id){
  if(!confirm('¿Anular el pedido #'+id+'? Se devuelve el stock.')) return;
  api('/api/v/cancelar',{method:'POST',body:{id:id}}).then(function(j){
    if(j.ok) toast('Pedido #'+id+' anulado','warn'); else alert(j.error||'No se pudo anular');
    pollMis(); pollCat();
    if($('#vlist')) cargarVentas();
  }).catch(function(e){ alert(e.message); });
}

/* ---------------- conectar con la PC (solo APK) ---------------- */
function normSrv(t){
  t=String(t||'').trim(); if(!t) return '';
  var m=t.match(/^(https?:\/\/)?([^\/:\s]+)(:\d+)?/i); if(!m) return '';
  return (m[1]||'http://').toLowerCase()+m[2]+(m[3]||':8081');
}
function showConectar(msg){
  $('#main').classList.add('hide'); $('#login').classList.add('hide'); $('#conectar').classList.remove('hide');
  $('#cinp').value=(LS.getItem('v_srv')||'').replace(/^https?:\/\//,'');
  $('#cerr').textContent=msg||'';
}
$('#cbtn2').onclick=function(){
  var base=normSrv($('#cinp').value);
  if(!base){ $('#cerr').textContent='Escribe la IP de la PC.'; return; }
  $('#cerr').textContent='Probando conexión...';
  var ac=(typeof AbortController!=='undefined')?new AbortController():null;
  var to=setTimeout(function(){ if(ac) ac.abort(); },5000);
  fetch(base+'/api/estado',ac?{signal:ac.signal}:{}).then(function(r){return r.json();}).then(function(j){
    clearTimeout(to);
    if(!j||!j.ok) throw new Error('x');
    LS.setItem('v_srv',base); S.token=''; LS.removeItem('v_token'); showLogin('');
  }).catch(function(){ clearTimeout(to); $('#cerr').textContent='No se pudo conectar. Revisa que el teléfono esté en el mismo WiFi que la PC y que el servidor esté abierto.'; });
};
$('#cinp').addEventListener('keydown',function(e){ if(e.key==='Enter') $('#cbtn2').click(); });
$('#lcamb').onclick=function(e){ e.preventDefault(); showConectar(''); };

/* ---------------- avisos del telefono (APK) ---------------- */
function pedirPermisoAvisos(){
  var ln=pluginNativo('LocalNotifications'); if(!ln) return;
  try{ var p=ln.requestPermissions(); if(p&&p.catch) p.catch(function(){}); }catch(e){}
}
function notificar(t,b){
  var ln=pluginNativo('LocalNotifications'); if(!ln) return;
  try{ var p=ln.schedule({notifications:[{id:Math.floor(Math.random()*2000000000)+1,title:t,body:b}]}); if(p&&p.catch) p.catch(function(){}); }catch(e){}
}

/* ---------------- descargas (en la APK el WebView no baja archivos con <a download>) ---------------- */
function blobABase64(blob){
  return new Promise(function(res,rej){
    var fr=new FileReader();
    fr.onload=function(){ res(String(fr.result).split(',')[1]||''); };
    fr.onerror=function(){ rej(fr.error||new Error('no se pudo leer el archivo')); };
    fr.readAsDataURL(blob);
  });
}
async function guardarArchivo(blob,nombre){
  var fs=pluginNativo('Filesystem'), share=pluginNativo('Share'), fallo='';
  function cancelo(e){ return !!e && (e.name==='AbortError' || /cancel/i.test(String(e.message||e))); }
  function cancelado(){ var c=new Error('cancelado'); c.cancelo=true; return c; }
  if(fs && share){
    try{
      var datos=await blobABase64(blob);
      var r=await fs.writeFile({path:nombre,data:datos,directory:'CACHE',recursive:true});
      await share.share({title:nombre,url:r.uri,dialogTitle:'Guardar o abrir el archivo'});
      return 'compartido';
    }catch(e){ if(cancelo(e)) throw cancelado(); fallo='plugin: '+((e&&e.message)||e); }
  }
  try{
    var f=new File([blob],nombre,{type:blob.type||'application/octet-stream'});
    if(navigator.canShare && navigator.canShare({files:[f]})){ await navigator.share({files:[f],title:nombre}); return 'compartido'; }
  }catch(e){ if(cancelo(e)) throw cancelado(); }
  if(IS_APP){ var er=new Error('sin-soporte'); er.detalle='Archivos='+(fs?'si':'NO')+', Compartir='+(share?'si':'NO')+(fallo?', '+fallo:''); throw er; }
  var url=URL.createObjectURL(blob), a=document.createElement('a');
  a.href=url; a.download=nombre; document.body.appendChild(a); a.click(); a.remove();
  setTimeout(function(){ URL.revokeObjectURL(url); },8000);
  return 'descargado';
}
function descargar(que,nombre){
  toast('Preparando archivo...');
  fetch(U('/api/v/exportar?que='+que),{headers:{'X-Token':S.token}}).then(function(r){
    if(r.status===401){ salir('Tu sesion vencio. Entra de nuevo.'); throw new Error('Sesion vencida'); }
    if(!r.ok) throw new Error('No se pudo generar el archivo');
    return r.blob();
  }).then(function(bl){ return guardarArchivo(bl,nombre); }).then(function(res){
    if(res==='descargado') toast('Archivo descargado','ok');
  }).catch(function(e){
    if(e&&e.cancelo) return;
    if(e&&e.message==='sin-soporte'){ alert('Esta APK no tiene los plugins de Archivos/Compartir.\n'+(e.detalle||'')); return; }
    toast((e&&e.message)||'No se pudo descargar','bad');
  });
}
function fechaHoy(){ var d=new Date(); function p(n){return (n<10?'0':'')+n;} return d.getFullYear()+'-'+p(d.getMonth()+1)+'-'+p(d.getDate()); }
function abrirMas(){
  var fs=pluginNativo('Filesystem'), sh=pluginNativo('Share'), ln=pluginNativo('LocalNotifications');
  var h='<h2>Más opciones</h2>'+
    '<button class="big" id="mdl1" style="margin-top:10px">Descargar stock actual (Excel)</button>'+
    '<button class="big" id="mdl2" style="margin-top:10px">Descargar mis ventas de hoy (Excel)</button>'+
    (NEEDS_SRV?'<button class="big" id="msrv" style="margin-top:10px;background:var(--btn);color:var(--fg)">Cambiar servidor<br><small>'+esc(getBase())+'</small></button>':'')+
    '<div style="margin-top:16px"><select class="temasel"></select></div>'+
    (IS_APP?'<div class="mut" style="margin-top:12px;font-size:13px">Archivos: '+((fs&&sh)?'sí':'NO')+' · Avisos: '+(ln?'sí':'NO')+'</div>':'')+
    '<button class="big" id="mcer" style="margin-top:12px;background:var(--btn);color:var(--fg)">Cerrar</button>';
  $('#sbox').innerHTML=h; abrirSheet(); window.__montarTema();
  $('#mdl1').onclick=function(){ cerrarSheet(); descargar('stock','stock_'+fechaHoy()+'.xlsx'); };
  $('#mdl2').onclick=function(){ cerrarSheet(); descargar('ventas','mis_ventas_'+fechaHoy()+'.xlsx'); };
  if($('#msrv')) $('#msrv').onclick=function(){ cerrarSheet(); showConectar(''); };
  $('#mcer').onclick=cerrarSheet;
}
$('#mas').onclick=abrirMas;

/* ---------------- apertura de turno (al empezar el dia o despues de cerrar) ---------------- */
var RESUMEN=[], RES_ABIERTO=true, AP_SHOWN=false;
function pedirApertura(){
  if(CMODO==='apertura' && !$('#sheet').classList.contains('hide')) return;
  api('/api/v/turno').then(function(j){ TURNO=j; RES_ABIERTO=(j.abierto!==false); if(j.abierto) return; pintarApertura(); }).catch(function(e){ toast(e.message,'bad'); });
}
function pintarApertura(){
  var j=TURNO, base=j.monedaBase||MONEDA, otras=[];
  (j.metodos||[]).forEach(function(m){ if(m.efectivo && String(m.moneda).toUpperCase()!==String(base).toUpperCase() && otras.indexOf(m.moneda)<0) otras.push(m.moneda); });
  CMODO='apertura'; bc={}; COBRO_OPEN=false; BACK=null;
  var h='<h2>Abrir turno</h2><div class="muted" style="margin-bottom:8px">Antes de vender declara con cuánto efectivo empiezas: en '+esc(base)+', en otra moneda o mixto. Lo cobrado por transferencia u otros métodos no se declara.</div>'+
    '<div class="dos"><div><div id="tbil" class="cnt"></div></div><div><h3>Otras monedas en efectivo</h3>';
  if(!otras.length) h+='<div class="muted">No hay métodos en efectivo de otra moneda.</div>';
  otras.forEach(function(c){ h+='<div class="mut" style="margin-top:6px">'+esc(c)+'</div><input type="number" min="0" step="any" placeholder="0" data-ao="'+esc(c)+'" style="width:100%;text-align:right">'; });
  h+='</div></div><div class="row2"><button id="cancelc">Cerrar</button><button class="okb" id="aguardar">Abrir turno</button></div>';
  $('#sbox').innerHTML=h; renderBilletes(); abrirSheet(true);
}
function guardarApertura(){
  var bil={}, otras={};
  Object.keys(bc).forEach(function(k){ if(bc[k]>0) bil[k]=bc[k]; });
  document.querySelectorAll('[data-ao]').forEach(function(inp){ var v=parseFloat(String(inp.value).replace(',','.'))||0; if(v>0) otras[inp.getAttribute('data-ao')]=v; });
  if(!Object.keys(bil).length && !Object.keys(otras).length && !confirm('Vas a abrir el turno con 0 de efectivo. ¿Continuar?')) return;
  api('/api/v/abrir-turno',{method:'POST',body:{billetes:bil,otras:otras}}).then(function(j){
    if(!j.ok){ toast(j.error||'No se pudo abrir el turno','bad'); return; }
    TURNO=null; RES_ABIERTO=true; cerrarSheet(); toast('Turno abierto','ok'); pollMis(); flushCola();
  }).catch(function(e){ toast(e.message,'bad'); });
}
function resumenHoy(){
  if(RES_ABIERTO===false) return '<span style="display:block;font-weight:normal;font-size:13px;opacity:.8">Turno cerrado · abre tu turno para vender</span>';
  var h='';
  (RESUMEN||[]).forEach(function(m){ if(!m.sistema && !m.inicial) return; var v=m.efectivo?m.esperado:m.sistema; h+='<span style="display:block;font-weight:normal;font-size:13px;opacity:.85">'+esc(m.metodo)+': <b>'+fmt(v)+' '+esc(m.moneda||MONEDA)+'</b>'+(m.efectivo?' en caja':'')+'</span>'; });
  return h;
}
/* Comportamiento de aplicacion: sin seleccion de texto ni menu contextual (salvo en campos de escribir) */
(function(){
  var st=document.createElement('style');
  st.textContent='html,body{-webkit-user-select:none;user-select:none;-webkit-touch-callout:none}input,textarea,select,[contenteditable="true"],table,table *,.tw,.tw *{-webkit-user-select:text;user-select:text}';
  document.head.appendChild(st);
  function campo(t){ return !!(t && t.closest && t.closest('input,textarea,select,[contenteditable="true"],table,.tw')); }
  document.addEventListener('contextmenu',function(e){ if(!campo(e.target)) e.preventDefault(); });
  document.addEventListener('selectstart',function(e){ if(!campo(e.target)) e.preventDefault(); });
})();

/* ---------------- inicio ---------------- */
var timers=[];
function iniciar(){
  $('#login').classList.add('hide'); $('#conectar').classList.add('hide'); $('#main').classList.remove('hide');
  pedirPermisoAvisos();
  $('#who').textContent=S.nombre||'Vendedor';
  CATV=0; ultEst=null; renderTodo(); renderBanner(); renderMis();
  if(window.innerWidth>=900) setTimeout(function(){ var q=$('#q'); if(q) q.focus(); },150);
  pollCat(); pollMis(); if(cola.length) flushCola();
  timers.forEach(clearInterval); timers=[
    setInterval(function(){ if(S.token) pollCat(); },4000),
    setInterval(function(){ if(S.token) pollMis(); },5000),
    setInterval(function(){ if(S.token && cola.length && RES_ABIERTO!==false) flushCola(); },5000)
  ];
}
/* Divisor entre ticket (izquierda) y catalogo (derecha): se arrastra y se recuerda en el telefono/PC */
(function initSplit(){
  var sp=$('#split'), cols=$('.cols'); if(!sp||!cols) return;
  function aplicar(px){
    var ancho=(cols.clientWidth||window.innerWidth)-32-10;
    var lim=Math.max(300, Math.min(px, ancho-360));
    document.documentElement.style.setProperty('--cA', lim+'px');
    return lim;
  }
  var guardado=parseInt(LS.getItem('v_ancho')||'0',10);
  if(guardado>0) aplicar(guardado);
  var arrastre=false;
  sp.addEventListener('pointerdown',function(e){
    if(window.innerWidth<900) return;
    arrastre=true; sp.classList.add('on');
    try{ sp.setPointerCapture(e.pointerId); }catch(er){}
    document.body.style.userSelect='none'; e.preventDefault();
  });
  sp.addEventListener('pointermove',function(e){
    if(!arrastre) return;
    var r=cols.getBoundingClientRect();
    aplicar(e.clientX-r.left-16);
  });
  function fin(){
    if(!arrastre) return;
    arrastre=false; sp.classList.remove('on'); document.body.style.userSelect='';
    var w=parseInt(getComputedStyle(document.documentElement).getPropertyValue('--cA'),10);
    if(w>0) LS.setItem('v_ancho',String(w));
  }
  sp.addEventListener('pointerup',fin);
  sp.addEventListener('pointercancel',fin);
  sp.addEventListener('dblclick',function(){ aplicar(380); LS.removeItem('v_ancho'); });
})();
/* Para instalar el vendedor como aplicacion en la PC (Edge/Chrome): necesita un service worker */
if('serviceWorker' in navigator && !NEEDS_SRV){ navigator.serviceWorker.register('/sw.js').catch(function(){}); }
window.__montarTema();
if(NEEDS_SRV && !getBase()) showConectar(''); else if(S.token) iniciar(); else showLogin('');
})();
</script></body></html>
'@

# ------------------------------------------------------------------
# Arranque
# ------------------------------------------------------------------
Cargar-Config
Cargar-Lista $global:vendFile $global:vendedores
Cargar-Lista $global:usuFile $global:usuarios
Copiar-Conector-Incluido
Cargar-DBCfg
Cargar-Stock
Cargar-Sesiones
Cargar-Cierres
Cargar-Overrides
Cargar-Fotos
Cargar-Persistencia
$null = Cargar-Catalogo-BD
try {
    $fi0 = Get-Item -LiteralPath ([string]$global:config['excelRuta']) -ErrorAction Stop
    if ($global:catInfo['cargado']) { $global:excelFirma = [string]$fi0.LastWriteTimeUtc.Ticks + "|" + [string]$fi0.Length }
} catch {}

$global:listener = New-Object System.Net.HttpListener
$global:listener.Prefixes.Add("http://+:$($global:puerto)/")
try {
    $tm = $global:listener.TimeoutManager
    $tm.EntityBody = [TimeSpan]::FromSeconds(20)
    $tm.DrainEntityBody = [TimeSpan]::FromSeconds(10)
    $tm.HeaderWait = [TimeSpan]::FromSeconds(20)
    $tm.IdleConnection = [TimeSpan]::FromSeconds(120)
} catch {}
try {
    $global:listener.Start()
} catch {
    Write-Host ""
    Write-Host "No se pudo iniciar el servidor en el puerto $($global:puerto)."
    Write-Host "Casi siempre es porque falta ejecutarlo como Administrador (usa iniciar.bat)."
    Write-Host "Tambien puede ser que ya haya otro servidor abierto usando ese puerto."
    Write-Host "Detalle: $_"
    Start-Sleep -Seconds 20
    exit
}
if (-not $global:instalado) { try {
    $reglaNombre = "ServidorPedidos"
    Get-NetFirewallRule -DisplayName $reglaNombre -ErrorAction SilentlyContinue | Remove-NetFirewallRule -ErrorAction SilentlyContinue
    New-NetFirewallRule -DisplayName $reglaNombre -Direction Inbound -Protocol TCP -LocalPort $global:puerto -Action Allow -Profile Any -Enabled True | Out-Null
    Get-NetConnectionProfile -ErrorAction SilentlyContinue | Where-Object { $_.NetworkCategory -eq 'Public' } | Set-NetConnectionProfile -NetworkCategory Private -ErrorAction SilentlyContinue
} catch {
    Write-Host "Aviso: no se pudo abrir el Firewall automaticamente. Si los telefonos no conectan, permite el puerto $($global:puerto)."
} }
try {
    $lista = @(Get-NetIPAddress -AddressFamily IPv4 -ErrorAction SilentlyContinue | Where-Object {
        $_.IPAddress -ne "127.0.0.1" -and $_.IPAddress -notlike "169.254*" -and $_.InterfaceAlias -notmatch 'Virtual|VPN|Loopback|Hyper-V|VMware|VirtualBox|Tailscale|ZeroTier|Bluetooth|vEthernet'
    } | Sort-Object -Property @{ Expression = { if ($_.InterfaceAlias -match 'Wi-?Fi|Wireless') { 0 } else { 1 } } })
    $global:ips = @($lista | ForEach-Object { [string]$_.IPAddress })
} catch { $global:ips = @() }

Write-Host "=================================================="
Write-Host " Servidor de Pedidos (version simple) - puerto $($global:puerto)"
Write-Host " Version 43 (serializador propio)"
Write-Host "=================================================="
foreach ($i in $global:ips) { Write-Host " Vendedores -> http://$($i):$($global:puerto)/vendedor" }
Write-Host " Panel en esta PC -> http://localhost:$($global:puerto)/"
if ($global:catInfo['cargado']) { Write-Host (" Catalogo: {0} productos" -f $global:catInfo['cantidad']) }
elseif ($global:catInfo['error']) { Write-Host (" Catalogo: " + $global:catInfo['error']) }
if ($global:usuarios.Count -eq 0) { Write-Host " Primera vez: crea tu usuario en el panel (se abre solo)." }
$lic0 = Estado-Licencia
Write-Host (" Codigo de esta PC: " + $lic0['idEquipo'])
if ($lic0['modo'] -eq "licencia") { Write-Host (" Licencia activa" + $(if ($lic0['vence']) { " hasta " + $lic0['vence'] } else { " (sin vencimiento)" })) }
elseif ($lic0['modo'] -eq "prueba") { Write-Host (" PRUEBA: quedan {0} dias (termina el {1})" -f $lic0['dias'], $lic0['vence']) }
else { Write-Host (" LICENCIA VENCIDA: " + $lic0['motivo']) }
Write-Host "=================================================="
Write-Host "Deja esta ventana abierta. Para detener: Ctrl+C"
Write-Host ""

function Abrir-Panel {
    $url = "http://localhost:$($global:puerto)/"
    $cands = @(
        (Join-Path ${env:ProgramFiles(x86)} "Microsoft\Edge\Application\msedge.exe"),
        (Join-Path $env:ProgramFiles "Microsoft\Edge\Application\msedge.exe"),
        (Join-Path $env:ProgramFiles "Google\Chrome\Application\chrome.exe"),
        (Join-Path ${env:ProgramFiles(x86)} "Google\Chrome\Application\chrome.exe"),
        (Join-Path $env:LOCALAPPDATA "Google\Chrome\Application\chrome.exe")
    )
    foreach ($exe in $cands) {
        if ($exe -and (Test-Path $exe)) {
            try { Start-Process -FilePath $exe -ArgumentList @("--app=$url", "--window-size=1280,800", "--no-first-run"); return } catch {}
        }
    }
    try { Start-Process $url } catch { Write-Host "Abre $url en el navegador." }
}
Abrir-Panel

# ------------------------------------------------------------------
# Bucle principal (una peticion a la vez; todo vive en memoria, es rapido)
# ------------------------------------------------------------------
$tarea = $global:listener.GetContextAsync()
$ultimaLimpieza = Get-Date
while ($global:listener.IsListening) {
    try {
        if (-not $tarea.Wait(1500)) {
            if (((Get-Date) - $ultimaLimpieza).TotalMinutes -gt 30) {
                $ultimaLimpieza = Get-Date
                $venc = @($global:sesiones.Keys | Where-Object { [long](A-Num $global:sesiones[$_]['exp']) -lt [DateTime]::Now.Ticks })
                if ($venc.Count -gt 0) { foreach ($k in $venc) { $global:sesiones.Remove($k) }; Guardar-Sesiones }
            }
            continue
        }
        $ctx = $tarea.Result
        $tarea = $global:listener.GetContextAsync()
    } catch {
        Write-Host (" Error de red: " + $_.Exception.Message)
        Start-Sleep -Milliseconds 300
        try { $tarea = $global:listener.GetContextAsync() } catch { break }
        continue
    }
    try {
        Atender $ctx
    } catch {
        Write-Host (" Error atendiendo peticion: " + $_.Exception.Message)
        try { Json $ctx @{ ok = $false; error = "Error interno del servidor." } 500 } catch {}
    }
}
