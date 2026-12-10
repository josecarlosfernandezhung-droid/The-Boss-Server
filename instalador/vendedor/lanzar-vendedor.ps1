# Vendedor de Pedidos (PC): muestra la pantalla del vendedor del servidor que esta en otra PC.
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()

$dir = Join-Path $env:APPDATA 'TotoVendedor'
$fIP = Join-Path $dir 'ip.txt'
if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir | Out-Null }

function Probar([string]$ip) {
  try {
    $r = Invoke-RestMethod -Uri ("http://{0}:8081/api/estado" -f $ip) -TimeoutSec 5
    return [bool]$r.ok
  } catch { return $false }
}

function Abrir-Pantalla([string]$ip) {
  $url = "http://{0}:8081/vendedor" -f $ip
  $rutas = @(
    "${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe",
    "$env:ProgramFiles\Microsoft\Edge\Application\msedge.exe",
    "${env:ProgramFiles}\Google\Chrome\Application\chrome.exe",
    "${env:ProgramFiles(x86)}\Google\Chrome\Application\chrome.exe"
  )
  foreach ($r in $rutas) { if ($r -and (Test-Path $r)) { Start-Process -FilePath $r -ArgumentList "--app=$url"; return } }
  Start-Process $url
}

$f = New-Object System.Windows.Forms.Form
$f.Text = 'Vendedor de Pedidos'
$f.Size = New-Object System.Drawing.Size(460, 220)
$f.StartPosition = 'CenterScreen'
$f.FormBorderStyle = 'FixedDialog'
$f.MaximizeBox = $false
$f.Font = New-Object System.Drawing.Font('Segoe UI', 10)

$l1 = New-Object System.Windows.Forms.Label
$l1.Text = 'IP de la PC donde está el servidor:'
$l1.Location = New-Object System.Drawing.Point(16, 16); $l1.AutoSize = $true

$tb = New-Object System.Windows.Forms.TextBox
$tb.Location = New-Object System.Drawing.Point(16, 42); $tb.Size = New-Object System.Drawing.Size(300, 26)
if (Test-Path $fIP) { $tb.Text = (Get-Content $fIP | Select-Object -First 1) }

$bc = New-Object System.Windows.Forms.Button
$bc.Text = 'Conectar'; $bc.Location = New-Object System.Drawing.Point(326, 40); $bc.Size = New-Object System.Drawing.Size(110, 30)

$st = New-Object System.Windows.Forms.Label
$st.Location = New-Object System.Drawing.Point(16, 86); $st.Size = New-Object System.Drawing.Size(420, 60)

$f.Controls.AddRange(@($l1, $tb, $bc, $st))

function Intentar {
  $ip = $tb.Text.Trim() -replace '^https?://', '' -replace ':8081.*$', '' -replace '/.*$', ''
  if ($ip -eq '') { $st.Text = 'Escribe la IP de la PC del servidor.'; return }
  $st.Text = "Probando $ip ..."; $f.Refresh()
  if (Probar $ip) {
    Set-Content -Path $fIP -Value $ip
    Abrir-Pantalla $ip
    $f.Close()
  } else {
    $st.Text = "No conecta con $ip. Revisa la IP, que la PC del servidor esté encendida y que estén en el mismo WiFi. Escribe la IP otra vez."
    $tb.SelectAll(); $tb.Focus()
  }
}

$bc.Add_Click({ Intentar })
$tb.Add_KeyDown({ if ($_.KeyCode -eq 'Enter') { Intentar } })
$f.Add_Shown({ if ($tb.Text.Trim() -ne '') { Intentar } else { $tb.Focus() } })
[void]$f.ShowDialog()
