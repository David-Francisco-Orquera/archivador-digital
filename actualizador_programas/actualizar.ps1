# Actualizador de doble clic para los programas portables de David.
# Lo abre actualizar.bat (doble clic) o el propio programa (botón "Buscar actualización").
#
# Qué hace, en orden, SIN dejar la instalación a medias:
#   1. Lee actualizacion.json (al lado del programa): nombre del .exe y link del zip.
#   2. Baja el zip nuevo a una carpeta temporal (3 intentos) y lo descomprime ahí.
#   3. Cierra el programa (primero amable, después a la fuerza) y TODOS sus procesos hijos.
#   4. Espera a que Windows suelte los archivos (reintenta hasta 90 s).
#   5. Aparta lo viejo en _anterior, copia lo nuevo; si algo falla, devuelve lo viejo tal cual.
#   6. Nunca toca lo que se conserva (datos, logs, y lo que diga "conservar").
#   7. Vuelve a abrir el programa y avisa.
#   Si lo abrió el programa al arrancar (-Automatico, David 2026-12-03): si algo falla no muestra el
#   cartel de error (queda en el log) y vuelve a abrir el programa como estaba, para que se siga usando.
# Origen: regla de David del 2026-11-20 (antes fallaba diciendo que el programa seguía abierto).
# IMPORTANTE: guardar este archivo como UTF-8 CON BOM (si no, PowerShell 5 rompe las tildes).
param(
    [string]$Carpeta = "",
    [int]$EsperarPid = 0,
    [switch]$SinPreguntar,
    [switch]$Silencioso,   # sin ventanas (para las pruebas automáticas)
    [switch]$NoAbrir,      # no volver a abrir el programa al terminar
    [switch]$Automatico    # lo abrió el programa al arrancar: si falla, sin cartel y reabrir lo de antes
)
$ErrorActionPreference = "Stop"
$ProgressPreference = "SilentlyContinue"
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

if (-not $Carpeta) { $Carpeta = $PSScriptRoot }
$Carpeta = (Resolve-Path $Carpeta).Path.TrimEnd("\")
$cfgRuta = Join-Path $Carpeta "actualizacion.json"

function Aviso([string]$texto, [string]$icono = "Information") {
    if ($Silencioso) { Write-Output $texto; return }
    [System.Windows.Forms.MessageBox]::Show($texto, "Actualizar", "OK", $icono) | Out-Null
}

if (-not (Test-Path $cfgRuta)) { Aviso "No encuentro actualizacion.json en`n$Carpeta" "Error"; exit 1 }
$cfg = Get-Content $cfgRuta -Raw -Encoding UTF8 | ConvertFrom-Json
$exe = $cfg.exe
$nombre = $cfg.programa
$conservar = @("datos", "logs", "actualizacion.json", "_anterior") + @($cfg.conservar | Where-Object { $_ })
$log = Join-Path $env:TEMP ("actualizar_" + ($exe -replace '\W', '') + ".log")
function Anotar([string]$t) { Add-Content -Path $log -Value ("{0:yyyy-MM-dd HH:mm:ss} {1}" -f (Get-Date), $t) -Encoding UTF8 }

# ------------------------------------------------------------------ ventanita de progreso
$form = New-Object System.Windows.Forms.Form
$form.Text = "Actualizando $nombre"
$form.Size = New-Object System.Drawing.Size(460, 140)
$form.StartPosition = "CenterScreen"
$form.FormBorderStyle = "FixedDialog"
$form.MaximizeBox = $false
$form.TopMost = $true
$etiqueta = New-Object System.Windows.Forms.Label
$etiqueta.AutoSize = $false
$etiqueta.Size = New-Object System.Drawing.Size(420, 70)
$etiqueta.Location = New-Object System.Drawing.Point(15, 15)
$etiqueta.Font = New-Object System.Drawing.Font("Segoe UI", 10)
$form.Controls.Add($etiqueta)
function Paso([string]$t) { $etiqueta.Text = $t; Anotar $t; $form.Refresh(); [System.Windows.Forms.Application]::DoEvents() }

function Reintentar([scriptblock]$accion, [int]$veces = 45, [int]$pausa = 2) {
    for ($i = 1; $i -le $veces; $i++) {
        try { & $accion; return } catch {
            if ($i -eq $veces) { throw }
            Start-Sleep -Seconds $pausa
            [System.Windows.Forms.Application]::DoEvents()
        }
    }
}

function Hijos([int]$id) {
    $r = @()
    Get-CimInstance Win32_Process -Filter "ParentProcessId=$id" -ErrorAction SilentlyContinue | ForEach-Object {
        $r += $_.ProcessId
        $r += Hijos $_.ProcessId
    }
    return $r
}

function Cerrar-Programa {
    # todo proceso que corre desde la carpeta del programa (el .exe, tesseract_portable, etc.)
    $procs = @(Get-Process -ErrorAction SilentlyContinue | Where-Object {
        try { $_.Path -and $_.Path.StartsWith($Carpeta + "\", [StringComparison]::OrdinalIgnoreCase) } catch { $false } })
    if ($EsperarPid) { $p = Get-Process -Id $EsperarPid -ErrorAction SilentlyContinue; if ($p) { $procs += $p } }
    if (-not $procs) { return }
    foreach ($p in $procs) { try { [void]$p.CloseMainWindow() } catch {} }
    for ($i = 0; $i -lt 15; $i++) {
        if (-not ($procs | Where-Object { -not $_.HasExited })) { break }
        Start-Sleep 1; [System.Windows.Forms.Application]::DoEvents()
    }
    foreach ($p in ($procs | Where-Object { -not $_.HasExited })) {
        $ids = @(Hijos $p.Id) + $p.Id
        foreach ($id in $ids) { Stop-Process -Id $id -Force -ErrorAction SilentlyContinue }
    }
    Start-Sleep 2
}

function Esperar-Libre([string]$ruta) {
    if (-not (Test-Path $ruta)) { return }
    Reintentar { $f = [IO.File]::Open($ruta, "Open", "ReadWrite", "None"); $f.Close() } 45 2
}

# Bajar sin congelar la ventanita: la descarga va por detrás y se muestra cuántos MB van.
# (Antes Windows ponía "No responde" mientras bajaban los ~100 MB, aunque la descarga seguía.)
function Bajar-Con-Avance([string]$link, [string]$destino, [long]$total) {
    $wc = New-Object System.Net.WebClient
    $wc.Headers.Add("User-Agent", "actualizador")
    try {
        $wc.DownloadFileAsync([Uri]$link, $destino)
        while ($wc.IsBusy) {
            Start-Sleep -Milliseconds 250
            $mb = 0
            try { if (Test-Path $destino) { $mb = [math]::Round((New-Object IO.FileInfo $destino).Length / 1MB) } } catch {}
            $cuanto = if ($total -gt 0) { "$mb de $([math]::Round($total / 1MB)) MB" } else { "$mb MB" }
            $etiqueta.Text = "Bajando la versión nueva...`n$cuanto (puede tardar unos minutos)"
            [System.Windows.Forms.Application]::DoEvents()
        }
        Start-Sleep -Milliseconds 300
    } finally { $wc.Dispose() }
    if (-not (Test-Path $destino)) { throw "La descarga no llegó." }
    $largo = (New-Object IO.FileInfo $destino).Length
    if ($largo -eq 0 -or ($total -gt 0 -and $largo -ne $total)) { throw "La descarga se cortó ($largo de $total bytes)." }
}

# Trabajo largo (descomprimir) por detrás, para que la ventanita siga respondiendo
function Por-Detras([scriptblock]$trabajo, [object[]]$argumentos) {
    $ps = [powershell]::Create()
    [void]$ps.AddScript($trabajo)
    foreach ($a in $argumentos) { [void]$ps.AddArgument($a) }
    $h = $ps.BeginInvoke()
    try {
        while (-not $h.IsCompleted) { Start-Sleep -Milliseconds 200; [System.Windows.Forms.Application]::DoEvents() }
        $ps.EndInvoke($h) | Out-Null
        if ($ps.HadErrors -and $ps.Streams.Error.Count) { throw $ps.Streams.Error[0].Exception }
    } finally { $ps.Dispose() }
}

# Descarga: del repositorio PRIVADO de descargas con la llave de solo lectura (cfg.repo, cfg.etiqueta,
# cfg.archivo, cfg.token), o de un link directo (cfg.zip). La llave nunca se escribe en el log.
function Bajar-Zip([string]$destino) {
    if ($cfg.repo -and $cfg.token) {
        $cab = @{ Authorization = "Bearer " + $cfg.token; Accept = "application/vnd.github+json"; "User-Agent" = "actualizador" }
        $rel = Invoke-RestMethod -Uri ("https://api.github.com/repos/{0}/releases/tags/{1}" -f $cfg.repo, $cfg.etiqueta) -Headers $cab -UseBasicParsing
        $asset = $rel.assets | Where-Object { $_.name -eq $cfg.archivo } | Select-Object -First 1
        if (-not $asset) { throw "La publicación $($cfg.etiqueta) no trae $($cfg.archivo)." }
        # GitHub responde con un salto a un link temporal: se pide sin seguirlo y se baja ese link SIN la llave
        $req = [System.Net.HttpWebRequest]::Create($asset.url)
        $req.Headers.Add("Authorization", "Bearer " + $cfg.token)
        $req.Accept = "application/octet-stream"
        $req.UserAgent = "actualizador"
        $req.AllowAutoRedirect = $false
        $resp = $req.GetResponse()
        $link = $resp.Headers["Location"]
        $resp.Close()
        if (-not $link) { throw "GitHub no dio el link de descarga." }
        Bajar-Con-Avance $link $destino ([long]$asset.size)
    } elseif ($cfg.zip) {
        Bajar-Con-Avance $cfg.zip $destino 0
    } else { throw "actualizacion.json no dice de dónde bajar." }
}

$tmp = Join-Path $env:TEMP ("actualizar_" + [guid]::NewGuid().ToString("N").Substring(0, 8))
$anterior = Join-Path $Carpeta "_anterior"
$copiados = @()
$apartados = @()
try {
    if (-not ($SinPreguntar -or $Silencioso)) {
        $r = [System.Windows.Forms.MessageBox]::Show("Se va a bajar la versión nueva de $nombre.`nEl programa se cerrará solo.`nSus datos no se tocan.`n`n¿Seguir?", "Actualizar", "YesNo", "Question")
        if ($r -ne "Yes") { exit 0 }
    }
    if (-not $Silencioso) { $form.Show() }
    New-Item -ItemType Directory -Path $tmp -Force | Out-Null
    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

    Paso "Bajando la versión nueva...`n(puede tardar unos minutos)"
    $zip = Join-Path $tmp "nuevo.zip"
    Reintentar { if (Test-Path $zip) { Remove-Item $zip -Force }; Bajar-Zip $zip } 3 5

    Paso "Descomprimiendo..."
    $nuevo = Join-Path $tmp "nuevo"
    # .NET directo: Expand-Archive falla en algunos Windows ("Cannot find an overload for ExtractToDirectory")
    Por-Detras {
        param($z, $d)
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        [System.IO.Compression.ZipFile]::ExtractToDirectory($z, $d)
    } @($zip, $nuevo)
    $exeNuevo = Get-ChildItem -Path $nuevo -Recurse -Filter $exe | Select-Object -First 1
    if (-not $exeNuevo) { throw "El zip bajado no trae $exe (¿link equivocado?)." }
    $origen = $exeNuevo.DirectoryName

    Paso "Cerrando $nombre y lo que tenga abierto..."
    Cerrar-Programa
    Paso "Esperando a que Windows suelte los archivos..."
    Esperar-Libre (Join-Path $Carpeta $exe)

    # restos de una actualización anterior que no se pudieron borrar
    if (Test-Path $anterior) { Remove-Item $anterior -Recurse -Force -ErrorAction SilentlyContinue }
    if (Test-Path $anterior) { $anterior = $anterior + "_" + (Get-Date -Format "yyyyMMddHHmmss") }
    New-Item -ItemType Directory -Path $anterior -Force | Out-Null

    Paso "Cambiando los archivos..."
    foreach ($item in Get-ChildItem -Path $origen -Force) {
        if ($conservar -contains $item.Name) { continue }
        $destino = Join-Path $Carpeta $item.Name
        if (Test-Path $destino) {
            Reintentar { Move-Item -LiteralPath $destino -Destination (Join-Path $anterior $item.Name) -Force } 30 2
            $apartados += $item.Name
        }
        Reintentar { Copy-Item -LiteralPath $item.FullName -Destination $destino -Recurse -Force } 10 2
        $copiados += $item.Name
    }
    Remove-Item $anterior -Recurse -Force -ErrorAction SilentlyContinue
    Remove-Item $tmp -Recurse -Force -ErrorAction SilentlyContinue
    $form.Close()
    Anotar "OK"
    if (-not $NoAbrir) { Start-Process -FilePath (Join-Path $Carpeta $exe) -WorkingDirectory $Carpeta }
    Aviso "$nombre quedó actualizado."
    exit 0
}
catch {
    $msg = $_.Exception.Message
    Anotar "ERROR: $msg"
    # dejar todo como estaba
    foreach ($n in $copiados) { Remove-Item -LiteralPath (Join-Path $Carpeta $n) -Recurse -Force -ErrorAction SilentlyContinue }
    foreach ($n in $apartados) {
        try { Move-Item -LiteralPath (Join-Path $anterior $n) -Destination (Join-Path $Carpeta $n) -Force } catch { Anotar "no se pudo devolver $n" }
    }
    if ((Test-Path $anterior) -and -not (Get-ChildItem $anterior -Force)) { Remove-Item $anterior -Force -ErrorAction SilentlyContinue }
    Remove-Item $tmp -Recurse -Force -ErrorAction SilentlyContinue
    $form.Close()
    # el programa se cerró para dejar actualizar: se vuelve a abrir como estaba
    $exeViejo = Join-Path $Carpeta $exe
    if ($EsperarPid -and -not $NoAbrir -and (Test-Path $exeViejo)) {
        try { Start-Process -FilePath $exeViejo -WorkingDirectory $Carpeta -ArgumentList "--sin-actualizar" } catch { Anotar "no se pudo reabrir: $($_.Exception.Message)" }
    }
    if (-not $Automatico) { Aviso "No se pudo actualizar. El programa quedó como estaba.`n`nMotivo: $msg`n`nDetalle en: $log" "Warning" }
    exit 1
}
