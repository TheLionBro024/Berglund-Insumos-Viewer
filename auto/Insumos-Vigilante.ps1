# Runs in the background (started at logon by the scheduled task from Instalar.ps1).
# When a USB is plugged in, it checks that it is THE Berglund USB (volume serial
# number below) and that it has a DADOS folder. It then takes the newest folder
# inside DADOS and, if that folder was never processed before, builds the
# Excel report, prints it once and remembers the folder.
#
#   .\Insumos-Vigilante.ps1           # watch for USB plug-ins (normal use)
#   .\Insumos-Vigilante.ps1 -Prueba   # check the drives once now, save but don't print or remember

param([switch] $Prueba)

$UsbSerial = 5306171      # volume serial of the Berglund USB (Win32_Volume.SerialNumber)
$DadosName = 'DADOS'

$here    = Split-Path -Parent $MyInvocation.MyCommand.Path
$builder = Join-Path $here 'Insumos-Imprimir.ps1'
$outDir  = Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'Insumos Berglund'
$done    = Join-Path $outDir 'procesados.txt'
$log     = Join-Path $outDir 'registro.log'
New-Item -ItemType Directory -Force -Path $outDir | Out-Null

function Write-Log($msg) {
    "{0:yyyy-MM-dd HH:mm:ss}  {1}" -f (Get-Date), $msg | Add-Content -LiteralPath $log -Encoding UTF8
}

function Show-Note($title, $text, $icon = 'Info') {
    try {
        Add-Type -AssemblyName System.Windows.Forms, System.Drawing
        $n = New-Object System.Windows.Forms.NotifyIcon
        $n.Icon = [System.Drawing.SystemIcons]::Information
        $n.Visible = $true
        $n.ShowBalloonTip(8000, $title, $text, $icon)
        Start-Sleep -Seconds 9
        $n.Dispose()
    } catch { }
}

function Invoke-Check {
    foreach ($vol in Get-CimInstance Win32_Volume -Filter 'DriveType = 2') {
        if ($vol.SerialNumber -ne $UsbSerial -or -not $vol.DriveLetter) { continue }

        $dados = Join-Path ($vol.DriveLetter + '\') $DadosName
        if (-not (Test-Path -LiteralPath $dados -PathType Container)) { Write-Log "USB $($vol.DriveLetter) sin carpeta $DadosName"; continue }

        $latest = Get-ChildItem -LiteralPath $dados -Directory | Sort-Object Name | Select-Object -Last 1
        if (-not $latest) { Write-Log "$dados no tiene carpetas"; continue }

        $already = (Test-Path -LiteralPath $done) -and ((Get-Content -LiteralPath $done) -contains $latest.Name)
        if ($already -and -not $Prueba) { Write-Log "Carpeta $($latest.Name) ya procesada, nada que hacer"; continue }

        Write-Log "Procesando $($latest.FullName)"
        try {
            if ($Prueba) { $file = & $builder -Folder $latest.FullName -OutDir $outDir -NoPrint }
            else         { $file = & $builder -Folder $latest.FullName -OutDir $outDir }
            if (-not $Prueba) { Add-Content -LiteralPath $done -Value $latest.Name -Encoding UTF8 }
            Write-Log "Listo: $file$(if ($Prueba) { ' (prueba, sin imprimir)' } else { ' (impreso)' })"
            Show-Note 'Insumos Berglund' ("Informe {0} {1}" -f $(if ($Prueba) { 'guardado' } else { 'enviado a imprimir' }), (Split-Path -Leaf $file))
        } catch {
            Write-Log "ERROR con $($latest.Name): $($_.Exception.Message)"
            Show-Note 'Insumos Berglund' "No se pudo generar el informe: $($_.Exception.Message)" 'Error'
        }
    }
}

if ($Prueba) { Invoke-Check; return }

# Only one watcher at a time
$mutex = New-Object System.Threading.Mutex($false, 'Global\BerglundInsumosVigilante')
if (-not $mutex.WaitOne(0)) { return }

Write-Log 'Vigilante iniciado'
Register-CimIndicationEvent -ClassName Win32_VolumeChangeEvent -SourceIdentifier 'UsbLlega' | Out-Null
try {
    while ($true) {
        $ev = Wait-Event -SourceIdentifier 'UsbLlega'
        $type = $ev.SourceEventArgs.NewEvent.EventType
        Remove-Event -EventIdentifier $ev.EventIdentifier
        if ($type -ne 2) { continue }          # 2 = device arrival
        Start-Sleep -Seconds 3                  # let Windows finish mounting it
        Get-Event -SourceIdentifier 'UsbLlega' -ErrorAction SilentlyContinue | Remove-Event
        Invoke-Check
    }
} finally {
    Unregister-Event -SourceIdentifier 'UsbLlega' -ErrorAction SilentlyContinue
    $mutex.ReleaseMutex()
}
