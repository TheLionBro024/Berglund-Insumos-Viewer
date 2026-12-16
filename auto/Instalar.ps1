# Installs the USB watcher: a scheduled task that starts it hidden at every logon,
# and starts it right away. Run once:  powershell -ExecutionPolicy Bypass -File Instalar.ps1

$ErrorActionPreference = 'Stop'
$script = Join-Path (Split-Path -Parent $MyInvocation.MyCommand.Path) 'Insumos-Vigilante.ps1'
$name = 'Berglund Insumos - USB'

$action = New-ScheduledTaskAction -Execute 'conhost.exe' `
    -Argument "--headless powershell.exe -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$script`""
$trigger = New-ScheduledTaskTrigger -AtLogOn -User "$env:USERDOMAIN\$env:USERNAME"
$settings = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries `
    -ExecutionTimeLimit ([TimeSpan]::Zero) -MultipleInstances IgnoreNew -StartWhenAvailable
$principal = New-ScheduledTaskPrincipal -UserId "$env:USERDOMAIN\$env:USERNAME" -LogonType Interactive -RunLevel Limited

Register-ScheduledTask -TaskName $name -Action $action -Trigger $trigger -Settings $settings `
    -Principal $principal -Description 'Imprime el informe de insumos al conectar el USB de Berglund.' -Force | Out-Null
Start-ScheduledTask -TaskName $name

"Instalado: '$name' se inicia con Windows y ya esta corriendo."
