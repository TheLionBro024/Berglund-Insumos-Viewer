# Stops and removes the USB watcher installed by Instalar.ps1.
$name = 'Berglund Insumos - USB'
Stop-ScheduledTask -TaskName $name -ErrorAction SilentlyContinue
Unregister-ScheduledTask -TaskName $name -Confirm:$false -ErrorAction SilentlyContinue
Get-CimInstance Win32_Process -Filter "Name = 'powershell.exe'" |
    Where-Object { $_.CommandLine -like '*Insumos-Vigilante.ps1*' } |
    ForEach-Object { Stop-Process -Id $_.ProcessId -Force }
"Desinstalado."
