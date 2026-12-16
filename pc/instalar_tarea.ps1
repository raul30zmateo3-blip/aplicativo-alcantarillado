# Instala la tarea de Windows que llena el Excel con lo que se carga en campo.
# Uso: clic derecho > Ejecutar con PowerShell (o: powershell -ExecutionPolicy Bypass -File instalar_tarea.ps1)
$dir = Split-Path -Parent $MyInvocation.MyCommand.Path
$cfgPath = Join-Path $dir 'config.json'
if (-not (Test-Path $cfgPath)) { Write-Host "Falta config.json en $dir"; Read-Host 'Enter para salir'; exit 1 }
$vbs = Join-Path $dir 'ejecutar_oculto.vbs'
$cmd = 'powershell.exe -NoProfile -ExecutionPolicy Bypass -File "' + (Join-Path $dir 'sync_campo.ps1') + '"'
Set-Content -Encoding ASCII $vbs ('CreateObject("Wscript.Shell").Run "' + $cmd.Replace('"','""') + '", 0, True')
$accion = New-ScheduledTaskAction -Execute 'wscript.exe' -Argument ('"' + $vbs + '"')
$t1 = New-ScheduledTaskTrigger -AtLogOn -User $env:USERNAME
$t2 = New-ScheduledTaskTrigger -Once -At (Get-Date).AddMinutes(1) -RepetitionInterval (New-TimeSpan -Minutes 5) -RepetitionDuration (New-TimeSpan -Days 3650)
$conf = New-ScheduledTaskSettingsSet -StartWhenAvailable -MultipleInstances IgnoreNew -ExecutionTimeLimit (New-TimeSpan -Minutes 30) -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries
Register-ScheduledTask -TaskName 'ControlCampoALC' -Action $accion -Trigger @($t1,$t2) -Settings $conf -Description 'Llena el Excel de control de alcantarillado con lo registrado en campo' -Force | Out-Null
Write-Host 'Tarea ControlCampoALC instalada: corre al iniciar sesion y cada 5 minutos.'
Start-ScheduledTask -TaskName 'ControlCampoALC'
Write-Host "Primera corrida iniciada. Revisa $dir\log.txt"
