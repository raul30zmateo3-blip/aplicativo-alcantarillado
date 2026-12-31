# Cambia el código de administrador (el que usa solo este programa) por uno largo hecho al azar.
# Lo guarda en config.json y deja ese archivo legible solo para tu usuario de Windows. No muestra el código.
# Uso: clic derecho > Ejecutar con PowerShell
$ErrorActionPreference = 'Stop'
try {
  [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
  $ruta = Join-Path (Split-Path -Parent $MyInvocation.MyCommand.Path) 'config.json'
  $cfg = Get-Content -Raw -Encoding UTF8 $ruta | ConvertFrom-Json
  $b = New-Object byte[] 24; $rng = [Security.Cryptography.RandomNumberGenerator]::Create(); $rng.GetBytes($b); $rng.Dispose()
  $nuevo = -join ($b | ForEach-Object { $_.ToString('x2') })
  $actual = $cfg.admin
  # primero se guarda en el disco: si algo falla a mitad, el código nuevo no se pierde
  $cfg.admin = $nuevo
  $tmp = "$ruta.nuevo"
  [IO.File]::WriteAllText($tmp, (ConvertTo-Json -InputObject $cfg -Depth 5), (New-Object Text.UTF8Encoding $false))
  $h = @{ apikey = $cfg.key }; if (-not $cfg.key.StartsWith('sb_')) { $h.Authorization = "Bearer $($cfg.key)" }
  $cuerpo = ConvertTo-Json @{ p_codigo = $actual; p_nuevo = $nuevo } -Compress
  try { $r = Invoke-WebRequest -UseBasicParsing -Method Post -Uri "$($cfg.url)/rest/v1/rpc/admin_cambiar_codigo" -Headers $h -ContentType 'application/json; charset=utf-8' -Body $cuerpo }
  catch {
    # 4xx: el servidor lo rechazó y sigue valiendo el código actual. Otro error: no se sabe, se conserva config.json.nuevo.
    if ($_.Exception.Response -and [int]$_.Exception.Response.StatusCode -lt 500) { Remove-Item $tmp }
    throw
  }
  if (([string]$r.Content).Trim() -ne 'true') { Remove-Item $tmp; throw 'Supabase no acepto el cambio' }
  Move-Item -Force $tmp $ruta
  if ($env:OS -eq 'Windows_NT') { & icacls $ruta /inheritance:r /grant:r "${env:USERDOMAIN}\${env:USERNAME}:F" 'SYSTEM:F' | Out-Null }
  Write-Host 'LISTO: codigo de administrador cambiado y guardado en config.json'
} catch { Write-Host ('NO SE CAMBIO: ' + $_.Exception.Message) }
