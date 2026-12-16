# Sincroniza la app de campo (Supabase) con el Excel. Lo ejecuta la tarea de Windows "ControlCampoALC" cada 5 minutos.
$ErrorActionPreference = 'Stop'
$dir = Split-Path -Parent $MyInvocation.MyCommand.Path
$cfg = Get-Content -Raw -Encoding UTF8 (Join-Path $dir 'config.json') | ConvertFrom-Json
$log = Join-Path $dir 'log.txt'
function Log($m) { $l = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss') + '  ' + $m; Add-Content -Encoding UTF8 $log $l; Write-Host $l }
function Rpc($fn, $body) {
  $json = ConvertTo-Json -InputObject $body -Depth 12 -Compress
  $bytes = [Text.Encoding]::UTF8.GetBytes($json)
  $h = @{ apikey = $cfg.key }; if (-not $cfg.key.StartsWith('sb_')) { $h.Authorization = "Bearer $($cfg.key)" }
  $r = Invoke-WebRequest -UseBasicParsing -Method Post -Uri "$($cfg.url)/rest/v1/rpc/$fn" -Headers $h -ContentType 'application/json; charset=utf-8' -Body $bytes
  $txt = [Text.Encoding]::UTF8.GetString($r.RawContentStream.ToArray())
  if ($txt) { return ($txt | ConvertFrom-Json) } else { return $null }
}
$mutex = New-Object Threading.Mutex($false, 'Global\ControlCampoALC')
if (-not $mutex.WaitOne(0)) { exit 0 }
try {
  [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
  $aplicar = Join-Path $dir 'aplicar_cola.ps1'
  $excelArgs = @(); if ($cfg.excel) { $excelArgs = @('-Excel', $cfg.excel) }
  $huboCambios = $false

  # 1) cola pendiente -> Excel
  $pend = @(Rpc 'admin_pendientes' @{ p_codigo = $cfg.admin })
  $pend = @($pend | Where-Object { $_ -ne $null })
  if ($pend.Count -gt 0) {
    Log "Pendientes: $($pend.Count)"
    $cola = Join-Path $dir 'cola.json'; $rs = Join-Path $dir 'resultado_sim.json'; $ra = Join-Path $dir 'resultado.json'
    [IO.File]::WriteAllText($cola, (ConvertTo-Json -InputObject @($pend) -Depth 12), (New-Object Text.UTF8Encoding $false))
    Remove-Item $rs, $ra -ErrorAction SilentlyContinue
    & powershell -NoProfile -ExecutionPolicy Bypass -File $aplicar -Cola $cola -Resultado $rs @excelArgs | Out-Null
    if (Test-Path $rs) { $sim = @(Get-Content -Raw -Encoding UTF8 $rs | ConvertFrom-Json | ForEach-Object { $_ }); Log ('Simulacion: ' + (($sim | Group-Object resultado | ForEach-Object { "$($_.Count) $($_.Name)" }) -join ', ')) }
    else { throw 'La simulacion no genero resultado' }
    & powershell -NoProfile -ExecutionPolicy Bypass -File $aplicar -Cola $cola -Aplicar -Resultado $ra @excelArgs | Out-Null
    if ($LASTEXITCODE -eq 3) { Log 'Excel con cambios sin guardar o en edicion: se reintenta en 5 min'; return }
    if (-not (Test-Path $ra)) { throw 'La aplicacion no genero resultado' }
    $res = @(Get-Content -Raw -Encoding UTF8 $ra | ConvertFrom-Json | ForEach-Object { $_ })
    $items = @()
    foreach ($x in $res) {
      $row = $pend | Where-Object { $_.id -eq $x.id } | Select-Object -First 1
      $esc = @($x.escritos | Where-Object { $_ })
      if ($x.resultado -in 'aplicado','igual','ya existe') {
        $txt = switch ($x.resultado) { 'aplicado' { 'Aplicado al Excel' } 'igual' { 'Ya estaba igual en el Excel' } default { 'Ya existia en el Excel' } }
        $items += @{ id = $x.id; aplicado = $true; conflicto = $false; resultado = "$txt ($($x.detalle))"; escritos = $esc }
      } elseif ($x.resultado -eq 'error') {
        $n = [int]$row.intentos + 1
        $items += @{ id = $x.id; aplicado = ($n -ge 3); conflicto = ($n -ge 3); intentos = $n; resultado = "Error: $($x.detalle)"; escritos = $esc }
      } else {
        $items += @{ id = $x.id; aplicado = $true; conflicto = $true; resultado = "Revisar: $($x.detalle)"; escritos = $esc }
      }
    }
    [void](Rpc 'admin_marcar' @{ p_codigo = $cfg.admin; p_items = @($items) })
    Log ('Aplicado: ' + (($res | Group-Object resultado | ForEach-Object { "$($_.Count) $($_.Name)" }) -join ', '))
    $huboCambios = $true
  }

  # 2) catálogo actualizado -> app (si el Excel cambió)
  $xlsx = if ($cfg.excel) { $cfg.excel } else { "$env:USERPROFILE\OneDrive\04 CONTROL Y PLANIFICACIÓN\4. REPORTES\2. CONSOLIDADO\V. CONTROL REDES ALCANTARILLADO - PASCO.xlsx" }
  $estado = Join-Path $dir 'ultimo_catalogo.txt'
  $mt = (Get-Item -LiteralPath $xlsx).LastWriteTimeUtc.Ticks
  $prev = if (Test-Path $estado) { Get-Content $estado } else { '' }
  if ($huboCambios -or [string]$mt -ne $prev) {
    $cat = Join-Path $dir 'catalogo.json'
    & powershell -NoProfile -ExecutionPolicy Bypass -File $aplicar -Catalogo $cat -Esquema (Join-Path $dir 'schema.json') @excelArgs | Out-Null
    if (-not (Test-Path $cat)) { throw 'No se genero el catalogo' }
    $json = [IO.File]::ReadAllText($cat)
    $body = '{"p_codigo":' + (ConvertTo-Json $cfg.admin) + ',"p_data":' + $json + '}'
    $h = @{ apikey = $cfg.key }; if (-not $cfg.key.StartsWith('sb_')) { $h.Authorization = "Bearer $($cfg.key)" }
    [void](Invoke-WebRequest -UseBasicParsing -Method Post -Uri "$($cfg.url)/rest/v1/rpc/admin_catalogo" -Headers $h -ContentType 'application/json; charset=utf-8' -Body ([Text.Encoding]::UTF8.GetBytes($body)))
    Set-Content $estado ([string]((Get-Item -LiteralPath $xlsx).LastWriteTimeUtc.Ticks))
    Log 'Catalogo actualizado en la app'
  }
} catch {
  Log ('ERROR: ' + $_.Exception.Message)
} finally {
  $mutex.ReleaseMutex()
}
