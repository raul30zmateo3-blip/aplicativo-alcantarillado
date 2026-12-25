# Sincroniza la app de campo (Supabase) con los Excel de redes y de domiciliarias. Lo ejecuta la tarea de Windows "ControlCampoALC" cada 5 minutos.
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
  $base = "$env:USERPROFILE\OneDrive\04 CONTROL Y PLANIFICACIÓN\4. REPORTES\2. CONSOLIDADO"
  $xlsx = if ($cfg.excel) { $cfg.excel } else { "$base\V. CONTROL REDES ALCANTARILLADO - PASCO.xlsx" }
  $xlsxDom = if ($cfg.excel_dom) { $cfg.excel_dom } else { "$base\V. CONTROL DOMICILIARIAS - PASCO.xlsx" }
  $aplicarDom = Join-Path $dir 'aplicar_domiciliarias.ps1'
  $hayDom = (Test-Path -LiteralPath $aplicarDom) -and (Test-Path -LiteralPath $xlsxDom)

  # Aplica al Excel los pendientes de un libro y marca su resultado. Devuelve $true si terminó y $false si el Excel está ocupado.
  function AplicarLibro($pend, $script, $excel, $suf, $nombre) {
    Log "Pendientes $nombre`: $($pend.Count)"
    $cola = Join-Path $dir "cola$suf.json"; $rs = Join-Path $dir "resultado_sim$suf.json"; $ra = Join-Path $dir "resultado$suf.json"
    [IO.File]::WriteAllText($cola, (ConvertTo-Json -InputObject @($pend) -Depth 12), (New-Object Text.UTF8Encoding $false))
    Remove-Item $rs, $ra -ErrorAction SilentlyContinue
    & powershell -NoProfile -ExecutionPolicy Bypass -File $script -Cola $cola -Resultado $rs -Excel $excel | Out-Null
    if ($LASTEXITCODE -eq 0 -and (Test-Path $rs)) { $sim = @(Get-Content -Raw -Encoding UTF8 $rs | ConvertFrom-Json | ForEach-Object { $_ }); Log ('Simulacion: ' + (($sim | Group-Object resultado | ForEach-Object { "$($_.Count) $($_.Name)" }) -join ', ')) }
    else { throw 'La simulacion no genero resultado' }
    & powershell -NoProfile -ExecutionPolicy Bypass -File $script -Cola $cola -Aplicar -Resultado $ra -Excel $excel | Out-Null
    if ($LASTEXITCODE -eq 3) { Log "Excel de $nombre con cambios sin guardar o en edicion: se reintenta en 5 min"; return $false }
    if ($LASTEXITCODE -ne 0 -or -not (Test-Path $ra)) { throw 'La aplicacion no genero resultado' }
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
    Log ("Aplicado $nombre`: " + (($res | Group-Object resultado | ForEach-Object { "$($_.Count) $($_.Name)" }) -join ', '))
    return $true
  }
  # Vuelve a leer el catálogo de un libro si cambió desde la última subida. Devuelve la marca a guardar, o $null si no cambió.
  function LeerCatalogo($script, $excel, $cat, $estado, $forzar, $extra) {
    $prev = if (Test-Path $estado) { ([string](Get-Content $estado)).Trim() } else { '' }
    $mt = [string](Get-Item -LiteralPath $excel).LastWriteTimeUtc.Ticks
    if (-not $forzar -and $mt -eq $prev -and (Test-Path $cat)) { return $null }
    $tmp = "$cat.nuevo"; Remove-Item $tmp -ErrorAction SilentlyContinue
    & powershell -NoProfile -ExecutionPolicy Bypass -File $script -Catalogo $tmp -Excel $excel @extra | Out-Null
    if ($LASTEXITCODE -ne 0 -or -not (Test-Path $tmp)) { throw 'No se genero el catalogo' }
    Move-Item -Force $tmp $cat
    return $mt
  }

  # 1) cola pendiente -> cada registro a su Excel. Si un Excel está ocupado o falla, el otro se llena igual.
  $pend = @(Rpc 'admin_pendientes' @{ p_codigo = $cfg.admin })
  $pend = @($pend | Where-Object { $_ -ne $null })
  $pendDom = @($pend | Where-Object { ([string]$_.tipo) -like 'dom_*' })
  $pendRed = @($pend | Where-Object { ([string]$_.tipo) -notlike 'dom_*' })
  $okRed = $true; $cambioRed = $false; $okDom = $hayDom; $cambioDom = $false
  if ($pendRed.Count) {
    try { $okRed = AplicarLibro $pendRed $aplicar $xlsx '' 'redes'; $cambioRed = $okRed } catch { $okRed = $false; Log ('ERROR redes: ' + $_.Exception.Message) }
  }
  if ($pendDom.Count) {
    if (-not $hayDom) { Log "ERROR domiciliarias: hay $($pendDom.Count) pendientes y no encuentro $xlsxDom o aplicar_domiciliarias.ps1" }
    else { try { $okDom = AplicarLibro $pendDom $aplicarDom $xlsxDom '_dom' 'domiciliarias'; $cambioDom = $okDom } catch { $okDom = $false; Log ('ERROR domiciliarias: ' + $_.Exception.Message) } }
  }

  # 2) catálogo actualizado -> app (si alguno de los dos Excel cambió)
  $cat = Join-Path $dir 'catalogo.json'; $estado = Join-Path $dir 'ultimo_catalogo.txt'
  $catDom = Join-Path $dir 'catalogo_dom.json'; $estadoDom = Join-Path $dir 'ultimo_catalogo_dom.txt'
  $mRed = $null; $mDom = $null
  if ($okRed) { try { $mRed = LeerCatalogo $aplicar $xlsx $cat $estado $cambioRed @('-Esquema', (Join-Path $dir 'schema.json')) } catch { Log ('ERROR catalogo redes: ' + $_.Exception.Message) } }
  if ($okDom) { try { $mDom = LeerCatalogo $aplicarDom $xlsxDom $catDom $estadoDom $cambioDom @('-Esquema', (Join-Path $dir 'schema_dom.json')) } catch { Log ('ERROR catalogo domiciliarias: ' + $_.Exception.Message) } }
  if (($mRed -or $mDom) -and (Test-Path $cat)) {
    # se suben juntos: el de domiciliarias va dentro del de redes, en "dom"
    $json = [IO.File]::ReadAllText($cat).Trim()
    if (Test-Path $catDom) { $json = $json.Substring(0, $json.Length - 1) + ',"dom":' + [IO.File]::ReadAllText($catDom) + '}' }
    $body = '{"p_codigo":' + (ConvertTo-Json $cfg.admin) + ',"p_data":' + $json + '}'
    $h = @{ apikey = $cfg.key }; if (-not $cfg.key.StartsWith('sb_')) { $h.Authorization = "Bearer $($cfg.key)" }
    [void](Invoke-WebRequest -UseBasicParsing -Method Post -Uri "$($cfg.url)/rest/v1/rpc/admin_catalogo" -Headers $h -ContentType 'application/json; charset=utf-8' -Body ([Text.Encoding]::UTF8.GetBytes($body)))
    if ($mRed) { Set-Content $estado $mRed }
    if ($mDom) { Set-Content $estadoDom $mDom }
    Log 'Catalogo actualizado en la app'
  }
} catch {
  Log ('ERROR: ' + $_.Exception.Message)
} finally {
  $mutex.ReleaseMutex()
}
