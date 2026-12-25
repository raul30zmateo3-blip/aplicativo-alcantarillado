# Aplica al Excel V. CONTROL DOMICILIARIAS - PASCO los registros de domiciliarias del aplicativo de campo.
# Uso:  powershell -ExecutionPolicy Bypass -File aplicar_domiciliarias.ps1 -Cola cola_dom.json            (simula, no escribe)
#       powershell -ExecutionPolicy Bypass -File aplicar_domiciliarias.ps1 -Cola cola_dom.json -Aplicar   (respaldo + escribe + guarda)
#       powershell -ExecutionPolicy Bypass -File aplicar_domiciliarias.ps1 -Catalogo catalogo_dom.json    (exporta los lotes para la app)
param(
  [string]$Cola = '',
  [string]$Catalogo = '',
  [string]$Esquema = '',
  [string]$Excel = "$env:USERPROFILE\OneDrive\04 CONTROL Y PLANIFICACIÓN\4. REPORTES\2. CONSOLIDADO\V. CONTROL DOMICILIARIAS - PASCO.xlsx",
  [switch]$Aplicar,
  [string]$Resultado = '',
  [string]$Salida = ''
)
$ErrorActionPreference = 'Stop'
$aqui = Split-Path -Parent $MyInvocation.MyCommand.Path
if (-not $Esquema) { $Esquema = Join-Path $aqui 'schema_dom.json' }
if (-not $Salida) { $Salida = Join-Path (Split-Path -Parent $Excel) 'APP_CAMPO' }
New-Item -ItemType Directory -Force -Path $Salida | Out-Null
$stamp = Get-Date -Format 'yyyyMMdd_HHmmss'
$HOJA = 'DOMICILIARIAS ALCANTARILLADO'; $TABLA = 'Tabla12'
$INV = [Globalization.CultureInfo]::InvariantCulture

# Igual que normL() de index.html: sin tildes ni ceros a la izquierda; punto, guion y espacio valen lo mismo; con prima distinto de sin prima.
# Entre dos números se conserva la separación, para que CP4-62 no se confunda con CP46-2.
function Norm([object]$s) {
  if ($null -eq $s) { return '' }
  $t = ([string]$s).ToUpperInvariant() -replace "[\u00B4\u2019\u2032``']", 'Q'
  $t = $t.Normalize([Text.NormalizationForm]::FormD) -replace '\p{Mn}', ''
  $t = [regex]::Replace($t, '[0-9]+', { param($m) $n = $m.Value.TrimStart('0'); if ($n) { $n } else { '0' } })
  $t = $t -replace '([0-9])[^A-Z0-9]+(?=[0-9])', '$1_'
  return ($t -replace '[^A-Z0-9_]', '')
}
function Vacio($v) { return ($null -eq $v) -or ([string]$v).Trim() -eq '' }
function Num($s) { return [double]::Parse(([string]$s), [Globalization.NumberStyles]::Float, $INV) }
function FechaOA($s) { return ([datetime]::ParseExact($s, 'yyyy-MM-dd', $INV)).ToOADate() }
function Texto($v, $t) { # valor de una celda en la misma forma en que lo muestra la app
  if (Vacio $v) { return '' }
  if ($v -is [int]) { return '' } # error de Excel (#N/A, #REF!...)
  if ($v -is [double]) {
    if ($t -eq 'date') { if ($v -lt 1) { return '' }; return [datetime]::FromOADate($v).ToString('yyyy-MM-dd') }
    return ([Math]::Round($v, 4)).ToString($INV)
  }
  return ([string]$v).Trim()
}
function Igual($a, $b, $t) {
  $x = Texto $a $t; $y = ([string]$b).Trim(); $dx = 0.0; $dy = 0.0
  if ([double]::TryParse($x, [Globalization.NumberStyles]::Float, $INV, [ref]$dx) -and [double]::TryParse($y, [Globalization.NumberStyles]::Float, $INV, [ref]$dy)) { return [Math]::Abs($dx - $dy) -lt 0.0001 }
  return $x.ToUpperInvariant() -eq $y.ToUpperInvariant()
}

# --- abrir Excel: usa el libro si ya está abierto; si no, un Excel aparte y oculto, para no tocar los otros libros abiertos ---
$nombreLibro = Split-Path -Leaf $Excel
$xl = $null; $wb = $null; $abierto = $false; $codigo = 0; $calc = $null
try { $xl = [Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application') } catch {}
if ($xl) { foreach ($w in $xl.Workbooks) { if ($w.Name -eq $nombreLibro) { $wb = $w } } }
try {
  if (-not $wb) {
    $xl = New-Object -ComObject Excel.Application; $abierto = $true; $xl.Visible = $false; $xl.DisplayAlerts = $false
    $wb = $xl.Workbooks.Open($Excel, 0)  # 0 = no preguntar por los vínculos a otros libros
  }
  # no escribir si el usuario tiene cambios sin guardar, Excel está ocupado o el libro abrió en solo lectura (se reintenta en la siguiente corrida)
  if ($Aplicar -and ((-not $xl.Ready) -or ((-not $abierto) -and (-not $wb.Saved)) -or $wb.ReadOnly)) {
    Write-Host 'OCUPADO: Excel tiene cambios sin guardar, una celda en edición o está en solo lectura'; $codigo = 3; return
  }

  $ws = $wb.Worksheets.Item($HOJA)
  $lo = $ws.ListObjects.Item($TABLA)
  $filaEnc = $lo.HeaderRowRange.Row; $col0 = $lo.Range.Column; $nCol = $lo.ListColumns.Count
  $enc = $lo.HeaderRowRange.Value2; $hdr = @{}
  for ($c = 1; $c -le $nCol; $c++) { $hdr[([string]$enc[1,$c]).Trim()] = $c }
  function Col($n) { if (-not $hdr.ContainsKey($n)) { throw "No encuentro la columna '$n' en la hoja $HOJA" }; return $hdr[$n] }
  $filas = $lo.ListRows.Count
  $datos = $ws.Range($ws.Cells.Item($filaEnc + 1, $col0), $ws.Cells.Item($filaEnc + $filas, $col0 + $nCol - 1)).Value2
  $cL = Col 'LOTE'; $cI = Col 'INICIO'; $cF = Col 'FIN'

  # --- modo catálogo: exporta los lotes con sus valores actuales para la app ---
  if ($Catalogo) {
    $sch = Get-Content -Raw -Encoding UTF8 $Esquema | ConvertFrom-Json
    $campos = @(foreach ($sec in $sch.dom) { foreach ($blk in $sec[1]) { foreach ($f in $blk[1]) { $f } } })
    $cols = @($campos | ForEach-Object { Col $_.c })
    $base = @('LOTE','CUADRANTE','CALLE','INICIO','FIN','FRENTE','SECTOR' | ForEach-Object { Col $_ })
    $lotes = New-Object System.Collections.ArrayList
    for ($r = 1; $r -le $filas; $r++) {
      if (Vacio $datos[$r,$cL]) { continue }
      $fila = New-Object System.Collections.ArrayList
      foreach ($c in $base) { [void]$fila.Add((Texto $datos[$r,$c] '')) }
      $vals = New-Object System.Collections.ArrayList
      for ($i = 0; $i -lt $campos.Count; $i++) { $x = Texto $datos[$r,$cols[$i]] $campos[$i].t; [void]$vals.Add($(if ($x -eq '') { $null } else { $x })) }
      [void]$fila.Add($vals.ToArray())
      [void]$lotes.Add($fila.ToArray())
    }
    $obj = [ordered]@{ fecha = (Get-Date -Format 'dd/MM/yyyy HH:mm'); schema = $sch; l = $lotes.ToArray() }
    [IO.File]::WriteAllText($Catalogo, (ConvertTo-Json -InputObject $obj -Depth 12 -Compress), (New-Object Text.UTF8Encoding $false))
    Write-Host "Catalogo domiciliarias: $($lotes.Count) conexiones"
    return
  }

  $items = @(Get-Content -Raw -Encoding UTF8 $Cola | ConvertFrom-Json | ForEach-Object { $_ })
  $res = New-Object System.Collections.ArrayList

  # lote normalizado -> lista de conexiones (un mismo lote puede tener dos, en tramos distintos)
  $idx = @{}
  function Anotar($lote, $ini, $fin, $fila) {
    $k = Norm $lote; if (-not $k) { return }
    if (-not $idx.ContainsKey($k)) { $idx[$k] = New-Object System.Collections.ArrayList }
    [void]$idx[$k].Add(@{ fila = $fila; tramo = (Norm $ini) + '|' + (Norm $fin) })
  }
  $ultima = 0
  for ($r = 1; $r -le $filas; $r++) {
    Anotar $datos[$r,$cL] $datos[$r,$cI] $datos[$r,$cF] ($filaEnc + $r)
    for ($c = 1; $c -le 6; $c++) { if (-not (Vacio $datos[$r,$c])) { $ultima = $r; break } }
  }
  $sim = @{}      # lo escrito en esta corrida (en simulación, lo que se habría escrito)
  $cambio = $false
  function Celda($fila, $n) { return $ws.Cells.Item($fila, $col0 + (Col $n) - 1) }
  function Escribir($fila, $n, $valor, $t) {
    $sim["$fila|$n"] = $valor
    if (-not $Aplicar) { return }
    $cel = Celda $fila $n
    # texto que Excel convertiría solo en fecha o fórmula (12-5, =...): se guarda como texto
    $v = if ($valor -is [double]) { [double]$valor } elseif (([string]$valor) -match '^[0-9=+@-].') { "'" + [string]$valor } else { [string]$valor }
    [void]$cel.GetType().InvokeMember('Value2', [Reflection.BindingFlags]::SetProperty, $null, $cel, @($v))
    if ($t -eq 'date' -and $cel.NumberFormat -eq 'General') { $cel.NumberFormat = 'dd/mm/yyyy' }
    $script:cambio = $true
  }
  # estado de una celda: valor, si es fórmula y si esa fórmula es la fecha automática TODAY()
  function Leer($fila, $n) {
    $o = @{ v = $null; formula = $false; hoy = $false }
    if ($sim.ContainsKey("$fila|$n")) { $o.v = $sim["$fila|$n"]; return $o }
    if ($fila -gt $filaEnc + $filas -and -not $Aplicar) { return $o } # fila nueva en simulación
    $cel = Celda $fila $n; $o.v = $cel.Value2; $o.formula = [bool]$cel.HasFormula
    if ($o.formula) { $o.hoy = ([string]$cel.Formula) -match 'TODAY\(\)' }
    if ($o.v -is [int]) { $o.v = $null }
    return $o
  }
  # Alarga la tabla una fila sin insertar celdas: insertar corre las fórmulas de GIS DOMICILIARIAS y el lote nuevo no saldría ahí
  function AgregarFila {
    $u = $filaEnc + $filas; $cf = $col0 + $nCol - 1
    $debajo = $ws.Range($ws.Cells.Item($u + 1, $col0), $ws.Cells.Item($u + 1, $cf))
    foreach ($v in $debajo.Value2) { if (-not (Vacio $v)) { throw "Debajo de la tabla hay datos en la fila $($u + 1): no se puede agregar el lote" } }
    $script:cambio = $true
    $lo.Resize($ws.Range($ws.Cells.Item($filaEnc, $col0), $ws.Cells.Item($u + 1, $cf)))
    # mismo formato que la fila anterior (3 = xlFillFormats)
    [void]$ws.Range($ws.Cells.Item($u, $col0), $ws.Cells.Item($u, $cf)).AutoFill($ws.Range($ws.Cells.Item($u, $col0), $ws.Cells.Item($u + 1, $cf)), 3)
  }
  function ValorNumTexto($s) { if ($s -match '^(0|[1-9][0-9]{0,14})$') { return [double]$s }; return $s }

  if ($Aplicar) {
    $dirResp = Join-Path $Salida 'RESPALDOS'; New-Item -ItemType Directory -Force -Path $dirResp | Out-Null
    $resp = Join-Path $dirResp ("RESPALDO_{0}_{1}" -f $stamp, $wb.Name)
    $wb.SaveCopyAs($resp)
    Write-Host "Respaldo: $resp"
    $calc = $xl.Calculation; $xl.Calculation = -4135  # manual mientras escribe
  }

  # 1) lotes nuevos, 2) fichas, cada uno en orden de llegada
  $items = @($items | Sort-Object creado)
  $orden = @($items | Where-Object { $_.tipo -eq 'dom_nuevo' }) + @($items | Where-Object { $_.tipo -eq 'dom_cambios' })
  foreach ($r in $orden) {
    $out = [ordered]@{ id = $r.id; tipo = $r.tipo; nombre = $r.nombre; resultado = ''; detalle = ''; escritos = @() }
    try {
      $k = Norm $r.nombre; if (-not $k) { throw 'El registro no tiene lote' }
      $tramo = (Norm $r.ini) + '|' + (Norm $r.fin)
      $cand = @(); if ($idx.ContainsKey($k)) { $cand = @($idx[$k] | ForEach-Object { $_ }) }
      $mismo = @($cand | Where-Object { $_.tramo -eq $tramo })
      if ($r.tipo -eq 'dom_nuevo') {
        $alReves = (Norm $r.fin) + '|' + (Norm $r.ini)
        if (-not $mismo.Count) { $mismo = @($cand | Where-Object { $_.tramo -eq $alReves }) }
        if ($mismo.Count) { $out.resultado = 'ya existe'; $out.detalle = "fila $($mismo[0].fila)" }
        elseif ($cand.Count -and -not $r.repetido) { $out.resultado = 'conflicto'; $out.detalle = "El lote ya está en la fila $($cand[0].fila) con otro tramo" }
        else {
          # primera fila libre después de la última con datos; si la tabla está llena, se agrega una al final
          if ($ultima -lt $filas) { $ultima++ }
          else { if ($Aplicar) { AgregarFila; $filas++ }; $ultima++ }
          $fila = $filaEnc + $ultima
          $nuevo = [ordered]@{ 'FRENTE' = (ValorNumTexto $r.frente); 'SECTOR' = (ValorNumTexto $r.sector); 'CUADRANTE' = (ValorNumTexto $r.cuadrante)
            'LOTE' = $r.nombre; 'MANZANA' = '-'; 'CALLE' = $r.calle; 'C.RED' = $r.cred; 'C.CONEXION' = $r.cconexion; 'INICIO' = $r.ini; 'FIN' = $r.fin; 'TIPO DE CONEXIÓN' = $r.tipoConexion }
          foreach ($n in $nuevo.Keys) { if (-not (Vacio $nuevo[$n])) { Escribir $fila $n $nuevo[$n] '' } }
          Anotar $r.nombre $r.ini $r.fin $fila
          $out.resultado = 'aplicado'; $out.detalle = "fila $fila"
        }
      }
      else {
        # si el lote está (o estaba al registrar) en más de un tramo, tiene que coincidir también el tramo
        if ($cand.Count -gt 1 -or $r.repetido) { $cand = $mismo }
        if ($cand.Count -ne 1) {
          $out.resultado = 'conflicto'
          $out.detalle = if ($cand.Count) { "El lote está $($cand.Count) veces con el mismo tramo" } else { "No encuentro el lote en el Excel ($($r.ini) a $($r.fin))" }
        } else {
          $fila = $cand[0].fila; $hechos = @(); $conf = @(); $omit = @()
          foreach ($c in $r.cambios) {
            $a = Leer $fila $c.c; $nuevo = ([string]$c.v).Trim()
            $libre = (Vacio $a.v) -or $a.hoy -or ($c.t -eq 'date' -and $a.v -is [double] -and $a.v -eq 0)
            if ($a.formula -and -not $libre) { $omit += "$($c.l): lo calcula una fórmula"; continue }
            if (-not $a.hoy -and (Igual $a.v $nuevo $c.t)) { continue }
            if ($c.t -eq 'st') { if ((Texto $a.v 'st').ToUpperInvariant() -eq 'APROBADO') { $conf += "$($c.l): ya APROBADO en Excel"; continue } }
            elseif (-not $libre -and ((Vacio $c.antes) -or -not (Igual $a.v $c.antes $c.t))) { $conf += "$($c.l): Excel tiene '$(Texto $a.v $c.t)', campo pedía '$nuevo'"; continue }
            if ($nuevo -eq '') { $omit += "$($c.l): borrar no permitido"; continue }
            $val = switch ($c.t) { 'date' { FechaOA $nuevo } 'num' { Num $nuevo } 'txt' { ValorNumTexto $nuevo } default { $nuevo } }
            Escribir $fila $c.c $val $c.t
            $hechos += $c.l; $out.escritos += "$($c.h)|$($c.c)"
            # APROBADO sin fecha en el registro: poner la del día si la celda de fecha está vacía
            if ($c.t -eq 'st' -and $nuevo -eq 'APROBADO' -and $c.d -and -not (@($r.cambios) | Where-Object { $_.c -eq $c.d })) {
              $f = Leer $fila $c.d
              if ($f.hoy -or (Vacio $f.v)) { Escribir $fila $c.d ((Get-Date).Date.ToOADate()) 'date'; $hechos += "$($c.l) (fecha de hoy)"; $out.escritos += "$($c.h)|$($c.d)" }
            }
          }
          $out.resultado = if ($conf -or $omit) { if ($hechos) { 'parcial' } else { 'conflicto' } } elseif ($hechos) { 'aplicado' } else { 'igual' }
          $out.detalle = (@("fila $fila", "escritos: $($hechos.Count)") + $conf + $omit) -join ' · '
        }
      }
    } catch { $out.resultado = 'error'; $out.detalle = $_.Exception.Message }
    [void]$res.Add([pscustomobject]$out)
  }
  if ($Aplicar) { $xl.Calculation = $calc; $calc = $null; if ($cambio) { $wb.Save() } }

  # el resultado se escribe solo después de guardar: si guardar falla, los registros siguen pendientes
  $modo = if ($Aplicar) { 'APLICADO' } else { 'SIMULACION' }
  if (-not $Resultado) { $Resultado = Join-Path $Salida "resultado_dom_$modo`_$stamp.json" }
  ConvertTo-Json -InputObject @($res) -Depth 4 | Set-Content -Encoding UTF8 $Resultado
  $pend = @($res | Where-Object { $_.resultado -in 'error','conflicto','parcial' })
  if ($Aplicar -and $pend.Count) { $pend | Select-Object id, tipo, nombre, resultado, detalle | Export-Csv -NoTypeInformation -Encoding UTF8 (Join-Path $Salida "PENDIENTES_DOMICILIARIAS_$stamp.csv") }
  Write-Host "== $modo =="
  $res | Group-Object resultado | ForEach-Object { Write-Host ("{0,-14} {1}" -f $_.Name, $_.Count) }
  $res | Format-Table nombre, resultado, detalle -AutoSize | Out-String -Width 220 | Write-Host
} catch {
  Write-Host ('ERROR: ' + $_.Exception.Message); $codigo = 1
} finally {
  if ($null -ne $calc) { try { $xl.Calculation = $calc } catch {} }
  if ($abierto -and $wb) { try { $wb.Close($false) } catch {} }
  if ($abierto -and $xl) { try { $xl.Quit() } catch {} }
  exit $codigo
}
