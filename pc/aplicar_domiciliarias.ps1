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

. (Join-Path $aqui 'excel_com.ps1')
$ex = $null; $xl = $null; $wb = $null; $codigo = 0; $calc = $null; $hechas = @()
try {
  $ex = AbrirLibro $Excel; $xl = $ex.xl; $wb = $ex.wb
  # no escribir si el usuario tiene cambios sin guardar, Excel está ocupado o el libro abrió en solo lectura (se reintenta en la siguiente corrida)
  if ($Aplicar -and ((-not (Prop $xl 'Ready')) -or ((-not $ex.propio) -and (-not (Prop $wb 'Saved'))) -or (Prop $wb 'ReadOnly'))) {
    Write-Host 'OCUPADO: Excel tiene cambios sin guardar, una celda en edición o está en solo lectura'; $codigo = 3; return
  }

  # --- leer la tabla completa de una vez y comprobar que llegó entera ---
  $ws = (Prop $wb 'Worksheets').Item($HOJA)
  $lo = (Prop $ws 'ListObjects').Item($TABLA)
  $celdas = Prop $ws 'Cells'
  $rEnc = Prop $lo 'HeaderRowRange'
  $filaEnc = [int](Prop $rEnc 'Row'); $col0 = [int](Prop $rEnc 'Column')
  $nCol = [int](Prop (Prop $lo 'ListColumns') 'Count'); $filas = [int](Prop (Prop $lo 'ListRows') 'Count')
  if ($filaEnc -lt 1 -or $col0 -lt 1 -or $nCol -lt 2 -or $filas -lt 2) { throw "No se pudo leer la tabla $TABLA (encabezado $filaEnc, columnas $nCol, filas $filas)" }
  function Rango($f1, $c1, $f2, $c2) { $r = $ws.Range($celdas.Item($f1, $c1), $celdas.Item($f2, $c2)); if ($null -eq $r) { throw 'Excel no devolvio el rango' }; return ,$r }
  $enc = Prop $rEnc 'Value2'; $hdr = @{}
  for ($c = 1; $c -le $nCol; $c++) { $hdr[([string]$enc[1,$c]).Trim()] = $c }
  function Col($n) { if (-not $hdr.ContainsKey($n)) { throw "No encuentro la columna '$n' en la hoja $HOJA" }; return $hdr[$n] }
  $cL = Col 'LOTE'; $cI = Col 'INICIO'; $cF = Col 'FIN'
  $rDatos = Rango ($filaEnc + 1) $col0 ($filaEnc + $filas) ($col0 + $nCol - 1)
  $datos = Prop $rDatos 'Value2'; $formulas = Prop $rDatos 'Formula'
  foreach ($m in $datos, $formulas) { if ($m -isnot [Array] -or $m.Rank -ne 2 -or $m.GetLength(0) -ne $filas -or $m.GetLength(1) -ne $nCol) { throw 'La tabla no se leyo completa' } }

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
  $perm = CamposPermitidos ((Get-Content -Raw -Encoding UTF8 $Esquema | ConvertFrom-Json).dom)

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
  # Primero se decide todo sin tocar el Excel ($plan); después se escribe, se comprueba y recién se guarda.
  $sim = @{}; $plan = New-Object System.Collections.ArrayList; $filasPlan = $filas
  function Escribir($fila, $n, $valor, $t) {
    $c = Col $n; $sim["$fila|$c"] = $valor
    [void]$plan.Add(@{ fila = $fila; col = $c; valor = $valor; t = $t })
  }
  # estado de una celda: valor, si es fórmula y si esa fórmula es la fecha automática TODAY()
  function Leer($fila, $n) {
    $c = Col $n; $o = @{ v = $null; formula = $false; hoy = $false }
    if ($sim.ContainsKey("$fila|$c")) { $o.v = $sim["$fila|$c"]; return $o }
    $r = $fila - $filaEnc; if ($r -gt $filas) { return $o }  # fila que se va a agregar
    $f = [string]$formulas[$r,$c]; $o.v = $datos[$r,$c]
    if ($o.v -is [int]) { $o.v = $null }
    $o.formula = $f.StartsWith('='); $o.hoy = $o.formula -and $f -match 'TODAY\(\)'
    return $o
  }
  function ValorNumTexto($s) { if ($s -match '^(0|[1-9][0-9]{0,14})$') { return [double]$s }; return $s }

  # 1) lotes nuevos, 2) fichas, cada uno en orden de llegada
  $items = @($items | Sort-Object creado)
  $orden = @($items | Where-Object { $_.tipo -eq 'dom_nuevo' }) + @($items | Where-Object { $_.tipo -eq 'dom_cambios' })
  foreach ($r in $orden) {
    $out = [ordered]@{ id = $r.id; tipo = $r.tipo; nombre = $r.nombre; resultado = ''; detalle = ''; escritos = @() }
    $nPlan = $plan.Count; $simAntes = $sim.Clone()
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
          $ultima++; if ($ultima -gt $filasPlan) { $filasPlan = $ultima }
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
          foreach ($c0 in $r.cambios) {
            $f = $perm["$($c0.h)|$($c0.c)"]
            if (-not $f) { $omit += "$($c0.l): el aplicativo no puede llenar ese campo"; continue }
            $c = [pscustomobject]@{ h = $f.h; c = $f.c; t = $f.t; d = $f.d; l = $c0.l; v = $c0.v; antes = $c0.antes }
            if ($f.t -eq 'st' -and [string]$c.v -ne '' -and $f.o -cnotcontains [string]$c.v) { $omit += "$($c.l): estado no válido"; continue }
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
    } catch {
      # un registro con error no deja nada a medias
      $plan.RemoveRange($nPlan, $plan.Count - $nPlan); $sim = $simAntes
      $out.resultado = 'error'; $out.detalle = $_.Exception.Message; $out.escritos = @()
    }
    [void]$res.Add([pscustomobject]$out)
  }

  if ($Aplicar -and $plan.Count) {
    $dirResp = Join-Path $Salida 'RESPALDOS'; New-Item -ItemType Directory -Force -Path $dirResp | Out-Null
    $resp = Join-Path $dirResp ("RESPALDO_{0}_{1}" -f $stamp, (Split-Path -Leaf $Excel))
    $wb.SaveCopyAs($resp)
    if (-not (Test-Path -LiteralPath $resp)) { throw 'No se pudo crear el respaldo' }
    Write-Host "Respaldo: $resp"
    $calc = Prop $xl 'Calculation'; Asignar $xl 'Calculation' (-4135)  # manual mientras escribe
    if ($filasPlan -gt $filas) {
      # Alarga la tabla sin insertar celdas: insertar corre las fórmulas de GIS DOMICILIARIAS y el lote nuevo no saldría ahí
      $u = $filaEnc + $filas; $z = $filaEnc + $filasPlan; $cf = $col0 + $nCol - 1
      foreach ($v in (Prop (Rango ($u + 1) $col0 $z $cf) 'Value2')) { if (-not (Vacio $v)) { throw "Debajo de la tabla hay datos en la fila $($u + 1): no se puede agregar el lote" } }
      $lo.Resize((Rango $filaEnc $col0 $z $cf))
      if ([int](Prop (Prop $lo 'ListRows') 'Count') -ne $filasPlan) { throw 'No se pudo alargar la tabla' }
      # mismo formato que la última fila (3 = xlFillFormats)
      [void](Rango $u $col0 $u $cf).AutoFill((Rango $u $col0 $z $cf), 3)
    }
    foreach ($e in $plan) {
      $cel = $celdas.Item($e.fila, $col0 + $e.col - 1); $hechas += $e
      # texto que Excel convertiría solo en fecha o fórmula (12-5, =...): se guarda como texto
      $v = if ($e.valor -is [double]) { [double]$e.valor } elseif (([string]$e.valor) -match '^[0-9=+@-].') { "'" + [string]$e.valor } else { [string]$e.valor }
      Asignar $cel 'Value2' $v
      if ($e.t -eq 'date' -and (Prop $cel 'NumberFormat') -eq 'General') { Asignar $cel 'NumberFormat' 'dd/mm/yyyy' }
    }
    # comprobar celda por celda antes de guardar
    foreach ($k in $sim.Keys) {
      $p = $k -split '\|'; $leido = Prop ($celdas.Item([int]$p[0], $col0 + [int]$p[1] - 1)) 'Value2'; $debe = $sim[$k]
      $bien = if ($debe -is [double]) { $leido -is [double] -and [Math]::Abs($leido - $debe) -lt 0.0001 } else { [string]$leido -ceq [string]$debe }
      if (-not $bien) { throw "La fila $($p[0]) no quedo bien escrita: no se guarda nada" }
    }
    Asignar $xl 'Calculation' $calc; $calc = $null
    $wb.Save()
    $hechas = @()
  }

  # el resultado se escribe solo después de guardar: si guardar falla, los registros siguen pendientes
  $modo = if ($Aplicar) { 'APLICADO' } else { 'SIMULACION' }
  if (-not $Resultado) { $Resultado = Join-Path $Salida "resultado_dom_$modo`_$stamp.json" }
  ConvertTo-Json -InputObject @($res) -Depth 4 | Set-Content -Encoding UTF8 $Resultado
  $pend = @($res | Where-Object { $_.resultado -in 'error','conflicto','parcial' })
  if ($Aplicar -and $pend.Count) { $pend | Select-Object id, tipo, nombre, resultado, detalle | CsvSeguro | Export-Csv -NoTypeInformation -Encoding UTF8 (Join-Path $Salida "PENDIENTES_DOMICILIARIAS_$stamp.csv") }
  Write-Host "== $modo =="
  $res | Group-Object resultado | ForEach-Object { Write-Host ("{0,-14} {1}" -f $_.Name, $_.Count) }
  $res | Format-Table nombre, resultado, detalle -AutoSize | Out-String -Width 220 | Write-Host
} catch {
  Write-Host ('ERROR: ' + $_.Exception.Message); $codigo = 1
  # si el libro es el que el usuario tiene abierto, se devuelven las celdas a como estaban (el oculto se cierra sin guardar)
  if ($ex -and -not $ex.propio) {
    foreach ($e in $hechas) {
      $r = $e.fila - $filaEnc
      try { Asignar ($celdas.Item($e.fila, $col0 + $e.col - 1)) 'Formula' $(if ($r -le $filas) { [string]$formulas[$r,$e.col] } else { '' }) } catch {}
    }
  }
} finally {
  if ($null -ne $calc) { try { Asignar $xl 'Calculation' $calc } catch {} }
  CerrarLibro $ex
  exit $codigo
}
