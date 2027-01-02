# Aplica la cola del aplicativo de campo al Excel V. CONTROL REDES ALCANTARILLADO - PASCO
# Uso:  powershell -ExecutionPolicy Bypass -File aplicar_cola.ps1 -Cola cola.json            (simula, no escribe)
#       powershell -ExecutionPolicy Bypass -File aplicar_cola.ps1 -Cola cola.json -Aplicar   (respaldo + escribe + guarda)
param(
  [string]$Cola = '',
  [string]$Catalogo = '',
  [string]$Esquema = '',
  [string]$Excel = "$env:USERPROFILE\OneDrive\04 CONTROL Y PLANIFICACIÓN\4. REPORTES\2. CONSOLIDADO\V. CONTROL REDES ALCANTARILLADO - PASCO.xlsx",
  [switch]$Aplicar,
  [string]$Resultado = '',
  [string]$Salida = ''
)
$ErrorActionPreference = 'Stop'
if (-not $Esquema) { $Esquema = Join-Path (Split-Path -Parent $MyInvocation.MyCommand.Path) 'schema.json' }
if (-not $Salida) { $Salida = Join-Path (Split-Path -Parent $Excel) 'APP_CAMPO' }
$salida = $Salida
New-Item -ItemType Directory -Force -Path $salida | Out-Null
$stamp = Get-Date -Format 'yyyyMMdd_HHmmss'

function Norm([object]$s) {
  if ($null -eq $s) { return '' }
  $t = ([string]$s).ToUpper().Normalize([Text.NormalizationForm]::FormD)
  $t = -join ($t.ToCharArray() | Where-Object { [Globalization.CharUnicodeInfo]::GetUnicodeCategory($_) -ne 'NonSpacingMark' })
  $t = $t -replace "[´``']", 'Q'
  $t = [regex]::Replace($t, '\d+', { param($m) [string][int64]$m.Value })
  return ($t -replace '[^A-Z0-9Q]', '')
}

$B = 'DATA BUZONES'
$CLAVE = @{ 'TOPOGRAFIA'='NOMBRE TRAMO'; 'MECANICA DE SUELOS'='NOMBRE TRAMO'; 'ALCANTARILLADO'='NOMBRE TRAMO'; 'DATA BUZONES'='BZ' }

# --- abrir Excel ---
. (Join-Path (Split-Path -Parent $MyInvocation.MyCommand.Path) 'excel_com.ps1')
$ex = AbrirLibro $Excel; $xl = $ex.xl; $wb = $ex.wb; $propio = $ex.propio
# no escribir si el usuario tiene cambios sin guardar o Excel está ocupado (se reintenta en la siguiente corrida)
if ($Aplicar -and ((-not (Prop $xl 'Ready')) -or ((-not $propio) -and (-not (Prop $wb 'Saved'))) -or (Prop $wb 'ReadOnly'))) {
  Write-Host 'OCUPADO: Excel tiene cambios sin guardar, una celda en edición o está en solo lectura'
  CerrarLibro $ex
  exit 3
}
$calc = $xl.Calculation

$cache = @{}
function Hoja($n) {
  if (-not $cache.ContainsKey($n)) {
    $ws = $wb.Worksheets.Item($n)
    $used = $ws.UsedRange
    $lastCol = $used.Column + $used.Columns.Count - 1
    $lastRow = $used.Row + $used.Rows.Count - 1
    $hdr = @{}
    $h = $ws.Range($ws.Cells(2,1), $ws.Cells(2,$lastCol)).Value2
    for ($c = 1; $c -le $lastCol; $c++) { $v = [string]$h[1,$c]; if ($v -and -not $hdr.ContainsKey($v.Trim())) { $hdr[$v.Trim()] = $c } }
    $cache[$n] = @{ ws = $ws; hdr = $hdr; lastRow = $lastRow; idx = @{} }
  }
  return $cache[$n]
}
function Col($h, $name) { if (-not $name) { return 0 }; if (-not $h.hdr.ContainsKey($name)) { throw "No encuentro la columna '$name' en la hoja $($h.ws.Name)" }; return $h.hdr[$name] }
function Indice($h, $keyName) {
  if (-not $h.idx.ContainsKey($keyName)) {
    $c = Col $h $keyName; $map = @{}
    $vals = $h.ws.Range($h.ws.Cells(3,$c), $h.ws.Cells($h.lastRow,$c)).Value2
    for ($r = 1; $r -le $vals.GetLength(0); $r++) { $k = Norm $vals[$r,1]; if ($k -and $k -ne 'AL' -and -not $map.ContainsKey($k)) { $map[$k] = $r + 2 } }
    $h.idx[$keyName] = $map
  }
  return $h.idx[$keyName]
}
function Escribir($cell, $valor) { if ($Aplicar) { [void]$cell.GetType().InvokeMember('Value2', [Reflection.BindingFlags]::SetProperty, $null, $cell, @((TextoSeguro $valor))) } }
function Igual($act, $antes, $t) {
  if ($null -eq $antes -or [string]$antes -eq '') { return $false }
  if (($t -eq 'date' -or $t -eq 'month') -and $act -is [double]) { $d = [datetime]::FromOADate($act); $act = if ($t -eq 'date') { $d.ToString('yyyy-MM-dd') } else { $d.ToString('yyyy-MM') } }
  $da = 0.0; $db = 0.0
  if ([double]::TryParse([string]$act, [Globalization.NumberStyles]::Float, [Globalization.CultureInfo]::InvariantCulture, [ref]$da) -and [double]::TryParse([string]$antes, [Globalization.NumberStyles]::Float, [Globalization.CultureInfo]::InvariantCulture, [ref]$db)) { return [Math]::Abs($da - $db) -lt 1e-6 }
  return ([string]$act).Trim().ToUpper() -eq ([string]$antes).Trim().ToUpper()
}
# --- terreno en MECANICA DE SUELOS: 1 = rocoso (TR), 2 = normal (TN). Excavación = LI - 1.60 = rocoso + normal ---
# "TERRENO" no es una columna: resume TIPO DE SUELO y LONG EXCA. Las filas libres traen TN sin longitud; eso todavía no es un terreno elegido.
$MS = 'MECANICA DE SUELOS'
function Lleno($v) { return ($null -ne $v -and ([string]$v).Trim() -ne '') }
function Terreno($t1, $l1, $t2, $l2) {
  $a = (Lleno $t1) -and (Lleno $l1); $b = (Lleno $t2) -and (Lleno $l2)
  if (($a -and ([string]$t1).Trim() -ne 'TR') -or ($b -and ([string]$t2).Trim() -ne 'TN')) { return "$t1 + $t2" }
  if ($a -and $b) { return 'AMBOS' } elseif ($a) { return 'ROCOSO' } elseif ($b) { return 'NORMAL' }
  return $null
}
function FormulaAltura($h) { $x = "Tabla410[[#This Row],[$h]]"; $f = '0'; $i = 9; foreach ($m in '5','4.5','4','3.5','3','2.5','2','1.75','1.5','1.25') { $f = "IF($x<=$m,""$('ABCDEFGHIJ'[$i])"",$f)"; $i-- }; return "=$f" }
function EscribirFormula($cell, $f) { if ($Aplicar) { [void]$cell.GetType().InvokeMember('Formula', [Reflection.BindingFlags]::SetProperty, $null, $cell, @([string]$f)) } }
# Deja la fila como las que ya están llenas a mano: tipo, longitud, cama y alturas del terreno que se usa, y vacías las del que no.
function EscribirTerreno($h, $fila, $ter, $rocoso) {
  $tr = '[#This Row]'; $notas = @()
  $alt = "((Tabla19[[#This Row],[CT 1]])-(Tabla19[[#This Row],[CS 1]]))+((Tabla19[[#This Row],[CT 2]])-(Tabla19[[#This Row],[CLL 2]]))"
  $lados = @(
    @{ usa = $ter -ne 'NORMAL'; tipo = 'TR'; c = @('TIPO DE SUELO 1','LONG EXCA 1','CAMA DE ARENA','H excavac (m)','H excavac (m)+CAMA','COD ALTURA')
       long = $(if ($ter -eq 'AMBOS') { $rocoso } else { "=Tabla410[$tr,[LI]]-1.6" }); h = "=ROUNDUP(ROUND((($alt)/2),6),3)" },
    @{ usa = $ter -ne 'ROCOSO'; tipo = 'TN'; c = @('TIPO DE SUELO 2','LONG EXCA 2','CAMA DE ARENA2','H excavac (m)2','H excavac (m)+CAMA2','COD ALTURA2')
       long = "=Tabla410[$tr,[LI]]-J$fila-1.6"; h = "=($alt)/2" })
  # altura medida y escrita a mano: si el tramo cambia de terreno, pasa al otro lado en vez de perderse
  $mano = $null
  foreach ($n in 'H excavac (m)+CAMA','H excavac (m)+CAMA2') { $x = $h.ws.Cells($fila, (Col $h $n)); if ($null -eq $mano -and -not $x.HasFormula -and $x.Value2 -is [double]) { $mano = $x.Value2 } }
  foreach ($l in $lados) {
    $cel = @($l.c | ForEach-Object { ,($h.ws.Cells($fila, (Col $h $_))) })
    if (-not $l.usa) { if ($Aplicar) { foreach ($x in $cel) { if ($x.HasFormula -or (Lleno $x.Value2)) { [void]$x.ClearContents() } } }; continue }
    Escribir $cel[0] $l.tipo
    if ($l.long -is [string]) { EscribirFormula $cel[1] $l.long } else { Escribir $cel[1] $l.long }
    if ($ter -eq 'AMBOS') { Escribir $cel[2] 0.125 } else { EscribirFormula $cel[2] "=IF(OR(Tabla410[$tr,[$($l.c[0])]]=""TN""),0.1,0.15)" }
    # una altura escrita a mano se respeta
    $fs = @($l.h, "=ROUNDUP(ROUND(Tabla410[$tr,[$($l.c[3])]]+Tabla410[$tr,[$($l.c[2])]],6),3)", (FormulaAltura $l.c[4]))
    for ($i = 0; $i -lt 3; $i++) {
      if ($i -eq 1 -and $null -ne $mano -and (-not (Lleno $cel[4].Value2) -or $cel[4].HasFormula)) { Escribir $cel[4] $mano; $notas += "se conservó la altura escrita a mano ($mano)" }
      elseif (-not (Lleno $cel[3 + $i].Value2) -or $cel[3 + $i].HasFormula) { EscribirFormula $cel[3 + $i] $fs[$i] }
      else { $notas += "$($l.c[3 + $i]) está escrito a mano y no se cambió" }
    }
  }
  # la etiqueta del GIS muestra la altura (He) del terreno que se usa
  $g = $h.ws.Cells($fila, (Col $h 'GIS SUELOS'))
  if ($g.HasFormula) {
    $f = ([string]$g.Formula).Replace('[H excavac (m)+CAMA2]', '[H excavac (m)+CAMA]'); if ($ter -eq 'NORMAL') { $f = $f.Replace('[H excavac (m)+CAMA]', '[H excavac (m)+CAMA2]') }
    if ($f -cne [string]$g.Formula) { EscribirFormula $g $f }
  }
  return ,$notas
}
function FechaOA($s) { return ([datetime]::ParseExact($s, 'yyyy-MM-dd', $null)).ToOADate() }


# --- modo catálogo: exporta los valores actuales del Excel para la app ---
if ($Catalogo) {
  $sch = Get-Content -Raw -Encoding UTF8 $Esquema | ConvertFrom-Json
  function Plano($s) { $o = @(); foreach ($sec in $s) { foreach ($blk in $sec[1]) { foreach ($f in $blk[1]) { $o += $f } } }; return ,$o }
  function Conv($v, $t) {
    if ($null -eq $v) { return $null }
    if ($v -is [string]) { if ($v.Trim() -eq '') { return $null } }
    if ($t -eq 'date' -or $t -eq 'month') {
      if ($v -is [double]) { if ($v -lt 1) { return $null }; $d = [datetime]::FromOADate($v); if ($t -eq 'date') { return $d.ToString('yyyy-MM-dd') } else { return $d.ToString('yyyy-MM') } }
      return [string]$v
    }
    if ($v -is [double]) { if ([Math]::Floor($v) -eq $v -and [Math]::Abs($v) -lt 1e15) { return [int64]$v }; return [Math]::Round($v, 4) }
    return $v
  }
  function Datos($n) { $h = Hoja $n; $lc = ($h.hdr.Values | Measure-Object -Maximum).Maximum; return ,($h.ws.Range($h.ws.Cells(3,1), $h.ws.Cells($h.lastRow, $lc)).Value2) }
  $FT = Plano $sch.tramo; $FB = Plano $sch.buzon
  $D = @{}; foreach ($n in 'TOPOGRAFIA','MECANICA DE SUELOS','ALCANTARILLADO','DATA BUZONES') { $D[$n] = Datos $n }
  $filaDe = @{}
  foreach ($n in 'TOPOGRAFIA','MECANICA DE SUELOS','ALCANTARILLADO') {
    $c = Col (Hoja $n) 'NOMBRE TRAMO'; $m = @{}; $arr = $D[$n]
    for ($r = 1; $r -le $arr.GetLength(0); $r++) { $v = [string]$arr[$r,$c]; if ($v -and -not $v.StartsWith('-') -and -not $m.ContainsKey($v.Trim())) { $m[$v.Trim()] = $r } }
    $filaDe[$n] = $m
  }
  $hT = Hoja 'TOPOGRAFIA'; $cC = Col $hT 'CUADRANTE'; $cE = Col $hT 'ESTADO TRAMO'
  $tr = New-Object System.Collections.ArrayList
  foreach ($name in $filaDe['TOPOGRAFIA'].Keys) {
    $r0 = $filaDe['TOPOGRAFIA'][$name]; $vals = New-Object System.Collections.ArrayList
    $rs = $filaDe[$MS][$name]; $ter = $null
    if ($rs) { $hS = Hoja $MS; $q = @('TIPO DE SUELO 1','LONG EXCA 1','TIPO DE SUELO 2','LONG EXCA 2' | ForEach-Object { $D[$MS][$rs, (Col $hS $_)] }); $ter = Terreno $q[0] $q[1] $q[2] $q[3] }
    foreach ($f in $FT) { if ($f.h -eq $MS -and $f.c -eq 'TERRENO') { [void]$vals.Add($ter); continue }
      # altura de excavación (topografía + cama) del terreno que se usa
      if ($f.h -eq $MS -and $f.c -eq 'ALTURA') { [void]$vals.Add($(if ($ter) { Conv $D[$MS][$rs, (Col $hS $(if ($ter -eq 'NORMAL') { 'H excavac (m)+CAMA2' } else { 'H excavac (m)+CAMA' }))] 'num' } else { $null })); continue }
      $rr = $filaDe[$f.h][$name]; if ($rr) { [void]$vals.Add((Conv $D[$f.h][$rr, (Col (Hoja $f.h) $f.c)] $f.t)) } else { [void]$vals.Add($null) } }
    [void]$tr.Add(@($name, (Conv $D['TOPOGRAFIA'][$r0,$cC] 'num'), $D['TOPOGRAFIA'][$r0,$cE], $vals.ToArray()))
  }
  $hB = Hoja $B; $arr = $D[$B]; $cBZ = Col $hB 'BZ'; $cBC = Col $hB 'CUADRANTE'; $cBE = Col $hB 'ESTADO DE BUZON'
  $colsB = @($FB | ForEach-Object { Col $hB $_.c })
  $bz = New-Object System.Collections.ArrayList
  for ($r = 1; $r -le $arr.GetLength(0); $r++) {
    $n = [string]$arr[$r,$cBZ]; if (-not $n -or $n.Trim() -eq '-' -or $n.Trim() -eq '') { continue }
    $vals = New-Object System.Collections.ArrayList
    for ($i = 0; $i -lt $FB.Count; $i++) { [void]$vals.Add((Conv $arr[$r, $colsB[$i]] $FB[$i].t)) }
    [void]$bz.Add(@($n.Trim(), (Conv $arr[$r,$cBC] 'num'), $arr[$r,$cBE], $vals.ToArray()))
  }
  $nt = $wb.Worksheets.Item('NO TOCAR'); $u = $nt.UsedRange; $na = $nt.Range($nt.Cells(1,1), $nt.Cells($u.Row + $u.Rows.Count - 1, 4)).Value2
  $cu = New-Object System.Collections.ArrayList
  for ($r = 1; $r -le $na.GetLength(0); $r++) { if ($null -ne $na[$r,1] -and $na[$r,2]) { [void]$cu.Add(@((Conv $na[$r,1] 'num'), $na[$r,2], $na[$r,3], $na[$r,4])) } }
  $obj = [ordered]@{ fecha = (Get-Date -Format 'dd/MM/yyyy HH:mm'); schema = $sch; t = $tr.ToArray(); b = $bz.ToArray(); cuad = $cu.ToArray() }
  $json = ConvertTo-Json -InputObject $obj -Depth 12 -Compress
  [IO.File]::WriteAllText($Catalogo, $json, (New-Object Text.UTF8Encoding $false))
  CerrarLibro $ex
  Write-Host "Catalogo: $($tr.Count) tramos, $($bz.Count) buzones"
  exit 0
}

$items = Get-Content -Raw -Encoding UTF8 $Cola | ConvertFrom-Json
$sch = Get-Content -Raw -Encoding UTF8 $Esquema | ConvertFrom-Json
$PERMITIDO = @{ tramo = (CamposPermitidos $sch.tramo); buzon = (CamposPermitidos $sch.buzon) }
$res = New-Object System.Collections.ArrayList
$sim = @{}  # en simulación recuerda lo que se habría escrito

if ($Aplicar) {
  $dirResp = Join-Path $salida 'RESPALDOS'; New-Item -ItemType Directory -Force -Path $dirResp | Out-Null
  $resp = Join-Path $dirResp ("RESPALDO_{0}_{1}" -f $stamp, $wb.Name)
  $wb.SaveCopyAs($resp)
  Write-Host "Respaldo: $resp"
  $xl.Calculation = -4135  # manual mientras escribe
  # que Excel no copie una fórmula a toda la columna de la tabla
  $autoFx = Prop $xl.AutoCorrect 'AutoFillFormulasInLists'; $xl.AutoCorrect.AutoFillFormulasInLists = $false
}

try {
  # 1) buzones nuevos, 2) tramos nuevos, 3) recalcular, 4) fichas (en orden de llegada)
  $items = @($items | Sort-Object creado)
  $orden = @($items | Where-Object { $_.tipo -eq 'nuevo_buzon' }) + @($items | Where-Object { $_.tipo -eq 'nuevo_tramo' }) + @('RECALC') + @($items | Where-Object { $_.tipo -eq 'cambios' })
  foreach ($r in $orden) {
    if ($r -eq 'RECALC') { if ($Aplicar) { $xl.Calculate(); foreach ($n in @($cache.Keys)) { $cache[$n].idx = @{} } }; continue }
    $out = [ordered]@{ id = $r.id; tipo = $r.tipo; nombre = $r.nombre; partida = ''; resultado = ''; detalle = ''; escritos = @() }
    try {
      if ($r.tipo -eq 'nuevo_buzon') {
        $h = Hoja $B; $idx = Indice $h 'BZ'
        if ($idx.ContainsKey((Norm $r.nombre))) { $out.resultado = 'ya existe'; $out.detalle = "fila $($idx[(Norm $r.nombre)])" }
        else {
          $cK = Col $h 'DENOMINACION'; $fila = 0
          $vals = $h.ws.Range($h.ws.Cells(3,$cK), $h.ws.Cells($h.lastRow,$cK)).Value2
          $ult = 0; for ($i = 1; $i -le $vals.GetLength(0); $i++) { if ($vals[$i,1]) { $ult = $i } }
          for ($i = $ult + 1; $i -le $vals.GetLength(0); $i++) { if (-not $vals[$i,1]) { $fila = $i + 2; break } }
          if (-not $fila) { throw 'No hay filas vacías en la tabla de DATA BUZONES' }
          $ws = $h.ws
          $num = [string]$r.numero; $numV = if ($num -match '^\d+$') { [double]$num } else { $num }
          Escribir $ws.Cells($fila, $cK) ([string]$r.denominacion)
          Escribir $ws.Cells($fila, (Col $h 'BUZON')) $numV
          if ($r.cuadrante) { $cv = [string]$r.cuadrante; Escribir $ws.Cells($fila, (Col $h 'CUADRANTE')) $(if ($cv -match '^\d+$') { [double]$cv } else { $cv }) }
          Escribir $ws.Cells($fila, (Col $h 'ESTADO DE BUZON')) ([string]$r.estadoRed)
          Escribir $ws.Cells($fila, (Col $h 'INTERVENIDO')) '1'
          if ($r.cotaTapa) { Escribir $ws.Cells($fila, (Col $h 'COTA TAPA')) ([double]$r.cotaTapa) }
          if ($r.cotaFondo) { Escribir $ws.Cells($fila, (Col $h 'COTA FONDO')) ([double]$r.cotaFondo) }
          if ($r.obs) { Escribir $ws.Cells($fila, (Col $h 'OBSERVACION')) ([string]$r.obs) }
          $idx[(Norm $r.nombre)] = $fila
          $out.resultado = 'aplicado'; $out.detalle = "fila $fila"
        }
      }
      elseif ($r.tipo -eq 'nuevo_tramo') {
        $h = Hoja 'TOPOGRAFIA'; $idx = Indice $h 'NOMBRE TRAMO'
        if ($idx.ContainsKey((Norm $r.nombre))) { $out.resultado = 'ya existe'; $out.detalle = "fila $($idx[(Norm $r.nombre)])" }
        else {
          $hb = Hoja $B; $ib = Indice $hb 'BZ'; $partes = @()
          foreach ($bz in @($r.ini, $r.fin)) {
            $k = Norm $bz
            if (-not $ib.ContainsKey($k)) { throw "El buzón $bz no está en DATA BUZONES" }
            $fb = $ib[$k]
            $partes += ,@($hb.ws.Cells($fb, (Col $hb 'DENOMINACION')).Value2, $hb.ws.Cells($fb, (Col $hb 'BUZON')).Value2)
          }
          $cPF = Col $h 'PF 1'; $fila = 0
          $lim = [Math]::Min([Math]::Min($h.lastRow, (Hoja 'MECANICA DE SUELOS').lastRow), (Hoja 'ALCANTARILLADO').lastRow)
          $vals = $h.ws.Range($h.ws.Cells(3,$cPF), $h.ws.Cells($lim,$cPF)).Value2
          for ($i = 1; $i -le $vals.GetLength(0); $i++) { if (-not $vals[$i,1]) { $fila = $i + 2; break } }
          if (-not $fila) { throw 'No hay filas vacías en TOPOGRAFIA dentro de las tablas de suelos y alcantarillado' }
          $ws = $h.ws
          Escribir $ws.Cells($fila, $cPF) $partes[0][0]
          Escribir $ws.Cells($fila, (Col $h 'BZ INICIAL')) $partes[0][1]
          Escribir $ws.Cells($fila, (Col $h 'PF 2')) $partes[1][0]
          Escribir $ws.Cells($fila, (Col $h 'BZ FINAL')) $partes[1][1]
          Escribir $ws.Cells($fila, (Col $h 'ESTADO TRAMO')) ([string]$r.estadoRed)
          Escribir $ws.Cells($fila, (Col $h 'INTERVENIDO')) 1
          if ($r.lh) { Escribir $ws.Cells($fila, (Col $h 'LH')) ([double]$r.lh) }
          foreach ($n in 'TOPOGRAFIA','MECANICA DE SUELOS','ALCANTARILLADO') { (Indice (Hoja $n) 'NOMBRE TRAMO')[(Norm $r.nombre)] = $fila }
          $out.resultado = 'aplicado'; $out.detalle = "fila $fila"
        }
      }
      else {
        # ficha: lista de cambios campo por campo
        $hechos = @(); $conf = @(); $omit = @(); $notas = @(); $suelo = @{}
        $perm = $PERMITIDO[[string]$r.objeto]; if (-not $perm) { throw 'El registro no dice si es tramo o buzón' }
        foreach ($c0 in $r.cambios) {
          $f = $perm["$($c0.h)|$($c0.c)"]
          if (-not $f -or ($f.h -eq $MS -and $f.c -eq 'ALTURA')) { $omit += "$($c0.l): el aplicativo no puede llenar ese campo"; continue }
          $c = [pscustomobject]@{ h = $f.h; c = $f.c; t = $f.t; d = $f.d; l = $c0.l; v = $c0.v; antes = $c0.antes }
          if ($f.t -eq 'st' -and [string]$c.v -ne '' -and $f.o -cnotcontains [string]$c.v) { $omit += "$($c.l): estado no válido"; continue }
          if ($c.h -eq $MS -and $c.c -in 'TERRENO','LONG EXCA 1') { $suelo[$c.c] = $c; continue }  # van juntos, después de la LH y las cotas
          $h = Hoja $c.h; $idx = Indice $h $CLAVE[$c.h]; $k = Norm $r.nombre
          if (-not $idx.ContainsKey($k)) { $omit += "$($c.l): no está en $($c.h)"; continue }
          $fila = $idx[$k]; $cell = $h.ws.Cells($fila, (Col $h $c.c))
          $congela = $cell.HasFormula -and ($c.t -eq 'date') -and ([string]$cell.Formula -match 'TODAY\(\)')
          # cota de salida o llegada: la tabla trae la fórmula "igual al fondo del buzón"; una cota distinta del campo la reemplaza
          $deFondo = $cell.HasFormula -and $c.h -eq 'TOPOGRAFIA' -and ($c.c -eq 'CS 1' -or $c.c -eq 'CLL 2') -and ([string]$cell.Formula -match '\[CF [12]\]|DATA BUZONES')
          if ($cell.HasFormula -and -not $congela -and -not $deFondo) { $omit += "$($c.l): es fórmula"; continue }
          $act = $cell.Value2; $sk = "$($c.h)|$fila|$($c.c)"
          if ($sim.ContainsKey($sk)) { $act = $sim[$sk] }
          $vacio = ($null -eq $act) -or ([string]$act).Trim() -eq '' -or (($c.t -eq 'date' -or $c.t -eq 'month') -and $act -is [double] -and $act -eq 0)
          if ($congela) { $vacio = $true }
          $nuevo = [string]$c.v
          switch ($c.t) {
            'date'  { $val = if ($nuevo) { FechaOA $nuevo } else { $null } }
            'month' { $val = if ($nuevo) { FechaOA ($nuevo + '-01') } else { $null } }
            'num'   { $val = if ($nuevo) { [double]::Parse($nuevo, [Globalization.CultureInfo]::InvariantCulture) } else { $null } }
            default { $val = if ($nuevo -match '^\d+$' -and ($act -is [double] -or $vacio) -and ($c.t -ne 'txt' -or $c.c -eq 'CUADRANTE')) { [double]$nuevo } else { $nuevo } }
          }
          $actS = ([string]$act).Trim().ToUpper()
          $igual = (-not $vacio) -and ((($val -is [double]) -and ($act -is [double]) -and [Math]::Abs($act - $val) -lt 1e-6) -or ($actS -eq ([string]$val).Trim().ToUpper()))
          if ($igual) { continue }
          if ($deFondo -and -not $sim.ContainsKey($sk)) { $vacio = $true }
          if ($c.t -eq 'st') {
            if ($actS -eq 'APROBADO') { $conf += "$($c.l): ya APROBADO en Excel"; continue }
          } elseif (-not $vacio -and -not (Igual $act $c.antes $c.t)) { $conf += "$($c.l): Excel tiene '$act', campo pedía '$nuevo'"; continue }
          if ($null -eq $val -or ($val -is [string] -and $val -eq '')) { $omit += "$($c.l): borrar no permitido"; continue }
          Escribir $cell $val; $sim[$sk] = $val; $hechos += $c.l; $out.escritos += "$($c.h)|$($c.c)"
          # estado APROBADO sin fecha en el registro: poner la fecha del día si la celda de fecha está vacía
          if ($c.t -eq 'st' -and $nuevo -eq 'APROBADO' -and $c.d -and -not (@($r.cambios) | Where-Object { $_.h -eq $c.h -and $_.c -eq $c.d })) {
            $cd = $h.ws.Cells($fila, (Col $h $c.d)); $dk = "$($c.h)|$fila|$($c.d)"
            $dv = if ($sim.ContainsKey($dk)) { $sim[$dk] } else { $cd.Value2 }
            $dcong = $cd.HasFormula -and ([string]$cd.Formula -match 'TODAY\(\)')
            if ((-not $cd.HasFormula -or $dcong) -and ($dcong -or $null -eq $dv -or ([string]$dv).Trim() -eq '' -or ($dv -is [double] -and $dv -eq 0))) {
              $hoy = (Get-Date).Date.ToOADate(); Escribir $cd $hoy; $sim[$dk] = $hoy; $hechos += "$($c.l) (fecha de hoy)"; $out.escritos += "$($c.h)|$($c.d)"
            }
          }
        }
        if ($suelo.Count) {
          $h = Hoja $MS; $idx = Indice $h $CLAVE[$MS]; $k = Norm $r.nombre; $cT = $suelo['TERRENO']; $cR = $suelo['LONG EXCA 1']
          if (-not $idx.ContainsKey($k)) { $omit += "Terreno: no está en $MS" }
          else {
            $fila = $idx[$k]; $sk = "$MS|$fila|TERRENO"
            # una longitud con fórmula cuenta como llena aunque todavía no se haya recalculado
            $q = @('TIPO DE SUELO 1','LONG EXCA 1','TIPO DE SUELO 2','LONG EXCA 2' | ForEach-Object { $x = $h.ws.Cells($fila, (Col $h $_)); if ($x.HasFormula -and $_ -like 'LONG*') { 'formula' } else { $x.Value2 } })
            $actT = Terreno $q[0] $q[1] $q[2] $q[3]; $actR = if ($actT -eq 'AMBOS') { if ($q[1] -eq 'formula') { $h.ws.Cells($fila, (Col $h 'LONG EXCA 1')).Value2 } else { $q[1] } } else { $null }
            if ($sim.ContainsKey($sk)) { $actT = $sim[$sk][0]; $actR = $sim[$sk][1] }
            $ter = if ($cT -and [string]$cT.v) { [string]$cT.v } elseif (-not $cT) { $actT } else { $null }
            $roc = if ($ter -ne 'AMBOS') { $null } elseif ($cR -and [string]$cR.v) { [double]::Parse([string]$cR.v, [Globalization.CultureInfo]::InvariantCulture) } else { $actR }
            $mismoR = ($ter -ne 'AMBOS') -or (($roc -is [double]) -and ($actR -is [double]) -and [Math]::Abs($roc - $actR) -lt 1e-6)
            if (-not $ter) { $omit += 'Terreno: borrar no permitido' }
            elseif ($cR -and $ter -ne 'AMBOS') { $omit += 'Excavación en rocoso: solo se escribe cuando el terreno es AMBOS' }
            elseif ($ter -eq 'AMBOS' -and (-not ($roc -is [double]) -or $roc -le 0)) { $omit += 'Terreno: faltan los metros en rocoso' }
            elseif ($actT -eq $ter -and $mismoR) { }
            elseif ($actT -and $actT -ne $ter -and $actT -ne [string]$cT.antes) { $conf += "Terreno: Excel tiene '$actT', campo pedía '$ter'" }
            elseif ($actT -eq 'AMBOS' -and $ter -eq 'AMBOS' -and -not (Igual $actR $cR.antes 'num')) { $conf += "Excavación en rocoso: Excel tiene '$actR', campo pedía '$roc'" }
            else {
              $tot = $null
              if ($Aplicar) { $xl.Calculate(); $li = $h.ws.Cells($fila, (Col $h 'LI')).Value2; $tot = if ($li -is [double]) { $li - 1.6 } else { 0.0 } }
              if ($null -ne $tot -and $tot -le 0) { $omit += 'Terreno: la longitud inclinada del Excel no pasa de 1.60; completa la LH y las cotas' }
              elseif ($null -ne $tot -and $roc -and $roc -ge $tot) { $omit += "Terreno: los metros en rocoso ($roc) no pueden llegar a la excavación total ($([Math]::Round($tot, 3)))" }
              else {
                $notas = EscribirTerreno $h $fila $ter $roc; $sim[$sk] = @($ter, $roc)
                if ($cT) { $hechos += $cT.l; $out.escritos += "$MS|TERRENO" }
                if ($cR) { $hechos += $cR.l; $out.escritos += "$MS|LONG EXCA 1" }
              }
            }
          }
        }
        $out.partida = ($r.cambios | ForEach-Object { $_.l }) -join ' | '
        $out.resultado = if ($conf -or $omit) { if ($hechos) { 'parcial' } else { 'conflicto' } } elseif ($hechos) { 'aplicado' } else { 'igual' }
        $out.detalle = (@("escritos: $($hechos.Count)") + $conf + $omit + $notas) -join ' · '
      }
    } catch { $out.resultado = 'error'; $out.detalle = $_.Exception.Message }
    [void]$res.Add([pscustomobject]$out)
  }
} finally {
  if ($Aplicar) { $xl.AutoCorrect.AutoFillFormulasInLists = $autoFx; $xl.Calculation = $calc; $xl.Calculate(); $wb.Save() }
  CerrarLibro $ex
}

$modo = if ($Aplicar) { 'APLICADO' } else { 'SIMULACION' }
if (-not $Resultado) { $Resultado = Join-Path $salida "resultado_$modo`_$stamp.json" }
ConvertTo-Json -InputObject @($res) -Depth 4 | Set-Content -Encoding UTF8 $Resultado
$pend = $res | Where-Object { $_.resultado -in 'no encontrado','error','omitido','conflicto','parcial' }
if ($pend) { $pend | CsvSeguro | Export-Csv -NoTypeInformation -Encoding UTF8 (Join-Path $salida "PENDIENTES_CAMPO_$stamp.csv") }
Write-Host "== $modo =="
$res | Group-Object resultado | ForEach-Object { Write-Host ("{0,-14} {1}" -f $_.Name, $_.Count) }
$res | Format-Table nombre, resultado, detalle -AutoSize | Out-String -Width 220 | Write-Host
