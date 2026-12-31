# Funciones comunes para abrir y leer Excel sin perder datos. Lo usan aplicar_cola.ps1 y aplicar_domiciliarias.ps1.
# Un Excel recién abierto rechaza llamadas por unos segundos (RPC_E_CALL_REJECTED) y PowerShell toma esas lecturas como vacías.
# El filtro de mensajes hace que Windows repita la llamada rechazada, hasta 90 segundos, en vez de devolver el error.
if ($env:OS -eq 'Windows_NT') {
  Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
namespace ControlCampo {
  [ComImport, Guid("00000016-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
  public interface IOleMessageFilter {
    [PreserveSig] int HandleInComingCall(int tipo, IntPtr tarea, int ms, IntPtr info);
    [PreserveSig] int RetryRejectedCall(IntPtr tarea, int ms, int rechazo);
    [PreserveSig] int MessagePending(IntPtr tarea, int ms, int tipo);
  }
  public class Filtro : IOleMessageFilter {
    static Filtro actual;
    [DllImport("ole32.dll")] static extern int CoRegisterMessageFilter(IOleMessageFilter nuevo, out IOleMessageFilter anterior);
    public static int Registrar() { IOleMessageFilter a; actual = new Filtro(); return CoRegisterMessageFilter(actual, out a); }
    public int HandleInComingCall(int tipo, IntPtr tarea, int ms, IntPtr info) { return 0; }
    public int RetryRejectedCall(IntPtr tarea, int ms, int rechazo) { return ms < 90000 ? 250 : -1; }
    public int MessagePending(IntPtr tarea, int ms, int tipo) { return 2; }
  }
}
'@
  $hr = [ControlCampo.Filtro]::Registrar()
  if ($hr -ne 0) { throw "No se pudo preparar la comunicacion con Excel (codigo $hr)" }
}

# Un texto que empieza con = + - @ sería una fórmula en Excel: se antepone ' para que quede como texto y no se ejecute.
function TextoSeguro($v) { if ($v -is [string] -and $v -match '^[=+@-].') { return "'" + $v }; return $v }
# Lo mismo para los CSV de pendientes, que se abren con Excel. En un CSV el ' se ve, pero la fórmula no se ejecuta.
function CsvSeguro { process { $o = [ordered]@{}; foreach ($p in $_.psobject.Properties) { $v = if ($p.Value -is [array]) { $p.Value -join ' ' } else { $p.Value }; $o[$p.Name] = if ($v -is [string] -and $v -match '^\s*[=+@-]') { "'" + $v } else { $v } }; [pscustomobject]$o } }
# Campos que el aplicativo puede llenar, según el esquema de la PC: "hoja|columna" -> campo.
# El tipo y las opciones salen de aquí y no de lo que manda el celular, para que nadie pueda disfrazar un cambio.
function CamposPermitidos($secciones) { $m = @{}; foreach ($s in $secciones) { foreach ($b in $s[1]) { foreach ($f in $b[1]) { $m["$($f.h)|$($f.c)"] = $f } } }; return $m }

# Lee una propiedad y falla si Excel no responde; con $objeto.Propiedad, PowerShell devolvería vacío sin avisar.
function Prop($objeto, [string]$nombre) {
  if ($null -eq $objeto) { throw "Excel no respondio al leer $nombre" }
  $err = $null
  for ($i = 0; $i -lt 10; $i++) {
    try { return ,($objeto.GetType().InvokeMember($nombre, [Reflection.BindingFlags]::GetProperty, $null, $objeto, $null)) }
    catch { $err = $_; Start-Sleep -Milliseconds 500 }
  }
  throw "Excel no respondio al leer ${nombre}: $($err.Exception.Message)"
}
function Asignar($objeto, [string]$nombre, $valor) {
  if ($null -eq $objeto) { throw "Excel no respondio al escribir $nombre" }
  if ($valor -is [psobject]) { $valor = $valor.psobject.BaseObject }
  [void]$objeto.GetType().InvokeMember($nombre, [Reflection.BindingFlags]::SetProperty, $null, $objeto, @($valor))
}

# Usa el libro si el usuario ya lo tiene abierto; si no, abre un Excel aparte y oculto, para no tocar sus otros libros.
function AbrirLibro([string]$ruta) {
  if (-not (Test-Path -LiteralPath $ruta)) { throw "No encuentro el Excel $ruta" }
  $nombre = Split-Path -Leaf $ruta; $xl = $null
  try { $xl = [Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application') } catch {}
  if ($xl) { foreach ($w in (Prop $xl 'Workbooks')) { if ((Prop $w 'Name') -eq $nombre) { return @{ xl = $xl; wb = $w; propio = $false } } } }
  $xl = New-Object -ComObject Excel.Application
  try {
    Asignar $xl 'Visible' $false; Asignar $xl 'DisplayAlerts' $false
    $libros = Prop $xl 'Workbooks'; $wb = $null
    for ($i = 0; $i -lt 6; $i++) {
      $wb = $libros.Open($ruta, 0)  # 0 = no preguntar por los vínculos a otros libros
      if (-not (Prop $wb 'ReadOnly')) { break }
      # la corrida anterior puede tardar unos segundos en soltar el archivo
      if ($i -lt 5) { $wb.Close($false); $wb = $null; Start-Sleep -Seconds 3 }
    }
    for ($i = 0; $i -lt 60 -and -not (Prop $xl 'Ready'); $i++) { Start-Sleep -Milliseconds 500 }
    return @{ xl = $xl; wb = $wb; propio = $true }
  } catch { try { $xl.Quit() } catch {}; throw }
}
function CerrarLibro($e) {
  if (-not $e -or -not $e.propio) { return }
  try { $e.wb.Close($false) } catch {}
  try { $e.xl.Quit() } catch {}
  foreach ($o in $e.wb, $e.xl) { try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($o) } catch {} }
  $e.wb = $null; $e.xl = $null
  [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
