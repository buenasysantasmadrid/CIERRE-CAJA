// ============================================================================
// ALBARANES: meses pasados plegados (08/12/2026, Luciana).
// En cada pestaña de proveedor cada mes es: fila "FECHA…" (cabecera), las
// filas del mes y la fila del total ("ENERO", "FEBRERO"…). Los meses
// anteriores al mes pasado se agrupan (de la cabecera a la última fila del
// mes) y se pliegan: solo se ve la fila del total, con el + para abrirlo.
// Así lo del mes pasado y el actual sale arriba al abrir la pestaña.
// Un grupo que ya existe no se toca (si Luciana lo abrió, se queda abierto).
// Los programas siguen escribiendo en sus filas como siempre.
// Corre con actualizarPendientes (cada 2 h); a mano: ?agruparMeses=1.
// ============================================================================
var MESES_AGRUPAR_ = ['ENERO', 'FEBRERO', 'MARZO', 'ABRIL', 'MAYO', 'JUNIO', 'JULIO', 'AGOSTO', 'SEPTIEMBRE', 'OCTUBRE', 'NOVIEMBRE', 'DICIEMBRE'];

function agruparMesesAlbaranes_(anio) {
  anio = Number(anio) || new Date().getFullYear();
  var id = buscarEnIndice_('ALBARANES', String(anio));
  if (!id) return { ok: false, error: 'No hay ALBARANES ' + anio };
  var hoy = new Date();
  // Se pliegan los meses (0-11) anteriores al mes pasado; en un año ya
  // terminado, hasta octubre (noviembre y diciembre abiertos).
  var limite = anio < hoy.getFullYear() ? 10 : (anio > hoy.getFullYear() ? -1 : hoy.getMonth() - 1);
  var ss = SpreadsheetApp.openById(id);
  var hechos = [];
  ss.getSheets().forEach(function (hoja) {
    var ultima = hoja.getLastRow();
    if (ultima < 10) return;
    var a = hoja.getRange(1, 1, ultima, 1).getDisplayValues().map(function (f) { return String(f[0]).trim().toUpperCase(); });
    var nuevos = 0, cabecera = -1;
    for (var i = 0; i < a.length; i++) {
      if (a[i] === 'FECHA') { cabecera = i + 1; continue; }
      var mes = MESES_AGRUPAR_.indexOf(a[i]);
      if (mes === -1 || cabecera === -1) continue;
      var desde = cabecera, hasta = i; // de la cabecera a la fila antes del total
      cabecera = -1;
      if (mes >= limite || hasta - desde < 1) continue;
      var grupo = null;
      try { grupo = hoja.getRowGroup(desde + 1, 1); } catch (e) { grupo = null; }
      if (grupo) continue;
      hoja.getRange(desde, 1, hasta - desde + 1, 1).shiftRowGroupDepth(1);
      try { hoja.getRowGroup(desde + 1, 1).collapse(); } catch (e) {}
      nuevos++;
    }
    if (nuevos) hechos.push(hoja.getName() + ': ' + nuevos);
  });
  return { ok: true, anio: anio, plegados: hechos };
}
