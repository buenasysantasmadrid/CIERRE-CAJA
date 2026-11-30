// ============================================================================
// Facturas pagadas por el banco (30/11/2026, Luciana)
// Si un pago del banco cubre una factura que en ALBARANES sigue "NO PAGADO",
// se pone como pagada: TARJETA/TRANSFERENCIA y DIA DE PAGO = día del pago.
//
// Quién encuentra cuáles: la hoja BANCO (Banco.gs marcarPagadas_), pestaña
// "MARCAR PAGADAS" (Año, Pestaña, Fila, ID app, Fecha factura, Nº, Importe,
// Pagada el, Banco, Movimiento). Aquí solo se cambia lo que sigue sin pagar.
// - Fila cargada desde la caja (tiene ID app): se cambia el movimiento de la
//   caja, igual que al tocar "No pagado" en la app (cambiarFormaPagoAlbaran_),
//   para que al volver a guardar ese día no vuelva a salir NO PAGADO.
// - Fila sin ID (factura del email, cargada a mano): se escribe en ALBARANES.
// Corre con actualizarPendientes (cada 2 horas), antes de hacer PENDIENTES.
// ============================================================================

var PAGADAS_BANCO_PESTANA_ = 'MARCAR PAGADAS';

function marcarPagadasPorBanco() {
  var hecho = marcarPagadasPorBanco_();
  Logger.log(JSON.stringify(hecho));
  return hecho;
}

function marcarPagadasPorBanco_() {
  var h = SpreadsheetApp.openById(PENDIENTES_BANCO_ID_).getSheetByName(PAGADAS_BANCO_PESTANA_);
  if (!h || h.getLastRow() < 2) return { marcadas: [], errores: [] };
  var filas = h.getRange(2, 1, h.getLastRow() - 1, 10).getValues();
  var marcadas = [], errores = [], planillas = {};

  filas.forEach(function (v) {
    var anio = String(v[0] || '').trim(), pestana = String(v[1] || '').trim();
    var fechaFact = v[4], numero = String(v[5] == null ? '' : v[5]).trim(), importe = Number(v[6]) || 0, pagadaEl = v[7];
    if (!anio || !pestana || !(fechaFact instanceof Date) || !(pagadaEl instanceof Date) || !importe) return;
    var texto = pestana + ' ' + Utilities.formatDate(fechaFact, 'Europe/Madrid', 'dd/MM/yyyy') + (numero ? ' nº ' + numero : '') + ' (' + importe.toFixed(2) + ' €)';
    try {
      if (!(anio in planillas)) { var idp = buscarEnIndice_('ALBARANES', anio); planillas[anio] = idp ? SpreadsheetApp.openById(idp) : null; }
      var ss = planillas[anio];
      if (!ss) { errores.push(texto + ': no hay ALBARANES ' + anio); return; }
      var hoja = ss.getSheetByName(pestana);
      if (!hoja) { errores.push(texto + ': no existe la pestaña'); return; }
      var f = buscarFilaPagadaBanco_(hoja, Number(v[2]) || 0, String(v[3] || '').trim(), fechaFact, numero, importe);
      if (!f) { errores.push(texto + ': no la encuentro en ALBARANES'); return; }
      if (!sigueSinPagarBanco_(f)) return; // ya la marcó alguien

      var diaPago = Utilities.formatDate(pagadaEl, 'Europe/Madrid', 'yyyy-MM-dd');
      var fechaCaja = f.id ? fechaCajaDeIdAlbaranes_(ss, f.id) : '';
      if (fechaCaja) {
        var r = cambiarFormaPagoAlbaran_({ idMovimiento: f.id, fecha: fechaCaja, nuevaFormaPago: 'transferencia', fechaPago: diaPago });
        if (!r || !r.ok) { errores.push(texto + ': ' + ((r && r.error) || 'no se pudo cambiar en la caja')); return; }
      } else {
        if (f.mapa.formaPago == null || f.mapa.diaPago == null) { errores.push(texto + ': la pestaña no tiene FORMA DE PAGO / DIA DE PAGO'); return; }
        hoja.getRange(f.fila, f.mapa.formaPago + 1).setValue('TARJETA/TRANSFERENCIA');
        hoja.getRange(f.fila, f.mapa.diaPago + 1).setValue(fechaComoDate_(diaPago)).setNumberFormat('dd/MM/yyyy').setFontWeight('bold');
      }
      marcadas.push(texto + ' → pagada el ' + Utilities.formatDate(pagadaEl, 'Europe/Madrid', 'dd/MM/yyyy') + ' (' + (v[8] || 'banco') + ')');
    } catch (err) { errores.push(texto + ': ' + (err.message || err)); }
  });
  if (marcadas.length) { try { invalidarCacheListados_(); } catch (e) {} }
  return { marcadas: marcadas, errores: errores };
}

// La fila de esa factura: primero la que dijo el BANCO (si sigue siendo
// ella), si no por ID app o por fecha + importe (+ nº) en toda la pestaña.
function buscarFilaPagadaBanco_(hoja, filaPista, id, fechaFact, numero, importe) {
  var encs = filasEncabezadoAlbaranes_(hoja);
  if (!encs.length) return null;
  var ultima = hoja.getLastRow();
  var valores = hoja.getRange(1, 1, ultima, ALBARANES_ANCHO_).getValues();
  var ids = hoja.getRange(1, ALBARANES_COL_ID_, ultima, 1).getValues();
  var dia = Utilities.formatDate(fechaFact, 'Europe/Madrid', 'yyyy-MM-dd');
  var mapas = {};
  function mapaDe(fila) {
    var enc = 0;
    encs.forEach(function (e) { if (e < fila) enc = e; });
    if (!enc) return null;
    if (!mapas[enc]) mapas[enc] = mapaColumnasAlbaranes_(valores[enc - 1]);
    return mapas[enc];
  }
  function datos(fila) {
    var m = mapaDe(fila);
    if (!m || m.fecha == null || m.importe == null) return null;
    var r = valores[fila - 1];
    return { fila: fila, mapa: m, id: String(ids[fila - 1][0] || '').trim(), fila_: r };
  }
  function esElla(d) {
    if (!d) return false;
    var r = d.fila_, m = d.mapa;
    if (id && d.id) return d.id === id;
    if (!(r[m.fecha] instanceof Date) || Utilities.formatDate(r[m.fecha], 'Europe/Madrid', 'yyyy-MM-dd') !== dia) return false;
    if (Math.abs((Number(r[m.importe]) || 0) - importe) > 0.02) return false;
    var n = m.factura != null ? String(r[m.factura] == null ? '' : r[m.factura]).trim() : '';
    return !numero || !n || n === numero;
  }
  var d = filaPista > 0 && filaPista <= ultima ? datos(filaPista) : null;
  if (esElla(d)) return d;
  for (var f = 1; f <= ultima; f++) {
    if (encs.indexOf(f) > -1) continue;
    d = datos(f);
    if (esElla(d)) return d;
  }
  return null;
}

function sigueSinPagarBanco_(d) {
  var r = d.fila_, m = d.mapa;
  if (m.diaPago != null && r[m.diaPago] instanceof Date) return false;
  var forma = m.formaPago != null ? normalizarClave_(r[m.formaPago]) : '';
  var obs = m.obs != null ? String(r[m.obs] || '') : '';
  if (/(^|·\s*)PAGADO/.test(obs)) return false;
  return forma === 'NO PAGADO' || /SIN\s+PAGAR|NO\s+PAGAD[OA]/i.test(obs);
}

// Fecha de la caja en la que se cargó ese gasto (pestaña oculta "IDs app").
function fechaCajaDeIdAlbaranes_(ss, id) {
  var h = ss.getSheetByName(ALBARANES_HOJA_IDS_);
  if (!h || h.getLastRow() < 2) return '';
  var v = h.getRange(2, 1, h.getLastRow() - 1, 2).getValues();
  for (var i = 0; i < v.length; i++) {
    if (String(v[i][0]) === id) return textoFechaIds_(v[i][1]);
  }
  return '';
}
