// ============================================================================
// Pestaña "FIN DE MES" en ALBARANES (06/12/2026, Luciana): lo mismo que los
// emails del día 3 (FacturasQueFaltan.gs) y del día 5 (Contables.gs,
// "lo que falta antes de mandar a los contables"), juntos y a la vista.
// Se elige el mes en B2 (o se marca "Actualizar" en E2) y se rellena sola.
// No manda emails ni toca nada: solo mira.
// ============================================================================

var FIN_DE_MES_PESTANA_ = 'FIN DE MES';
var FIN_DE_MES_PRIMERA_FILA_ = 5;
ALBARANES_PESTANAS_EXCLUIDAS_.push(FIN_DE_MES_PESTANA_);

function asegurarPestanaFinDeMes_(ss) {
  var hoja = ss.getSheetByName(FIN_DE_MES_PESTANA_);
  if (hoja) return hoja;
  var anio = anioDePlanillaAlbaranes_(ss);
  var meses = MESES_MAYUS_.map(function (m) { return m.charAt(0) + m.slice(1).toLowerCase() + ' ' + anio; });
  var informe = ss.getSheetByName(INFORME_MES_PESTANA_);
  hoja = ss.insertSheet(FIN_DE_MES_PESTANA_, informe ? informe.getIndex() : 0);
  hoja.getRange('A1').setValue('FIN DE MES: lo que falta').setFontWeight('bold').setFontSize(13);
  hoja.getRange('A2').setValue('Mes:').setFontWeight('bold').setHorizontalAlignment('right');
  var hoy = new Date(), mesAnt = new Date(hoy.getFullYear(), hoy.getMonth() - 1, 1);
  hoja.getRange('B2').setNumberFormat('@').setValue(meses[mesAnt.getFullYear() === anio ? mesAnt.getMonth() : 0])
    .setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(meses, true).setAllowInvalid(false).build())
    .setFontWeight('bold').setBackground('#fff2cc');
  hoja.getRange('D2').setValue('Actualizar:').setFontWeight('bold').setHorizontalAlignment('right');
  hoja.getRange('E2').insertCheckboxes();
  hoja.setColumnWidth(1, 70); hoja.setColumnWidth(2, 300); hoja.setColumnWidth(3, 420); hoja.setColumnWidth(4, 110); hoja.setColumnWidth(5, 90);
  hoja.setFrozenRows(FIN_DE_MES_PRIMERA_FILA_ - 1);
  return hoja;
}

function alEditarFinDeMes_(e) {
  var hoja = e.range.getSheet();
  if (e.range.getRow() !== 2) return;
  var col = e.range.getColumn();
  if (col !== 2 && col !== 5) return;
  if (col === 5 && hoja.getRange('E2').getValue() !== true) return;
  generarFinDeMesEnHoja_(hoja);
}

function generarFinDeMesEnHoja_(hoja) {
  var mes = mesDelInforme_(hoja);
  hoja.getRange('E2').setValue(false);
  if (mes === -1) { hoja.getRange('A3').setValue('Elige primero el mes en B2'); return; }
  var anio = anioDePlanillaAlbaranes_(hoja.getParent());
  hoja.getRange('A3').setValue('Mirando ' + MESES_MAYUS_[mes].toLowerCase() + '… (1-2 minutos)').setFontColor('#b06000');
  SpreadsheetApp.flush();
  try {
    var bloques = bloquesFinDeMes_(anio, mes);
    escribirFinDeMes_(hoja, bloques);
    hoja.getRange('A3').setValue('Actualizado el ' + Utilities.formatDate(new Date(), 'Europe/Madrid', 'dd/MM HH:mm') +
      '. Cambia el mes en B2 o marca "Actualizar" para volver a mirar.').setFontColor('#666666');
  } catch (err) {
    hoja.getRange('A3').setValue('No se pudo hacer: ' + (err && err.message || err)).setFontColor('#c0392b');
  }
}

// Los apartados: [{titulo, color, vacio, filas: [[qué, detalle, importe, fecha]]}]
function bloquesFinDeMes_(anio, mes) {
  var periodo = anio + '-' + ('0' + (mes + 1)).slice(-2);
  var faltan = facturasQueFaltan_(anio, mes);
  var res = paqueteContables_(periodo, false, true);
  if (!res.ok || !res.datos) throw new Error(res.error || 'no salió lo de los contables');
  var d = res.datos;
  var corta = function (f) { return f ? fechaCorta_(String(f).slice(0, 10)) : ''; };
  // Nº que la hoja guardó como fecha ("1/4378", "01/01"): no se puede recuperar.
  var num = function (n) {
    if (n instanceof Date || /GMT/.test(String(n))) return '(nº guardado como fecha en la hoja)';
    n = String(n == null ? '' : n).trim();
    return n ? 'nº ' + n : '';
  };
  // "Falta la factura del mes" ya sale en el primer apartado.
  var esperan = d.pend.esperanMes.filter(function (x) { return !/FALTA LA FACTURA DEL MES/.test(x.proveedor + ' ' + (x.numero || '')); });
  return [
    { titulo: '📋 Facturas que faltan (las de cada mes y lo cobrado en el banco sin factura)', color: '#d35400', vacio: 'Están todas.',
      filas: faltan.map(function (f) { return [f.proveedor, f.que, '', '']; }) },
    { titulo: '📄 Facturas cargadas cuyo PDF no llegó por email', color: '#c0392b', vacio: 'Todas tienen su PDF.',
      filas: d.sinPdf.map(function (f) { return [f.proveedor, num(f.numero), f.total, corta(f.fecha)]; }) },
    { titulo: '📦 Albaranes que esperan factura', color: '#e67e22', vacio: 'Ninguno.',
      filas: esperan.map(function (x) { return [x.proveedor, x.numero || '', x.total, corta(x.fecha)]; }) },
    { titulo: '💶 Diferencias entre facturas y albaranes', color: '#2471a3', vacio: 'Cuadran.',
      filas: d.difs.map(function (x) { return [x.proveedor, 'facturas ' + euros_(x.facturas) + ' · albaranes ' + euros_(x.sumaAlbaranes), x.dif, '']; }) },
    { titulo: '💳 Falta pagar', color: '#2471a3', vacio: 'Todo pagado.',
      filas: d.pend.sinPagar.map(function (x) { return [x.proveedor, num(x.numero), Number(x.importe) || 0, corta(x.fecha)]; }) },
    { titulo: '✅ Facturas del mes para los contables: ' + d.facturas.length + ' (' + euros_(d.facturas.reduce(function (s, f) { return s + f.total; }, 0)) + ')', color: '#1e8449',
      vacio: 'Cuando esté todo, pincha HASTA AQUÍ en la pestaña INFORME MES.', filas: [] }
  ];
}

function escribirFinDeMes_(hoja, bloques) {
  var ini = FIN_DE_MES_PRIMERA_FILA_;
  var ultima = Math.max(hoja.getMaxRows(), ini);
  hoja.getRange(ini, 1, ultima - ini + 1, 5).breakApart().clearContent().clearFormat();
  var valores = [], formatos = [];
  bloques.forEach(function (b) {
    valores.push([b.titulo + (b.filas.length ? '  (' + b.filas.length + ')' : ''), '', '', '', '']);
    formatos.push({ tipo: 'titulo', color: b.color });
    if (!b.filas.length) { valores.push(['', '✔ ' + b.vacio, '', '', '']); formatos.push({ tipo: 'vacio' }); }
    else {
      valores.push(['', 'Qué', 'Detalle', 'Importe', 'Fecha']); formatos.push({ tipo: 'cabecera', color: b.color });
      b.filas.forEach(function (f, i) { valores.push(['', f[0], f[1], f[2] === '' ? '' : f[2], f[3]]); formatos.push({ tipo: 'fila', par: i % 2 }); });
    }
    valores.push(['', '', '', '', '']); formatos.push({ tipo: 'hueco' });
  });
  if (hoja.getMaxRows() < ini + valores.length) hoja.insertRowsAfter(hoja.getMaxRows(), ini + valores.length - hoja.getMaxRows());
  hoja.getRange(ini, 1, valores.length, 5).setValues(valores).setVerticalAlignment('middle').setWrap(true);
  hoja.getRange(ini, 4, valores.length, 1).setNumberFormat('#,##0.00 €');
  formatos.forEach(function (f, i) {
    var r = ini + i;
    if (f.tipo === 'titulo') hoja.getRange(r, 1, 1, 5).merge().setFontWeight('bold').setFontSize(12).setFontColor('#ffffff').setBackground(f.color).setWrap(false);
    else if (f.tipo === 'cabecera') hoja.getRange(r, 2, 1, 4).setFontWeight('bold').setFontColor(f.color).setBackground('#f3f3f3');
    else if (f.tipo === 'vacio') hoja.getRange(r, 2, 1, 4).merge().setFontColor('#1e8449');
    else if (f.tipo === 'fila' && f.par) hoja.getRange(r, 2, 1, 4).setBackground('#f9f9f9');
  });
}

// Claude: GET ?finDeMes=AAAA-MM (crea la pestaña si no está y la rellena).
function rehacerFinDeMes_(periodo) {
  var m = /^(\d{4})-(\d{2})$/.exec(periodo);
  if (!m) return { ok: false, error: 'Mes no válido (AAAA-MM)' };
  var id = buscarEnIndice_('ALBARANES', m[1]);
  if (!id) return { ok: false, error: 'No hay ALBARANES ' + m[1] };
  var ss = SpreadsheetApp.openById(id);
  var hoja = asegurarPestanaFinDeMes_(ss);
  instalarTriggerInformeMes_(id);
  var mes = Number(m[2]) - 1;
  hoja.getRange('B2').setValue(MESES_MAYUS_[mes].charAt(0) + MESES_MAYUS_[mes].slice(1).toLowerCase() + ' ' + m[1]);
  generarFinDeMesEnHoja_(hoja);
  return { ok: true, estado: hoja.getRange('A3').getValue(), filas: hoja.getLastRow() };
}
