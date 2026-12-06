// Botón "HASTA AQUÍ" en ALBARANES › INFORME MES (05/12/2026, Luciana):
// al marcar la casilla se hace el paquete de los contables del mes de B2
// (ZIP + INFORME MES, carpeta Contables/AAAA-MM) y se manda por email. Ese
// momento es el corte: lo que llegue después va al paquete del mes siguiente.
// Pinchar otra vez lo rehace con lo que haya y lo vuelve a mandar.
var HASTA_AQUI_TITULO_ = 'H1:I1', HASTA_AQUI_CASILLA_ = 'H2:I2', HASTA_AQUI_ESTADO_ = 'H3:I3';

function asegurarBotonHastaAqui_(hoja) {
  if (hoja.getRange('H1').getValue() === 'HASTA AQUÍ') return;
  hoja.setColumnWidth(8, 150); hoja.setColumnWidth(9, 150);
  hoja.getRange(HASTA_AQUI_TITULO_).merge().setValue('HASTA AQUÍ')
    .setFontSize(16).setFontWeight('bold').setFontColor('#ffffff').setBackground('#1e8e3e').setHorizontalAlignment('center').setVerticalAlignment('middle');
  hoja.getRange(HASTA_AQUI_CASILLA_).merge().insertCheckboxes().setValue(false)
    .setFontSize(30).setFontColor('#ffffff').setBackground('#1e8e3e').setHorizontalAlignment('center').setVerticalAlignment('middle');
  hoja.getRange(HASTA_AQUI_ESTADO_).merge().setWrap(true).setFontSize(9).setHorizontalAlignment('center').setVerticalAlignment('middle');
  hoja.getRange('H1:I3').setBorder(true, true, true, true, false, false, '#137333', SpreadsheetApp.BorderStyle.SOLID_THICK);
  hoja.setRowHeight(2, 46);
  estadoHastaAqui_(hoja, 'verde', 'Enviar las facturas del mes elegido a los contables');
}

function estadoHastaAqui_(hoja, color, texto) {
  // 06/12/2026: ya no hay botón en H1:I3 (va por el menú, MenuAlbaranes.gs): el aviso sale en A3.
  if (hoja.getRange('H1').getValue() !== 'HASTA AQUÍ') {
    hoja.getRange('A3').setValue(texto).setFontColor({ verde: '#666666', naranja: '#b06000', hecho: '#137333', error: '#c0392b' }[color]);
    return;
  }
  var fondo = { verde: '#1e8e3e', naranja: '#f9ab00', hecho: '#e6f4ea', error: '#f4c7c3' }[color];
  var letra = color === 'verde' ? '#ffffff' : (color === 'hecho' ? '#137333' : '#202124');
  hoja.getRange('H1:I3').setBackground(fondo);
  hoja.getRange('H1').setFontColor(letra);
  hoja.getRange('H2').setFontColor(letra);
  hoja.getRange('H3').setValue(texto).setFontColor(letra);
}

// Desde alEditarAlbaranes: la casilla se marcó.
function alPincharHastaAqui_(hoja) {
  if (hoja.getRange('H2').getValue() !== true) return;
  var mes = mesDelInforme_(hoja);
  if (mes === -1) { hoja.getRange('H2').setValue(false); estadoHastaAqui_(hoja, 'error', 'Elige primero el mes en B2'); return; }
  var periodo = anioDePlanillaAlbaranes_(hoja.getParent()) + '-' + ('0' + (mes + 1)).slice(-2);
  PropertiesService.getScriptProperties().setProperty('hasta_aqui_pedido', JSON.stringify({ periodo: periodo, id: hoja.getParent().getId() }));
  estadoHastaAqui_(hoja, 'naranja', 'Preparando el paquete de ' + MESES_MAYUS_[mes].toLowerCase() + '… (2-3 minutos)');
  // Se hace aparte (puede tardar más de lo que deja una edición).
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'hacerHastaAqui') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('hacerHastaAqui').timeBased().after(1000).create();
}

function hacerHastaAqui() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'hacerHastaAqui') ScriptApp.deleteTrigger(t); });
  var props = PropertiesService.getScriptProperties();
  var pedido = props.getProperty('hasta_aqui_pedido');
  if (!pedido) return;
  props.deleteProperty('hasta_aqui_pedido');
  pedido = JSON.parse(pedido);
  var hoja = SpreadsheetApp.openById(pedido.id).getSheetByName(INFORME_MES_PESTANA_);
  var mesTxt = MESES_MAYUS_[Number(pedido.periodo.slice(5, 7)) - 1].toLowerCase();
  try {
    var res = paqueteContables_(pedido.periodo, true, false, true);
    if (!res.ok) throw new Error(res.error);
    hoja.getRange('H2').setValue(false);
    estadoHastaAqui_(hoja, 'hecho', '✅ ' + mesTxt + ' enviado el ' + res.hastaAqui + ' · hasta aquí\nPincha otra vez para mandarlo de nuevo');
  } catch (err) {
    hoja.getRange('H2').setValue(false);
    estadoHastaAqui_(hoja, 'error', 'No se pudo enviar: ' + (err && err.message || err));
  }
}
