// ============================================================================
// Menú "📒 Buenas y Santas" de ALBARANES (06/12/2026, Luciana: "lo quiero más
// profesional", en el menú de arriba y no en casillas).
// El menú es un programa pequeño pegado a la planilla (carpeta menu-albaranes)
// que llama aquí: GET ?menuAlbaranes=finDeMes|informeMes|hastaAqui&mes=AAAA-MM
// &claveMenu=CLAVE_MENU_ALBARANES_ (ClaveMenu.gs, fuera de GitHub).
// Se contesta enseguida y el trabajo se hace aparte (puede tardar minutos):
// mientras, la pestaña dice "Preparando…".
// ============================================================================

var MENU_ALBARANES_ACCIONES_ = ['finDeMes', 'informeMes', 'hastaAqui'];

function pedirMenuAlbaranes_(accion, periodo) {
  if (MENU_ALBARANES_ACCIONES_.indexOf(accion) === -1) return { ok: false, error: 'Acción no válida' };
  var m = /^(\d{4})-(\d{2})$/.exec(String(periodo || ''));
  if (!m || Number(m[2]) < 1 || Number(m[2]) > 12) return { ok: false, error: 'Mes no válido' };
  var id = buscarEnIndice_('ALBARANES', m[1]);
  if (!id) return { ok: false, error: 'No hay ALBARANES ' + m[1] };
  var ss = SpreadsheetApp.openById(id);
  var mes = Number(m[2]) - 1, nombre = MESES_MAYUS_[mes].charAt(0) + MESES_MAYUS_[mes].slice(1).toLowerCase() + ' ' + m[1];
  var hoja = accion === 'finDeMes' ? asegurarPestanaFinDeMes_(ss) : asegurarPestanaInformeMes_(ss);
  hoja.getRange('B2').clearDataValidations().setValue(nombre);
  hoja.getRange('A3').setValue(accion === 'hastaAqui'
    ? '⏳ Preparando el paquete de los contables de ' + nombre.toLowerCase() + ' (4-6 minutos). Cuando esté, aquí pondrá ✅ y te llegarán los emails.'
    : 'Preparando ' + nombre.toLowerCase() + '… (1-2 minutos)').setFontColor('#b06000');
  PropertiesService.getScriptProperties().setProperty('menu_albaranes_pedido', JSON.stringify({ accion: accion, periodo: periodo, id: id }));
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'hacerMenuAlbaranes') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('hacerMenuAlbaranes').timeBased().after(1000).create();
  return { ok: true, accion: accion, mes: nombre };
}

function hacerMenuAlbaranes() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'hacerMenuAlbaranes') ScriptApp.deleteTrigger(t); });
  var props = PropertiesService.getScriptProperties();
  var pedido = props.getProperty('menu_albaranes_pedido');
  if (!pedido) return;
  props.deleteProperty('menu_albaranes_pedido');
  pedido = JSON.parse(pedido);
  var ss = SpreadsheetApp.openById(pedido.id);
  if (pedido.accion === 'finDeMes') { generarFinDeMesEnHoja_(ss.getSheetByName(FIN_DE_MES_PESTANA_)); return; }
  var hoja = ss.getSheetByName(INFORME_MES_PESTANA_);
  if (pedido.accion === 'informeMes') {
    try { generarInformeMes_(ss, hoja); }
    catch (err) { hoja.getRange('A3').setValue('No se pudo generar: ' + (err && err.message || err)).setFontColor('#c0392b'); }
    return;
  }
  // hastaAqui: el paquete de los contables (como al pinchar la casilla, HastaAqui.gs).
  var mesTxt = MESES_MAYUS_[Number(pedido.periodo.slice(5, 7)) - 1].toLowerCase();
  try {
    var res = paqueteContables_(pedido.periodo, true, false, true);
    if (!res.ok) throw new Error(res.error);
    try { generarInformeMes_(ss, hoja); } catch (errG) { Logger.log('INFORME MES tras HASTA AQUÍ: ' + errG); }
    var nz = (res.zips || []).length;
    estadoHastaAqui_(hoja, 'hecho', '✅ Paquete de ' + mesTxt + ' listo (' + res.hastaAqui + '): te llegaron ' + (nz > 1 ? nz + ' emails' : '1 email') +
      ' "Facturas ' + mesTxt + '… · Buenas y Santas" para reenviar a los contables, y otro solo para ti con lo que hay que revisar. Lo que llegue después irá con el mes siguiente.');
  } catch (err) {
    estadoHastaAqui_(hoja, 'error', 'No se pudo enviar ' + mesTxt + ': ' + (err && err.message || err));
  }
}

// Las casillas y el botón de antes (desplegable en B2, "Actualizar" en D2:E2,
// HASTA AQUÍ en H1:I3) ya no hacen falta: todo va por el menú.
function quitarControlesEnCeldas_(hoja) {
  // 06/12/2026 (Luciana: "limpia, que quedaron recuadros"): las casillas de
  // H2:I2 seguían (clear() no quita las casillas), la fila 2 alta y el título vacío.
  hoja.getRange('B2').clearDataValidations().setBackground(null).setFontWeight('bold').setFontSize(12).setHorizontalAlignment('left');
  hoja.getRange('D2:E2').clearDataValidations().clearContent().clearFormat();
  hoja.getRange('H1:J3').breakApart().clearDataValidations().clear();
  hoja.getRange('A2').setFontWeight('bold').setHorizontalAlignment('right');
  hoja.setRowHeight(1, 30); hoja.setRowHeight(2, 24); hoja.setRowHeight(3, 21);
  if (hoja.getName() === INFORME_MES_PESTANA_)
    hoja.getRange('A1').setValue(INFORME_MES_TITULO_).setFontWeight('bold').setFontSize(13);
}
