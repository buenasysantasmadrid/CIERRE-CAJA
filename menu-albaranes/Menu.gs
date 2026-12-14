// ============================================================================
// Menú "📒 Buenas y Santas" de la planilla ALBARANES (06/12/2026, Luciana).
// Programa pegado a la planilla. No hace el trabajo: se lo pide a la app de la
// caja (CIERRE-CAJA/MenuAlbaranes.gs), que lo hace aparte en 1-2 minutos.
// La clave va en ClaveMenu.gs (fuera de GitHub).
// ============================================================================

var APP_CAJA_URL_ = 'https://script.google.com/macros/s/AKfycbyrfOE73JqgjTXAEaLetRz8aJg1Ldb-Du4dsqGgW34H-zgwLSJMrAkSKApiTCoz6t7m_A/exec';
var MESES_MENU_ = ['Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio', 'Julio', 'Agosto', 'Septiembre', 'Octubre', 'Noviembre', 'Diciembre'];

function onOpen() {
  var ui = SpreadsheetApp.getUi();
  var anio = anioMenu_(), hoy = new Date();
  // Año que aún no empezó: enero (un menú vacío Google no lo muestra).
  var hasta = anio < hoy.getFullYear() ? 11 : (anio > hoy.getFullYear() ? 0 : hoy.getMonth());
  var fin = ui.createMenu('Fin de mes: lo que falta'), inf = ui.createMenu('Informe del mes (contables)');
  for (var m = hasta; m >= 0; m--) {
    var n = ('0' + (m + 1)).slice(-2);
    fin.addItem(MESES_MENU_[m] + ' ' + anio, 'finDeMes' + n);
    inf.addItem(MESES_MENU_[m] + ' ' + anio, 'informeMes' + n);
  }
  ui.createMenu('📒 Buenas y Santas')
    .addSubMenu(fin)
    .addSubMenu(inf)
    .addItem('Descargar el informe del mes en Excel', 'descargarInformeMes')
    .addSeparator()
    .addItem('Hasta aquí: preparar el paquete de los contables…', 'hastaAquiMenu')
    .addToUi();
}

function anioMenu_() {
  var m = /(20\d\d)/.exec(SpreadsheetApp.getActive().getName());
  return m ? Number(m[1]) : new Date().getFullYear();
}

function pedirMenu_(accion, mesIndex) {
  var ss = SpreadsheetApp.getActive(), anio = anioMenu_();
  var periodo = anio + '-' + ('0' + (mesIndex + 1)).slice(-2);
  var nombre = MESES_MENU_[mesIndex].toLowerCase() + ' ' + anio;
  var r;
  try {
    var resp = UrlFetchApp.fetch(APP_CAJA_URL_ + '?menuAlbaranes=' + accion + '&mes=' + periodo + '&claveMenu=' + encodeURIComponent(CLAVE_MENU_ALBARANES_), { muteHttpExceptions: true });
    r = JSON.parse(resp.getContentText());
  } catch (err) { r = { ok: false, error: 'la app de la caja no contestó' }; }
  if (!r || !r.ok) { SpreadsheetApp.getUi().alert('No se pudo: ' + ((r && r.error) || 'error desconocido')); return; }
  var hoja = ss.getSheetByName(accion === 'finDeMes' ? 'FIN DE MES' : 'INFORME MES');
  if (hoja) hoja.activate();
  ss.toast(accion === 'hastaAqui' ? 'Preparando el paquete de ' + nombre + ' para los contables (4-6 minutos). Te llegarán los emails para reenviar; en INFORME MES (fila 3) verás cuándo está.'
    : 'Preparando ' + nombre + '… En 1-2 minutos se rellena la pestaña.', '📒 Buenas y Santas', 8);
}

function hastaAquiMenu() {
  var ui = SpreadsheetApp.getUi(), hoja = SpreadsheetApp.getActive().getSheetByName('INFORME MES');
  var texto = hoja ? String(hoja.getRange('B2').getDisplayValue()) : '', mes = -1;
  MESES_MENU_.forEach(function (n, i) { if (texto.toLowerCase().indexOf(n.toLowerCase()) > -1) mes = i; });
  if (mes === -1) { ui.alert('Primero abre el mes en 📒 Buenas y Santas › Informe del mes.'); return; }
  var resp = ui.alert('Hasta aquí: ' + MESES_MENU_[mes].toLowerCase() + ' ' + anioMenu_(),
    'Se prepara el paquete de ' + MESES_MENU_[mes].toLowerCase() + ' (tarda 4-6 minutos). Te llega un email por cada ZIP (el primero con el Excel): solo tienes que reenviarlos a los contables. Además te llega otro email solo para ti, con lo que hay que revisar.\n' +
    'Lo que llegue después irá con el mes siguiente.\n\n¿Lo preparo?', ui.ButtonSet.YES_NO);
  if (resp !== ui.Button.YES) return;
  pedirMenu_('hastaAqui', mes);
}

function finDeMes01() { pedirMenu_('finDeMes', 0); }
function finDeMes02() { pedirMenu_('finDeMes', 1); }
function finDeMes03() { pedirMenu_('finDeMes', 2); }
function finDeMes04() { pedirMenu_('finDeMes', 3); }
function finDeMes05() { pedirMenu_('finDeMes', 4); }
function finDeMes06() { pedirMenu_('finDeMes', 5); }
function finDeMes07() { pedirMenu_('finDeMes', 6); }
function finDeMes08() { pedirMenu_('finDeMes', 7); }
function finDeMes09() { pedirMenu_('finDeMes', 8); }
function finDeMes10() { pedirMenu_('finDeMes', 9); }
function finDeMes11() { pedirMenu_('finDeMes', 10); }
function finDeMes12() { pedirMenu_('finDeMes', 11); }
function informeMes01() { pedirMenu_('informeMes', 0); }
function informeMes02() { pedirMenu_('informeMes', 1); }
function informeMes03() { pedirMenu_('informeMes', 2); }
function informeMes04() { pedirMenu_('informeMes', 3); }
function informeMes05() { pedirMenu_('informeMes', 4); }
function informeMes06() { pedirMenu_('informeMes', 5); }
function informeMes07() { pedirMenu_('informeMes', 6); }
function informeMes08() { pedirMenu_('informeMes', 7); }
function informeMes09() { pedirMenu_('informeMes', 8); }
function informeMes10() { pedirMenu_('informeMes', 9); }
function informeMes11() { pedirMenu_('informeMes', 10); }
function informeMes12() { pedirMenu_('informeMes', 11); }


// El enlace "Descargar en Excel" estaba en la pestaña y salía en el Excel de
// los contables (10/12/2026, Luciana): ahora está aquí. Baja solo la pestaña
// INFORME MES con el mes que tenga elegido.
function descargarInformeMes() {
  var ss = SpreadsheetApp.getActive(), hoja = ss.getSheetByName('INFORME MES');
  if (!hoja) { SpreadsheetApp.getUi().alert('No hay pestaña INFORME MES'); return; }
  var url = 'https://docs.google.com/spreadsheets/d/' + ss.getId() + '/export?format=xlsx&gid=' + hoja.getSheetId();
  var mes = String(hoja.getRange('B2').getDisplayValue());
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput(
    '<div style="font-family:Arial;font-size:15px;padding:8px">Informe de <b>' + mes + '</b>:<br><br>' +
    '<a href="' + url + '" target="_blank" style="font-size:17px">⬇️ Descargar en Excel</a></div>').setWidth(320).setHeight(130), 'Informe del mes');
}
