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
  var hasta = anio < hoy.getFullYear() ? 11 : (anio > hoy.getFullYear() ? -1 : hoy.getMonth());
  var fin = ui.createMenu('Fin de mes: lo que falta'), inf = ui.createMenu('Informe del mes (contables)');
  for (var m = hasta; m >= 0; m--) {
    var n = ('0' + (m + 1)).slice(-2);
    fin.addItem(MESES_MENU_[m] + ' ' + anio, 'finDeMes' + n);
    inf.addItem(MESES_MENU_[m] + ' ' + anio, 'informeMes' + n);
  }
  ui.createMenu('📒 Buenas y Santas')
    .addSubMenu(fin)
    .addSubMenu(inf)
    .addSeparator()
    .addItem('Hasta aquí: preparar el paquete de los contables…', 'hastaAquiMenu')
    .addToUi();
  try {
    var hoja = SpreadsheetApp.getActiveSheet();
    recordarPestana_(hoja);
    irAbajo_(hoja);
  } catch (err) {}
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
  ss.toast(accion === 'hastaAqui' ? 'Preparando el paquete de ' + nombre + ' para los contables (2-3 minutos). Te llegará el email.'
    : 'Preparando ' + nombre + '… En 1-2 minutos se rellena la pestaña.', '📒 Buenas y Santas', 8);
}

function hastaAquiMenu() {
  var ui = SpreadsheetApp.getUi(), hoja = SpreadsheetApp.getActive().getSheetByName('INFORME MES');
  var texto = hoja ? String(hoja.getRange('B2').getDisplayValue()) : '', mes = -1;
  MESES_MENU_.forEach(function (n, i) { if (texto.toLowerCase().indexOf(n.toLowerCase()) > -1) mes = i; });
  if (mes === -1) { ui.alert('Primero abre el mes en 📒 Buenas y Santas › Informe del mes.'); return; }
  var resp = ui.alert('Hasta aquí: ' + MESES_MENU_[mes].toLowerCase() + ' ' + anioMenu_(),
    'Se prepara el paquete de ' + MESES_MENU_[mes].toLowerCase() + ' (ZIP e INFORME MES) y te llega por email para los contables.\n' +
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

// ============================================================================
// Abrir abajo del todo (08/12/2026, Luciana): al abrir la planilla y al cambiar
// de pestaña, ir a la última fila con datos (lo último cargado, p. ej. el mes
// pasado), sin tener que bajar. En las pestañas de resumen no hace nada.
// Funciona con onSelectionChange: solo salta cuando se entra en otra pestaña.
// ============================================================================
var NO_BAJAR_ = ['PENDIENTES', 'FIN DE MES', 'INFORME MES', 'FALTA FACTURA', 'CÓMO TRABAJA CADA PROVEEDOR', 'POR CONFIRMAR'];

function irAbajo_(hoja) {
  if (!hoja || NO_BAJAR_.indexOf(hoja.getName().toUpperCase()) > -1) return;
  var ultima = hoja.getLastRow();
  if (ultima < 30) return;
  // La última fila con algo escrito en A:C (las casillas o fórmulas sueltas no cuentan)
  var valores = hoja.getRange(1, 1, ultima, 3).getDisplayValues();
  for (var f = ultima; f > 1; f--) {
    if (valores[f - 1].join('').trim()) break;
  }
  hoja.setActiveSelection(hoja.getRange(Math.min(f + 1, hoja.getMaxRows()), 1));
}

function recordarPestana_(hoja) {
  try { CacheService.getUserCache().put('pestanaAlbaranes', String(hoja.getSheetId()), 21600); } catch (e) {}
}

function onSelectionChange(e) {
  try {
    var hoja = e.range.getSheet(), id = String(hoja.getSheetId());
    var antes = CacheService.getUserCache().get('pestanaAlbaranes');
    if (antes === id) return;
    recordarPestana_(hoja);
    irAbajo_(hoja);
  } catch (err) {}
}
