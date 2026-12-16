// ============================================================================
// ALBARANES: pestaña "PENDIENTES" (24/11/2026, Luciana)
// ============================================================================
// Todo lo que hay que mirar de facturas y albaranes, en un solo sitio y como
// está AHORA (lo mismo que llega por email). Se rehace cada 2 horas, junto
// con la columna DOCUMENTO (actualizarDocumentosAlbaranes). Lo que se
// soluciona sale solo:
//   · Facturas en "⚠️ Revisar" / "⚠️ No se pudo leer" (Drive): salen cuando
//     el archivo ya no está ahí.
//   · Albaranes sin factura y factura del mes que falta: salen al llegar la
//     factura.
//   · Repetidas y falta pagar (revisarAlbaranes_): salen al arreglar la fila.
//   · Facturas del mes sin PDF: salen al escanearla.
//   · PDF que se ven mal: salen cuando el PDF se cambia (va a la papelera).
// Lo que no se puede comprobar solo (diferencias de importe, sin proveedor,
// otros fallos de los últimos 30 días, errores de la última semana) lleva una
// casilla "Ya está": al marcarla, la fila desaparece y no vuelve
// (alEditarAlbaranes → alEditarPendientes_).
// ============================================================================

var PENDIENTES_PESTANA_ = 'PENDIENTES';
var PENDIENTES_BANCO_ID_ = '1bXCNK2EkdRWApdKOvDZ82k8ramjkWjfesAkuq1b3N_E'; // hoja "BANCO Buenas y Santas"
ALBARANES_PESTANAS_EXCLUIDAS_.push(PENDIENTES_PESTANA_);
var PENDIENTES_HECHOS_ = 'pendientes_hechos';
// Una sola tabla con filtro (24/11/2026, Luciana: poder mirar por meses).
var PENDIENTES_CAB_ = ['Mes', 'Qué pasa', 'Proveedor', 'Fecha', 'Nº', 'Importe', 'Detalle', 'PDF', 'Ya está', 'clave'];
var PENDIENTES_COL_HECHO_ = 9, PENDIENTES_COL_CLAVE_ = 10, PENDIENTES_FILA_CAB_ = 5;
var PENDIENTES_MESES_ = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'];
// Compras que pueden no tener factura: no se avisa de que falta (05/12/2026,
// Luciana): Frutería Liqin (el chino) y el limpiacristales nunca tienen; el
// super (Dia...): "el que tiene factura ok y el que no, no"; y lo de VARIOS
// (o un pago del banco) de menos de 20 €.
var SIN_FACTURA_NUNCA_ = [/LIQIN/, /LIMPIA ?CRISTAL/];
function noAvisarFaltaFactura_(proveedor, importe, pequenoCuenta) {
  var k = normalizarClave_(proveedor);
  if (SIN_FACTURA_NUNCA_.some(function (re) { return re.test(k); })) return true;
  if (/^(SUPER|DIA CARNE)(\s|$)/.test(k)) return true;
  if ((pequenoCuenta || /^VARIOS(\s|$)/.test(k)) && Math.abs(Number(importe) || 0) < 20) return true;
  return false;
}
function textoMesPendientes_(anio, mesIndex) { return anio + '-' + ('0' + (mesIndex + 1)).slice(-2) + ' ' + PENDIENTES_MESES_[mesIndex]; }

// Secciones, en este orden: [código, título, color].
var PENDIENTES_SECCIONES_ = [
  ['bandeja', 'Facturas del email sin cargar', '#c0392b'],
  ['fallo', 'Otros fallos al cargar facturas', '#c0392b'],
  ['diferencia', 'Diferencias de importe', '#d35400'],
  ['repetido', 'Repetidas en ALBARANES (una sobra)', '#8e44ad'],
  ['varios', 'Sin proveedor (¿a qué proveedor va?)', '#b7950b'],
  ['mensual', 'Falta la factura del mes', '#16a085'],
  ['albaran', 'Albaranes que esperan su factura', '#16a085'],
  ['habitual', '¿Falta alguna factura? (suele llegar cada mes)', '#b03a2e'],
  ['semanal', '¿Falta la factura de alguna semana? (llega todas las semanas)', '#b03a2e'],
  ['sinpdf', 'Facturas sin PDF en Drive', '#7f8c8d'],
  ['mal', 'PDF que se ven mal (volver a escanear)', '#7f8c8d'],
  ['carne', 'Carne por confirmar (elegir el producto en la pestaña POR CONFIRMAR de la Comparativa)', '#7b241c'],
  ['precios', 'Precios dudosos (no cambian ningún precio: ver la pestaña PRECIOS del Índice)', '#6c3483'],
  ['sinpagar', 'Falta pagar', '#2471a3'],
  ['banco', 'Pagado por banco y sin factura', '#1a5276'],
  ['tpv', 'Tarjetas: días que no cuadran con el banco', '#1a5276'],
  ['error', 'Errores de la app (última semana)', '#c0392b']
];

function leerHechosPendientes_() {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty(PENDIENTES_HECHOS_) || '{}'); } catch (e) { return {}; }
}

function idDeUrlDrive_(url) {
  var m = /\/d\/([\w-]{20,})/.exec(String(url || '')) || /[?&]id=([\w-]{20,})/.exec(String(url || ''));
  return m ? m[1] : '';
}

// Lo que corre cada 2 horas (activador aparte de actualizarDocumentosAlbaranes:
// juntas pasan de los 6 minutos). Los albaranes sin factura los lee de la
// pestaña FALTA FACTURA, que hace documentosAlbaranes_.
// 10/12/2026: todo junto tardaba casi 6 minutos (el límite de Google) y se
// cortaba: PENDIENTES se quedó sin actualizar desde el 09/12 00:30 (seguía
// diciendo que faltaba la factura de Pollería, que llegó el 09/12). Ahora en
// dos ejecuciones: primero lo del banco y después, en otra, la pestaña.
// 16/12/2026, Luciana: la pestaña PENDIENTES se quita (ya están FIN DE MES e
// INFORME MES). Cada 2 horas sigue lo del banco: marcar pagadas, tarjetas a
// Contabilidad y plegar meses. La pestaña ya no se escribe.
function actualizarPendientes() {
  try { trabajosBancoPendientes_(); } catch (e) { Logger.log('Banco: ' + e); }
  return { ok: true };
}
// Quita la pestaña PENDIENTES de ALBARANES de los años dados y los activadores
// que la rehacían. GET ?quitarPendientes=2026,2027&claveClaude=…
function quitarPestanaPendientes_(anios) {
  var hechas = [];
  ['escribirPendientesAhora', 'escribirPendientesAnioAnterior', 'actualizarPendientesAMano1', 'actualizarPendientesAMano2'].forEach(borrarActivador_);
  anios.forEach(function (anio) {
    var id = buscarEnIndice_('ALBARANES', String(anio));
    if (!id) return;
    var ss = SpreadsheetApp.openById(id), h = ss.getSheetByName(PENDIENTES_PESTANA_);
    if (h && ss.getSheets().length > 1) { ss.deleteSheet(h); hechas.push(String(anio)); }
  });
  return { ok: true, quitadas: hechas };
}
function escribirPendientesAhora() {
  borrarActivador_('escribirPendientesAhora');
  // En enero, después, también el PENDIENTES del año anterior (lo de diciembre).
  if (new Date().getMonth() === 0) pedirActualizarPendientes_('escribirPendientesAnioAnterior');
  return escribirPendientesSolo_();
}
function escribirPendientesAnioAnterior() {
  borrarActivador_('escribirPendientesAnioAnterior');
  return escribirPendientesSolo_(new Date().getFullYear() - 1);
}
function escribirPendientesSolo_(anioPedido) {
  var anio = Number(anioPedido) || new Date().getFullYear();
  var id = buscarEnIndice_('ALBARANES', String(anio));
  if (!id) return { ok: false, error: 'No hay ALBARANES ' + anio };
  var ss = SpreadsheetApp.openById(id);
  var ff = leerFaltaFactura_(ss);
  return { ok: true, pendientes: escribirPendientes_(ss, anio, ff.faltan, ff.mensuales) };
}
function trabajosBancoPendientes_() {
  var anio = new Date().getFullYear();
  // Lo que el banco ya pagó y seguía NO PAGADO pasa a pagado (PagadasBanco.gs).
  try { Logger.log('Pagadas por banco: ' + JSON.stringify(marcarPagadasPorBanco_())); } catch (e) { Logger.log('Pagadas por banco: ' + e); }
  // Lo que ingresó el banco de cada datáfono, a Contabilidad (TarjetasBanco.gs).
  try { Logger.log('Tarjetas del banco: ' + JSON.stringify(tarjetasBancoEnContabilidad_())); } catch (e) { Logger.log('Tarjetas del banco: ' + e); }
  // Meses pasados plegados en cada pestaña (AgruparMeses.gs).
  try { Logger.log('Meses plegados: ' + JSON.stringify(agruparMesesAlbaranes_(anio))); } catch (e) { Logger.log('Meses plegados: ' + e); }
}

// Las dos tablas de la pestaña FALTA FACTURA (escribirFaltaFactura_), en el
// mismo formato que documentosAlbaranes_.
function leerFaltaFactura_(ss) {
  var r = { faltan: [], mensuales: [] };
  var h = ss.getSheetByName(FALTA_FACTURA_PESTANA_);
  if (!h || h.getLastRow() < 5) return r;
  var rango = h.getRange(1, 1, h.getLastRow(), 7);
  var v = rango.getValues(), fo = rango.getFormulas();
  var parte = '';
  for (var i = 0; i < v.length; i++) {
    var a = String(v[i][0] || '');
    if (a === 'Proveedor' && v[i][1] === 'Fecha albarán') { parte = 'faltan'; continue; }
    if (a === 'Proveedor' && v[i][1] === 'Mes') { parte = 'mensual'; continue; }
    if (/^Factura mensual que falta/.test(a)) { parte = ''; continue; } // título (sin albaranes arriba)
    if (!a || /^TOTAL \(/.test(a) || /^(No hay ninguno|Ninguna)/.test(a)) { if (/^TOTAL/.test(a)) parte = ''; continue; }
    if (parte === 'faltan') {
      var url = (/HYPERLINK\("([^"]+)"/i.exec(fo[i][6] || '') || [])[1] || '';
      r.faltan.push([a, v[i][1], v[i][2], v[i][3], v[i][4], v[i][5], url]);
    } else if (parte === 'mensual') {
      r.mensuales.push([a, v[i][1], v[i][2], v[i][3]]);
    }
  }
  return r;
}

// faltan / mensuales: los de documentosAlbaranes_ (FALTA FACTURA).
function escribirPendientes_(ss, anio, faltan, mensuales) {
  var hoy = new Date();
  var hechos = leerHechosPendientes_();
  var items = [];
  var poner = function (sec, prov, fecha, num, importe, que, url, clave, mes) {
    if (clave && hechos[clave]) return;
    var f = fecha instanceof Date ? fecha : (/^\d{4}-\d{2}-\d{2}$/.test(String(fecha)) ? fechaComoDate_(fecha) : '');
    items.push({ sec: sec, prov: prov || '', fecha: f, mes: mes || (f ? textoMesPendientes_(f.getFullYear(), f.getMonth()) : ''),
      num: num || '', importe: Number(importe) || '', que: que || '', url: url || '', clave: clave || '' });
  };
  var log = function (q, err) { Logger.log('PENDIENTES, ' + q + ': ' + err); };

  // Lo apuntado en "Movimientos facturas" (Índice) los últimos 30 días.
  var mov = [];
  try {
    var hm = SpreadsheetApp.openById(INDICE_SHEET_ID_).getSheetByName(MOV_FACTURAS_PESTANA_);
    var desde = new Date(hoy.getTime() - 30 * 86400000);
    if (hm && hm.getLastRow() > 1) mov = hm.getRange(2, 1, hm.getLastRow() - 1, 6).getValues().filter(function (f) { return f[0] instanceof Date && f[0] >= desde; });
  } catch (err) { log('movimientos', err); }
  var queDeEnlace = {};
  mov.forEach(function (f) { if (f[5] && f[1] === 'fallo') queDeEnlace[idDeUrlDrive_(f[5])] = f[4]; });

  // 1. Facturas del email en "⚠️ Revisar" y "⚠️ No se pudo leer".
  try {
    var itB = carpetaFacturas_().getFoldersByName(BANDEJA_UNICA_);
    if (itB.hasNext()) {
      var bandeja = itB.next();
      [BANDEJA_REVISAR_, BANDEJA_NO_LEIDAS_].forEach(function (sub) {
        var itS = bandeja.getFoldersByName(sub);
        if (!itS.hasNext()) return;
        var fs = itS.next().getFiles();
        while (fs.hasNext()) {
          var f = fs.next(), esp = leerEsperando_(f);
          if (esp && esp.r) {
            var r = esp.r;
            poner('bandeja', r.proveedor_lista || r.proveedor, r.fecha, r.numero_factura, r.importe_total,
              'No encontré su albarán ni su foto en la caja. La sigo probando cada hora; si en un día no aparece, la cargo sola (NO PAGADO, o pagada si fue con tarjeta).', f.getUrl());
          } else {
            poner('bandeja', f.getName(), f.getDateCreated(), '', '',
              (queDeEnlace[f.getId()] || (sub === BANDEJA_NO_LEIDAS_ ? 'No se pudo leer.' : 'Hay que mirarla.')) + ' Está en "' + sub + '": cargarla a mano o volver a ponerla en "' + BANDEJA_UNICA_ + '".', f.getUrl());
          }
        }
      });
    }
  } catch (err) { log('bandejas', err); }

  // 2. Fallos, diferencias y sin proveedor (con casilla "Ya está"). Los de
  // las carpetas Revisar / No se pudo leer ya salen arriba.
  mov.forEach(function (f) {
    var tipo = f[1], que = String(f[4] || '');
    if (['fallo', 'diferencia', 'varios'].indexOf(tipo) === -1) return;
    if (tipo === 'varios' && que.indexOf('¿') === -1) return; // solo las que preguntan algo
    // Factura del mes comparada sola con todos los albaranes: puede haber 1 o 2
    // facturas al mes; ahora se compara la suma (5b, mes ya terminado).
    if (tipo === 'diferencia' && /^Factura del mes /.test(que)) return;
    if (tipo === 'varios' && (variosConocido_(f[2]) || servicioConocido_(f[2]))) return; // ya contestado (ServiciosVarios.gs)
    if (tipo === 'fallo' && (que.indexOf(BANDEJA_REVISAR_) > -1 || que.indexOf(BANDEJA_NO_LEIDAS_) > -1 || que.indexOf('No sé si es de albarán') > -1)) return;
    var clave = tipo + '|' + Utilities.formatDate(f[0], 'Europe/Madrid', 'yyyyMMddHHmmss') + '|' + String(f[2]).slice(0, 40);
    poner(tipo, f[2], f[0], '', f[3], que, f[5], clave);
  });

  // 3. Albaranes sin factura y factura del mes que falta.
  (mensuales || []).forEach(function (m) { poner('mensual', m[0], '', '', m[3], 'Factura de ' + m[1] + ' (' + m[2] + ' albaranes).', '', '', PENDIENTES_MESES_.indexOf(m[1]) > -1 ? textoMesPendientes_(Number(anio), PENDIENTES_MESES_.indexOf(m[1])) : ''); });
  (faltan || []).forEach(function (f) {
    // Atlanta factura cada semana (05/12/2026, Luciana): más de 7 días sin ella, avisar.
    var atlantaTarde = /^ATLANTA/.test(normalizarClave_(f[0])) && Number(f[5]) > 7;
    poner('albaran', f[0], f[1], f[2], f[3], (atlantaTarde ? '⚠️ Más de una semana sin su factura: pedirla a Atlanta · ' : '') +
      (f[4] ? f[4].toLowerCase() + ' · ' : '') + (f[5] !== '' ? 'esperando hace ' + f[5] + ' días' : ''), f[6]);
  });

  // 3b. Facturas que suelen llegar cada mes y el mes pasado no llegó
  // (FacturasQueFaltan.gs; desde el día 5, para darles tiempo).
  try {
    if (hoy.getDate() >= 5) {
      var mp = new Date(hoy.getFullYear(), hoy.getMonth() - 1, 1);
      facturasQueFaltan_(mp.getFullYear(), mp.getMonth()).forEach(function (x) {
        if (!/^No hay nada cargado/.test(x.que)) return; // lo demás ya sale en otras secciones
        poner('habitual', x.proveedor, '', '', '', 'Suele llegar cada mes y en ' + PENDIENTES_MESES_[mp.getMonth()] + ' no hay nada. ' + x.que.replace('No hay nada cargado. ', ''), '',
          'habitual|' + mp.getFullYear() + '-' + mp.getMonth() + '|' + normalizarClave_(x.proveedor), textoMesPendientes_(mp.getFullYear(), mp.getMonth()));
      });
    }
  } catch (err) { log('habituales', err); }

  // 4. Repetidas y falta pagar.
  try {
    var rev = revisarAlbaranes_(anio);
    (rev.repetidos || []).forEach(function (g) {
      poner('repetido', g[0].proveedor, g[0].fecha, g[0].numero, g[0].importe,
        'Está ' + g.length + ' veces: ' + g.map(function (x) { return 'pestaña ' + x.pestana + ' fila ' + x.fila + (x.caja ? ' (caja del ' + fechaCorta_(x.caja).slice(0, 5) + ')' : ' (a mano)'); }).join(', '));
    });
    // Los de factura a fin de mes (o cada 3 meses: Iberolactal, Pollería...)
    // se pagan todos juntos con la factura: una sola línea por mes
    // (25/11/2026, Luciana: "es mucha info para una cosa que no es un problema").
    var juntos = {};
    (rev.sinPagar || []).forEach(function (x) {
      var f = x.fecha instanceof Date ? x.fecha : (/^\d{4}-\d{2}-\d{2}$/.test(String(x.fecha)) ? fechaComoDate_(x.fecha) : null);
      if (f && INFORME_MES_FACTURA_MENSUAL_.indexOf(normalizarClave_(x.pestana)) > -1) {
        var k = x.pestana + '|' + f.getFullYear() + '-' + f.getMonth();
        var j = juntos[k] = juntos[k] || { prov: x.proveedor, pestana: x.pestana, fecha: f, n: 0, total: 0 };
        j.n++; j.total += Number(x.importe) || 0;
        return;
      }
      poner('sinpagar', x.proveedor, x.fecha, x.numero, x.importe, 'NO PAGADO (pestaña ' + x.pestana + ', fila ' + x.fila + ')');
    });
    Object.keys(juntos).forEach(function (k) {
      var j = juntos[k];
      // Iberolactal se paga todo junto el día 10 del mes siguiente (05/12/2026,
      // Luciana): antes de eso no es nada pendiente.
      if (normalizarClave_(j.pestana) === 'IBEROLACTAL' && hoy < new Date(j.fecha.getFullYear(), j.fecha.getMonth() + 1, 11)) return;
      poner('sinpagar', j.prov, new Date(j.fecha.getFullYear(), j.fecha.getMonth(), 1), '', Math.round(j.total * 100) / 100,
        'Esperando la factura del ' + (esTrimestral_(normalizarClave_(j.pestana)) ? 'trimestre' : 'mes') + ' para pagar (' + j.n + ' albarán' + (j.n === 1 ? '' : 'es') + ' de ' + PENDIENTES_MESES_[j.fecha.getMonth()] + '). No es un problema.');
    });
  } catch (err) { log('repetidas / sin pagar', err); }

  // 4b. Pagos del banco sin su factura en ALBARANES (hoja BANCO, pestaña
  // MOVIMIENTOS, columna "Cruce con facturas"; 25/11/2026, Luciana). La hoja
  // es de buenasysantasmadrid y tiene que estar compartida con lfisbein.
  try {
    var hb = SpreadsheetApp.openById(PENDIENTES_BANCO_ID_).getSheetByName('MOVIMIENTOS');
    if (hb && hb.getLastRow() > 1) {
      hb.getRange(2, 1, hb.getLastRow() - 1, 13).getValues().forEach(function (v) {
        var fecha = v[0], importe = Number(v[5]) || 0, cruce = String(v[9] || '');
        if (!(fecha instanceof Date) || fecha.getFullYear() !== Number(anio) || importe >= 0) return;
        if (!/^(Sin factura|No encuentro)/.test(cruce)) return;
        // Se espera a que llegue la factura (25/11/2026, Luciana): 3 días desde
        // el pago; Pidebio factura cada quincena (días 5 y 20), 20 días.
        var espera = /PIDEBIO/.test(normalizarClave_(v[8] + ' ' + v[4])) ? 20 : 3;
        if (hoy.getTime() - fecha.getTime() < espera * 86400000) return;
        if (noAvisarFaltaFactura_(v[8] + ' ' + v[4], importe, true)) return; // menos de 20 €, Liqin, limpiacristales
        var clave = 'banco|' + Utilities.formatDate(fecha, 'Europe/Madrid', 'yyyy-MM-dd') + '|' + importe.toFixed(2) + '|' + String(v[4] || '').slice(0, 25);
        poner('banco', v[8] || String(v[4] || v[3] || '').slice(0, 40), fecha, '', -importe,
          'Pagado por ' + (v[12] || 'banco') + ': "' + String(v[4] || v[3] || '').slice(0, 80) + '". ' + cruce + '. Pedir la factura (o marcar "Ya está" si no hace falta).', '', clave);
      });
    }
  } catch (err) { log('banco sin factura', err); }

  // 5. Facturas sin PDF (este mes y el anterior, hasta hace 3 días).
  try {
    var limite = Utilities.formatDate(new Date(hoy.getTime() - 3 * 86400000), 'Europe/Madrid', 'yyyy-MM-dd');
    [1, 0].forEach(function (atras) {
      var d = new Date(hoy.getFullYear(), hoy.getMonth() - atras, 1);
      if (d.getFullYear() !== Number(anio)) return;
      var mm = ('0' + (d.getMonth() + 1)).slice(-2);
      facturasConPdf_(String(anio), mm, pdfsDelMes_(DriveApp.getFolderById(CARPETA_FACTURAS_ID_), String(anio), mm)).forEach(function (f) {
        if (f.pdf !== 'NO' || f.fecha > limite) return;
        if (noAvisarFaltaFactura_(f.proveedor, f.total)) return;
        poner('sinpdf', f.proveedor, f.fecha, f.numero, f.total, 'Está en ALBARANES pero no en Drive: escanearla (los contables la necesitan).');
      });
    });
  } catch (err) { log('sin PDF', err); }

  // 5a. Proveedores que traen factura todas las semanas (05/12/2026, Luciana:
  // "si echas en falta una semana, avísame: lo mismo me faltó enviarla").
  try {
    semanasSinFactura_(ss, Number(anio)).forEach(function (x) {
      poner('semanal', x.proveedor, x.lunes, '', '', 'La semana del ' + Utilities.formatDate(x.lunes, 'Europe/Madrid', 'dd/MM') + ' al ' + Utilities.formatDate(x.domingo, 'Europe/Madrid', 'dd/MM') +
        ' no hay nada (las ' + x.antes + ' de las 6 semanas anteriores, sí). ¿Faltó enviar la factura?', '',
        'semanal|' + x.clave + '|' + Utilities.formatDate(x.lunes, 'Europe/Madrid', 'yyyy-MM-dd'));
    });
  } catch (err) { log('semanas sin factura', err); }

  // 5c. Tarjetas que no cuadran con lo que ingresó el banco (TarjetasBanco.gs).
  try {
    tarjetasDudosas_().forEach(function (x) {
      var p = x.k.split('-');
      poner('tpv', 'TPV ' + x.t, new Date(+p[0], +p[1] - 1, +p[2], 12), '', '', x.texto + '. Mirar BANCO › DATÁFONOS y la fila del día en Contabilidad.', '', 'tpv|' + x.t + '|' + x.k);
    });
  } catch (err) { log('tarjetas del banco', err); }

  // 5b. Facturas del mes (Pollería, Mercandalucía, Las 3B...: pueden ser 1 o 2
  // en el mes; 05/12/2026, Luciana): cuando el mes ya terminó, la suma de sus
  // facturas tiene que ser igual a la de sus albaranes. Si no, se avisa.
  try {
    diferenciasFacturasDelMes_(ss, Number(anio)).forEach(function (x) {
      poner('diferencia', x.proveedor, new Date(x.anio, x.mes, 1, 12), x.numeros, x.dif,
        'Facturas de ' + PENDIENTES_MESES_[x.mes] + ' (' + x.n + '): ' + euros_(x.facturas) + ' · sus ' + x.albaranes + ' albaranes: ' + euros_(x.sumaAlbaranes) +
        ' · diferencia ' + (x.dif > 0 ? '+' : '') + euros_(x.dif) + (x.dif > 0 ? ' (las facturas son más)' :
          x.minimasEfectivo > x.n ? ' (falta otra factura: lo pagado en efectivo nunca va en una factura de más de 1.000 €, así que tienen que ser al menos ' + x.minimasEfectivo + ')' : ' (falta facturar o falta una factura)'),
        x.url, 'mensualdif|' + x.clave + '|' + x.anio + '-' + x.mes + '|' + x.facturas.toFixed(2) + '|' + x.sumaAlbaranes.toFixed(2),
        textoMesPendientes_(x.anio, x.mes));
    });
  } catch (err) { log('facturas del mes', err); }

  // 6. PDF que se ven mal (revisarCalidadPdfs_): mientras sigan en Drive.
  try {
    var props = PropertiesService.getScriptProperties().getProperties();
    Object.keys(props).filter(function (k) { return k.indexOf('calidadPdfs_') === 0; }).forEach(function (k) {
      var malos = [];
      try { malos = JSON.parse(props[k]); } catch (e) { return; }
      malos.forEach(function (m) {
        var id = idDeUrlDrive_(m.url);
        var archivo;
        try { archivo = id && DriveApp.getFileById(id); if (!archivo || archivo.isTrashed()) return; } catch (e) { return; }
        var partes = String(m.nombre).split(' / ');
        // Solo importan las facturas que van a los contables (25/11/2026,
        // Luciana): un albarán, o la foto de una factura que después llega por
        // email (Envapro, Frutapro), da igual que se vea mal.
        var desc = String(archivo.getDescription() || '').split('\n')[0];
        if (desc === DOC_ALBARAN_) return;
        var trat = partes.length > 1 ? tratamientoDe_(partes[0]) : null;
        if (trat && trat.c === 'FACTURA' && trat.f === 'DE_FACTURA') return;
        // Proveedor que en la caja trae albarán o ticket (Mercandalucía, Super…):
        // lo de la caja es el albarán; la factura buena llega aparte.
        if (trat && (trat.c === 'ALBARAN' || trat.c === 'GASTO') && desc !== 'factura') return;
        poner('mal', partes.length > 1 ? partes[0] : '', (/\d{4}-\d{2}-\d{2}/.exec(m.nombre) || [''])[0], '', '', m.problema, m.url, 'mal|' + id);
      });
    });
  } catch (err) { log('PDF que se ven mal', err); }

  // 6b. Precios que no cuadran (PreciosLectura.gs), uno por documento.
  try {
    preciosDudosos_().forEach(function (x) {
      if (/^MERCADONA/.test(normalizarClave_(x.proveedor)) && !/A-V\d/i.test(String(x.numero))) return; // simplificada
      poner('precios', x.proveedor, x.fecha, x.numero, '', x.que.join(' | ').slice(0, 450), x.url, 'precio|' + x.clave);
    });
  } catch (err) { log('precios', err); }

  // 6c. Carne de los albaranes sin saber qué producto es (ComparativaCarne.gs).
  try {
    carnePorConfirmar_().forEach(function (x) { poner('carne', x.proveedor, x.fecha, x.numero, '', x.que, x.url, x.clave); });
  } catch (err) { log('carne', err); }

  // 7. Errores de la app de la última semana.
  try {
    erroresDeLaSemana_(new Date(hoy.getTime() - 7 * 86400000)).forEach(function (e) {
      poner('error', e.asunto, new Date(e.ultima), '', '', (e.veces > 1 ? e.veces + ' veces. ' : '') + String(e.detalle || '').split('\n')[0].slice(0, 200), '',
        'error|' + String(e.asunto).slice(0, 60) + '|' + String(e.ultima));
    });
  } catch (err) { log('errores', err); }

  pintarPendientes_(ss, items);
  try { instalarTriggerInformeMes_(ss.getId()); } catch (err) { log('activador', err); }
  var cuenta = {};
  items.forEach(function (x) { cuenta[x.sec] = (cuenta[x.sec] || 0) + 1; });
  return cuenta;
}

// 24/11/2026 (Luciana): por secciones, y arriba un desplegable "Ver mes"
// (B3) que deja ver solo ese mes (esconde las demás filas). La columna K
// (escondida) dice qué es cada fila: S|<sección>, C (títulos) o D (dato).
var PENDIENTES_COL_MARCA_ = 11, PENDIENTES_CELDA_MES_ = 'B3', PENDIENTES_TODOS_ = 'Todos los meses';

function pintarPendientes_(ss, items) {
  var h = ss.getSheetByName(PENDIENTES_PESTANA_) || ss.insertSheet(PENDIENTES_PESTANA_, 0);
  var mesAntes = String(h.getRange(PENDIENTES_CELDA_MES_).getValue() || '');
  if (h.getFilter()) h.getFilter().remove();
  h.getRange(1, 1, h.getMaxRows(), h.getMaxColumns()).breakApart().clearDataValidations();
  h.clear();
  h.showColumns(1, h.getMaxColumns());
  h.showRows(1, h.getMaxRows());
  h.setFrozenRows(0);
  var ancho = PENDIENTES_CAB_.length; // A–J
  var orden = {}, titulo = {};
  PENDIENTES_SECCIONES_.forEach(function (s, i) { orden[s[0]] = i; titulo[s[0]] = s[1]; });

  h.getRange(1, 1).setValue('Pendientes de facturas y albaranes').setFontWeight('bold').setFontSize(14);
  h.getRange(2, 1).setValue('Actualizado el ' + Utilities.formatDate(new Date(), 'Europe/Madrid', 'dd/MM/yyyy HH:mm') +
    ' (se rehace solo cada 2 horas). Lo que se soluciona sale solo; lo que tiene casilla "Ya está": marcarla cuando esté arreglado y desaparece.').setFontColor('#666');
  var meses = {};
  items.forEach(function (x) { meses[x.mes || '(sin fecha)'] = true; });
  var lista = [PENDIENTES_TODOS_].concat(Object.keys(meses).sort().reverse());
  h.getRange('A3').setValue('Ver mes:').setFontWeight('bold').setHorizontalAlignment('right');
  h.getRange(PENDIENTES_CELDA_MES_).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(lista, true).setAllowInvalid(false).build())
    .setValue(lista.indexOf(mesAntes) > -1 ? mesAntes : PENDIENTES_TODOS_)
    .setFontWeight('bold').setBackground('#fff2cc').setBorder(true, true, true, true, false, false);
  // Casilla para rehacerla a mano sin esperar las 2 horas (25/11/2026, Luciana).
  h.getRange(PENDIENTES_ETIQUETA_ACTUALIZAR_).setValue('Actualizar ahora:').setFontWeight('bold').setHorizontalAlignment('right');
  h.getRange(PENDIENTES_CELDA_ACTUALIZAR_).insertCheckboxes().setValue(false).setBackground('#fff2cc');

  items.sort(function (a, b) {
    return (orden[a.sec] - orden[b.sec]) || ((a.fecha ? a.fecha.getTime() : 0) - (b.fecha ? b.fecha.getTime() : 0));
  });
  var fila = 6;
  PENDIENTES_SECCIONES_.forEach(function (s) {
    var deEsta = items.filter(function (x) { return x.sec === s[0]; });
    if (!deEsta.length) return;
    h.getRange(fila, 1, 1, PENDIENTES_COL_HECHO_).merge().setFontWeight('bold').setFontColor('#fff').setBackground(s[2]);
    h.getRange(fila, PENDIENTES_COL_MARCA_).setValue('S|' + s[0]);
    fila++;
    h.getRange(fila, 1, 1, ancho).setValues([PENDIENTES_CAB_]).setFontWeight('bold').setBackground('#f1efe6');
    h.getRange(fila, PENDIENTES_COL_MARCA_).setValue('C|' + s[0]);
    fila++;
    var n = deEsta.length;
    h.getRange(fila, 1, n, ancho).setValues(deEsta.map(function (x) {
      return [x.mes || '(sin fecha)', s[1].split(' (')[0], x.prov, x.fecha, x.num, x.importe, x.que, '', x.clave ? false : 'sale sola', x.clave];
    }));
    h.getRange(fila, PENDIENTES_COL_MARCA_, n, 1).setValue('D|' + s[0]);
    h.getRange(fila, 8, n, 1).setFormulas(deEsta.map(function (x) { return [x.url ? '=HYPERLINK("' + x.url + '";"Ver")' : '']; }));
    h.getRange(fila, 4, n, 1).setNumberFormat('dd/MM/yyyy');
    h.getRange(fila, 6, n, 1).setNumberFormat('#,##0.00 €');
    h.getRange(fila, 9, n, 1).setFontColor('#aaa');
    var k = 0;
    while (k < n) {
      if (!deEsta[k].clave) { k++; continue; }
      var desde = k;
      while (k < n && deEsta[k].clave) k++;
      h.getRange(fila + desde, 9, k - desde, 1).insertCheckboxes();
    }
    fila += n + 1;
  });
  h.setColumnWidth(1, 130); h.setColumnWidth(2, 190); h.setColumnWidth(3, 190); h.setColumnWidth(4, 90); h.setColumnWidth(5, 120);
  h.setColumnWidth(6, 90); h.setColumnWidth(7, 480); h.setColumnWidth(8, 50); h.setColumnWidth(9, 75);
  if (fila > 6) h.getRange(6, 7, fila - 6, 1).setWrap(true);
  h.hideColumns(PENDIENTES_COL_CLAVE_, 2);
  h.setFrozenRows(4);
  aplicarMesPendientes_(h);
}

// Deja ver solo el mes elegido en B3 (o todo), con los títulos de cada
// sección y el resumen de arriba contando solo ese mes.
function aplicarMesPendientes_(h) {
  var mes = String(h.getRange(PENDIENTES_CELDA_MES_).getValue() || PENDIENTES_TODOS_);
  var todos = mes === PENDIENTES_TODOS_;
  var ultima = h.getLastRow();
  var titulo = {};
  PENDIENTES_SECCIONES_.forEach(function (s) { titulo[s[0]] = s[1]; });
  if (ultima < 6) { h.getRange('A4').setValue('No hay nada pendiente. 👍').setFontWeight('bold'); return; }
  h.showRows(6, ultima - 5);
  var v = h.getRange(6, 1, ultima - 5, PENDIENTES_COL_MARCA_).getValues();
  var ver = v.map(function () { return true; });
  var cuenta = {}, suma = {};
  v.forEach(function (r, i) {
    var m = String(r[PENDIENTES_COL_MARCA_ - 1] || '').split('|');
    if (m[0] !== 'D') return;
    var esta = todos || r[0] === mes;
    ver[i] = esta;
    if (esta) { cuenta[m[1]] = (cuenta[m[1]] || 0) + 1; suma[m[1]] = (suma[m[1]] || 0) + (Number(r[5]) || 0); }
  });
  v.forEach(function (r, i) {
    var m = String(r[PENDIENTES_COL_MARCA_ - 1] || '').split('|');
    if (m[0] === 'S' || m[0] === 'C') ver[i] = !!cuenta[m[1]];
    if (m[0] === 'S' && cuenta[m[1]]) {
      h.getRange(6 + i, 1).setValue(titulo[m[1]] + '  (' + cuenta[m[1]] + (suma[m[1]] ? ' · ' + euros_(Math.round(suma[m[1]] * 100) / 100) : '') + ')');
    }
    if (!m[0]) ver[i] = todos; // las filas en blanco entre secciones
  });
  var i = 0;
  while (i < ver.length) {
    if (ver[i]) { i++; continue; }
    var desde = i;
    while (i < ver.length && !ver[i]) i++;
    h.hideRows(6 + desde, i - desde);
  }
  var resumen = PENDIENTES_SECCIONES_.filter(function (s) { return cuenta[s[0]]; }).map(function (s) { return s[1].split(' (')[0] + ': ' + cuenta[s[0]]; });
  h.getRange('A4').setValue(resumen.length ? resumen.join(' · ') : 'Nada pendiente ' + (todos ? '' : 'en ' + mes.slice(8) + ' ') + '👍').setFontWeight('bold');
}

// Desde alEditarAlbaranes: casilla "Ya está" marcada → se guarda y la fila
// se borra.
function alEditarPendientes_(e) {
  var hoja = e.range.getSheet();
  if (e.range.getA1Notation() === PENDIENTES_CELDA_MES_) { aplicarMesPendientes_(hoja); return; }
  if (e.range.getA1Notation() === PENDIENTES_CELDA_ACTUALIZAR_) {
    if (hoja.getRange(PENDIENTES_CELDA_ACTUALIZAR_).getValue() !== true) return;
    hoja.getRange('A4').setValue('⏳ Actualizando… tarda unos minutos (la pestaña se rehace sola al terminar).').setFontWeight('bold');
    pedirActualizarPendientes_('actualizarPendientesAMano1');
    return;
  }
  if (e.range.getColumn() !== PENDIENTES_COL_HECHO_ || e.range.getNumRows() !== 1) return;
  if (hoja.getRange(e.range.getRow(), PENDIENTES_COL_HECHO_).getValue() !== true) return;
  var clave = String(hoja.getRange(e.range.getRow(), PENDIENTES_COL_CLAVE_).getValue() || '');
  if (!clave) return;
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var hechos = leerHechosPendientes_();
    hechos[clave] = new Date().toISOString().slice(0, 10);
    // Solo se guardan los de los últimos 60 días (lo más viejo ya no sale).
    var limite = new Date(Date.now() - 60 * 86400000).toISOString().slice(0, 10);
    Object.keys(hechos).forEach(function (k) { if (hechos[k] < limite && k.indexOf('mal|') !== 0) delete hechos[k]; });
    PropertiesService.getScriptProperties().setProperty(PENDIENTES_HECHOS_, JSON.stringify(hechos));
  } finally {
    lock.releaseLock();
  }
  hoja.deleteRow(e.range.getRow());
}


// ---------- Actualizar a mano (casilla E3) ----------
// Primero FALTA FACTURA (documentosAlbaranes_) y después PENDIENTES, en dos
// ejecuciones seguidas: juntas pueden pasar de los 6 minutos.
var PENDIENTES_ETIQUETA_ACTUALIZAR_ = 'D3', PENDIENTES_CELDA_ACTUALIZAR_ = 'E3';
function pedirActualizarPendientes_(funcion) {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === funcion) ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger(funcion).timeBased().after(1000).create();
}
function borrarActivador_(funcion) {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === funcion) ScriptApp.deleteTrigger(t); });
}
function actualizarPendientesAMano1() {
  borrarActivador_('actualizarPendientesAMano1');
  try { actualizarDocumentosAlbaranes(); } catch (e) { Logger.log(e); }
  pedirActualizarPendientes_('actualizarPendientesAMano2');
}
function actualizarPendientesAMano2() {
  borrarActivador_('actualizarPendientesAMano2');
  actualizarPendientes();
}

// Cuánto puede no cuadrar la factura del mes con sus albaranes sin avisar:
// Iberolactal ±5 € (05/12/2026, Luciana); los demás, céntimos.
// 10/12/2026, Luciana: la suma de las facturas del mes cuadra con la de los
// albaranes más o menos 10 € (Pollería: 2 facturas, 1.213,72 € y albaranes
// 1.213,74 €).
var TOLERANCIA_FACTURA_MES_ = { IBEROLACTAL: 5 };
var TOLERANCIA_FACTURA_MES_GENERAL_ = 10;
function toleranciaFacturaMes_(proveedor) {
  var t = TOLERANCIA_FACTURA_MES_[normalizarClave_(proveedor)];
  return t != null ? t : TOLERANCIA_FACTURA_MES_GENERAL_;
}

// 10/12/2026, Luciana: lo que se paga en EFECTIVO nunca lleva una factura de
// más de 1.000 €. Si los albaranes del mes pagados en efectivo suman más, el
// proveedor manda 2 o más facturas (Pollería: 533,27 + 680,45 €). Devuelve
// cuántas facturas hay que esperar como mínimo (0 si no hay nada en efectivo).
var EFECTIVO_MAX_FACTURA_ = 1000;
function facturasMinimasEfectivo_(filas) {
  var ef = 0;
  (filas || []).forEach(function (f) { if (f.importe && normalizarClave_(f.forma) === 'EFECTIVO') ef += f.importe; });
  return ef > 0 ? Math.ceil(Math.round(ef * 100) / 100 / EFECTIVO_MAX_FACTURA_) : 0;
}

// Proveedores con factura del mes: meses ya terminados (los 3 últimos de este
// año) que tienen factura(s) en Drive cuya suma no es la de sus albaranes.
function diferenciasFacturasDelMes_(ss, anio) {
  var hoy = new Date(), r = [];
  var ultimoMes = hoy.getFullYear() === anio ? hoy.getMonth() - 1 : 11;
  for (var mes = Math.max(0, ultimoMes - 2); mes <= ultimoMes; mes++) {
    var pdfs = facturasMensualesEnDrive_(anio, mes);
    Object.keys(pdfs).forEach(function (clave) {
      if (esTrimestral_(clave)) return;
      var lista = pdfs[clave];
      if (!lista.length || lista.some(function (p) { return p.total == null; })) return;
      var hoja = pestanaAlbaranesParaProveedor_(ss, clave);
      var b = hoja ? filasDelMesAlbaranes_(hoja, mes) : null;
      if (!b) return;
      var filas = b.filas.filter(function (f) { return f.importe; });
      var sumaA = Math.round(filas.reduce(function (s, f) { return s + f.importe; }, 0) * 100) / 100;
      var sumaF = Math.round(lista.reduce(function (s, p) { return s + p.total; }, 0) * 100) / 100;
      var dif = Math.round((sumaF - sumaA) * 100) / 100;
      if (Math.abs(dif) <= toleranciaFacturaMes_(clave)) return;
      r.push({ proveedor: hoja.getName(), clave: clave, anio: anio, mes: mes, n: lista.length, numeros: lista.map(function (p) { return p.numero; }).join(', '),
        facturas: sumaF, sumaAlbaranes: sumaA, albaranes: filas.length, dif: dif, url: lista[0].url || '',
        minimasEfectivo: facturasMinimasEfectivo_(filas) });
    });
  }
  return r;
}

// Semanas (de lunes a domingo, desde noviembre de 2026, terminadas hace 3 días
// o más) en que un proveedor de los que vienen cada semana no tiene nada en
// ALBARANES. "Cada semana" = algo en 5 de las 6 semanas anteriores.
var SEMANAL_DESDE_ = new Date(2026, 10, 2); // lunes 2/11/2026
var SEMANAL_FUERA_ = ['VARIOS', 'SUPER', 'SERVICIOS', 'EXTRAS', 'FC VYR', 'GLOVO', 'NOO'];
function semanasSinFactura_(ss, anio) {
  var hoy = new Date(), r = [];
  var lunesDe = function (d) { var x = new Date(d.getFullYear(), d.getMonth(), d.getDate()); x.setDate(x.getDate() - (x.getDay() + 6) % 7); return x; };
  var k = function (d) { return Utilities.formatDate(d, 'Europe/Madrid', 'yyyy-MM-dd'); };
  var limite = new Date(hoy.getTime() - 3 * 86400000);
  ss.getSheets().forEach(function (h) {
    var nombre = h.getName(), clave = normalizarClave_(nombre);
    if (ALBARANES_PESTANAS_EXCLUIDAS_.indexOf(nombre) > -1 || SEMANAL_FUERA_.indexOf(clave) > -1 || nombre === INFORME_MES_PESTANA_) return;
    if (INFORME_MES_FACTURA_MENSUAL_.indexOf(clave) > -1) return; // albaranes diarios + factura del mes
    var semanas = {};
    for (var m = 8; m <= hoy.getMonth() || (anio < hoy.getFullYear() && m <= 11); m++) {
      var b;
      try { b = filasDelMesAlbaranes_(h, m); } catch (e) { b = null; }
      if (!b) continue;
      b.filas.forEach(function (f) { if (f.fecha && f.importe) semanas[k(lunesDe(f.fecha))] = true; });
    }
    for (var lunes = new Date(SEMANAL_DESDE_); ; lunes = new Date(lunes.getFullYear(), lunes.getMonth(), lunes.getDate() + 7)) {
      var domingo = new Date(lunes.getFullYear(), lunes.getMonth(), lunes.getDate() + 6);
      if (domingo > limite || lunes.getFullYear() > anio) break;
      if (semanas[k(lunes)]) continue;
      var antes = 0;
      for (var i = 1; i <= 6; i++) if (semanas[k(new Date(lunes.getFullYear(), lunes.getMonth(), lunes.getDate() - 7 * i))]) antes++;
      if (antes >= 5) r.push({ proveedor: nombre, clave: clave, lunes: lunes, domingo: domingo, antes: antes });
    }
  });
  return r;
}
