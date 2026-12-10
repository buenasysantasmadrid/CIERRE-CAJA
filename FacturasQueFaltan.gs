// ============================================================================
// FACTURAS QUE FALTAN — el día 3 de cada mes a las 9:00 llega un email con
// las facturas habituales del mes anterior que no están cargadas.
//   · "Habitual": un proveedor (o un servicio de la pestaña SERVICIOS, por
//     su nombre) que tuvo algo cargado en ALBARANES en al menos 2 de los 3
//     meses anteriores a ese mes. Si ese mes no tiene nada, falta.
//   · Pollería, La Jaula, Mercandalucía y Las 3B (factura mensual): falta si
//     hay albaranes del mes pero su factura del mes no está en Drive.
//   · Atlanta, Disbesa, Iberolactal y CBG (primero el albarán, después la
//     factura): falta la factura de cada albarán del mes que no pasó a factura.
//   · Varios, Super, Extras y Glovo no cuentan: no son fijos.
//   · Banco (06/12/2026): lo cobrado ese mes sin factura en ALBARANES (hoja BANCO).
// El activador se pone solo desde los guardados de la caja (Bandejas.gs).
// ============================================================================

// Los que traen albarán y después la factura (nombres de pestaña de ALBARANES).
var FALTAN_ALBARAN_LUEGO_FACTURA_ = ['ATLANTA', 'DISBESA', 'IBEROLACTAL', 'CBG'];

var ERROR_BANCO_FALTAN_ = '';
var FALTAN_NOMBRES_MES_ = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'];

function asegurarActivadorFacturasQueFaltan_() {
  var hay = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'mandarFacturasQueFaltan'; });
  if (!hay) ScriptApp.newTrigger('mandarFacturasQueFaltan').timeBased().onMonthDay(3).atHour(9).nearMinute(0).inTimezone('Europe/Madrid').create();
}

// Lo del día 3: el mes anterior.
function mandarFacturasQueFaltan() {
  var hoy = new Date();
  var anio = hoy.getFullYear(), mes = hoy.getMonth() - 1;
  if (mes < 0) { mes = 11; anio--; }
  return mandarFacturasQueFaltanDe_(anio, mes, '');
}

// muestra: texto delante del asunto (Claude: GET ?muestraFaltanFacturas=AAAA-MM).
function mandarFacturasQueFaltanDe_(anio, mes, muestra) {
  var faltan = facturasQueFaltan_(anio, mes);
  var nombreMes = FALTAN_NOMBRES_MES_[mes] + ' ' + anio;
  var esc = function (s) { return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); };
  var asunto = (muestra ? muestra + ' — ' : '') + (faltan.length ? '¿Y estas facturas de ' + nombreMes + '? Faltan ' + faltan.length : 'Facturas de ' + nombreMes + ': no falta ninguna');
  var html = '<div style="font-family:Arial,Helvetica,sans-serif;max-width:640px;color:#222">' +
    '<h1 style="font-size:20px;margin:0 0 4px">Facturas de ' + esc(nombreMes) + '</h1>' +
    (faltan.length
      ? '<p style="color:#555;font-size:14px">Estas llegan casi todos los meses y en ' + esc(nombreMes) + ' no están cargadas. ¿Ya las tienes?</p>' +
        '<table style="border-collapse:collapse;width:100%;font-size:14px;border-left:4px solid #d35400">' +
        faltan.map(function (f, i) {
          return '<tr style="background:' + (i % 2 ? '#fff' : '#f7f7f7') + '"><td style="padding:8px 10px;font-weight:bold">' + esc(f.proveedor) + '</td>' +
            '<td style="padding:8px 10px">' + esc(f.que) + '</td></tr>';
        }).join('') + '</table>' +
        '<p style="color:#555;font-size:14px;margin-top:16px">Si la tienes, guárdala en la carpeta <b>📥 Facturas nuevas</b> y se carga sola. ' +
        'Si alguna ya no va a llegar (por ejemplo, un servicio que se dio de baja), díselo a Claude.</p>'
      : '<p style="color:#1e8449;font-size:14px">✔ Están todas las facturas habituales.</p>') +
    '<p style="margin-top:32px;color:#aaa;font-size:11px">Llega el día 3 de cada mes a las 9:00.</p></div>';
  var texto = faltan.length
    ? 'Facturas de ' + nombreMes + ' que faltan:\n' + faltan.map(function (f) { return '• ' + f.proveedor + ': ' + f.que; }).join('\n') +
      '\n\nSi la tienes, guárdala en la carpeta "📥 Facturas nuevas".'
    : 'Están todas las facturas habituales de ' + nombreMes + '.';
  MailApp.sendEmail({ to: Session.getEffectiveUser().getEmail(), subject: asunto, htmlBody: html, body: texto });
  return { ok: true, mes: nombreMes, faltan: faltan, errorBanco: ERROR_BANCO_FALTAN_ };
}

// El mismo servicio aunque el nombre cambie de una factura a otra: lo que va
// entre paréntesis si lo hay ("Telefónica de España, S.A.U. (O2)" = "O2"),
// si no la primera palabra ("CARSAN GESTION" = "Carsan", "Love Energy, S.L." =
// "Love Energy").
function claveServicioFaltan_(nombre) {
  var s = String(nombre || '');
  var par = /\(([^)]+)\)/.exec(s);
  if (par) s = par[1];
  var palabras = normalizarClave_(s).replace(/[^A-Z0-9 ]/g, ' ').split(/\s+/).filter(function (p) { return p; });
  return palabras[0] || normalizarClave_(nombre);
}

// Servicios que llegan cada 3 meses (03/12/2026, Luciana), por su clave de claveServicioFaltan_.
var SERVICIOS_TRIMESTRALES_FALTAN_ = ['SGAE', 'AGEDI'];

// [{ proveedor, que }]
function facturasQueFaltan_(anio, mes) {
  var cache = {};
  var planilla = function (a) {
    if (!(a in cache)) { var id = buscarEnIndice_('ALBARANES', String(a)); cache[a] = id ? SpreadsheetApp.openById(id) : null; }
    return cache[a];
  };
  // Qué hay cargado un mes: { clave: { nombre, total, n } }. SERVICIOS, por servicio.
  // Pestañas con algo cargado cada mes ("a-m" → { clave: true }): para saber
  // cuánto historial hay (SERVICIOS empieza en octubre de 2026).
  var pestanasConDatos = {};
  var delMes = function (a, m) {
    var r = {};
    var ss = planilla(a);
    if (!ss) return null;
    var conDatos = pestanasConDatos[a + '-' + m] = {};
    ss.getSheets().forEach(function (h) {
      var nombre = h.getName(), clave = normalizarClave_(nombre);
      if (ALBARANES_PESTANAS_EXCLUIDAS_.indexOf(nombre) > -1 || nombre === INFORME_MES_PESTANA_) return;
      // SERVICIOS sí cuenta (por servicio); Varios, Super, Extras, Glovo y FC VYR no.
      if (BANDEJA_PROVEEDORES_GENERICOS_.indexOf(clave) > -1 && clave !== normalizarClave_(ALBARANES_PESTANA_SERVICIOS_)) return;
      var b;
      try { b = filasDelMesAlbaranes_(h, m); } catch (err) { return; }
      if (!b) return;
      b.filas.forEach(function (f) {
        if (!f.importe) return;
        conDatos[clave] = true;
        var k = clave, n = nombre;
        if (clave === normalizarClave_(ALBARANES_PESTANA_SERVICIOS_)) {
          if (!f.detalle) return;
          k = clave + ' / ' + claveServicioFaltan_(f.detalle); n = 'Servicios — ' + f.detalle;
        }
        var x = r[k] = r[k] || { nombre: n, total: 0, n: 0 };
        x.total += f.importe; x.n++;
      });
    });
    return r;
  };
  var antes = function (k) { var a = anio, m = mes - k; while (m < 0) { m += 12; a--; } return [a, m]; };

  var actual = delMes(anio, mes) || {};
  var cuenta = {}, ultimo = {}, hace3 = {};
  [1, 2, 3].forEach(function (k) {
    var am = antes(k);
    var d = delMes(am[0], am[1]);
    if (!d) return;
    Object.keys(d).forEach(function (c) {
      if (k === 3) hace3[c] = true;
      cuenta[c] = (cuenta[c] || 0) + 1;
      if (!ultimo[c]) ultimo[c] = { nombre: d[c].nombre, total: d[c].total, mes: FALTAN_NOMBRES_MES_[am[1]] };
    });
  });

  // Habitual: en 2 de los 3 meses anteriores. Si su pestaña tiene menos
  // historial (menos de 2 meses con algo), basta con que llegara una vez
  // (03/12/2026, Luciana: en noviembre no avisaba de ningún servicio).
  var mesesConHistorial = function (c) {
    var tab = c.split(' / ')[0], n = 0;
    [1, 2, 3].forEach(function (k) { var am = antes(k); if ((pestanasConDatos[am[0] + '-' + am[1]] || {})[tab]) n++; });
    return n;
  };
  var faltan = [];
  Object.keys(cuenta).forEach(function (c) {
    if (actual[c]) return;
    // Lo que se compra pasando por la caja (albarán, ticket, foto de factura o
    // gasto): un mes sin nada es un mes sin compras, no una factura que falta
    // (10/12/2026: a Bailandera se le compra de vez en cuando y salía "suele llegar
    // cada mes"). Las facturas de esas compras ya se vigilan por albarán.
    var tratC = TRATAMIENTOS_[c.split(' / ')[0]];
    if (tratC && ['ALBARAN', 'FACTURA', 'DEFINITIVA', 'GASTO'].indexOf(tratC.c) > -1) return;
    // Trimestrales (SGAE, AGEDI): falta si la última llegó hace 3 meses y no en los 2 últimos.
    if (SERVICIOS_TRIMESTRALES_FALTAN_.indexOf(c.split(' / ')[1]) > -1) { if (!hace3[c] || cuenta[c] > 1) return; }
    else if (cuenta[c] < Math.min(2, Math.max(1, mesesConHistorial(c)))) return;
    var u = ultimo[c];
    faltan.push({ proveedor: u.nombre, que: 'No hay nada cargado. La última, en ' + u.mes + ': ' + euros_(Math.round(u.total * 100) / 100) });
  });

  // Los de factura mensual: albaranes del mes sin la factura del mes en Drive.
  var pdfs = facturasMensualesEnDrive_(anio, mes);
  INFORME_MES_FACTURA_MENSUAL_.forEach(function (clave) {
    var x = actual[clave];
    if (!x) return;
    // Pueden ser varias facturas en el mes (10/12/2026, Luciana): si ya llegó
    // alguna pero la suma no llega a la de los albaranes, falta otra (lo
    // pagado en efectivo nunca va en una factura de más de 1.000 €).
    var llegadas = pdfs[clave] || [];
    if (llegadas.length) {
      if (esTrimestral_(clave) || llegadas.some(function (p) { return p.total == null; })) return;
      var sumaF = Math.round(llegadas.reduce(function (s, p) { return s + p.total; }, 0) * 100) / 100;
      var falta = Math.round((x.total - sumaF) * 100) / 100;
      if (falta > toleranciaFacturaMes_(clave)) {
        faltan.push({ proveedor: x.nombre, que: 'Falta otra factura del mes: llegaron ' + llegadas.length + ' (' + euros_(sumaF) + ') y los ' + x.n + ' albaranes suman ' +
          euros_(Math.round(x.total * 100) / 100) + ' (faltan ' + euros_(falta) + ')' });
      }
      return;
    }
    // Cada 3 meses: solo al acabar el trimestre, y vale la de cualquiera de sus meses.
    if (esTrimestral_(clave)) {
      if (mes % 3 !== 2) return;
      if ((facturasMensualesEnDrive_(anio, mes - 1)[clave] || []).length || (facturasMensualesEnDrive_(anio, mes - 2)[clave] || []).length) return;
    }
    faltan.push({ proveedor: x.nombre, que: 'Falta la factura del mes (' + x.n + ' albaranes, ' + euros_(Math.round(x.total * 100) / 100) + ')' });
  });

  // Atlanta, Disbesa, Iberolactal y CBG: primero traen el albarán y después
  // la factura. Falta la de cada albarán del mes que no pasó a factura (al
  // pasar, en observaciones queda "Ticket <nº del albarán>", ver
  // FacturaTicket.gs). Los "SIN FACTURA" no cuentan.
  // 03/12/2026 (Luciana): misma regla que la pestaña FALTA FACTURA (tipoDocumentoFila_,
  // DocumentosAlbaranes.gs). Antes una factura que llegó directa por email (sin
  // albarán, ID "pdf-…") salía como "falta la factura" aunque ya estaba cargada.
  var ssMes = planilla(anio);
  var docsDrive = null;
  if (ssMes) ssMes.getSheets().forEach(function (h) {
    var claveH = normalizarClave_(h.getName());
    if (FALTAN_ALBARAN_LUEGO_FACTURA_.indexOf(claveH) === -1) return;
    var b;
    try { b = filasDelMesAlbaranes_(h, mes); } catch (err) { return; }
    if (!b) return;
    if (!docsDrive) { try { docsDrive = indiceDocsDrive_(anio); } catch (err) { docsDrive = []; } }
    var sin = b.filas.filter(function (f) {
      if (!f.importe) return false;
      return tipoDocumentoFila_({ obs: f.obs, info: '', id: f.id, numero: f.numero, fecha: f.fecha }, claveH, docsDrive, true).tipo === 'ALBARÁN';
    });
    if (!sin.length) return;
    var total = Math.round(sin.reduce(function (s, f) { return s + f.importe; }, 0) * 100) / 100;
    faltan.push({
      proveedor: h.getName(),
      que: (sin.length === 1 ? 'Falta la factura de 1 albarán: ' : 'Faltan las facturas de ' + sin.length + ' albaranes (' + euros_(total) + '): ') +
        sin.map(function (f) {
          return (f.numero ? 'nº ' + f.numero + ' ' : '') + 'del ' + (f.fecha ? Utilities.formatDate(f.fecha, 'Europe/Madrid', 'dd/MM') : '?') + ' (' + euros_(f.importe) + ')';
        }).join(', ')
    });
  });
  // 06/12/2026 (Luciana): cruce con el banco. Lo cobrado ese mes que la hoja
  // BANCO no casa con ninguna factura de ALBARANES ("Sin factura…" en la
  // columna Cruce de MOVIMIENTOS): si ya sale arriba se le añade el cobro; si
  // no, sale como nuevo. Pidebio y Madrid Rural (FC VYR) no cuentan.
  try {
    cobrosBancoSinFactura_(anio, mes).forEach(function (c) {
      var kc = normalizarClave_(c.proveedor).replace(/[^A-Z0-9]/g, '');
      var nota = 'cobrado en el banco el ' + c.fecha + ' (' + euros_(c.importe) + ')';
      var ya = kc && faltan.filter(function (f) {
        var kf = normalizarClave_(f.proveedor).replace(/[^A-Z0-9]/g, '');
        return kf.indexOf(kc) > -1 || kc.indexOf(kf) > -1;
      })[0];
      if (ya) ya.que += ' · ' + nota.charAt(0).toUpperCase() + nota.slice(1);
      else faltan.push({ proveedor: c.proveedor, que: 'Cobrado en el banco el ' + c.fecha + ' (' + euros_(c.importe) + ') y no hay factura cargada' + (c.detalle ? ' · ' + c.detalle : '') });
    });
  } catch (err) { ERROR_BANCO_FALTAN_ = String(err); Logger.log('Cruce con el banco: ' + err); }
  return faltan.sort(function (a, b) { return a.proveedor.localeCompare(b.proveedor); });
}

// Pagos del mes en la hoja BANCO (pestaña MOVIMIENTOS) sin factura en ALBARANES.
// Columnas: A Fecha, E Observaciones, F Importe, I Proveedor, J Cruce con facturas.
function cobrosBancoSinFactura_(anio, mes) {
  var h = SpreadsheetApp.openById(PENDIENTES_BANCO_ID_).getSheetByName('MOVIMIENTOS');
  if (!h || h.getLastRow() < 2) return [];
  var fuera = [];
  FC_VYR_PROVEEDORES_.forEach(function (p) { p.claves.forEach(function (k) { fuera.push(k.replace(/[^A-Z0-9]/g, '')); }); });
  // La fecha y el importe pueden venir como texto ("04/11/2026", "-36,00 €").
  var aFecha = function (x) {
    if (x instanceof Date) return x;
    var m = /^(\d{1,2})\/(\d{1,2})\/(\d{4})/.exec(String(x || '').trim());
    return m ? new Date(Number(m[3]), Number(m[2]) - 1, Number(m[1])) : null;
  };
  var aNumero = function (x) {
    if (typeof x === 'number') return x;
    var s = String(x || '').replace(/[^0-9,.\-−]/g, '').replace('−', '-');
    if (s.indexOf(',') > -1) s = s.replace(/\./g, '').replace(',', '.');
    return Number(s) || 0;
  };
  return h.getRange(2, 1, h.getLastRow() - 1, 10).getValues().map(function (v) {
    v = v.slice(); v[0] = aFecha(v[0]); v[5] = aNumero(v[5]); return v;
  }).filter(function (v) {
    var f = v[0], imp = v[5];
    if (!(f instanceof Date) || f.getFullYear() !== anio || f.getMonth() !== mes || imp >= 0) return false;
    if (!/^(Sin factura|No encuentro)/i.test(String(v[9] || ''))) return false;
    var k = normalizarClave_(v[8]).replace(/[^A-Z0-9]/g, '');
    return fuera.indexOf(k) === -1;
  }).map(function (v) {
    var obs = String(v[4] || '').split('//').pop().replace(/·.*$/, '').replace(/\s+/g, ' ').trim();
    return { proveedor: String(v[8] || '').trim() || 'Sin proveedor', fecha: Utilities.formatDate(v[0], 'Europe/Madrid', 'dd/MM'),
      importe: Math.round(-Number(v[5]) * 100) / 100, detalle: String(v[8] || '').trim() ? '' : obs.slice(0, 60) };
  });
}
