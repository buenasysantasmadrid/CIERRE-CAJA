// ============================================================================
// PAQUETE PARA LOS CONTABLES — el día 5 de cada mes a las 8:00 se prepara
// lo del mes anterior en "Facturas proveedores / Contables / AAAA-MM":
//   · Un ZIP con los PDF del mes ordenados por proveedor (lo de
//     "Facturas proveedores / AAAA / MM / <proveedor>"), sin las subcarpetas
//     "Albaranes" (albaranes y tickets que ya tienen su factura: estarían
//     repetidos). Si pesa demasiado para un solo archivo, va en varias partes.
//   · Un Excel con cada factura del mes según ALBARANES (proveedor, fecha,
//     nº, base, IVA, total, forma de pago) y si tiene su PDF (solo
//     facturas: los albaranes que esperan factura y los "sin factura
//     nunca" van solo en el email, ver clasificarMesAlbaranes_); y en otra
//     pestaña, lo que falta pagar (ver RevisionAlbaranes.gs).
// Llega un email a la cuenta que publica la app con el ZIP y el Excel
// adjuntos (si pesan demasiado, solo los enlaces), para revisarlo y
// reenviarlo; arriba, lo que hay que mirar (facturas sin PDF, albaranes sin
// factura, falta pagar).
// Volver a prepararlo reemplaza lo anterior de ese mes.
// ============================================================================

var CONTABLES_CARPETA_ = 'Contables';
// Por parte: cada ZIP va adjunto en su propio email (10/12/2026, Luciana) y
// Gmail no deja más de 25 MB por email (el primero lleva también el Excel).
var CONTABLES_ZIP_MAX_ = 18 * 1024 * 1024;
// Pestañas de ALBARANES que no son facturas de proveedores.
var CONTABLES_PESTANAS_FUERA_ = ['EXTRAS'];
var CONTABLES_ADJUNTOS_MAX_ = 20 * 1024 * 1024; // Gmail no deja más de 25 MB por email

function asegurarActivadorPaqueteContables_() {
  var cache = CacheService.getScriptCache();
  if (cache.get('activador_contables')) return;
  var hay = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'prepararPaqueteContables'; });
  if (!hay) ScriptApp.newTrigger('prepararPaqueteContables').timeBased().onMonthDay(5).atHour(8).nearMinute(0).inTimezone('Europe/Madrid').create();
  cache.put('activador_contables', '1', 21600);
}

// Lo que corre el día 5: el mes anterior. Solo el email con lo que falta
// (05/12/2026, Luciana): los ZIP se hacen al pinchar HASTA AQUÍ (HastaAqui.gs).
function prepararPaqueteContables() {
  var hoy = new Date();
  var mes = new Date(hoy.getFullYear(), hoy.getMonth() - 1, 1, 12);
  return paqueteContables_(Utilities.formatDate(mes, 'Europe/Madrid', 'yyyy-MM'), true, true);
}

// "Hasta aquí" de cada mes: el momento en que se mandó su paquete. Lo que
// llega después va en el paquete del mes siguiente. Sin envío guardado: el
// día 6 del mes siguiente (como antes).
function corteContables_(anio, mmNum) {
  var t = PropertiesService.getScriptProperties().getProperty('contables_corte_' + anio + '-' + ('0' + mmNum).slice(-2));
  return t ? new Date(Number(t)) : new Date(Number(anio), Number(mmNum), 6);
}

// periodo: "AAAA-MM". conEmail: manda el email (Claude puede prepararlo sin él).
// soloTexto: el aviso del día 5, sin ZIP ni Excel. hastaAqui: este envío es el
// corte del mes (lo que llegue después va al mes siguiente).
function paqueteContables_(periodo, conEmail, soloTexto, hastaAqui) {
  if (!/^\d{4}-\d{2}$/.test(String(periodo))) return { ok: false, error: 'Mes no válido' };
  var anio = periodo.slice(0, 4), mm = periodo.slice(5, 7);
  var raiz = DriveApp.getFolderById(CARPETA_FACTURAS_ID_);
  var salida = soloTexto ? null : carpetaHija_(carpetaHija_(raiz, CONTABLES_CARPETA_), periodo);
  if (salida) {
    var viejos = salida.getFiles();
    while (viejos.hasNext()) viejos.next().setTrashed(true);
  }

  // Corte: al pinchar HASTA AQUÍ es ahora (salvo que el mes siguiente ya se
  // haya mandado: entonces se queda el de antes, para no repetir facturas).
  var props = PropertiesService.getScriptProperties();
  var sig = new Date(Number(anio), Number(mm), 1);
  var sigYaMandado = !!props.getProperty('contables_corte_' + Utilities.formatDate(sig, 'Europe/Madrid', 'yyyy-MM'));
  var corte = (hastaAqui && !sigYaMandado) ? new Date() : corteContables_(anio, Number(mm));
  if (soloTexto && !props.getProperty('contables_corte_' + periodo)) corte = new Date();
  // Barra de progreso en INFORME MES fila 3 (10/12/2026, Luciana: "quiero ir
  // viendo que está trabajando").
  var hojaProg = null;
  if (hastaAqui) { try { hojaProg = SpreadsheetApp.openById(buscarEnIndice_('ALBARANES', anio)).getSheetByName(INFORME_MES_PESTANA_); } catch (eP) {} }
  progresoPaquete_(hojaProg, 5, 'buscando los PDF del mes…');
  var todosMes = pdfsDelMes_(raiz, anio, mm);
  progresoPaquete_(hojaProg, 15, 'revisando las facturas (' + todosMes.length + ' PDF)…');
  var archivos = todosMes.filter(function (a) { return a.archivo.getDateCreated() < corte; });
  var tardeMes = todosMes.filter(function (a) { return a.archivo.getDateCreated() >= corte; });
  var facturas = facturasConPdf_(anio, mm, todosMes);
  if (tardeMes.length) {
    var vanDespues = {};
    facturasConPdf_(anio, mm, tardeMes).forEach(function (f) { if (f.pdf === 'Sí' && !/ — factura del mes \(/.test(f.proveedor)) vanDespues[f.proveedor + '|' + f.numero + '|' + f.total] = true; });
    facturas = facturas.filter(function (f) { return !vanDespues[f.proveedor + '|' + f.numero + '|' + f.total]; });
  }
  // Y las del mes anterior que llegaron después de su día 5 entran aquí.
  var mesAnt = new Date(Number(anio), Number(mm) - 2, 1);
  var anioAnt = String(mesAnt.getFullYear()), mmAnt = ('0' + (mesAnt.getMonth() + 1)).slice(-2);
  var corteAnt = corteContables_(anioAnt, Number(mmAnt));
  var tardeAnt = pdfsDelMes_(raiz, anioAnt, mmAnt).filter(function (a) { return a.archivo.getDateCreated() >= corteAnt; });
  if (tardeAnt.length) {
    var nombreAnt = MESES_MAYUS_[mesAnt.getMonth()].toLowerCase();
    facturasConPdf_(anioAnt, mmAnt, tardeAnt).forEach(function (f) {
      if (f.pdf !== 'Sí' || / — factura del mes \(/.test(f.proveedor)) return;
      f.proveedor += ' (de ' + nombreAnt + ', llegó después de mandarlo)';
      facturas.push(f);
    });
    archivos = archivos.concat(tardeAnt);
  }
  progresoPaquete_(hojaProg, 22, 'mirando lo que falta pagar y los albaranes sin factura…');
  var pend = pendientesContables_();
  // Solo lo de ese mes o antes (05/12/2026, Luciana: en el de noviembre salían
  // facturas de diciembre sin pagar).
  var finMes = periodo + '-31';
  pend.sinPagar = pend.sinPagar.filter(function (x) { return !x.fecha || String(x.fecha).slice(0, 10) <= finMes; });
  // Los de factura del mes (Iberolactal, Pollería...) se pagan todos juntos
  // (Iberolactal el día 10 del mes siguiente): una línea por mes (05/12/2026, Luciana).
  var juntosP = {}, sueltosP = [];
  pend.sinPagar.forEach(function (x) {
    var clave = normalizarClave_(x.pestana || x.proveedor);
    var f = String(x.fecha || '').slice(0, 7);
    if (INFORME_MES_FACTURA_MENSUAL_.indexOf(clave) === -1 || !f) { sueltosP.push(x); return; }
    var j = juntosP[clave + '|' + f] = juntosP[clave + '|' + f] || { pestana: x.pestana, clave: clave, mes: f, n: 0, importe: 0, dias: x.dias };
    j.n++; j.importe += Number(x.importe) || 0;
    if (x.dias > j.dias) j.dias = x.dias;
  });
  Object.keys(juntosP).forEach(function (k) {
    var j = juntosP[k], mesI = Number(j.mes.slice(5, 7)) - 1;
    sueltosP.push({ pestana: j.pestana, proveedor: j.pestana + ' — ' + j.n + ' albarán' + (j.n === 1 ? '' : 'es') + ' de ' + MESES_MAYUS_[mesI].toLowerCase() + ' (se pagan juntos' + (j.clave === 'IBEROLACTAL' ? ', el día 10 del mes siguiente' : ' con la factura del mes') + ')',
      fecha: j.mes + '-01', numero: '', importe: Math.round(j.importe * 100) / 100, dias: j.dias });
  });
  sueltosP.sort(function (a, b) { return String(a.fecha) < String(b.fecha) ? -1 : String(a.fecha) > String(b.fecha) ? 1 : 0; });
  pend.sinPagar = sueltosP;
  pend.albaranes = pend.albaranes.filter(function (x) { return !x.fecha || String(x.fecha).slice(0, 10) <= finMes; });
  // Lo que no es factura (albaranes que esperan factura y sin factura
  // nunca) no va en el Excel de los contables: solo en el email, para la dueña.
  var noFacturas = clasificarMesAlbaranes_(anio, Number(mm) - 1);
  // Lo que puede no tener factura (Liqin, super, limpiacristales, VARIOS de
  // menos de 20 €; Pendientes.gs noAvisarFaltaFactura_) no se avisa.
  pend.esperanMes = noFacturas.esperan.filter(function (x) { return !noAvisarFaltaFactura_(x.proveedor, x.total); });
  pend.nuncaMes = noFacturas.nunca;

  var nombreMes = MESES_MAYUS_[Number(mm) - 1].charAt(0) + MESES_MAYUS_[Number(mm) - 1].slice(1).toLowerCase();
  var titulo = 'Facturas ' + nombreMes + ' ' + anio;
  // El archivo que va con los ZIP es el INFORME MES de ALBARANES (05/12/2026,
  // Luciana). Si fallara, el Excel de antes.
  if (soloTexto) {
    var sinPdfT = facturas.filter(function (f) { return f.pdf === 'NO' && !noAvisarFaltaFactura_(f.proveedor, f.total); });
    var difs = [];
    try {
      var ssA = SpreadsheetApp.openById(buscarEnIndice_('ALBARANES', anio));
      difs = diferenciasFacturasDelMes_(ssA, Number(anio)).filter(function (x) { return x.mes === Number(mm) - 1; });
    } catch (errD) { Logger.log('Diferencias: ' + errD); }
    if (conEmail) mandarEmailFaltaContables_(nombreMes + ' ' + anio, facturas, sinPdfT, pend, difs);
    return { ok: true, soloTexto: true, periodo: periodo, facturas: facturas.length, sinPdf: sinPdfT.length, esperan: pend.esperanMes.length, diferencias: difs.length, sinPagar: pend.sinPagar.length,
      datos: { facturas: facturas, sinPdf: sinPdfT, pend: pend, difs: difs } }; // para la pestaña FIN DE MES (FinDeMes.gs)
  }
  progresoPaquete_(hojaProg, 30, 'haciendo el Excel…');
  var excel;
  try { excel = informeMesXlsx_(anio, Number(mm) - 1, salida, 'Informe ' + nombreMes.toLowerCase() + ' ' + anio); }
  catch (err) {
    Logger.log('INFORME MES para los contables: ' + err);
    excel = excelFacturas_(salida, titulo, facturas, [
      { nombre: 'Falta pagar', columnas: ['Proveedor', 'Fecha', 'Nº factura', 'Importe', 'Días'], fechas: [2], euros: [4],
        filas: pend.sinPagar.map(function (x) { return [x.proveedor, x.fecha ? fechaComoDate_(x.fecha) : '', x.numero, x.importe, x.dias]; }) }
    ]);
  }

  progresoPaquete_(hojaProg, 36, 'repartiendo los PDF en los ZIP…');
  // El ZIP (en partes si hace falta). Aquí solo se reparten los archivos: los
  // ZIP se hacen en crearZipParte_. Sin Excel dentro del ZIP: Luciana lo
  // manda aparte (05/12/2026).
  var partes = [[]], peso = 0;
  archivos.forEach(function (a) {
    var tam = a.archivo.getSize();
    if (peso + tam > CONTABLES_ZIP_MAX_ && partes[partes.length - 1].length) { partes.push([]); peso = 0; }
    partes[partes.length - 1].push({ id: a.archivo.getId(), carpeta: a.carpeta });
    peso += tam;
  });
  // 10/12/2026: con los emails, todo junto pasaba de los 6 minutos y Google lo
  // cortaba sin avisar (no llegó nada). Con email, los ZIP y sus emails se
  // hacen después, en ejecuciones aparte (seguirPaqueteContables).
  var zips = conEmail ? [] : partes.map(function (p, i) { return crearZipParte_(p, i, partes.length, titulo, salida); });

  var sinPdf = facturas.filter(function (f) { return f.pdf === 'NO' && !noAvisarFaltaFactura_(f.proveedor, f.total); });
  var res = {
    ok: true, periodo: periodo, carpeta: salida.getUrl(), pdfs: archivos.length, facturas: facturas.length,
    sinPdf: sinPdf.map(function (f) { return f.proveedor + ' ' + euros_(f.total) + ' (' + fechaCorta_(f.fecha) + ')'; }),
    zips: partes.map(function (p, i) { return nombreZipParte_(titulo, i, partes.length); })
  };
  res.albaranesSinFactura = pend.albaranes.length;
  res.esperanFactura = pend.esperanMes.map(function (x) { return x.proveedor + ' ' + euros_(x.total) + (x.numero ? ' (' + x.numero + ')' : ''); });
  res.sinFacturaNunca = pend.nuncaMes.length;
  res.sinPagar = pend.sinPagar.length;
  if (hastaAqui) props.setProperty('contables_corte_' + periodo, String(corte.getTime()));
  res.hastaAqui = Utilities.formatDate(corte, 'Europe/Madrid', 'dd/MM HH:mm');
  if (conEmail) {
    mandarEmailContables_(titulo, res, sinPdf, facturas, partes.length, excel.archivo, pend);
    var est = { titulo: titulo, salidaId: salida.getId(), excelId: excel.archivo.getId(), partes: partes, i: 0,
      albaranesId: buscarEnIndice_('ALBARANES', anio), mesTxt: nombreMes.toLowerCase(), hastaAqui: res.hastaAqui,
      total: archivos.length, hechos: 0 };
    progresoPaquete_(hojaProg, 40, 'ya te llegó el email "solo para ti". En un momento empiezan los ZIP (' + partes.length + ')…');
    CacheService.getScriptCache().put(CONTABLES_SEGUIR_, JSON.stringify(est), 21600);
    pedirSeguirPaquete_();
    res.emailsEnCamino = partes.length;
  }
  return res;
}

// Los PDF del mes ("Facturas proveedores / AAAA / MM / <proveedor>"), sin
// las subcarpetas Albaranes.
function pdfsDelMes_(raiz, anio, mm) {
  var archivos = [];
  var itAnio = raiz.getFoldersByName(anio);
  var itMes = itAnio.hasNext() ? itAnio.next().getFoldersByName(mm) : null;
  if (itMes && itMes.hasNext()) {
    var provs = itMes.next().getFolders();
    while (provs.hasNext()) {
      var prov = provs.next();
      if (normalizarClave_(prov.getName()) === 'SIN PROVEEDOR') continue;
      var fs = prov.getFiles();
      while (fs.hasNext()) {
        var f = fs.next();
        // Los albaranes de los proveedores con factura mensual no van a los
        // contables (va la factura del mes). En los demás se dejan: a veces
        // el escáner toma una factura por albarán (Iberolactal, Atlanta).
        // 05/12/2026, Luciana: ningún albarán va a los contables (ni los papeles
        // de "Sin proveedor"); de los de factura del mes, solo la factura.
        var descF = String(f.getDescription() || '').split('\n')[0];
        if (descF === DOC_ALBARAN_) continue;
        if (INFORME_MES_FACTURA_MENSUAL_.indexOf(normalizarClave_(prov.getName())) > -1 && descF !== 'factura') continue;
        // Mercadona: la factura simplificada (ticket "4463-90-105241") no hace
        // falta, ya está su factura completa "A-V2026-..." (05/12/2026, Luciana).
        if (normalizarClave_(prov.getName()) === 'MERCADONA' && !/A-V\d/i.test(f.getName())) continue;
        archivos.push({ carpeta: prov.getName(), archivo: f });
      }
    }
  }
  archivos.sort(function (a, b) { return (a.carpeta + a.archivo.getName()).localeCompare(b.carpeta + b.archivo.getName()); });
  return archivos;
}

// Las facturas del mes según ALBARANES, y si tienen PDF (pdf: Sí / NO / ?
// si no tienen número para buscarlo).
function facturasConPdf_(anio, mm, archivos) {
  var claves = archivos.map(function (a) { return claveNumeroFactura_(a.archivo.getName().replace(/\.[a-z0-9]{2,4}$/i, '').replace(/ \(\d+\)$/, '')); });
  return facturasDelMesAlbaranes_(anio, Number(mm) - 1).map(function (f) {
    var k = claveNumeroFactura_(f.numero);
    // La línea "factura del mes" (1 o 2 facturas, "02, 40") sale de los PDF de Drive.
    if (/ — factura del mes \(/.test(f.proveedor)) { f.pdf = 'Sí'; return f; }
    f.pdf = !k ? '?' : (claves.some(function (c) { return c.slice(-k.length) === k; }) ? 'Sí' : 'NO');
    return f;
  });
}

// Lo pendiente a hoy: albaranes escaneados sin su factura (últimos 3
// meses) y lo que falta pagar (este año y, hasta marzo, el anterior).
function pendientesContables_() {
  var hoy = new Date();
  var r = { albaranes: [], sinPagar: [] };
  try { r.albaranes = albaranesSinFactura_(3); } catch (err) { Logger.log('Albaranes sin factura: ' + err); }
  var anios = [hoy.getFullYear()];
  if (hoy.getMonth() < 3) anios.unshift(hoy.getFullYear() - 1);
  anios.forEach(function (a) {
    var rev = revisarAlbaranes_(a);
    (rev.sinPagar || []).forEach(function (x) {
      x.dias = x.fecha ? Math.floor((hoy - fechaComoDate_(x.fecha)) / 86400000) : '';
      r.sinPagar.push(x);
    });
  });
  return r;
}

// Cada factura del mes en ALBARANES: una fila por gasto de cada pestaña de
// proveedor (en VARIOS, SUPER y SERVICIOS, el nombre real).
function facturasDelMesAlbaranes_(anio, mesIndex) {
  return clasificarMesAlbaranes_(anio, mesIndex).facturas;
}

// Lo del mes en ALBARANES separado como en el INFORME MES (Albaranes.gs):
//  · facturas: lo que va a los contables. Los proveedores con factura
//    mensual (INFORME_MES_FACTURA_MENSUAL_) entran como una línea (la suma
//    de sus albaranes) si su factura del mes está escaneada en Drive.
//  · esperan: albaranes que esperan factura (los de esos proveedores si
//    falta la factura del mes, "ALBARÁN" en observaciones o sin nº).
//  · nunca: "SIN FACTURA" en observaciones.
function clasificarMesAlbaranes_(anio, mesIndex) {
  var r = { facturas: [], esperan: [], nunca: [] };
  var id = buscarEnIndice_('ALBARANES', anio);
  if (!id) return r;
  var dia = function (d) { return d ? Utilities.formatDate(d, 'Europe/Madrid', 'yyyy-MM-dd') : ''; };
  var pdfsMensuales = facturasMensualesEnDrive_(Number(anio), mesIndex);
  SpreadsheetApp.openById(id).getSheets().forEach(function (h) {
    var nombre = h.getName();
    if (ALBARANES_PESTANAS_EXCLUIDAS_.indexOf(nombre) > -1 || nombre === INFORME_MES_PESTANA_ || CONTABLES_PESTANAS_FUERA_.indexOf(normalizarClave_(nombre)) > -1) return;
    var b = filasDelMesAlbaranes_(h, mesIndex);
    if (!b) return;
    var esMensual = INFORME_MES_FACTURA_MENSUAL_.indexOf(normalizarClave_(nombre)) > -1;
    var mensual = { n: 0, iva: 0, total: 0, fecha: '' };
    b.filas.forEach(function (f) {
      if (!f.importe) return;
      var iva = Math.round(f.iva * 100) / 100;
      var x = {
        proveedor: f.detalle ? nombre + ' — ' + f.detalle : nombre, fecha: dia(f.fecha), numero: f.numero,
        base: Math.round((f.importe - iva) * 100) / 100, iva: iva, total: f.importe, forma: f.forma
      };
      var notas = normalizarClave_(f.obs);
      if (esMensual) { mensual.n++; mensual.iva += iva; mensual.total += f.importe; return; }
      if (/SIN FACTURA/.test(notas)) { r.nunca.push(x); return; }
      if (!String(f.numero).trim() || /ALBARAN/.test(notas.replace(/SIN ALBARAN/g, ""))) { r.esperan.push(x); return; }
      r.facturas.push(x);
    });
    if (esMensual && mensual.n) {
      var tot = Math.round(mensual.total * 100) / 100, ivaM = Math.round(mensual.iva * 100) / 100;
      var pdfs = pdfsMensuales[normalizarClave_(nombre)] || [];
      var linea = { proveedor: nombre + ' — ' + mensual.n + ' albaranes del mes', fecha: pdfs.length && pdfs[0].fecha ? dia(pdfs[0].fecha) : '',
        numero: pdfs.map(function (p) { return p.numero; }).join(', '), base: Math.round((tot - ivaM) * 100) / 100, iva: ivaM, total: tot, forma: '' };
      var deFactura = importesFacturasMensuales_(pdfs); // lo leído de la factura, si está
      if (pdfs.length && deFactura) { linea.base = deFactura[0]; linea.iva = deFactura[1]; linea.total = deFactura[2]; }
      if (pdfs.length) { linea.proveedor = nombre + ' — factura del mes (' + mensual.n + ' albaranes)'; r.facturas.push(linea); }
      else { linea.numero = 'FALTA LA FACTURA DEL MES'; r.esperan.push(linea); }
    }
  });
  var orden = function (a, b) { return a.proveedor.localeCompare(b.proveedor) || (a.fecha < b.fecha ? -1 : a.fecha > b.fecha ? 1 : 0); };
  r.facturas.sort(orden); r.esperan.sort(orden); r.nunca.sort(orden);
  return r;
}

// Se arma como hoja de Google y se guarda en .xlsx (la hoja se borra).
// extras: más pestañas, [{nombre, columnas, filas, fechas: [nº de columna], euros: [nº de columna]}].
function excelFacturas_(carpeta, titulo, facturas, extras) {
  var ss = SpreadsheetApp.create(titulo);
  var hoja = ss.getSheets()[0];
  hoja.setName('Facturas');
  var filas = [['Proveedor', 'Fecha', 'Nº factura', 'Base', 'IVA', 'Total', 'Forma de pago', 'PDF']].concat(facturas.map(function (f) {
    return [f.proveedor, f.fecha ? fechaComoDate_(f.fecha) : '', f.numero, f.base, f.iva, f.total, f.forma, f.pdf];
  }));
  var n = filas.length;
  filas.push(['TOTAL', '', '', '=SUM(D2:D' + n + ')', '=SUM(E2:E' + n + ')', '=SUM(F2:F' + n + ')', '', '']);
  hoja.getRange(1, 1, filas.length, 8).setValues(filas);
  hoja.getRange(1, 1, 1, 8).setFontWeight('bold').setBackground('#e8e8e8');
  hoja.getRange(filas.length, 1, 1, 8).setFontWeight('bold');
  hoja.getRange(2, 2, Math.max(n - 1, 1), 1).setNumberFormat('dd/MM/yyyy');
  hoja.getRange(2, 4, filas.length - 1, 3).setNumberFormat('#,##0.00 €');
  hoja.setFrozenRows(1);
  hoja.autoResizeColumns(1, 8);
  (extras || []).forEach(function (x) {
    var h = ss.insertSheet(x.nombre);
    var datos = [x.columnas].concat(x.filas.length ? x.filas : [x.columnas.map(function (c, i) { return i ? '' : 'Nada pendiente'; })]);
    h.getRange(1, 1, datos.length, x.columnas.length).setValues(datos);
    h.getRange(1, 1, 1, x.columnas.length).setFontWeight('bold').setBackground('#e8e8e8');
    (x.fechas || []).forEach(function (c) { h.getRange(2, c, datos.length - 1, 1).setNumberFormat('dd/MM/yyyy'); });
    (x.euros || []).forEach(function (c) { h.getRange(2, c, datos.length - 1, 1).setNumberFormat('#,##0.00 €'); });
    h.setFrozenRows(1);
    h.autoResizeColumns(1, x.columnas.length);
  });
  SpreadsheetApp.flush();
  var resp = UrlFetchApp.fetch('https://docs.google.com/spreadsheets/d/' + ss.getId() + '/export?format=xlsx', {
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }
  });
  var blob = resp.getBlob().setName(titulo + '.xlsx');
  var archivo = carpeta.createFile(blob.copyBlob());
  DriveApp.getFileById(ss.getId()).setTrashed(true);
  return { blob: blob, archivo: archivo };
}

function mandarEmailContables_(titulo, res, sinPdf, facturas, n, excel, pend) {
  var esc = function (s) { return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); };
  var total = facturas.reduce(function (s, f) { return s + f.total; }, 0);
  var revisar = sinPdf.length
    ? '<h2 style="margin:24px 0 4px;font-size:17px;color:#c0392b">Facturas sin PDF <span style="font-weight:normal;color:#888">(' + sinPdf.length + ')</span></h2>' +
      '<p style="margin:0 0 10px;color:#666;font-size:13px">Están en ALBARANES pero su PDF no está en Drive. Conviene buscarlas antes de mandarlo.</p>' +
      '<table style="border-collapse:collapse;width:100%;font-size:14px;border-left:4px solid #c0392b">' + sinPdf.map(function (f, i) {
        return '<tr style="background:' + (i % 2 ? '#fff' : '#f7f7f7') + '"><td style="padding:8px 10px;font-weight:bold">' + esc(f.proveedor) + '</td>' +
          '<td style="padding:8px 10px;text-align:right;white-space:nowrap">' + euros_(f.total) + '</td>' +
          '<td style="padding:8px 10px;color:#999;font-size:12px">' + fechaCorta_(f.fecha) + '</td></tr>';
      }).join('') + '</table>'
    : '<p style="margin-top:20px;color:#1e8449">✔ Todas las facturas de ALBARANES tienen su PDF.</p>';
  var tabla = function (color, titulo2, explica, filas) {
    return '<h2 style="margin:28px 0 4px;font-size:17px;color:' + color + '">' + titulo2 + '</h2>' +
      '<p style="margin:0 0 10px;color:#666;font-size:13px">' + explica + '</p>' +
      '<table style="border-collapse:collapse;width:100%;font-size:14px;border-left:4px solid ' + color + '">' + filas.map(function (f, i) {
        return '<tr style="background:' + (i % 2 ? '#fff' : '#f7f7f7') + '"><td style="padding:8px 10px;font-weight:bold">' + esc(f[0]) + '</td>' +
          '<td style="padding:8px 10px;text-align:right;white-space:nowrap">' + f[1] + '</td>' +
          '<td style="padding:8px 10px;color:#999;font-size:12px">' + f[2] + '</td></tr>';
      }).join('') + '</table>';
  };
  if (pend && pend.esperanMes && pend.esperanMes.length) {
    revisar += tabla('#e67e22', 'Albaranes que esperan factura <span style="font-weight:normal;color:#888">(' + pend.esperanMes.length + ')</span>',
      'No están en el Excel de los contables. Cuando llegue la factura, escanéala y vuelve a preparar el paquete.',
      pend.esperanMes.map(function (x) { return [x.proveedor + (x.numero ? ' · ' + x.numero : ''), euros_(x.total), x.fecha ? fechaCorta_(x.fecha) : '']; }));
  }
  if (pend && pend.nuncaMes && pend.nuncaMes.length) {
    revisar += tabla('#7f8c8d', 'Sin factura nunca <span style="font-weight:normal;color:#888">(' + pend.nuncaMes.length + ')</span>',
      'Marcados como "Sin factura nunca": solo para que lo tengas controlado, no van a los contables.',
      pend.nuncaMes.map(function (x) { return [x.proveedor, euros_(x.total), x.fecha ? fechaCorta_(x.fecha) : '']; }));
  }
  if (pend && pend.sinPagar.length) {
    var debe = pend.sinPagar.reduce(function (t, x) { return t + x.importe; }, 0);
    revisar += tabla('#2471a3', 'Falta pagar <span style="font-weight:normal;color:#888">(' + pend.sinPagar.length + ' · ' + euros_(debe) + ')</span>',
      'Cargadas como "No pagado" y sin día de pago (también en el Excel).',
      pend.sinPagar.map(function (x) { return [x.proveedor, euros_(x.importe), (x.fecha ? fechaCorta_(x.fecha) : '') + (x.dias >= 2 ? ' · hace ' + x.dias + ' días' : '')]; }));
  }
  // 10/12/2026, Luciana: un email por cada ZIP, para reenviarlos tal cual a
  // los contables (el primero lleva también el Excel). Lo nuestro (qué falta,
  // qué hay que pagar...) va en un email aparte, solo para nosotros.
  var para = 'lfisbein@gmail.com,info@buenasysantas.es'; // 05/12/2026, Luciana
  var asunto = function (i) { return 'Facturas ' + titulo.replace(/^Facturas /, '').toLowerCase() + ' · Buenas y Santas' + (n > 1 ? ' (' + (i + 1) + ' de ' + n + ')' : ''); };
  var enlacesDrive = '<a href="' + excel.getUrl() + '" style="color:#2471a3">' + esc(excel.getName()) + '</a> (los ZIP se están haciendo: estarán en la carpeta en unos minutos)';

  // 1. Solo para nosotros: resumen y lo que hay que mirar.
  MailApp.sendEmail({
    to: para,
    subject: titulo + ': paquete listo — ' + (n > 1 ? 'reenvía los ' + n + ' emails' : 'reenvía el email') + ' "' + asunto(0).replace(/ \(1 de \d+\)$/, '') + '" (este no)',
    body: titulo + ': ' + res.pdfs + ' PDF y ' + res.facturas + ' facturas. Te llegan ' + n + ' email(s) aparte para reenviar a los contables.',
    htmlBody: '<div style="font-family:Arial,Helvetica,sans-serif;max-width:640px;color:#222">' +
      '<h1 style="font-size:20px;margin:0 0 4px">' + esc(titulo) + ': paquete listo</h1>' +
      '<p style="margin:0;color:#888;font-size:13px">' + res.pdfs + ' PDF · ' + res.facturas + ' facturas · ' + euros_(total) + '</p>' +
      '<div style="margin:18px 0;padding:12px 14px;background:#e6f4ea;border-left:4px solid #1e8e3e;font-size:15px">' +
        '<b>Qué hacer:</b> te llega' + (n > 1 ? 'n ' + n + ' emails' : ' 1 email') + ' con el asunto <b>"' + esc(asunto(0).replace(/ \(1 de \d+\)$/, '')) + (n > 1 ? ' (1 de ' + n + ')…' : '') + '"</b>. ' +
        (n > 1 ? 'Reenvía cada uno' : 'Reenvíalo') + ' a los contables tal cual' + (n > 1 ? ' (el 1 lleva además el Excel)' : ' (lleva el ZIP y el Excel)') + '.<br>' +
        '<span style="color:#666;font-size:13px">Este email es solo para ti: no lo reenvíes.</span></div>' +
      revisar +
      '<p style="margin:24px 0 6px;font-size:13px;color:#666">Todo está también en Drive:</p>' +
      '<p style="margin:0;font-size:14px;line-height:1.8">' + enlacesDrive + '</p>' +
      '<p style="margin:12px 0 0;font-size:13px"><a href="' + res.carpeta + '" style="color:#2471a3">Abrir la carpeta</a></p>' +
      '<p style="margin-top:32px;color:#aaa;font-size:11px">Se prepara con 📒 Buenas y Santas › Hasta aquí en ALBARANES. Para mandarlo otra vez, vuelve a hacerlo.</p></div>'
  });

}

function asuntoZipContables_(titulo, i, n) {
  return 'Facturas ' + titulo.replace(/^Facturas /, '').toLowerCase() + ' · Buenas y Santas' + (n > 1 ? ' (' + (i + 1) + ' de ' + n + ')' : '');
}
function nombreZipParte_(titulo, i, n) {
  return titulo + (n > 1 ? ' (parte ' + (i + 1) + ' de ' + n + ')' : '') + '.zip';
}
function crearZipParte_(parte, i, n, titulo, salida, alAvanzar) {
  var blobs = parte.map(function (a, k) {
    var f = DriveApp.getFileById(a.id);
    if (alAvanzar && k % 8 === 0) alAvanzar(k);
    return f.getBlob().setName(sinCaracteresRaros_(a.carpeta) + '/' + f.getName());
  });
  return salida.createFile(Utilities.zip(blobs, nombreZipParte_(titulo, i, n)));
}

// Para reenviar: un email por ZIP, sin nada nuestro (el primero con el Excel).
function mandarEmailZipContables_(titulo, z, excel, i, n) {
  var esc = function (s) { return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); };
  var adj = [z.getBlob()];
  if (excel) adj.push(excel.getBlob());
  var cabe = z.getSize() + (excel ? excel.getSize() : 0) <= 24 * 1024 * 1024;
  var mes = titulo.replace(/^Facturas /, '').toLowerCase();
  var lleva = (n > 1 ? 'la parte ' + (i + 1) + ' de ' + n + ' de los PDF (ZIP)' : 'los PDF (ZIP)') + (excel ? ' y el listado en Excel' : '');
  MailApp.sendEmail({
    to: 'lfisbein@gmail.com,info@buenasysantas.es',
    subject: asuntoZipContables_(titulo, i, n),
    attachments: cabe ? adj : [],
    body: 'Hola:\n\nOs mando las facturas de ' + mes + ' de Buenas y Santas: ' + lleva + '.' +
      (cabe ? '' : '\nPesa demasiado para adjuntarlo; está aquí: ' + z.getUrl() + (excel ? ' y ' + excel.getUrl() : '')) + '\n\nUn saludo.',
    htmlBody: '<div style="font-family:Arial,Helvetica,sans-serif;font-size:14px;color:#222">' +
      '<p>Hola:</p><p>Os mando las facturas de <b>' + esc(mes) + '</b> de Buenas y Santas: ' + esc(lleva) + '.</p>' +
      (cabe ? '' : '<p>Pesa demasiado para adjuntarlo: <a href="' + z.getUrl() + '">' + esc(z.getName()) + '</a>' + (excel ? ' · <a href="' + excel.getUrl() + '">' + esc(excel.getName()) + '</a>' : '') + '</p>') +
      '<p>Un saludo.</p></div>'
  });
}

// Los ZIP del paquete y sus emails, de a poco (cada ejecución, como mucho 3,5
// minutos; si queda algo, sigue en otra). En INFORME MES fila 3 se ve cómo va.
var CONTABLES_SEGUIR_ = 'contables_seguir';
function progresoPaquete_(hoja, pct, texto) {
  if (!hoja) return;
  try {
    pct = Math.max(0, Math.min(100, Math.round(pct)));
    var llenos = Math.round(pct / 5);
    hoja.getRange('A3').setValue('⏳ ' + '█'.repeat(llenos) + '░'.repeat(20 - llenos) + ' ' + pct + '% · ' + texto).setFontColor('#b06000');
    SpreadsheetApp.flush();
  } catch (e) {}
}
function pedirSeguirPaquete_() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'seguirPaqueteContables') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('seguirPaqueteContables').timeBased().after(1000).create();
}
function seguirPaqueteContables() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'seguirPaqueteContables') ScriptApp.deleteTrigger(t); });
  var cache = CacheService.getScriptCache();
  var est = JSON.parse(cache.get(CONTABLES_SEGUIR_) || 'null');
  if (!est) return;
  var hoja = null;
  try { hoja = SpreadsheetApp.openById(est.albaranesId).getSheetByName(INFORME_MES_PESTANA_); } catch (e) {}
  var estado = function (color, texto) { if (hoja) hoja.getRange('A3').setValue(texto).setFontColor(color); };
  var n = est.partes.length, t0 = Date.now();
  try {
    var salida = DriveApp.getFolderById(est.salidaId);
    while (est.i < n && Date.now() - t0 < 3.5 * 60 * 1000) {
      var total = est.total || 1, base = est.hechos || 0, iz = est.i;
      var z = crearZipParte_(est.partes[iz], iz, n, est.titulo, salida, function (k) {
        progresoPaquete_(hoja, 40 + Math.round(55 * (base + k) / total), 'haciendo el ZIP ' + (iz + 1) + ' de ' + n + ' (' + (base + k) + ' de ' + total + ' PDF)…');
      });
      est.hechos = base + est.partes[iz].length;
      progresoPaquete_(hoja, 40 + Math.round(55 * est.hechos / total), 'mandando el email ' + (iz + 1) + ' de ' + n + '…');
      mandarEmailZipContables_(est.titulo, z, iz === 0 ? DriveApp.getFileById(est.excelId) : null, iz, n);
      est.i++;
      cache.put(CONTABLES_SEGUIR_, JSON.stringify(est), 21600);
    }
    if (est.i < n) { pedirSeguirPaquete_(); return; }
    cache.remove(CONTABLES_SEGUIR_);
    estado('#137333', '✅ Paquete de ' + est.mesTxt + ' listo (' + est.hastaAqui + '): te llegaron ' + (n > 1 ? n + ' emails' : '1 email') + ' "Facturas ' + est.mesTxt +
      '… · Buenas y Santas" para reenviar a los contables, y otro solo para ti. Lo que llegue después irá con el mes siguiente.');
  } catch (err) {
    estado('#c0392b', '❌ No se pudo terminar el paquete de ' + est.mesTxt + ' (iba por el email ' + (est.i + 1) + ' de ' + n + '): ' + (err && err.message || err) + '. Vuelve a hacer Hasta aquí.');
    try { registrarError_('el paquete de los contables no se terminó', String(err && err.stack || err)); } catch (e2) {}
  }
}

// La pestaña INFORME MES de ALBARANES del mes, rehecha y guardada como .xlsx.
function informeMesXlsx_(anio, mesIndex, carpeta, titulo) {
  var ss = SpreadsheetApp.openById(buscarEnIndice_('ALBARANES', String(anio)));
  var hoja = ss.getSheetByName(INFORME_MES_PESTANA_);
  if (!hoja) throw new Error('No hay pestaña INFORME MES');
  if (mesDelInforme_(hoja) !== mesIndex) hoja.getRange('B2').setValue(MESES_MAYUS_[mesIndex].toLowerCase() + ' ' + anio);
  if (mesDelInforme_(hoja) !== mesIndex) throw new Error('No pude elegir el mes en el INFORME MES');
  generarInformeMes_(ss, hoja);
  SpreadsheetApp.flush();
  var nuevo = SpreadsheetApp.create(titulo);
  var copia = hoja.copyTo(nuevo).setName('Informe');
  nuevo.getSheets().forEach(function (h) { if (h.getSheetId() !== copia.getSheetId()) nuevo.deleteSheet(h); });
  var r = copia.getDataRange();
  r.setValues(r.getValues()); // sin fórmulas ni desplegables
  copia.getRange('A1:F3').clearDataValidations();
  copia.getRange('D2:E2').clearContent(); // "Actualizar"
  copia.getRange('G1:J3').breakApart().clear(); // "Descargar en Excel" y el botón HASTA AQUÍ
  copia.getRange('A1').setValue(INFORME_MES_TITULO_); // solo Buenas y Santas, facturas del mes y el mes (10/12/2026)
  // Sin "ALBARANES QUE ESPERAN FACTURA": eso va solo en el email (05/12/2026, Luciana).
  var colA = copia.getRange(1, 1, copia.getLastRow(), 1).getValues();
  for (var i = 0; i < colA.length; i++) {
    if (/^ALBARANES QUE ESPERAN FACTURA/.test(String(colA[i][0]))) {
      var desde = i; // la fila vacía de antes también
      if (desde > 0 && !String(colA[desde - 1][0])) desde--;
      var hasta = colA.length;
      for (var j = i + 1; j < colA.length; j++) if (/^SIN FACTURA NUNCA/.test(String(colA[j][0]))) { hasta = j - 1; break; }
      copia.deleteRows(desde + 1, hasta - desde);
      break;
    }
  }
  var a3 = String(copia.getRange('A3').getValue()).replace(/ · \d+ esperan factura \(al final\)/, '');
  copia.getRange('A3').setValue(a3);
  SpreadsheetApp.flush();
  var resp = UrlFetchApp.fetch('https://docs.google.com/spreadsheets/d/' + nuevo.getId() + '/export?format=xlsx', {
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }
  });
  var blob = resp.getBlob().setName(titulo + '.xlsx');
  var archivo = carpeta.createFile(blob.copyBlob());
  DriveApp.getFileById(nuevo.getId()).setTrashed(true);
  return { blob: blob, archivo: archivo };
}

// Email del día 5: solo texto, con lo que falta para cerrar el mes.
function mandarEmailFaltaContables_(titulo, facturas, sinPdf, pend, difs) {
  var esc = function (s) { return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); };
  var total = facturas.reduce(function (s, f) { return s + f.total; }, 0);
  var tabla = function (color, titulo2, filas, vacio) {
    var h = '<h2 style="margin:24px 0 6px;font-size:16px;color:' + color + '">' + titulo2 + ' <span style="font-weight:normal;color:#888">(' + filas.length + ')</span></h2>';
    if (!filas.length) return h + '<p style="margin:0;color:#1e8449;font-size:13px">✔ ' + vacio + '</p>';
    return h + '<table style="border-collapse:collapse;width:100%;font-size:14px;border-left:4px solid ' + color + '">' + filas.map(function (f, i) {
      return '<tr style="background:' + (i % 2 ? '#fff' : '#f7f7f7') + '"><td style="padding:7px 10px;font-weight:bold">' + esc(f[0]) + '</td>' +
        '<td style="padding:7px 10px;color:#999;font-size:12px">' + (f[2] || '') + '</td>' +
        '<td style="padding:7px 10px;text-align:right;white-space:nowrap">' + f[1] + '</td></tr>';
    }).join('') + '</table>';
  };
  var mensual = pend.esperanMes.filter(function (x) { return /FALTA LA FACTURA DEL MES/.test(x.proveedor + ' ' + (x.numero || '')); });
  var esperan = pend.esperanMes.filter(function (x) { return mensual.indexOf(x) === -1; });
  var cuerpo =
    tabla('#c0392b', '📄 Facturas cargadas cuyo PDF no me llegó por email', sinPdf.map(function (f) { return [f.proveedor + (f.numero ? ' nº ' + f.numero : ''), euros_(f.total), fechaCorta_(f.fecha)]; }), 'Todas tienen su PDF.') +
    tabla('#e67e22', '🧾 Falta la factura del mes', mensual.map(function (x) { return [x.proveedor.replace(/ — FALTA LA FACTURA DEL MES.*/, ''), euros_(x.total), '']; }), 'Están todas.') +
    tabla('#e67e22', '📦 Albaranes que esperan factura', esperan.map(function (x) { return [x.proveedor + (x.numero ? ' · ' + x.numero : ''), euros_(x.total), x.fecha ? fechaCorta_(x.fecha) : '']; }), 'Ninguno.') +
    tabla('#2471a3', '💶 Diferencias entre facturas y albaranes', difs.map(function (x) { return [x.proveedor, (x.dif > 0 ? '+' : '') + euros_(x.dif), 'facturas ' + euros_(x.facturas) + ' · albaranes ' + euros_(x.sumaAlbaranes)]; }), 'Cuadran.') +
    tabla('#2471a3', '💳 Falta pagar', pend.sinPagar.map(function (x) { return [x.proveedor, euros_(x.importe), x.fecha ? fechaCorta_(x.fecha) : '']; }), 'Todo pagado.');
  MailApp.sendEmail({
    to: 'lfisbein@gmail.com,info@buenasysantas.es',
    subject: titulo + ': lo que falta antes de mandar a los contables',
    body: titulo + ': lo que falta antes de mandar a los contables. Cuando esté, pincha HASTA AQUÍ en ALBARANES › INFORME MES.',
    htmlBody: '<div style="font-family:Arial,Helvetica,sans-serif;max-width:640px;color:#222">' +
      '<h1 style="font-size:20px;margin:0 0 6px">' + esc(titulo) + ': lo que falta</h1>' +
      '<p style="margin:0;font-size:14px">Esto es lo que falta para cerrar el mes. Cuando esté, pincha <b>HASTA AQUÍ</b> en ALBARANES › INFORME MES y te mando los ZIP.</p>' +
      cuerpo +
      '<div style="background:#e6f4ea;border-radius:8px;padding:12px;margin-top:22px;font-size:14px">Hoy hay <b>' + facturas.length + ' facturas</b> (' + euros_(total) + '). Cuando todo esté bien → <b>HASTA AQUÍ</b>.</div></div>'
  });
}
