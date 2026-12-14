// ============================================================================
// Año nuevo (14/12/2026, Luciana: dejar 2027 listo antes de sus vacaciones).
// ALBARANES, GLOVO y COMPARATIVA_CARNE de un año se crean copiando el archivo
// del año anterior (con sus pestañas, fórmulas, formatos y, en ALBARANES, el
// script del menú 📒) y VACIÁNDOLO: no se copia ni un dato del año anterior.
// Se guarda en la misma carpeta, se comparte con buenasysantasmadrid y se
// apunta en "Archivos" del Índice. obtenerOCrearPlanilla_ lo usa solo, así
// que 2028 también se hace solo si nadie lo prepara antes.
// Claude: GET ?prepararAnio=AAAA&tipo=ALBARANES|GLOVO|COMPARATIVA_CARNE
// (uno por llamada: ALBARANES tarda 2-4 minutos).
// ============================================================================
var TIPOS_ANUALES_COPIA_ = ['ALBARANES', 'GLOVO', 'COMPARATIVA_CARNE', 'CONTABILIDAD', 'STOCK_PRODUCCION'];

function prepararArchivoAnual_(tipo, anio, revaciar) {
  anio = Number(anio);
  var ya = buscarEnIndice_(tipo, String(anio));
  // Volver a vaciar uno ya creado: solo antes de que empiece ese año (aún sin datos).
  if (ya && revaciar && anio > new Date().getFullYear()) {
    var ssR = SpreadsheetApp.openById(ya);
    var h = tipo === 'ALBARANES' ? vaciarAlbaranes_(ssR) : tipo === 'GLOVO' ? vaciarGlovo_(ssR, anio) : tipo === 'CONTABILIDAD' ? vaciarContabilidad_(ssR) : tipo === 'STOCK_PRODUCCION' ? vaciarStock_(ssR) : vaciarComparativa_(ssR);
    return { ok: true, tipo: tipo, anio: anio, id: ya, revaciado: h };
  }
  if (ya) return { ok: true, tipo: tipo, anio: anio, id: ya, yaEstaba: true };
  var lock = LockService.getScriptLock();
  lock.waitLock(60000);
  try {
    archivosValoresCache_ = null;
    try { CacheService.getScriptCache().remove('indice_' + tipo + '_' + anio); } catch (e) {}
    ya = buscarEnIndice_(tipo, String(anio));
    if (ya) return { ok: true, tipo: tipo, anio: anio, id: ya, yaEstaba: true };
    var idAnterior = buscarEnIndice_(tipo, String(anio - 1));
    if (!idAnterior) throw new Error('No hay ' + tipo + ' ' + (anio - 1) + ' en el Índice para copiarlo.');
    var anterior = DriveApp.getFileById(idAnterior);
    var nombre = anterior.getName().indexOf(String(anio - 1)) > -1
      ? anterior.getName().replace(String(anio - 1), String(anio))
      : anterior.getName() + ' ' + anio;
    var padres = anterior.getParents();
    var copia;
    try { copia = padres.hasNext() ? anterior.makeCopy(nombre, padres.next()) : anterior.makeCopy(nombre); }
    catch (e) { copia = anterior.makeCopy(nombre); } // sin permiso en esa carpeta: a Mi unidad
    var id = copia.getId();
    var ss = SpreadsheetApp.openById(id);
    var hecho;
    if (tipo === 'ALBARANES') hecho = vaciarAlbaranes_(ss);
    else if (tipo === 'GLOVO') hecho = vaciarGlovo_(ss, anio);
    else if (tipo === 'COMPARATIVA_CARNE') hecho = vaciarComparativa_(ss);
    else if (tipo === 'CONTABILIDAD') hecho = vaciarContabilidad_(ss);
    else if (tipo === 'STOCK_PRODUCCION') hecho = vaciarStock_(ss);
    SpreadsheetApp.flush();
    try { compartirConBuenas_(id); } catch (e) { Logger.log('Compartir ' + nombre + ': ' + e); }
    aCarpetaDelAnio_(id, anio);
    registrarEnIndice_(tipo, String(anio), id, nombre);
    try { CacheService.getScriptCache().remove('indice_' + tipo + '_' + anio); } catch (e) {}
    return { ok: true, tipo: tipo, anio: anio, id: id, nombre: nombre, url: ss.getUrl(), vaciado: hecho };
  } finally {
    lock.releaseLock();
  }
}

// Quita grupos de filas (meses plegados) y deja todo a la vista.
function quitarGruposFilas_(hoja) {
  var max = hoja.getMaxRows();
  for (var i = 0; i < 3; i++) {
    try { hoja.getRange(1, 1, max, 1).shiftRowGroupDepth(-1); } catch (e) { break; }
  }
  try { hoja.showRows(1, max); } catch (e) {}
}

function vaciarAlbaranes_(ss) {
  var r = [];
  ss.getSheets().forEach(function (hoja) {
    var n = hoja.getName(), ultima = hoja.getLastRow();
    quitarGruposFilas_(hoja);
    if (n === ALBARANES_HOJA_IDS_ || n === FALTA_FACTURA_PESTANA_) {
      if (ultima > (n === ALBARANES_HOJA_IDS_ ? 1 : 3)) hoja.getRange(n === ALBARANES_HOJA_IDS_ ? 2 : 4, 1, ultima - (n === ALBARANES_HOJA_IDS_ ? 1 : 3), hoja.getMaxColumns()).clearContent().clearNote();
      r.push(n + ': vacía');
      return;
    }
    if (n === 'PENDIENTES' || n === 'FIN DE MES' || n === 'INFORME MES') {
      var desde = n === 'PENDIENTES' ? 4 : 3;
      if (ultima >= desde) hoja.getRange(desde, 1, ultima - desde + 1, hoja.getMaxColumns()).clearContent().clearNote();
      if (n !== 'PENDIENTES') hoja.getRange('B2').clearContent();
      r.push(n + ': vacía (se rellena sola)');
      return;
    }
    if (n === 'VERDE REBELDE') { // pestaña vieja escrita a mano: fuera lo que no es fórmula desde la fila 4
      if (ultima >= 4) {
        var rv = hoja.getRange(4, 1, ultima - 3, hoja.getMaxColumns()), fv = rv.getFormulas(), vv = rv.getValues();
        var bor = [];
        for (var i = 0; i < vv.length; i++) for (var c = 0; c < vv[i].length; c++) if (vv[i][c] !== '' && !fv[i][c]) bor.push(hoja.getRange(i + 4, c + 1).getA1Notation());
        if (bor.length) hoja.getRangeList(bor).clearContent();
      }
      r.push(n + ': vacía');
      return;
    }
    var encs = filasEncabezadoAlbaranes_(hoja);
    if (!encs.length) { r.push(n + ': sin tocar'); return; }
    var rangos = encs.map(function (f) { return 'A' + (f + 1) + ':Z' + (f + ALBARANES_FILAS_DATOS_); });
    var lista = hoja.getRangeList(rangos);
    lista.clearContent();
    lista.clearNote();
    r.push(n + ': ' + encs.length + ' meses vacíos');
  });
  ss.getSheets().forEach(function (hoja) {
    if (filasEncabezadoAlbaranes_(hoja).length) {
      try { protegerPestanaAlbaranes_(hoja); } catch (e) { Logger.log('Proteger ' + hoja.getName() + ': ' + e); }
    }
  });
  return r;
}

// Cada mes con la forma nueva (la de NOVIEMBRE 2026): pedidos en B:D desde la
// fila 5, totales por día en H:M (filas 14-44, 1-15 y 16-fin). TOTAL: 1º =
// del 1 al 15, 2º = del 16 a fin de mes, BANCO vacío para rellenar.
function vaciarGlovo_(ss, anio) {
  var r = [];
  var modelo = ss.getSheetByName('NOVIEMBRE');
  if (!modelo) throw new Error('Glovo: no está la pestaña NOVIEMBRE para usar de modelo.');
  var filas = modelo.getMaxRows(), cols = modelo.getMaxColumns();
  MESES_MAYUS_.forEach(function (mesNombre, m) {
    var hoja = ss.getSheetByName(mesNombre);
    if (!hoja) return;
    if (hoja.getName() !== 'NOVIEMBRE') {
      if (hoja.getMaxRows() < filas) hoja.insertRowsAfter(hoja.getMaxRows(), filas - hoja.getMaxRows());
      if (hoja.getMaxColumns() < cols) hoja.insertColumnsAfter(hoja.getMaxColumns(), cols - hoja.getMaxColumns());
      hoja.clear();
      modelo.getRange(1, 1, filas, cols).copyTo(hoja.getRange(1, 1, filas, cols));
    }
  });
  MESES_MAYUS_.forEach(function (mesNombre, m) {
    var hoja = ss.getSheetByName(mesNombre);
    if (!hoja) return;
    hoja.getRange('B1').setValue(mesNombre);
    hoja.getRange(GLOVO_FILA_DESDE_, 2, GLOVO_FILA_HASTA_ - GLOVO_FILA_DESDE_ + 1, 3).clearContent().clearNote();
    hoja.getRange(GLOVO_FILA_DESDE_, GLOVO_COL_ID_, GLOVO_FILA_HASTA_ - GLOVO_FILA_DESDE_ + 1, 1).clearContent();
    hoja.getRange('H8:K12').clearContent().clearNote(); // tabla de problemas
    var dias = new Date(anio, m + 1, 0).getDate();
    var fechas = [], filasI = [], filasL = [];
    for (var d = 1; d <= 31; d++) {
      if (d > dias) { fechas.push(['']); filasI.push(['']); filasL.push(['']); continue; }
      var desde = 'DATE(' + anio + ',' + (m + 1) + ',' + d + ')';
      var rango = '$B$' + GLOVO_FILA_DESDE_ + ':$B$252,">="&' + desde + ',$B$' + GLOVO_FILA_DESDE_ + ':$B$252,"<"&(' + desde + '+1)';
      fechas.push(['=DATE(' + anio + ',' + (m + 1) + ',' + d + ')']);
      filasI.push(['=SUMIFS($F$' + GLOVO_FILA_DESDE_ + ':$F$252,' + rango + ')']);
      filasL.push(['=SUMIFS($D$' + GLOVO_FILA_DESDE_ + ':$D$252,' + rango + ')']);
    }
    var f0 = GLOVO_TOTALES_FILA_, f1 = f0 + 30;
    hoja.getRange('H' + f0 + ':H' + f1).setValues(filasLocales_(hoja, fechas)).setNumberFormat('d-mmm');
    hoja.getRange('I' + f0 + ':I' + f1).setValues(filasLocales_(hoja, filasI));
    hoja.getRange('L' + f0 + ':L' + f1).setValues(filasLocales_(hoja, filasL));
    // Para que arreglarTotalesGlovo_ no lo vuelva a tocar.
    PropertiesService.getScriptProperties().setProperty('glovo_totales_v3_' + ss.getId() + '_' + (m + 1), '1');
  });
  var tot = ss.getSheetByName('TOTAL');
  if (tot) {
    MESES_MAYUS_.forEach(function (mesNombre, m) {
      var f = 4 + m * 5, ref = mesNombre + '!';
      tot.getRange(f, 2, 5, 8).clearContent();
      tot.getRange(f, 2).setValue(mesNombre);
      tot.getRange(f, 3, 5, 1).setValues([['1º'], ['2º'], [''], [''], ['']]);
      tot.getRange(f, 4, 2, 1).setFormulas([['=' + ref + 'J' + (GLOVO_TOTALES_FILA_ + 14)], ['=' + ref + 'J' + (GLOVO_TOTALES_FILA_ + 30)]]);
      tot.getRange(f, 5).setFormula('=SUM(D' + f + ':D' + (f + 4) + ')');
      tot.getRange(f, 7, 2, 1).setFormulas([['=F' + f + '-D' + f], ['=F' + (f + 1) + '-D' + (f + 1)]]);
      tot.getRange(f, 8, 1, 2).setFormulas([['=' + ref + 'D' + (GLOVO_FILA_HASTA_ + 1), '=' + ref + 'E' + (GLOVO_FILA_HASTA_ + 1)]]);
    });
  }
  r.push('12 meses con la forma nueva, sin pedidos; TOTAL con BANCO vacío');
  return r;
}

// Comparativa: los kilos de cada día (filas de producto) y POR CONFIRMAR.
function vaciarComparativa_(ss) {
  var r = [];
  ss.getSheets().forEach(function (hoja) {
    var n = hoja.getName(), ultima = hoja.getLastRow();
    if (n === COMP_PESTANA_) {
      if (ultima > 2) hoja.getRange(3, 1, ultima - 2, hoja.getMaxColumns()).clearContent().clearNote();
      r.push(n + ': vacía');
      return;
    }
    if (n === 'totales' || n === 'Hoja1' || ultima < 3) { r.push(n + ': sin tocar'); return; }
    var ancho = Math.min(hoja.getMaxColumns(), 32); // A:AF (días); AG y siguientes son fórmulas
    var rango = hoja.getRange(1, 1, ultima, ancho);
    var v = rango.getValues(), fo = rango.getFormulas();
    var borrar = [];
    for (var i = 0; i < v.length; i++) {
      var a = normalizarClave_(v[i][0]);
      if (!a || a === 'GENERO' || a === 'POLLO') continue;
      for (var c = 1; c < ancho; c++) {
        if (v[i][c] !== '' && !fo[i][c]) borrar.push(hoja.getRange(i + 1, c + 1).getA1Notation());
      }
    }
    if (borrar.length) { hoja.getRangeList(borrar).clearContent(); hoja.getRangeList(borrar).clearNote(); }
    r.push(n + ': ' + borrar.length + ' celdas vaciadas');
  });
  return r;
}

// Contabilidad: queda la MASTER (la de ahora, con TPV 3 y lo del banco); las
// pestañas de cada mes se crean solas desde ella al guardar el primer día.
// "años" y "comparativa" pasan a números (sin fórmulas a las pestañas de
// los meses, que se borran): el año nuevo se añade solo (AniosComparativa.gs).
function vaciarContabilidad_(ss) {
  var r = [];
  ['años', 'comparativa'].forEach(function (n) {
    var h = ss.getSheetByName(n);
    if (!h || h.getLastRow() < 1) return;
    var rango = h.getRange(1, 1, h.getLastRow(), h.getLastColumn());
    rango.setValues(rango.getValues());
    r.push(n + ': en números');
  });
  ['Registro', 'Movimientos'].forEach(function (n) {
    var h = ss.getSheetByName(n);
    if (h && h.getLastRow() > 1) h.getRange(2, 1, h.getLastRow() - 1, h.getMaxColumns()).clearContent();
  });
  if (!ss.getSheetByName('MASTER')) throw new Error('Contabilidad: falta la pestaña MASTER.');
  ss.getSheets().forEach(function (h) {
    var nm = h.getName();
    if (MESES_MAYUS_.indexOf(nm) > -1) { ss.deleteSheet(h); r.push(nm + ': borrada (se crea sola)'); }
  });
  return r;
}

// ============================================================================
// Carpeta del año (14/12/2026, Luciana): todo lo de un año va al Drive de
// lfisbein, carpeta "bys lfisbein" › "AAAA" (se crea si no está).
// Claude: GET ?carpetaAnio=AAAA mueve ahí lo de ese año que está en el Índice.
// ============================================================================
var CARPETA_BYS_ = 'bys lfisbein';

function carpetaDelAnio_(anio) {
  var it = DriveApp.getFoldersByName(CARPETA_BYS_), madre = null;
  while (it.hasNext()) {
    var f = it.next();
    if (f.isTrashed()) continue;
    if (madre) throw new Error('Hay más de una carpeta "' + CARPETA_BYS_ + '".');
    madre = f;
  }
  if (!madre) throw new Error('No encuentro la carpeta "' + CARPETA_BYS_ + '".');
  var hijas = madre.getFoldersByName(String(anio));
  while (hijas.hasNext()) { var h = hijas.next(); if (!h.isTrashed()) return h; }
  return madre.createFolder(String(anio));
}

// Pone el archivo en la carpeta de su año; si algo falla, se queda donde está.
function aCarpetaDelAnio_(id, anio) {
  try {
    var carpeta = carpetaDelAnio_(anio);
    var archivo = DriveApp.getFileById(id);
    var padres = archivo.getParents();
    while (padres.hasNext()) if (padres.next().getId() === carpeta.getId()) return false;
    archivo.moveTo(carpeta);
    return true;
  } catch (e) {
    Logger.log('Carpeta del año ' + anio + ': ' + e);
    return false;
  }
}

function ordenarCarpetaAnio_(anio) {
  anio = String(anio);
  var carpeta = carpetaDelAnio_(anio), movidos = [], ya = [];
  valoresArchivos_().slice(1).forEach(function (f) {
    var periodo = f[1] instanceof Date ? Utilities.formatDate(f[1], 'Europe/Madrid', 'yyyy-MM') : String(f[1] || '');
    if (periodo.indexOf(anio) !== 0 || !f[2]) return;
    (aCarpetaDelAnio_(String(f[2]), anio) ? movidos : ya).push(String(f[3] || f[2]));
  });
  return { ok: true, carpeta: carpeta.getUrl(), movidos: movidos, yaEstaban: ya };
}

// ============================================================================
// HORARIO del año nuevo (14/12/2026, Luciana: sin Ramiro ni Jessica).
// Copia el HORARIO del año anterior (con su script) en bys lfisbein › AAAA:
// ENERO sale de la forma de DICIEMBRE con las semanas del año nuevo y sin
// horas; los demás meses se borran (se hacen cada mes, como siempre).
// PERSONAL: los que siguen, con su contrato actual desde el primer lunes;
// saldo inicial vacío = el script de HORARIO lo calcula del año anterior.
// Claude: GET ?prepararHorario=AAAA&quedan=Julio,Shenay,…&anterior=ID
// ============================================================================
function prepararHorario_(anio, idAnterior, quedan, enSala) {
  anio = Number(anio);
  var anterior = DriveApp.getFileById(idAnterior);
  var nombre = anterior.getName().replace(String(anio - 1), String(anio));
  if (nombre === anterior.getName()) throw new Error('El nombre del HORARIO anterior no lleva el año.');
  var carpeta = carpetaDelAnio_(anio);
  var ya = carpeta.getFilesByName(nombre);
  if (ya.hasNext()) return { ok: true, yaEstaba: true, url: ya.next().getUrl() };
  var copia = anterior.makeCopy(nombre, carpeta);
  var ss = SpreadsheetApp.openById(copia.getId());
  var r = [];
  // 1) ENERO desde DICIEMBRE
  var dic = ss.getSheetByName('DICIEMBRE');
  if (!dic) throw new Error('HORARIO: falta DICIEMBRE para hacer enero.');
  var viejoEne = ss.getSheetByName('ENERO');
  var ene = dic.copyTo(ss);
  if (viejoEne) ss.deleteSheet(viejoEne);
  ene.setName('ENERO');
  ss.setActiveSheet(ene); ss.moveActiveSheet(dic.getIndex());
  ene.getRange('A1').setValue('ENERO');
  var ultima = ene.getLastRow();
  if (ultima > 250) ene.getRange(251, 1, ultima - 250, ene.getMaxColumns()).clearContent().clearNote();
  var v = ene.getRange(1, 1, 250, 9).getValues(), fo = ene.getRange(1, 1, 250, 9).getFormulas();
  var inicios = [];
  for (var i = 0; i < 250; i++) if (String(v[i][1]).trim() === 'Lunes') inicios.push(i + 1);
  var lunes = new Date(anio, 0, 1, 12);
  while (lunes.getDay() !== 1) lunes.setDate(lunes.getDate() + 1); // primer lunes del año
  var bor = [];
  inicios.forEach(function (s, k) {
    var e = k + 1 < inicios.length ? inicios[k + 1] - 1 : 250;
    var lun = new Date(lunes.getTime()); lun.setDate(lunes.getDate() + 7 * k);
    if (lun.getMonth() !== 0) { // semana que ya no es de enero: fuera entera
      ene.getRange(s, 1, e - s + 1, 9).clearContent().clearNote();
      return;
    }
    var dias = [];
    for (var d = 0; d < 7; d++) { var x = new Date(lun.getTime()); x.setDate(lun.getDate() + d); dias.push(x.getDate()); }
    ene.getRange(s + 1, 2, 1, 7).setValues([dias]);
    for (var f = s + 2; f <= e; f++) {
      var nom = String(v[f - 1][0]).trim();
      if (nom && quedan.indexOf(nom) === -1 && enSala.indexOf(nom) === -1 && !fo[f - 1][0]) bor.push('A' + f);
      for (var c = 1; c < 9; c++) if (v[f - 1][c] !== '' && !fo[f - 1][c]) bor.push(ene.getRange(f, c + 1).getA1Notation());
    }
  });
  if (bor.length) ene.getRangeList(bor).clearContent();
  r.push('ENERO: ' + inicios.filter(function (s, k) { var l = new Date(lunes.getTime()); l.setDate(lunes.getDate() + 7 * k); return l.getMonth() === 0; }).length + ' semanas, sin horas');
  // 2) Fuera los demás meses y lo que es solo del año anterior
  ['FEBRERO', 'MARZO', 'ABRIL', 'MAYO', 'JUNIO', 'JULIO', 'AGOSTO', 'SEPTIEMBRE', 'OCTUBRE', 'NOVIEMBRE', 'DICIEMBRE', 'PRUEBA'].forEach(function (n) {
    var h = ss.getSheetByName(n); if (h) ss.deleteSheet(h);
  });
  ss.getSheets().forEach(function (h) {
    var n = h.getName();
    if (n.indexOf('👤 ') !== 0) return;
    if (quedan.indexOf(n.slice(3)) === -1) { ss.deleteSheet(h); r.push(n + ': borrada'); }
    else h.clear(); // se repinta sola con 2027
  });
  // 3) PERSONAL
  var ps = ss.getSheetByName('PERSONAL');
  var pv = ps.getRange(6, 1, 22, 4).getValues();
  var contratos = [];
  var primerLunes = new Date(lunes.getTime());
  quedan.forEach(function (n) {
    var fila = pv.filter(function (x) { return String(x[0]).trim() === n; })[0];
    contratos.push([n, primerLunes, fila ? Number(fila[3]) || 0 : 0, 'Contrato al empezar ' + anio]);
  });
  ps.getRange(6, 1, 22, 3).clearContent();
  ps.getRange(6, 5, 22, 1).clearContent();
  ps.getRange(6, 1, quedan.length, 1).setValues(quedan.map(function (n) { return [n]; }));
  var telefonos = {};
  pv.forEach(function (x) { telefonos[String(x[0]).trim()] = x[1]; });
  ps.getRange(6, 2, quedan.length, 1).setValues(quedan.map(function (n) { return [telefonos[n] || '']; }));
  ps.getRange(5, 3).setValue('Saldo inicial ' + (anio - 1) + ' (h) · vacío = se calcula solo');
  ps.getRange(6, 7, Math.max(ps.getLastRow() - 5, 1), 4).clearContent();
  ps.getRange(6, 7, contratos.length, 4).setValues(contratos);
  r.push('PERSONAL: ' + contratos.map(function (c) { return c[0] + ' ' + c[2] + ' h/sem'; }).join(', '));
  // 4) AJUSTES y DESCUENTOS vacíos
  ['AJUSTES', 'DESCUENTOS'].forEach(function (n) {
    var h = ss.getSheetByName(n);
    if (h && h.getLastRow() > 1) h.getRange(2, 1, h.getLastRow() - 1, 5).clearContent();
  });
  try { compartirConBuenas_(copia.getId()); } catch (e) {}
  return { ok: true, id: copia.getId(), url: ss.getUrl(), nombre: nombre, hecho: r };
}

// Totales semanales de ENERO del HORARIO nuevo: sin sumas a mano heredadas
// (+1, +2,5…) ni #REF!: =SUM(Bn:Hn).
function totalesHorarioLimpios_(id) {
  var h = SpreadsheetApp.openById(id).getSheetByName('ENERO'), hechos = [];
  var fo = h.getRange(1, 9, 250, 1).getFormulas();
  fo.forEach(function (x, i) {
    var f = String(x[0]), n = i + 1;
    var base = '=SUM(B' + n + ':H' + n + ')', resto = f.indexOf(base) === 0 ? f.slice(base.length).replace(/\s/g, '') : null;
    if (/^=SUM\(#REF!\)$/i.test(f) || (resto && /^[+-][0-9.,]+$/.test(resto))) {
      h.getRange(n, 9).setFormula('=SUM(B' + n + ':H' + n + ')');
      hechos.push('I' + n + ': ' + f);
    }
  });
  return { ok: true, arreglados: hechos };
}

// Stock producción: en cada mes, las cantidades de cada día (B:AF) de las
// filas de producto; quedan los productos, los títulos y las fórmulas.
function vaciarStock_(ss) {
  var r = [];
  ss.getSheets().forEach(function (hoja) {
    var n = hoja.getName(), ultima = Math.min(hoja.getLastRow(), 120);
    var esMes = MESES_MAYUS_.indexOf(normalizarClave_(n)) > -1 || /^COPIA DE /.test(normalizarClave_(n));
    if (!esMes || ultima < 3) { r.push(n + ': sin tocar'); return; }
    var ancho = Math.min(hoja.getMaxColumns(), 32);
    var rango = hoja.getRange(1, 1, ultima, ancho), v = rango.getValues(), fo = rango.getFormulas();
    var borrar = [];
    for (var i = 0; i < v.length; i++) {
      var a = normalizarClave_(v[i][0]);
      if (!a || a === 'EMPANADAS' || a === 'QUICHES' || a === 'QUICHE') continue;
      for (var c = 1; c < ancho; c++) if (v[i][c] !== '' && !fo[i][c]) borrar.push(hoja.getRange(i + 1, c + 1).getA1Notation());
    }
    if (borrar.length) hoja.getRangeList(borrar).clearContent();
    r.push(n + ': ' + borrar.length + ' celdas vaciadas');
  });
  return r;
}

// Cambio de tinta y Arreglos no van por año (14/12/2026, Luciana): en
// "Archivos" del Índice, Periodo = TODOS y el nombre sin el año.
function archivosSinAnio_() {
  var h = hojaIndice_('Archivos'), v = h.getDataRange().getValues(), hechos = [];
  for (var i = 1; i < v.length; i++) {
    var t = tipoDeArchivos_(v[i][0]);
    if (t !== 'CAMBIO_TINTA' && t !== 'ARREGLO_ELECTRODOMESTICOS') continue;
    h.getRange(i + 1, 2).setNumberFormat('@').setValue('TODOS');
    h.getRange(i + 1, 4).setValue(String(v[i][3]).replace(/\s*20\d\d\s*/g, ' ').trim());
    hechos.push(t);
  }
  archivosValoresCache_ = null;
  try { CacheService.getScriptCache().removeAll(['indice_CAMBIO_TINTA_2026', 'indice_ARREGLO_ELECTRODOMESTICOS_2026']); } catch (e) {}
  return { ok: true, cambiados: hechos };
}
