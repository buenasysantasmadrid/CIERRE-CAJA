// ============================================================================
// ALBARANES — cada gasto de proveedor que se carga en la app se escribe
// también en la planilla anual de Albaranes (tipo ALBARANES del Índice, ver
// Indice.gs): en la pestaña de ese proveedor, en el bloque del mes de la
// fecha.
//
// Forma de cada pestaña de proveedor (la de siempre): 12 bloques uno debajo
// del otro, uno por mes (enero arriba). Cada bloque tiene una fila de
// encabezados que empieza con "FECHA" en la columna A, 42 filas de datos y
// una fila de total (ej. enero: encabezados fila 3, datos 4–45, total 46).
// Las columnas se ubican leyendo los encabezados de cada bloque (no por
// posición), porque no todas las pestañas son iguales. Formato actual
// (desde el 28/09/2026, ver albaranesPasarAFormatoNuevo más abajo):
//   FECHA · Nº FACTURA · IVA · IMPORTE · OBERVACIONES · FORMA DE PAGO · DIA DE PAGO · VARIOS   (la mayoría)
//   FECHA · PROVEEDOR · Nº FACTURA · IVA · IMPORTE · OBERVACIONES · FORMA DE PAGO · DIA DE PAGO · VARIOS   (VARIOS y SUPER)
//   FECHA · NOMBRE · IMPORTE   (EXTRAS)
// Formato de antes (se sigue entendiendo, por si queda algún bloque así):
//   FECHA · FACTURA Nº · IMPORTE · IVA · OBERVACIONES   (la mayoría)
//   FECHA · INFO · FACTURA Nº · IMPORTE · IVA · OBERVACIONES   (VINO)
//   FECHA · SUPER · IMPORTE · IVA · OBERVACIONES   (SUPER)
//   FECHA · PROVEEDOR · OBERVACIONES · IMPORTE · IVA   (VARIOS)
//
// La columna Z (oculta) guarda el ID del movimiento de la app, para poder
// actualizarlo o borrarlo sin duplicar: la app manda el día entero en cada
// sincronización. La pestaña oculta "IDs app" lleva la cuenta de qué ID
// está en qué pestaña y de qué fecha es. Las filas cargadas a mano (sin ID
// en la columna Z) no se tocan, salvo para ordenarlas por fecha dentro del
// bloque.
//
// Los datos de 2026 que venían del sistema viejo (fórmulas IMPORTRANGE) se
// cargan como valores fijos con "Albaranes: restaurar datos viejos 2026"
// (menú del Índice, ver restaurarAlbaranesViejos2026 más abajo). Mientras
// un bloque tenga fórmulas, el script no escribe en él, para no pisarlas.
// ============================================================================

var ALBARANES_COL_ID_ = 26; // Z
var ALBARANES_ANCHO_ = 9;   // A–I: la parte visible de cada bloque
var ALBARANES_FILAS_DATOS_ = 42;
var ALBARANES_HOJA_IDS_ = 'IDs app';
// Pestañas del archivo de Albaranes que no son de un proveedor con la forma
// de siempre: no se restauran ni se escribe en ellas.
var ALBARANES_PESTANAS_EXCLUIDAS_ = ['TOTALES', 'VERDE REBELDE', ALBARANES_HOJA_IDS_];

// Tildes y demás marcas que quedan sueltas después de normalize('NFD').
var DIACRITICOS_ = new RegExp('[' + String.fromCharCode(0x300) + '-' + String.fromCharCode(0x36f) + ']', 'g');

function normalizarClave_(v) {
  return String(v == null ? '' : v)
    .normalize('NFD').replace(DIACRITICOS_, '')
    .toUpperCase().replace(/\s+/g, ' ').trim();
}

// Filas (1-based) de los encabezados de cada bloque de mes: las celdas de la
// columna A que dicen "FECHA", en orden (la primera es enero).
function filasEncabezadoAlbaranes_(hoja) {
  var ultima = hoja.getLastRow();
  if (ultima < 1) return [];
  var colA = hoja.getRange(1, 1, ultima, 1).getValues();
  var filas = [];
  for (var i = 0; i < colA.length; i++) {
    if (normalizarClave_(colA[i][0]) === 'FECHA') filas.push(i + 1);
  }
  return filas;
}

// Qué columna (0-based dentro de A–I) lleva cada dato en este bloque.
function mapaColumnasAlbaranes_(encabezados) {
  var mapa = {};
  encabezados.forEach(function (h, i) {
    var k = normalizarClave_(h).replace(/[^A-Z]/g, '');
    if (k === 'FECHA') mapa.fecha = i;
    else if (k === 'FORMADEPAGO') mapa.formaPago = i;
    else if (k === 'DIADEPAGO') mapa.diaPago = i;
    else if (k.indexOf('FACTURA') > -1 || k === 'ALBARAN') mapa.factura = i; // FACTURA Nº / Nº FACTURA
    else if (k === 'IMPORTE' || k === 'TOTAL') mapa.importe = i;
    else if (k === 'IVA') mapa.iva = i;
    else if (k.indexOf('OB') === 0) mapa.obs = i; // OBERVACIONES / OBSERVACIONES
    else if (k === 'INFO') mapa.info = i;
    else if (k === 'SUPER' || k === 'PROVEEDOR' || k === 'NOMBRE') mapa.detalle = i;
  });
  return mapa;
}

// Proveedor "Servicios" de la app (como VARIOS y SUPER: el nombre real va
// en la columna PROVEEDOR): va a la pestaña SERVICIOS.
var ALBARANES_PESTANA_SERVICIOS_ = 'SERVICIOS';

// Crea la pestaña SERVICIOS (al final, copiando VARIOS vacía) y su fila en
// TOTALES, si no está. Se hace sola al guardar cualquier caja; se puede
// correr a mano desde el editor.
function crearPestanaServiciosAlbaranes() {
  var resumen = [];
  planillasDelTipo_('ALBARANES').forEach(function (p) {
    var ss = SpreadsheetApp.openById(p.id);
    resumen.push(p.nombre + ': ' + (asegurarPestanaServiciosAlbaranes_(ss) ? 'pestaña SERVICIOS lista' : 'no se pudo (no hay pestaña VARIOS para copiar)'));
  });
  Logger.log(resumen.join('\n'));
  return resumen;
}

function asegurarPestanaServiciosAlbaranes_(ss) {
  return asegurarPestanaConProveedorAlbaranes_(ss, ALBARANES_PESTANA_SERVICIOS_);
}

// FC VYR: las facturas de Pidebio y Madrid Rural (llegan por email a
// "Facturas nuevas"). Pestaña como SERVICIOS (el proveedor en la columna
// PROVEEDOR), con su fila en TOTALES pero FUERA del TOTAL de compras
// (ALBARANES_FUERA_DEL_TOTAL_). Sí van a los contables (Excel y ZIP del
// día 5) y al INFORME MES. El PDF va a la carpeta del proveedor (Pidebio,
// Madrid Rural).
var ALBARANES_PESTANA_FC_VYR_ = 'FC VYR';
var FC_VYR_PROVEEDORES_ = [
  { nombre: 'Pidebio', claves: ['PIDEBIO', 'PLATAFORMA IBERICA DISTRIBUCION ECOLOGICA'] },
  { nombre: 'Madrid Rural', claves: ['MADRID RURAL', 'AGROHUB'] }
];
// El nombre corto ('Pidebio', 'Madrid Rural') si alguno de los textos es de
// un proveedor de FC VYR; si no, ''.
function proveedorFcVyr_() {
  var textos = Array.prototype.slice.call(arguments).map(function (t) {
    return ' ' + normalizarClave_(t).replace(/[^A-Z0-9]+/g, ' ') + ' ';
  });
  for (var i = 0; i < FC_VYR_PROVEEDORES_.length; i++) {
    var p = FC_VYR_PROVEEDORES_[i];
    if (textos.some(function (t) { return p.claves.some(function (c) { return t.indexOf(' ' + c + ' ') > -1; }); })) return p.nombre;
  }
  return '';
}
function asegurarPestanaFcVyrAlbaranes_(ss) {
  return asegurarPestanaConProveedorAlbaranes_(ss, ALBARANES_PESTANA_FC_VYR_);
}

// Crea la pestaña `nombre` (al final, copiando VARIOS vacía) y su fila en
// TOTALES, si no está.
function asegurarPestanaConProveedorAlbaranes_(ss, nombre) {
  var hoja = pestanaAlbaranesParaProveedor_(ss, nombre);
  if (hoja) return hoja;
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    hoja = pestanaAlbaranesParaProveedor_(ss, nombre); // la pudo crear otro guardado mientras se esperaba
    if (hoja) return hoja;
    var modelo = pestanaAlbaranesParaProveedor_(ss, 'VARIOS');
    if (!modelo) return null;
    crearPestanaProveedorAlbaranes_(ss, nombre, modelo);
    hoja = ss.getSheetByName(nombre);
    ss.setActiveSheet(hoja);
    ss.moveActiveSheet(ss.getNumSheets());
    try { ponerEnTotalesAlbaranes_(ss, nombre); } catch (err) { Logger.log('TOTALES ' + nombre + ': ' + err); }
    SpreadsheetApp.flush();
    return hoja;
  } finally {
    lock.releaseLock();
  }
}

// Fila de la pestaña en TOTALES: en una fila libre antes del TOTAL; si no
// hay, se agrega una justo antes y el TOTAL se vuelve a escribir (sin NOO
// ni lo de ALBARANES_FUERA_DEL_TOTAL_, ver sacarDelTotalAlbaranes_).
function ponerEnTotalesAlbaranes_(ss, nombre) {
  var r = arreglarTotalesAlbaranes_(ss, [nombre]);
  if (r.some(function (x) { return x.indexOf('no hubo fila libre') > -1; })) {
    var hoja = ss.getSheetByName('TOTALES');
    var filaTotal = filaTotalDeTotales_(hoja);
    if (filaTotal === -1) return;
    hoja.insertRowBefore(filaTotal);
    arreglarTotalesAlbaranes_(ss, [nombre]);
  }
  sacarDelTotalAlbaranes_(ss, ALBARANES_COPIA_VIEJA_.de);
}

// Proveedor "Glovo" de la app: facturas a favor (lo que nos paga Glovo por
// el servicio, GLOVOAPP SPAIN PLATFORM SL). Pestaña GLOVO con la forma de
// siempre, al final; sin fila en TOTALES y fuera del TOTAL (ver
// ALBARANES_FUERA_DEL_TOTAL_), porque está contabilizado en otro archivo.
var ALBARANES_PESTANA_GLOVO_ = 'GLOVO';
function asegurarPestanaGlovoAlbaranes_(ss) {
  var hoja = pestanaAlbaranesParaProveedor_(ss, ALBARANES_PESTANA_GLOVO_);
  if (hoja) return hoja;
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    hoja = pestanaAlbaranesParaProveedor_(ss, ALBARANES_PESTANA_GLOVO_);
    if (hoja) return hoja;
    // De modelo, una pestaña de proveedor normal (sin columna PROVEEDOR).
    var modelo = null;
    ss.getSheets().some(function (h) {
      var n = normalizarClave_(h.getName());
      if (ALBARANES_PESTANAS_EXCLUIDAS_.indexOf(h.getName()) > -1 || ALBARANES_PESTANAS_CON_PROVEEDOR_.indexOf(n) > -1 || n === 'EXTRAS' || n === 'NOO') return false;
      var enc = filasEncabezadoAlbaranes_(h)[0];
      if (!enc) return false;
      var m = mapaColumnasAlbaranes_(h.getRange(enc, 1, 1, ALBARANES_ANCHO_).getValues()[0]);
      if (m.factura == null || m.importe == null || m.formaPago == null) return false;
      modelo = h;
      return true;
    });
    if (!modelo) return null;
    crearPestanaProveedorAlbaranes_(ss, ALBARANES_PESTANA_GLOVO_, modelo);
    hoja = ss.getSheetByName(ALBARANES_PESTANA_GLOVO_);
    ss.setActiveSheet(hoja);
    ss.moveActiveSheet(ss.getNumSheets());
    SpreadsheetApp.flush();
    return hoja;
  } finally {
    lock.releaseLock();
  }
}

// Proveedores que cambiaron de nombre: cualquiera de los nombres de un grupo
// encuentra la pestaña, se llame como se llame (el primero es el nuevo).
// Delta Cafe es el café de Disbesa (18/11/2026).
// Wineup se llama VIÑALS en todas partes (10/12/2026, Luciana).
var ALBARANES_ALIAS_ = [['DISBESA CAFE', 'DELTA CAFE'], ['VIÑALS', 'WINEUP', 'VINALS WINE', 'VINALS WINE & FOOD']];
// Pestañas donde puede estar el albarán de una factura de ese proveedor.
var ALBARANES_BUSCAR_JUNTOS_ = [['DISBESA', 'DISBESA CAFE']];

// Lo cargado como "Vino" va a VIÑALS (ex WINEUP; desde el 23/11/2026 Vino ya no está en el desplegable).
// 10/12/2026, Luciana: "Bailandera es Gabarrera": el proveedor se llama
// GABARRERA en todas partes (la cervecera SOC.COOP.MADR. DE CERVEZA ARTESANA;
// Bailandera es una de sus cervezas). Lo cargado como Bailandera va a GABARRERA.
var ALBARANES_REDIRIGIR_ = { 'VINO': 'VINALS', 'BAILANDERA': 'GABARRERA' };

function pestanaAlbaranesParaProveedor_(ss, proveedor) {
  var buscado = normalizarClave_(proveedor);
  if (!buscado) return null;
  buscado = ALBARANES_REDIRIGIR_[buscado] || buscado;
  var nombres = ALBARANES_ALIAS_.map(function (g) { return g.map(normalizarClave_); })
    .filter(function (g) { return g.indexOf(buscado) > -1; })[0] || [buscado];
  var hojas = ss.getSheets();
  for (var i = 0; i < hojas.length; i++) {
    var nombre = hojas[i].getName();
    if (ALBARANES_PESTANAS_EXCLUIDAS_.indexOf(nombre) > -1) continue;
    if (nombres.indexOf(normalizarClave_(nombre)) > -1) return hojas[i];
  }
  return null;
}

// Solo Claude (GET ?renombrarPestanaAlbaranes=AAAA): la pestaña con el nombre
// viejo de cada grupo de ALBARANES_ALIAS_ pasa a llamarse con el nuevo (las
// fórmulas de TOTALES se cambian solas; la etiqueta de TOTALES se rehace).
function renombrarPestanasAlias_(anio) {
  var id = buscarEnIndice_('ALBARANES', String(anio));
  if (!id) return { ok: false, error: 'No hay ALBARANES ' + anio };
  var ss = SpreadsheetApp.openById(id);
  var hechos = [];
  ALBARANES_ALIAS_.forEach(function (g) {
    var hoja = pestanaAlbaranesParaProveedor_(ss, g[0]);
    if (!hoja) { hechos.push(g[0] + ': no hay pestaña'); return; }
    if (hoja.getName() === g[0]) { hechos.push(g[0] + ': ya se llamaba así'); return; }
    var viejo = hoja.getName();
    hoja.setName(g[0]);
    hechos.push(viejo + ' → ' + g[0]);
    // "IDs app" guarda el nombre de la pestaña de cada gasto: si queda el
    // viejo, al volver a guardar esa caja no se borraría la fila y se repetiría.
    var ids = getOrCrearHojaIdsAlbaranes_(ss);
    var n = ids.getLastRow();
    if (n > 1) {
      var col = ids.getRange(2, 3, n - 1, 1).getValues();
      var cambiadas = 0;
      col.forEach(function (c) { if (c[0] === viejo) { c[0] = g[0]; cambiadas++; } });
      if (cambiadas) { ids.getRange(2, 3, n - 1, 1).setNumberFormat('@').setValues(col); hechos.push('IDs app: ' + cambiadas + ' filas con el nombre nuevo'); }
    }
  });
  SpreadsheetApp.flush();
  hechos = hechos.concat(arreglarTotalesAlbaranes_(ss, []));
  invalidarCacheListados_();
  return { ok: true, hechos: hechos };
}

function getOrCrearHojaIdsAlbaranes_(ss) {
  var hoja = ss.getSheetByName(ALBARANES_HOJA_IDS_);
  if (!hoja) {
    hoja = ss.insertSheet(ALBARANES_HOJA_IDS_);
    hoja.appendRow(['ID Movimiento', 'Fecha', 'Pestaña', 'Fecha factura']);
    hoja.setFrozenRows(1);
    hoja.hideSheet();
  }
  return hoja;
}

// Gastos de proveedor del día, con las claves internas de la app (tipo
// 'gasto', subtipo 'efectivo'/'tarjeta'/...). Sirve tanto para lo que manda
// la app al guardar (movimientosRaw) como para un día leído de "Registro"
// con obtenerDiaJSON_ (ahí "movimientos" ya son los internos).
function gastosDelDia_(dia) {
  var gastos = [];
  ['mediodia', 'noche'].forEach(function (k) {
    var t = dia && dia[k];
    if (!t) return;
    (t.movimientosRaw || t.movimientos || []).forEach(function (m) {
      var tipo = String(m.tipo || '').toLowerCase();
      // "Pago de factura ...": la línea que deja en la caja del día del pago
      // una factura vieja que se paga (en efectivo, con tarjeta o por
      // transferencia). No es un albarán nuevo: el original ya queda marcado
      // como "PAGADO ...", así que no se escribe otra vez.
      if (String(m.info || '').indexOf('Pago de factura ') === 0) return;
      if (tipo === 'gasto' && m.id && m.proveedor) gastos.push(m);
    });
  });
  return gastos;
}

function fechaComoDate_(fechaISO) {
  var p = String(fechaISO).split('-');
  return new Date(parseInt(p[0], 10), parseInt(p[1], 10) - 1, parseInt(p[2], 10), 12);
}

function filaVaciaAlbaranes_() {
  var fila = [];
  for (var i = 0; i < ALBARANES_ANCHO_; i++) fila.push('');
  return fila;
}

var FORMA_PAGO_ALBARAN_ = {
  // Tarjeta y transferencia son lo mismo (desde el 16/11/2026): una sola forma.
  efectivo: 'EFECTIVO', efectivo_antiguo: 'EFECTIVO', tarjeta: 'TARJETA/TRANSFERENCIA',
  transferencia: 'TARJETA/TRANSFERENCIA', no_pagado: 'NO PAGADO', no_efectivo: 'NO EFECTIVO'
};

// Forma de pago, día de pago y observaciones (Info sin las etiquetas de
// pago) de un gasto. Una factura que estaba "No pagado" y se pagó después
// tiene en Info "PAGADO <MODALIDAD> <fecha> · ..." (ver
// cambiarFormaPagoAlbaran_): el día de pago es esa fecha. Si se pagó en el
// momento, es la fecha de la caja en la que se cargó; si no está pagada
// (No pagado, o escrito "SIN PAGAR" en Info), queda vacío. El "PAGADO …"
// puede venir detrás de la etiqueta de la forma de pago ("TARJETA · PAGADO
// …") si el movimiento se volvió a guardar desde la app.
function pagoDeGasto_(m, fechaCajaISO) {
  var info = String(m.info || '');
  var pagado = /(?:^|·\s*)PAGADO(?:\s+([A-Z\/]+))?(?:\s+(\d{4}-\d{2}-\d{2}))?/.exec(info);
  var forma = FORMA_PAGO_ALBARAN_[m.subtipo] || '';
  var dia = '';
  if (pagado) {
    forma = pagado[1] || forma;
    dia = pagado[2] || '';
  } else if (m.subtipo !== 'no_pagado' && !sinPagarEnInfo_(info)) {
    dia = fechaCajaISO || '';
  }
  return { forma: forma, dia: dia, obs: quitarTagInfo_(info) };
}

// Arma la fila (A–I) de un gasto según las columnas de ese bloque.
// `fechaISO` es la fecha de la factura; `fechaCajaISO`, la de la caja en la
// que se cargó.
function filaAlbaran_(m, fechaISO, mapa, fechaCajaISO) {
  var fila = filaVaciaAlbaranes_();
  var formaPago = m.subtipo === 'efectivo' ? 'EFECTIVO' : '';
  var info = String(m.info || '');
  // Las formas de pago que no son efectivo ya vienen marcadas en Info
  // (TARJETA, NO PAGADO, TRANSFERENCIA, PAGADO ...); el efectivo no.
  var textoObs = [info, formaPago].filter(String).join(' · ');
  var detalle = m.proveedorDetalle || '';

  // Formato nuevo: la forma y el día de pago van en sus columnas, y en
  // observaciones queda solo lo que se escribió.
  if (mapa.formaPago != null) {
    var pago = pagoDeGasto_(m, fechaCajaISO);
    fila[mapa.formaPago] = pago.forma;
    if (mapa.diaPago != null && pago.dia) fila[mapa.diaPago] = fechaComoDate_(pago.dia);
    info = pago.obs;
    textoObs = pago.obs;
  }

  if (mapa.fecha != null) fila[mapa.fecha] = fechaComoDate_(fechaISO);
  if (mapa.importe != null) fila[mapa.importe] = Number(m.importe) || 0;
  if (mapa.iva != null && m.iva != null && m.iva !== '') fila[mapa.iva] = Number(m.iva) || 0;

  // Un nº como "1/4378" o "12-05" la hoja lo convierte en fecha (Carsan,
  // 25/11/2026): con el apóstrofo delante se queda como texto.
  var numFactura = String(m.factura || '');
  if (/^\d{1,4}[\/.-]\d{1,4}([\/.-]\d{1,4})?$/.test(numFactura)) numFactura = "'" + numFactura;
  if (mapa.factura != null) fila[mapa.factura] = numFactura;
  else if (m.factura) textoObs = ['Fact. ' + m.factura, textoObs].filter(String).join(' · ');

  if (mapa.info != null) {
    fila[mapa.info] = info;
    textoObs = mapa.formaPago != null ? '' : formaPago;
  }

  if (mapa.obs != null) {
    fila[mapa.obs] = textoObs;
  } else if (!detalle) {
    detalle = textoObs; // ej. EXTRAS: solo tiene NOMBRE
  }
  if (mapa.detalle != null) fila[mapa.detalle] = detalle;

  return fila;
}

// Reescribe un bloque de mes: saca los IDs de `idsABorrar`, pone/actualiza
// las filas de `nuevas` ({id, fila}) y deja todo ordenado por fecha, sin
// huecos. Las filas sin ID (cargadas a mano) se conservan.
function reescribirBloqueAlbaranes_(hoja, filaEncabezado, idsABorrar, nuevas) {
  var primera = filaEncabezado + 1;
  var rango = hoja.getRange(primera, 1, ALBARANES_FILAS_DATOS_, ALBARANES_ANCHO_);
  var formulas = rango.getFormulas();
  for (var f = 0; f < formulas.length; f++) {
    for (var c = 0; c < formulas[f].length; c++) {
      if (formulas[f][c]) {
        throw new Error('El bloque de la pestaña "' + hoja.getName() + '" (fila ' + primera + ') todavía tiene fórmulas (IMPORTRANGE del sistema viejo) — hay que borrarlas antes de que la app pueda escribir ahí.');
      }
    }
  }
  var valores = rango.getValues();
  var rangoIds = hoja.getRange(primera, ALBARANES_COL_ID_, ALBARANES_FILAS_DATOS_, 1);
  var ids = rangoIds.getValues();

  var nuevasPorId = {};
  nuevas.forEach(function (n) { nuevasPorId[n.id] = n.fila; });

  var filas = [];
  for (var i = 0; i < valores.length; i++) {
    var id = String(ids[i][0] || '');
    var vacia = valores[i].every(function (v) { return v === '' || v == null; });
    if (id && idsABorrar[id]) continue;
    if (id && nuevasPorId[id]) {
      filas.push({ id: id, fila: nuevasPorId[id] });
      delete nuevasPorId[id];
      continue;
    }
    if (vacia && !id) continue;
    filas.push({ id: id, fila: valores[i] });
  }
  Object.keys(nuevasPorId).forEach(function (id) { filas.push({ id: id, fila: nuevasPorId[id] }); });

  guardarBloqueOrdenado_(hoja, filaEncabezado, filas);
}

// Escribe `filas` ({id, fila}) en el bloque, ordenadas por fecha y sin
// huecos, y borra lo que sobre.
function guardarBloqueOrdenado_(hoja, filaEncabezado, filas) {
  var primera = filaEncabezado + 1;
  var rango = hoja.getRange(primera, 1, ALBARANES_FILAS_DATOS_, ALBARANES_ANCHO_);
  var rangoIds = hoja.getRange(primera, ALBARANES_COL_ID_, ALBARANES_FILAS_DATOS_, 1);
  if (filas.length > ALBARANES_FILAS_DATOS_) {
    throw new Error('El bloque de la pestaña "' + hoja.getName() + '" (fila ' + primera + ') no tiene más lugar (' + ALBARANES_FILAS_DATOS_ + ' filas).');
  }

  // Orden por fecha (las filas sin fecha quedan al final, en su orden).
  var mapa = mapaColumnasAlbaranes_(hoja.getRange(filaEncabezado, 1, 1, ALBARANES_ANCHO_).getValues()[0]);
  var colFecha = mapa.fecha != null ? mapa.fecha : 0;
  filas.forEach(function (r, i) { r.orden = i; });
  filas.sort(function (a, b) {
    var fa = a.fila[colFecha] instanceof Date ? a.fila[colFecha].getTime() : Infinity;
    var fb = b.fila[colFecha] instanceof Date ? b.fila[colFecha].getTime() : Infinity;
    return fa !== fb ? fa - fb : a.orden - b.orden;
  });

  // Columna DOCUMENTO (J, DocumentosAlbaranes.gs): se mueve con su fila (por
  // ID o, sin ID, por fecha + nº + importe). Lo nuevo queda vacío hasta la
  // próxima actualización (cada 2 horas).
  var conDoc = normalizarClave_(hoja.getRange(filaEncabezado, ALBARANES_COL_DOC_).getValue()) === 'DOCUMENTO';
  var claveFila = function (v, id) {
    if (id) return 'id:' + id;
    var fe = v[colFecha] instanceof Date ? v[colFecha].getTime() : String(v[colFecha]);
    return [fe, mapa.factura != null ? String(v[mapa.factura]) : '', mapa.importe != null ? Number(v[mapa.importe]) : ''].join('|');
  };
  var docPrevio = {};
  if (conDoc) {
    var antes = rango.getValues(), idsAntes = rangoIds.getValues(), docsAntes = hoja.getRange(primera, ALBARANES_COL_DOC_, ALBARANES_FILAS_DATOS_, 1).getValues();
    antes.forEach(function (v, i) { if (docsAntes[i][0]) docPrevio[claveFila(v, String(idsAntes[i][0] || ''))] = docsAntes[i][0]; });
  }

  var salida = [], salidaIds = [], salidaDoc = [];
  for (var k = 0; k < ALBARANES_FILAS_DATOS_; k++) {
    var f = k < filas.length ? filas[k].fila.slice(0, ALBARANES_ANCHO_) : [];
    while (f.length < ALBARANES_ANCHO_) f.push('');
    salida.push(f);
    salidaIds.push([k < filas.length ? filas[k].id : '']);
    salidaDoc.push([k < filas.length ? (docPrevio[claveFila(f, filas[k].id)] || '') : '']);
  }
  rango.setValues(salida);
  rangoIds.setValues(salidaIds);
  if (conDoc) hoja.getRange(primera, ALBARANES_COL_DOC_, ALBARANES_FILAS_DATOS_, 1).setValues(salidaDoc);
  if (mapa.fecha != null) hoja.getRange(primera, mapa.fecha + 1, ALBARANES_FILAS_DATOS_, 1).setNumberFormat('dd/MM/yyyy');
  if (mapa.diaPago != null) hoja.getRange(primera, mapa.diaPago + 1, ALBARANES_FILAS_DATOS_, 1).setNumberFormat('dd/MM/yyyy').setFontWeight('bold');
  if (!hoja.isColumnHiddenByUser(ALBARANES_COL_ID_)) hoja.hideColumns(ALBARANES_COL_ID_);
}

// Fecha de la factura de un gasto (la que se elige en el formulario, que
// puede no ser la de la caja). Si no tiene una válida, la de la caja.
function fechaFacturaGasto_(m, fechaCajaISO) {
  var f = String((m && m.fecha) || '');
  return /^\d{4}-\d{2}-\d{2}$/.test(f) ? f : fechaCajaISO;
}

function textoFechaIds_(v) {
  return v instanceof Date
    ? Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd')
    : String(v || '');
}

// Deja el archivo de Albaranes igual a lo que tiene la app para la caja de
// `fechaISO`: agrega los gastos nuevos, actualiza los que cambiaron, y borra
// los que ya no están (o que cambiaron de proveedor o de fecha). Cada gasto
// se escribe con la fecha de SU factura (en el bloque de ese mes y en la
// planilla de ese año), aunque se haya cargado en la caja de otro día.
// `gastos` vacío = borrar todo lo de esa caja. Si `soloSiExiste`, no crea
// planillas que no estén en el Índice.
function sincronizarAlbaranesDelDia_(fechaISO, gastos, soloSiExiste) {
  var anioCaja = periodoAnual_(fechaISO);
  var porAnio = {};
  porAnio[anioCaja] = [];
  // Lo cargado en una caja de principios de año puede haber quedado (en un
  // guardado anterior) en la planilla del año anterior, si la factura era
  // de ese año. Más adelante en el año no se mira, para no abrir otra
  // planilla en cada guardado.
  if (parseInt(String(fechaISO).split('-')[1], 10) <= 3) porAnio[String(Number(anioCaja) - 1)] = [];
  gastos.forEach(function (m) {
    var anio = periodoAnual_(fechaFacturaGasto_(m, fechaISO));
    (porAnio[anio] = porAnio[anio] || []).push(m);
  });

  var escritos = 0, errores = [], nadas = [];
  Object.keys(porAnio).sort().forEach(function (anio) {
    var delAnio = porAnio[anio];
    var r = sincronizarAlbaranesDelDiaEnAnio_(anio, fechaISO, delAnio, soloSiExiste || !delAnio.length);
    if (r.nada) { if (delAnio.length) nadas.push(r.nada); return; }
    escritos += r.escritos || 0;
    if (r.error) errores.push(r.error);
  });

  var salida = { ok: errores.length === 0, escritos: escritos };
  if (errores.length) salida.error = errores.join(' ');
  if (!escritos && !errores.length && nadas.length) salida.nada = nadas.join(' ');
  return salida;
}

// Lo mismo, dentro de la planilla de Albaranes de un año.
function sincronizarAlbaranesDelDiaEnAnio_(anio, fechaISO, gastos, soloSiExiste) {
  var idPlanilla = soloSiExiste
    ? buscarEnIndice_('ALBARANES', anio)
    : obtenerOCrearPlanilla_('ALBARANES', anio);
  if (!idPlanilla) return { ok: true, nada: 'No hay planilla de Albaranes ' + anio + ' en el Índice.' };

  var ss = SpreadsheetApp.openById(idPlanilla);
  // La pestaña SERVICIOS aparece con el primer guardado, aunque todavía no
  // se haya cargado ningún servicio.
  try { asegurarPestanaServiciosAlbaranes_(ss); } catch (errServicios) { Logger.log('SERVICIOS: ' + errServicios); }
  try { asegurarPestanaGlovoAlbaranes_(ss); } catch (errGlovo) { Logger.log('GLOVO: ' + errGlovo); }
  try { asegurarPestanaInformeMes_(ss); } catch (errInforme) { Logger.log('INFORME MES: ' + errInforme); }
  try { totalSinServiciosNiExtras_(ss); } catch (errTotal) { Logger.log('TOTAL sin SERVICIOS/EXTRAS: ' + errTotal); }
  var hojaIds = getOrCrearHojaIdsAlbaranes_(ss);
  var valoresIds = hojaIds.getDataRange().getValues();

  // "IDs app": ID Movimiento · Fecha (de la caja) · Pestaña · Fecha factura.
  // Las filas de antes no tienen fecha de factura: eran la de la caja.
  function registroIds(fila) {
    var fechaCaja = textoFechaIds_(fila[1]);
    return { fechaCaja: fechaCaja, pestana: String(fila[2] || ''), fechaFactura: textoFechaIds_(fila[3]) || fechaCaja };
  }
  function clave(r) { return r.pestana + '|' + r.fechaFactura.split('-')[1]; }

  // Lo que ya estaba escrito de esta caja: id -> {pestana, fechaFactura}.
  var previos = {};
  for (var i = 1; i < valoresIds.length; i++) {
    var r = registroIds(valoresIds[i]);
    if (r.fechaCaja === fechaISO) previos[String(valoresIds[i][0])] = r;
  }

  // Cambios agrupados por pestaña y mes: { 'NOMBRE|MM': { pestana, mes, borrar: {id:true}, nuevas: [] } }
  var porBloque = {};
  function cambiosDe(r) {
    var k = clave(r);
    if (!porBloque[k]) porBloque[k] = { pestana: r.pestana, fechaFactura: r.fechaFactura, borrar: {}, nuevas: [] };
    return porBloque[k];
  }

  var avisos = [];
  var actuales = {}; // id -> {fechaCaja, pestana, fechaFactura}
  gastos.forEach(function (m) {
    var hoja = pestanaAlbaranesParaProveedor_(ss, m.proveedor);
    if (!hoja) { avisos.push('No hay pestaña para el proveedor "' + m.proveedor + '".'); return; }
    var r = { fechaCaja: fechaISO, pestana: hoja.getName(), fechaFactura: fechaFacturaGasto_(m, fechaISO) };
    actuales[m.id] = r;
    cambiosDe(r).nuevas.push(m);
  });
  Object.keys(previos).forEach(function (id) {
    if (!actuales[id] || clave(actuales[id]) !== clave(previos[id])) cambiosDe(previos[id]).borrar[id] = true;
  });

  Object.keys(porBloque).forEach(function (k) {
    var cambios = porBloque[k];
    var hoja = ss.getSheetByName(cambios.pestana);
    if (!hoja) return;
    var mesIndex = parseInt(cambios.fechaFactura.split('-')[1], 10) - 1;
    var encabezados = filasEncabezadoAlbaranes_(hoja);
    var filaEnc = encabezados[mesIndex];
    var error = null;
    if (!filaEnc) {
      error = 'La pestaña "' + cambios.pestana + '" no tiene el bloque del mes ' + (mesIndex + 1) + '.';
    } else {
      var mapa = mapaColumnasAlbaranes_(hoja.getRange(filaEnc, 1, 1, ALBARANES_ANCHO_).getValues()[0]);
      var nuevas = cambios.nuevas.map(function (m) { return { id: m.id, fila: filaAlbaran_(m, fechaFacturaGasto_(m, fechaISO), mapa, fechaISO) }; });
      try {
        reescribirBloqueAlbaranes_(hoja, filaEnc, cambios.borrar, nuevas);
      } catch (err) {
        error = String(err.message || err);
      }
    }
    if (error) {
      avisos.push(error);
      // No se pudo escribir este bloque: "IDs app" tiene que seguir
      // reflejando lo que de verdad quedó en él (lo de antes).
      cambios.nuevas.forEach(function (m) {
        if (!previos[m.id] || clave(previos[m.id]) !== k) delete actuales[m.id];
        else actuales[m.id] = previos[m.id];
      });
      Object.keys(cambios.borrar).forEach(function (id) { if (!actuales[id]) actuales[id] = previos[id]; });
    }
  });

  // Reescribe "IDs app": saca las filas de esta caja y pone las actuales.
  var resto = [['ID Movimiento', 'Fecha', 'Pestaña', 'Fecha factura']];
  for (var j = 1; j < valoresIds.length; j++) {
    var rj = registroIds(valoresIds[j]);
    if (rj.fechaCaja !== fechaISO) resto.push([valoresIds[j][0], rj.fechaCaja, rj.pestana, rj.fechaFactura]);
  }
  Object.keys(actuales).forEach(function (id) {
    var ra = actuales[id];
    resto.push([id, ra.fechaCaja, ra.pestana, ra.fechaFactura]);
  });
  hojaIds.clearContents();
  hojaIds.getRange(1, 1, resto.length, 4).setNumberFormat('@').setValues(resto);

  // Si el INFORME MES muestra uno de los meses tocados, se pone al día.
  try {
    var mesesTocados = Object.keys(porBloque).map(function (k) { return parseInt(porBloque[k].fechaFactura.split('-')[1], 10) - 1; });
    refrescarInformeMesSiToca_(ss, mesesTocados);
  } catch (errInf) { Logger.log('INFORME MES: ' + errInf); }

  var salida = { ok: avisos.length === 0, escritos: Object.keys(actuales).length };
  if (avisos.length) salida.error = avisos.join(' ');
  return salida;
}

// Lo que corre en cada guardado de la app (ver doPost).
function escribirAlbaranes_(data) {
  try {
    return sincronizarAlbaranesDelDia_(data.fecha, gastosDelDia_(data), false);
  } catch (err) {
    return { ok: false, error: String(err) };
  }
}

// ============================================================================
// Una sola vez: restaurar los datos viejos de 2026 (menú del Índice).
// ============================================================================
// Los datos de enero a septiembre que traían las fórmulas IMPORTRANGE de la
// planilla de caja vieja están guardados como valores fijos en
// AlbaranesDatos2026.gs (sacados de la copia ALBARANES 2026.xlsx). Esto los
// escribe en cada bloque de mes, junto con lo que ya haya cargado la app
// (filas con ID en la columna Z), todo ordenado por fecha.
//
// No pisa nada: un bloque que ya tiene filas sin ID (cargadas a mano o de
// una restauración anterior) o que tiene fórmulas se saltea y se avisa en
// el resumen. Y no se puede correr dos veces.
function restaurarAlbaranesViejos2026() {
  var props = PropertiesService.getScriptProperties();
  if (props.getProperty('ALBARANES_2026_RESTAURADO')) {
    throw new Error('Los datos viejos de Albaranes 2026 ya se restauraron el ' + props.getProperty('ALBARANES_2026_RESTAURADO') + ' — no se vuelve a hacer para no duplicar.');
  }
  var id = buscarEnIndice_('ALBARANES', '2026');
  if (!id) throw new Error('No hay fila ALBARANES 2026 en la pestaña "Archivos" del Índice.');
  var ss = SpreadsheetApp.openById(id);
  var resumen = [];

  Object.keys(ALBARANES_DATOS_VIEJOS_2026_).forEach(function (nombre) {
    var bloquesDatos = ALBARANES_DATOS_VIEJOS_2026_[nombre];
    var total = bloquesDatos.reduce(function (s, b) { return s + b.length; }, 0);
    if (!total) return;
    var hoja = ss.getSheetByName(nombre);
    if (!hoja) { resumen.push(nombre + ': NO EXISTE la pestaña — no se restauró'); return; }
    var encabezados = filasEncabezadoAlbaranes_(hoja);
    if (encabezados.length !== 12) { resumen.push(nombre + ': tiene ' + encabezados.length + ' bloques "FECHA" (se esperaban 12) — no se restauró'); return; }

    var escritas = 0, salteados = [];
    bloquesDatos.forEach(function (filasViejas, b) {
      if (!filasViejas.length) return;
      var filaEnc = encabezados[b];
      var primera = filaEnc + 1;
      var rango = hoja.getRange(primera, 1, ALBARANES_FILAS_DATOS_, ALBARANES_ANCHO_);
      var tieneFormulas = rango.getFormulas().some(function (f) { return f.some(String); });
      var valores = rango.getValues();
      var ids = hoja.getRange(primera, ALBARANES_COL_ID_, ALBARANES_FILAS_DATOS_, 1).getValues();

      var actuales = [], hayManuales = false;
      for (var i = 0; i < valores.length; i++) {
        var vacia = valores[i].every(function (v) { return v === '' || v == null; });
        if (vacia) continue;
        if (!ids[i][0]) hayManuales = true;
        actuales.push({ id: String(ids[i][0] || ''), fila: valores[i] });
      }
      if (tieneFormulas || hayManuales) { salteados.push(b + 1); return; }

      var viejas = filasViejas.map(function (fila) {
        return {
          id: '',
          fila: fila.map(function (v) {
            return (typeof v === 'string' && v.indexOf('D:') === 0) ? fechaComoDate_(v.substring(2)) : v;
          })
        };
      });
      guardarBloqueOrdenado_(hoja, filaEnc, viejas.concat(actuales));
      escritas += viejas.length;
    });
    resumen.push(nombre + ': ' + escritas + ' filas restauradas' + (salteados.length ? ' — meses salteados porque ya tenían datos: ' + salteados.join(', ') : ''));
  });

  props.setProperty('ALBARANES_2026_RESTAURADO', hoyISO_());
  Logger.log(resumen.join('\n'));
  return resumen;
}

function restaurarAlbaranesViejos2026DesdeMenu() {
  var ui = SpreadsheetApp.getUi();
  var ok = ui.alert(
    'Albaranes: restaurar datos viejos 2026',
    'Esto vuelve a escribir en ALBARANES 2026 los datos de enero a septiembre (los que se borraron), sin tocar lo que haya cargado la app. Se hace una sola vez. ¿Continuar?',
    ui.ButtonSet.YES_NO
  );
  if (ok !== ui.Button.YES) return;
  ui.alert('Listo', restaurarAlbaranesViejos2026().join('\n'), ui.ButtonSet.OK);
}

// Vuelve a escribir en Albaranes todos los días de un mes de Cierre de
// Caja (desde el menú del Índice) — por ejemplo, para cargar lo que se
// guardó en la app antes de que existiera esta función.
function reenviarMesAAlbaranesDesdeMenu() {
  var ui = SpreadsheetApp.getUi();
  var resp = ui.prompt('Albaranes: reenviar un mes', 'Mes a reenviar (formato AAAA-MM, ej. 2026-09):', ui.ButtonSet.OK_CANCEL);
  if (resp.getSelectedButton() !== ui.Button.OK) return;
  var periodo = String(resp.getResponseText() || '').trim();
  if (!/^\d{4}-\d{2}$/.test(periodo)) { ui.alert('Formato inválido. Tiene que ser AAAA-MM, ej. 2026-09.'); return; }
  ui.alert('Listo', reenviarMesAAlbaranes(periodo).join('\n'), ui.ButtonSet.OK);
}

function reenviarMesAAlbaranes(periodo) {
  var resumen = [];
  planillasDelTipo_('CIERRE_CAJA').forEach(function (p) {
    var ss = SpreadsheetApp.openById(p.id);
    var registro = ss.getSheetByName('Registro');
    if (!registro) return;
    var valores = registro.getDataRange().getValues();
    var idxFecha = valores[0].indexOf('Fecha');
    if (idxFecha === -1) return;
    var fechas = {};
    for (var i = 1; i < valores.length; i++) {
      var raw = valores[i][idxFecha];
      var f = raw instanceof Date ? Utilities.formatDate(raw, Session.getScriptTimeZone(), 'yyyy-MM-dd') : String(raw || '');
      if (f.indexOf(periodo + '-') === 0) fechas[f] = true;
    }
    Object.keys(fechas).sort().forEach(function (fecha) {
      var dia = obtenerDiaJSON_(ss, fecha);
      var r = sincronizarAlbaranesDelDia_(fecha, gastosDelDia_(dia), false);
      resumen.push(fecha + ': ' + (r.ok ? r.escritos + ' gastos' : 'ERROR — ' + r.error));
    });
  });
  return resumen.length ? resumen : ['No hay días de ' + periodo + ' en las planillas de Cierre de Caja.'];
}

// ============================================================================
// Una vez: pasar Albaranes al formato con FORMA DE PAGO y DIA DE PAGO (menú).
// ============================================================================
// En cada pestaña de proveedor (menos EXTRAS), en los 12 meses, reordena
// las columnas al formato nuevo moviendo los datos que ya había (nada se
// pierde: en VINO lo de INFO pasa a OBERVACIONES; SUPER queda como VARIOS,
// con el nombre del súper en PROVEEDOR). Arregla la fila de total de cada
// mes (IVA e IMPORTE), la pestaña TOTALES (que sumaba la columna C, donde
// antes estaba el IMPORTE) y crea las pestañas de proveedores nuevos. Al
// final vuelve a escribir lo que cargó la app, para que se llenen FORMA DE
// PAGO y DIA DE PAGO. Un bloque ya pasado no se vuelve a tocar.
var ALBARANES_ENC_NORMAL_ = ['FECHA', 'Nº FACTURA', 'IVA', 'IMPORTE', 'OBERVACIONES', 'FORMA DE PAGO', 'DIA DE PAGO', 'VARIOS'];
var ALBARANES_ENC_CON_PROVEEDOR_ = ['FECHA', 'PROVEEDOR', 'Nº FACTURA', 'IVA', 'IMPORTE', 'OBERVACIONES', 'FORMA DE PAGO', 'DIA DE PAGO', 'VARIOS'];
var ALBARANES_PESTANAS_CON_PROVEEDOR_ = ['VARIOS', 'SUPER', 'SERVICIOS', 'FC VYR'];
var ALBARANES_PESTANAS_SIN_CAMBIO_ = ['EXTRAS'];
var ALBARANES_PROVEEDORES_NUEVOS_ = ['LOS FUENTEÑOS', 'VIÑALS'];

function letraColumna_(n) { // 1 -> A
  var s = '';
  while (n > 0) { var r = (n - 1) % 26; s = String.fromCharCode(65 + r) + s; n = Math.floor((n - 1) / 26); }
  return s;
}

function encabezadosAlbaranesPara_(nombrePestana) {
  return ALBARANES_PESTANAS_CON_PROVEEDOR_.indexOf(normalizarClave_(nombrePestana)) > -1
    ? ALBARANES_ENC_CON_PROVEEDOR_ : ALBARANES_ENC_NORMAL_;
}

// Pasa un bloque de mes al formato nuevo. Devuelve false si ya estaba.
function pasarBloqueAlbaranesAFormatoNuevo_(hoja, filaEnc) {
  var viejoEnc = hoja.getRange(filaEnc, 1, 1, ALBARANES_ANCHO_).getValues()[0];
  var viejo = mapaColumnasAlbaranes_(viejoEnc);
  if (viejo.formaPago != null) return false;
  var enc = encabezadosAlbaranesPara_(hoja.getName());
  var nuevo = mapaColumnasAlbaranes_(enc);

  var primera = filaEnc + 1;
  var rango = hoja.getRange(primera, 1, ALBARANES_FILAS_DATOS_, ALBARANES_ANCHO_);
  if (rango.getFormulas().some(function (f) { return f.some(String); })) {
    throw new Error('el bloque de la fila ' + filaEnc + ' tiene fórmulas');
  }
  var datos = rango.getValues().map(function (v) {
    var vacia = v.every(function (x) { return x === '' || x == null; });
    if (vacia) return filaVaciaAlbaranes_();
    function de(k) { return viejo[k] != null ? v[viejo[k]] : ''; }
    var fila = filaVaciaAlbaranes_();
    fila[nuevo.fecha] = de('fecha');
    fila[nuevo.factura] = de('factura');
    fila[nuevo.iva] = de('iva');
    fila[nuevo.importe] = de('importe');
    fila[nuevo.obs] = [de('info'), de('obs')].filter(function (x) { return x !== '' && x != null; }).join(' · ');
    if (nuevo.detalle != null) fila[nuevo.detalle] = de('detalle');
    else if (de('detalle') !== '') fila[nuevo.obs] = [de('detalle'), fila[nuevo.obs]].filter(String).join(' · ');
    return fila;
  });

  var encFila = enc.slice();
  while (encFila.length < ALBARANES_ANCHO_) encFila.push('');
  hoja.getRange(filaEnc, 1, 1, ALBARANES_ANCHO_).setValues([encFila]);
  rango.setValues(datos);
  rango.setNumberFormat('General');
  [nuevo.fecha, nuevo.diaPago].forEach(function (c) {
    hoja.getRange(primera, c + 1, ALBARANES_FILAS_DATOS_, 1).setNumberFormat('dd/MM/yyyy');
  });
  [nuevo.iva, nuevo.importe].forEach(function (c) {
    hoja.getRange(primera, c + 1, ALBARANES_FILAS_DATOS_ + 1, 1).setNumberFormat('#,##0.00');
  });

  // Fila de total del mes: suma de IVA y de IMPORTE en sus columnas nuevas.
  var filaTotal = primera + ALBARANES_FILAS_DATOS_;
  var total = hoja.getRange(filaTotal, 2, 1, ALBARANES_ANCHO_ - 1);
  total.clearContent();
  [nuevo.iva, nuevo.importe].forEach(function (c) {
    var L = letraColumna_(c + 1);
    hoja.getRange(filaTotal, c + 1).setFormula('=SUM(' + L + primera + ':' + L + (filaTotal - 1) + ')');
  });
  return true;
}

// Albaranes solo la edita EDITOR_UNICO_ (ver CierreCaja.gs); el resto de la
// gente con acceso puede editar únicamente la columna VARIOS de cada pestaña
// de proveedor (la que tiene ese encabezado en los bloques de mes; las
// pestañas sin esa columna quedan protegidas enteras). La app escribe como
// el dueño, así que la protección no la frena. Se aplica desde el menú y sola
// a las pestañas de proveedor nuevas y a la planilla de un año nuevo.
var DESCRIPCION_PROTECCION_ALBARANES_ = 'Albaranes: solo el dueño (columna VARIOS libre)';

function protegerPestanaAlbaranes_(hoja) {
  var libres = [];
  filasEncabezadoAlbaranes_(hoja).forEach(function (filaEnc) {
    hoja.getRange(filaEnc, 1, 1, ALBARANES_ANCHO_).getValues()[0].forEach(function (h, i) {
      var col = letraColumna_(i + 1);
      if (normalizarClave_(h) === 'VARIOS' && libres.indexOf(col) === -1) libres.push(col);
    });
  });
  protegerPestanaSoloEditor_(hoja, DESCRIPCION_PROTECCION_ALBARANES_, libres);
}

function protegerAlbaranes() {
  return protegerPlanillasDelTipo_('ALBARANES', protegerPestanaAlbaranes_);
}

function protegerAlbaranesDesdeMenu() {
  SpreadsheetApp.getUi().alert('Albaranes protegida', protegerAlbaranes().join('\n'),SpreadsheetApp.getUi().ButtonSet.OK);
}

// Crea la pestaña de un proveedor nuevo copiando una ya pasada al formato
// nuevo, vacía (sin datos ni IDs).
function crearPestanaProveedorAlbaranes_(ss, nombre, modelo) {
  if (pestanaAlbaranesParaProveedor_(ss, nombre)) return false;
  var hoja = modelo.copyTo(ss);
  hoja.setName(nombre);
  ss.setActiveSheet(hoja);
  ss.moveActiveSheet(modelo.getIndex() + 1);
  hoja.getRange('A1').setValue(nombre);
  filasEncabezadoAlbaranes_(hoja).forEach(function (filaEnc) {
    hoja.getRange(filaEnc + 1, 1, ALBARANES_FILAS_DATOS_, ALBARANES_ANCHO_).clearContent();
    hoja.getRange(filaEnc + 1, ALBARANES_COL_ID_, ALBARANES_FILAS_DATOS_, 1).clearContent();
  });
  try { protegerPestanaAlbaranes_(hoja); } catch (err) { Logger.log('No se pudo proteger ' + nombre + ': ' + err); }
  return true;
}

// TOTALES: cada fila toma, de una pestaña, el total del IMPORTE de cada mes
// (fila 46, 91, 136... de esa pestaña). La pestaña se lee de la fórmula de
// la columna C (='ATLANTA'!C46); la columna del IMPORTE, de sus encabezados.
function arreglarTotalesAlbaranes_(ss, nuevas) {
  var hoja = ss.getSheetByName('TOTALES');
  if (!hoja) return ['No hay pestaña TOTALES.'];
  var resumen = [];
  var ultima = Math.max(hoja.getLastRow(), 3);
  var formulasC = hoja.getRange(1, 3, ultima, 1).getFormulas();
  var valoresB = hoja.getRange(1, 2, ultima, 1).getValues();

  function escribirFila(r, nombre) {
    var pestana = ss.getSheetByName(nombre);
    if (!pestana) return false;
    var filaEnc = filasEncabezadoAlbaranes_(pestana)[0];
    if (!filaEnc) return false;
    var mapa = mapaColumnasAlbaranes_(pestana.getRange(filaEnc, 1, 1, ALBARANES_ANCHO_).getValues()[0]);
    if (mapa.importe == null) return false;
    var L = letraColumna_(mapa.importe + 1);
    var ref = "'" + nombre.replace(/'/g, "''") + "'";
    var filaTotal = filaEnc + 1 + ALBARANES_FILAS_DATOS_;
    var paso = 45; // distancia entre bloques de mes
    var fila = [];
    for (var mes = 0; mes < 12; mes++) fila.push('=' + ref + '!' + L + (filaTotal + paso * mes));
    hoja.getRange(r, 2).setValue(nombre);
    hoja.getRange(r, 3, 1, 12).setFormulas([fila]);
    return true;
  }

  var yaEstan = {};
  for (var r = 2; r <= ultima; r++) {
    var m = /^='?(.+?)'?!\$?[A-Z]+\$?46$/.exec(formulasC[r - 1][0] || '');
    if (!m) continue;
    var nombre = m[1].replace(/''/g, "'");
    yaEstan[normalizarClave_(nombre)] = true;
    if (escribirFila(r, nombre)) resumen.push('TOTALES fila ' + r + ': ' + nombre);
  }
  // Proveedores nuevos: en la primera fila libre antes de la fila TOTAL.
  nuevas.forEach(function (nombre) {
    if (yaEstan[normalizarClave_(nombre)]) return;
    for (var r2 = 3; r2 <= ultima; r2++) {
      var b = String(valoresB[r2 - 1][0] || '');
      if (normalizarClave_(b) === 'TOTAL') break;
      if (!b && !formulasC[r2 - 1][0]) {
        if (escribirFila(r2, nombre)) {
          resumen.push('TOTALES fila ' + r2 + ': ' + nombre + ' (nueva)');
          valoresB[r2 - 1][0] = nombre;
          formulasC[r2 - 1][0] = '=x';
        }
        return;
      }
    }
    resumen.push('TOTALES: no hubo fila libre para ' + nombre + ' — agregala a mano.');
  });
  return resumen;
}

// En TOTALES, la fila TOTAL (lo que se compró en el mes; también lo usa
// Contabilidad) no suma SERVICIOS ni EXTRAS, y tampoco NOO (copia vieja de
// FRUTAPRO). Se reescribe al guardar mientras la fila TOTAL no lleve ya los
// SUMIF de todos (alguien la pudo cambiar a mano), como mucho cada 6 horas.
var ALBARANES_FUERA_DEL_TOTAL_ = ['SERVICIOS', 'EXTRAS', 'GLOVO', 'FC VYR'];
function totalSinServiciosNiExtras_(ss) {
  var cache = CacheService.getScriptCache(), clave = 'totales_sin_servicios_extras_' + ss.getId();
  if (cache.get(clave)) return;
  var hoja = ss.getSheetByName('TOTALES');
  if (!hoja) return;
  var filaTotal = filaTotalDeTotales_(hoja);
  if (filaTotal === -1) return;
  var fuera = [ALBARANES_COPIA_VIEJA_.de].concat(ALBARANES_FUERA_DEL_TOTAL_);
  var formulas = hoja.getRange(filaTotal, 3, 1, 12).getFormulas()[0];
  var bien = formulas.every(function (f) {
    return fuera.every(function (n) { return String(f).toUpperCase().indexOf('"' + n + '"') > -1; });
  });
  if (!bien) Logger.log(sacarDelTotalAlbaranes_(ss, ALBARANES_COPIA_VIEJA_.de).join('\n') + ' (' + ss.getName() + ')');
  cache.put(clave, '1', 21600);
}

function albaranesPasarAFormatoNuevo() {
  var resumen = [];
  planillasDelTipo_('ALBARANES').forEach(function (p) {
    var ss = SpreadsheetApp.openById(p.id);
    var modelo = null;
    ss.getSheets().forEach(function (hoja) {
      var nombre = hoja.getName();
      if (ALBARANES_PESTANAS_EXCLUIDAS_.indexOf(nombre) > -1) return;
      if (ALBARANES_PESTANAS_SIN_CAMBIO_.indexOf(normalizarClave_(nombre)) > -1) return;
      var encabezados = filasEncabezadoAlbaranes_(hoja);
      if (!encabezados.length) return;
      var pasados = 0, errores = [];
      encabezados.forEach(function (filaEnc) {
        try { if (pasarBloqueAlbaranesAFormatoNuevo_(hoja, filaEnc)) pasados++; }
        catch (err) { errores.push(String(err.message || err)); }
      });
      if (pasados) resumen.push(p.nombre + ' / ' + nombre + ': ' + pasados + ' meses pasados al formato nuevo');
      if (errores.length) resumen.push(p.nombre + ' / ' + nombre + ': NO se pasó — ' + errores.join('; '));
      if (!modelo && ALBARANES_PESTANAS_CON_PROVEEDOR_.indexOf(normalizarClave_(nombre)) === -1 && !errores.length) modelo = hoja;
    });

    var creadas = [];
    if (modelo) {
      ALBARANES_PROVEEDORES_NUEVOS_.forEach(function (nombre) {
        if (crearPestanaProveedorAlbaranes_(ss, nombre, modelo)) creadas.push(nombre);
      });
    }
    if (creadas.length) resumen.push(p.nombre + ': pestañas nuevas ' + creadas.join(', '));
    resumen = resumen.concat(arreglarTotalesAlbaranes_(ss, creadas).map(function (x) { return p.nombre + ' / ' + x; }));

    // Lo que cargó la app, de nuevo (llena FORMA DE PAGO y DIA DE PAGO).
    var hojaIds = ss.getSheetByName(ALBARANES_HOJA_IDS_);
    if (hojaIds) {
      var meses = {};
      hojaIds.getDataRange().getValues().slice(1).forEach(function (fila) {
        var f = textoFechaIds_(fila[1]);
        if (/^\d{4}-\d{2}/.test(f)) meses[f.substring(0, 7)] = true;
      });
      Object.keys(meses).sort().forEach(function (periodo) {
        resumen = resumen.concat(reenviarMesAAlbaranes(periodo).filter(function (x) { return x.indexOf('ERROR') > -1; }));
      });
      resumen.push(p.nombre + ': reescrito lo cargado por la app en ' + Object.keys(meses).sort().join(', '));
    }
  });
  return resumen.length ? resumen : ['No había nada para pasar.'];
}

function albaranesPasarAFormatoNuevoDesdeMenu() {
  var ui = SpreadsheetApp.getUi();
  var ok = ui.alert(
    'Albaranes: formato con forma y día de pago',
    'Esto reordena las columnas de todas las pestañas de proveedor de Albaranes (FECHA · Nº FACTURA · IVA · IMPORTE · OBERVACIONES · FORMA DE PAGO · DIA DE PAGO · VARIOS; en VARIOS y SUPER, con PROVEEDOR después de FECHA), moviendo los datos que ya hay, arregla TOTALES y crea LOS FUENTEÑOS y WINEUP. Mejor hacerlo cuando nadie esté cargando en la app. ¿Continuar?',
    ui.ButtonSet.YES_NO
  );
  if (ok !== ui.Button.YES) return;
  ui.alert('Listo', albaranesPasarAFormatoNuevo().join('\n'), ui.ButtonSet.OK);
}

// ============================================================================
// Migración: completar Albaranes 2026 con el Excel viejo hasta el 27/09/2026.
// ============================================================================
// Los datos están en AlbaranesDatosHasta27Sep.gs (sacados de ALBARANES
// 2026.xlsx; ese archivo se pega solo en el Apps Script, no va al repo).
// Desde el 28/09 todo lo carga la app.
//
// En cada pestaña y mes, cada albarán del Excel se busca en el Sheet por
// fecha + importe (lo restaurado el 25/09 y lo que cargó la app). Solo se
// agregan los que faltan; no se borra ni se cambia nada de lo que ya está.
// Se puede correr más de una vez: lo ya agregado no se duplica.
//
// Primero correr revisarAlbaranesHasta27Sep (no escribe nada, solo muestra
// en el registro qué agregaría) y después completarAlbaranesHasta27Sep.
function revisarAlbaranesHasta27Sep() {
  Logger.log(completarAlbaranesDesdeExcel_(true).join('\n'));
}

function completarAlbaranesHasta27Sep() {
  var resumen = completarAlbaranesDesdeExcel_(false);
  resumen = resumen.concat(ponerDiaDePagoEnNegrita_());
  Logger.log(resumen.join('\n'));
}

// DIA DE PAGO en negrita en todas las pestañas y meses de todas las
// planillas de Albaranes (encabezado y filas de datos). Lo que escribe la
// app después también queda en negrita (ver guardarBloqueOrdenado_).
function negritaDiaDePagoAlbaranes() {
  Logger.log(ponerDiaDePagoEnNegrita_().join('\n'));
}

function ponerDiaDePagoEnNegrita_() {
  var resumen = [];
  planillasDelTipo_('ALBARANES').forEach(function (p) {
    var ss = SpreadsheetApp.openById(p.id);
    var pestanas = 0;
    ss.getSheets().forEach(function (hoja) {
      if (ALBARANES_PESTANAS_EXCLUIDAS_.indexOf(hoja.getName()) > -1) return;
      var tocada = false;
      filasEncabezadoAlbaranes_(hoja).forEach(function (filaEnc) {
        var mapa = mapaColumnasAlbaranes_(hoja.getRange(filaEnc, 1, 1, ALBARANES_ANCHO_).getValues()[0]);
        if (mapa.diaPago == null) return;
        hoja.getRange(filaEnc, mapa.diaPago + 1, ALBARANES_FILAS_DATOS_ + 1, 1).setFontWeight('bold');
        tocada = true;
      });
      if (tocada) pestanas++;
    });
    resumen.push(p.nombre + ': DIA DE PAGO en negrita en ' + pestanas + ' pestañas');
  });
  return resumen.length ? resumen : ['No hay planillas de Albaranes en el Índice.'];
}

function claveAlbaranMigracion_(fecha, importe) {
  var f = fecha instanceof Date ? Utilities.formatDate(fecha, Session.getScriptTimeZone(), 'yyyy-MM-dd') : String(fecha || '');
  var imp = (importe === '' || importe == null || isNaN(Number(importe))) ? '' : Math.round(Number(importe) * 100);
  return f + '|' + imp;
}

function completarAlbaranesDesdeExcel_(soloRevisar) {
  var id = buscarEnIndice_('ALBARANES', '2026');
  if (!id) return ['No hay fila ALBARANES 2026 en la pestaña "Archivos" del Índice.'];
  var ss = SpreadsheetApp.openById(id);
  var resumen = [soloRevisar ? 'REVISIÓN (no se escribió nada):' : 'COMPLETADO:'];
  var totalAgregadas = 0;

  Object.keys(ALBARANES_DATOS_HASTA_27SEP_).forEach(function (nombre) {
    var hoja = pestanaAlbaranesParaProveedor_(ss, nombre);
    if (!hoja) { resumen.push(nombre + ': NO EXISTE la pestaña en el Sheet — no se cargó nada'); return; }
    var encabezados = filasEncabezadoAlbaranes_(hoja);
    if (encabezados.length !== 12) { resumen.push(nombre + ': tiene ' + encabezados.length + ' bloques "FECHA" (se esperaban 12) — no se cargó nada'); return; }

    // Filas del Excel agrupadas por mes.
    var porMes = {};
    ALBARANES_DATOS_HASTA_27SEP_[nombre].forEach(function (x) { (porMes[x[0]] = porMes[x[0]] || []).push(x); });

    var agregadas = 0, detalles = [];
    Object.keys(porMes).forEach(function (mes) {
      var filaEnc = encabezados[Number(mes) - 1];
      var primera = filaEnc + 1;
      var mapa = mapaColumnasAlbaranes_(hoja.getRange(filaEnc, 1, 1, ALBARANES_ANCHO_).getValues()[0]);
      var rango = hoja.getRange(primera, 1, ALBARANES_FILAS_DATOS_, ALBARANES_ANCHO_);
      if (rango.getFormulas().some(function (f) { return f.some(String); })) {
        detalles.push('mes ' + mes + ': tiene fórmulas, no se tocó');
        return;
      }
      var valores = rango.getValues();
      var ids = hoja.getRange(primera, ALBARANES_COL_ID_, ALBARANES_FILAS_DATOS_, 1).getValues();

      // Lo que ya hay en el bloque, contado por fecha + importe.
      var actuales = [], disponibles = {};
      for (var i = 0; i < valores.length; i++) {
        if (valores[i].every(function (v) { return v === '' || v == null; })) continue;
        actuales.push({ id: String(ids[i][0] || ''), fila: valores[i] });
        var k = claveAlbaranMigracion_(mapa.fecha != null ? valores[i][mapa.fecha] : '', mapa.importe != null ? valores[i][mapa.importe] : '');
        disponibles[k] = (disponibles[k] || 0) + 1;
      }

      var nuevas = [];
      porMes[mes].forEach(function (x) {
        var k = claveAlbaranMigracion_(x[1], x[3]);
        if (disponibles[k]) { disponibles[k]--; return; }
        var fila = filaVaciaAlbaranes_();
        if (mapa.fecha != null) fila[mapa.fecha] = fechaComoDate_(x[1]);
        if (mapa.factura != null) fila[mapa.factura] = x[2];
        if (mapa.importe != null) fila[mapa.importe] = x[3];
        if (mapa.iva != null) fila[mapa.iva] = x[4];
        var obs = x[5];
        if (mapa.factura == null && x[2] !== '') obs = ['Fact. ' + x[2], obs].filter(String).join(' · ');
        if (mapa.obs != null) fila[mapa.obs] = obs;
        if (mapa.detalle != null) fila[mapa.detalle] = x[6];
        nuevas.push({ id: '', fila: fila });
        detalles.push('mes ' + mes + ': ' + x[1] + ' · ' + x[3] + ' €' + (x[2] !== '' ? ' · fact. ' + x[2] : '') + (x[6] ? ' · ' + x[6] : ''));
      });
      if (!nuevas.length) return;
      if (actuales.length + nuevas.length > ALBARANES_FILAS_DATOS_) {
        detalles.push('mes ' + mes + ': NO ENTRAN (' + (actuales.length + nuevas.length) + ' filas, el bloque tiene ' + ALBARANES_FILAS_DATOS_ + ') — no se agregó nada en este mes');
        return;
      }
      if (!soloRevisar) guardarBloqueOrdenado_(hoja, filaEnc, actuales.concat(nuevas));
      agregadas += nuevas.length;
    });

    totalAgregadas += agregadas;
    resumen.push(nombre + ': ' + (agregadas ? agregadas + (soloRevisar ? ' para agregar' : ' agregadas') : 'ya estaba todo'));
    detalles.forEach(function (d) { resumen.push('    ' + d); });
  });

  resumen.push('TOTAL: ' + totalAgregadas + (soloRevisar ? ' filas para agregar' : ' filas agregadas'));
  return resumen;
}

// ----------------------------------------------------------------------------
// NOO → FRUTAPRO (una sola vez, desde el menú)
// ----------------------------------------------------------------------------
// La pestaña NOO es una copia vieja de FRUTAPRO: de enero a agosto tiene los
// mismos albaranes, y los de FRUTAPRO del 1 al 26/09 quedaron solo en NOO.
// Esto copia a FRUTAPRO, mes por mes, lo de NOO que le falta (misma fecha e
// importe = el mismo albarán) y saca NOO de la suma del TOTAL en TOTALES para
// que no cuente doble. NOO no se borra. Se puede correr más de una vez.
var ALBARANES_COPIA_VIEJA_ = { de: 'NOO', a: 'FRUTAPRO' };

function completarFrutaproDesdeNoo() {
  var resumen = [];
  planillasDelTipo_('ALBARANES').forEach(function (p) {
    var ss = SpreadsheetApp.openById(p.id);
    var origen = ss.getSheetByName(ALBARANES_COPIA_VIEJA_.de);
    var destino = pestanaAlbaranesParaProveedor_(ss, ALBARANES_COPIA_VIEJA_.a);
    if (!origen || !destino) { resumen.push(p.nombre + ': no tiene las pestañas ' + ALBARANES_COPIA_VIEJA_.de + ' y ' + ALBARANES_COPIA_VIEJA_.a); return; }
    var encO = filasEncabezadoAlbaranes_(origen), encD = filasEncabezadoAlbaranes_(destino);
    if (encO.length !== 12 || encD.length !== 12) { resumen.push(p.nombre + ': las pestañas no tienen los 12 meses — no se tocó'); return; }

    var total = 0;
    for (var mes = 0; mes < 12; mes++) {
      var cabO = origen.getRange(encO[mes], 1, 1, ALBARANES_ANCHO_).getValues()[0];
      var cabD = destino.getRange(encD[mes], 1, 1, ALBARANES_ANCHO_).getValues()[0];
      if (cabO.map(normalizarClave_).join('|') !== cabD.map(normalizarClave_).join('|')) {
        resumen.push(p.nombre + ' mes ' + (mes + 1) + ': las columnas no coinciden — no se tocó');
        continue;
      }
      var mapa = mapaColumnasAlbaranes_(cabD);
      var primeraD = encD[mes] + 1;
      var rangoD = destino.getRange(primeraD, 1, ALBARANES_FILAS_DATOS_, ALBARANES_ANCHO_);
      if (rangoD.getFormulas().some(function (f) { return f.some(String); })) continue;
      var valoresD = rangoD.getValues();
      var idsD = destino.getRange(primeraD, ALBARANES_COL_ID_, ALBARANES_FILAS_DATOS_, 1).getValues();
      var actuales = [], hay = {};
      valoresD.forEach(function (v, i) {
        if (v.every(function (x) { return x === '' || x == null; })) return;
        actuales.push({ id: String(idsD[i][0] || ''), fila: v });
        var k = claveAlbaranMigracion_(v[mapa.fecha], v[mapa.importe]);
        hay[k] = (hay[k] || 0) + 1;
      });
      var nuevas = [];
      origen.getRange(encO[mes] + 1, 1, ALBARANES_FILAS_DATOS_, ALBARANES_ANCHO_).getValues().forEach(function (v) {
        if (v.every(function (x) { return x === '' || x == null; })) return;
        var k = claveAlbaranMigracion_(v[mapa.fecha], v[mapa.importe]);
        if (hay[k]) { hay[k]--; return; }
        nuevas.push({ id: '', fila: v });
      });
      if (!nuevas.length) continue;
      if (actuales.length + nuevas.length > ALBARANES_FILAS_DATOS_) {
        resumen.push(p.nombre + ' mes ' + (mes + 1) + ': no entran ' + nuevas.length + ' albaranes más — no se tocó');
        continue;
      }
      guardarBloqueOrdenado_(destino, encD[mes], actuales.concat(nuevas));
      total += nuevas.length;
      resumen.push(p.nombre + ' mes ' + (mes + 1) + ': ' + nuevas.length + ' albaranes copiados de ' + ALBARANES_COPIA_VIEJA_.de);
    }
    if (!total) resumen.push(p.nombre + ': ' + ALBARANES_COPIA_VIEJA_.a + ' ya tenía todo');
    resumen = resumen.concat(sacarDelTotalAlbaranes_(ss, ALBARANES_COPIA_VIEJA_.de));
  });
  return resumen.length ? resumen : ['No hay planillas de Albaranes en el Índice.'];
}

function completarFrutaproDesdeNooDesdeMenu() {
  var ui = SpreadsheetApp.getUi();
  var ok = ui.alert('Albaranes: NOO → FRUTAPRO',
    'Copia a FRUTAPRO los albaranes de NOO que le faltan (septiembre del 1 al 26) y saca NOO de la suma del TOTAL en TOTALES. NOO no se borra. ¿Continuar?',
    ui.ButtonSet.YES_NO);
  if (ok !== ui.Button.YES) return;
  ui.alert('Listo', completarFrutaproDesdeNoo().join('\n'), ui.ButtonSet.OK);
}

// En TOTALES, la fila TOTAL suma todas las filas de proveedores (hasta la de
// antes del TOTAL) menos las de `nombre` y las de
// ALBARANES_FUERA_DEL_TOTAL_ (SERVICIOS, EXTRAS): SUMIF por el nombre de la
// columna B, así da igual en qué fila estén o si se agregan después.
function sacarDelTotalAlbaranes_(ss, nombre) {
  var hoja = ss.getSheetByName('TOTALES');
  if (!hoja) return ['No hay pestaña TOTALES.'];
  var filaTotal = filaTotalDeTotales_(hoja);
  if (filaTotal === -1) return ['TOTALES: no se encontró la fila TOTAL.'];
  var fuera = [nombre].concat(ALBARANES_FUERA_DEL_TOTAL_).filter(function (n, i, a) { return n && a.indexOf(n) === i; });
  // Desde la misma fila que ya sumaba (la 2 si no se sabe).
  var antes = /SUM\(\s*\$?[A-Z]+\$?(\d+)\s*:/i.exec(hoja.getRange(filaTotal, 3).getFormula() || '');
  var desde = antes && Number(antes[1]) < filaTotal ? Number(antes[1]) : 2;
  var nombres = '$B$' + desde + ':$B$' + (filaTotal - 1);
  var formulas = [];
  for (var c = 3; c <= 14; c++) { // C..N = enero..diciembre
    var L = letraColumna_(c), rango = L + desde + ':' + L + (filaTotal - 1);
    formulas.push(formulaLocal_(hoja, '=SUM(' + rango + ')' + fuera.map(function (n) {
      return '-SUMIF(' + nombres + ',"' + n + '",' + rango + ')';
    }).join('')));
  }
  hoja.getRange(filaTotal, 3, 1, 12).setFormulas([formulas]);
  return ['TOTALES: el TOTAL (fila ' + filaTotal + ') ya no suma ' + fuera.join(', ')];
}

function filaTotalDeTotales_(hoja) {
  var colB = hoja.getRange(1, 2, hoja.getLastRow(), 1).getValues();
  for (var i = 1; i < colB.length; i++) if (normalizarClave_(colB[i][0]) === 'TOTAL') return i + 1;
  return -1;
}

// ----------------------------------------------------------------------------
// TOTALES: DIAS, SEMANAS y promedios (filas de debajo del TOTAL)
// ----------------------------------------------------------------------------
// Las filas se buscan por lo que dice la columna B (o A):
//   DIAS             días trabajados de cada mes (suma de la columna A,
//                    0,5 / 1, de ese mes en Contabilidad)
//   SEMANAS          cuántos martes tiene el mes
//   PROMEDIO DIAS    TOTAL / DIAS      (desde septiembre de 2026)
//   PROMEDIO SEMANAS TOTAL / SEMANAS   (desde septiembre de 2026)
// Si no hay una fila DIAS o SEMANAS, se usan la 40 y la 41. Cada guardado
// de un día completa todos los meses del año hasta el suyo. Los promedios
// de antes de septiembre se pusieron a mano y no se tocan; tampoco una
// celda de promedio con otra cosa que no sea TOTAL / algo.
var DESDE_PROMEDIOS_TOTALES_ = { anio: 2026, mes: 8 };
var FILA_DIAS_TOTALES_ = 40;
var FILA_SEMANAS_TOTALES_ = 41;

function actualizarPromediosTotalesAlbaranes_(anio, mesIndex) {
  var idAlb = buscarEnIndice_('ALBARANES', String(anio));
  if (!idAlb) return 'No hay planilla de Albaranes ' + anio + ' en el Índice.';
  var hoja = SpreadsheetApp.openById(idAlb).getSheetByName('TOTALES');
  if (!hoja) return 'Albaranes ' + anio + ' no tiene pestaña TOTALES.';
  var filaTotal = filaTotalDeTotales_(hoja);
  if (filaTotal === -1) return 'TOTALES: no se encontró la fila TOTAL.';
  var filas = filasDiasSemanasTotales_(hoja, filaTotal);

  // SEMANAS: los 12 meses (no depende de lo trabajado).
  var semanas = [];
  for (var m = 0; m < 12; m++) semanas.push(martesDelMes_(anio, m));
  hoja.getRange(filas.semanas, 3, 1, 12).setValues([semanas]);

  // DIAS: de enero hasta este mes; un mes sin días en Contabilidad deja lo
  // que ya hubiera en la celda.
  var dias = hoja.getRange(filas.dias, 3, 1, 12).getValues()[0];
  var idCont = buscarEnIndice_('CONTABILIDAD', String(anio));
  var ssCont = idCont ? SpreadsheetApp.openById(idCont) : null;
  for (var k = 0; k <= mesIndex; k++) {
    var d = ssCont ? diasTrabajadosContabilidad_(ssCont, k) : 0;
    if (d > 0) dias[k] = d;
  }
  hoja.getRange(filas.dias, 3, 1, 12).setValues([dias]);

  // Promedios, de septiembre de 2026 hasta este mes.
  for (var p = 0; p <= mesIndex; p++) {
    if (anio * 12 + p < DESDE_PROMEDIOS_TOTALES_.anio * 12 + DESDE_PROMEDIOS_TOTALES_.mes) continue;
    if (!(Number(dias[p]) > 0)) continue;
    var L = letraColumna_(3 + p);
    if (filas.promDias) escribirPromedioTotales_(hoja, L, filaTotal, filas.promDias, '=' + L + filaTotal + '/' + L + filas.dias);
    if (filas.promSemanas) escribirPromedioTotales_(hoja, L, filaTotal, filas.promSemanas, '=' + L + filaTotal + '/' + L + filas.semanas);
  }
  return anio + ': DIAS en la fila ' + filas.dias + ' (' + dias.slice(0, mesIndex + 1).join(', ') + '), SEMANAS en la fila ' + filas.semanas +
    (filas.promDias ? ', PROMEDIO DIAS en la ' + filas.promDias : ', no hay fila PROMEDIO DIAS') +
    (filas.promSemanas ? ', PROMEDIO SEMANAS en la ' + filas.promSemanas : ', no hay fila PROMEDIO SEMANAS');
}

function diasTrabajadosContabilidad_(ssCont, mesIndex) {
  var mesCont = ssCont.getSheetByName(MESES_MAYUS_[mesIndex]);
  if (!mesCont) return 0;
  var dias = mesCont.getRange('A3:A33').getValues().reduce(function (s, f) { return s + (Number(f[0]) || 0); }, 0);
  return Math.round(dias * 10) / 10;
}

function martesDelMes_(anio, mesIndex) {
  var n = 0, ultimo = new Date(anio, mesIndex + 1, 0).getDate();
  for (var d = 1; d <= ultimo; d++) if (new Date(anio, mesIndex, d).getDay() === 2) n++;
  return n;
}

function filasDiasSemanasTotales_(hoja, filaTotal) {
  var ultima = Math.max(hoja.getLastRow(), FILA_SEMANAS_TOTALES_);
  var etiquetas = hoja.getRange(1, 1, ultima, 2).getValues();
  var res = { dias: 0, semanas: 0, promDias: 0, promSemanas: 0 };
  for (var f = filaTotal + 1; f <= ultima; f++) {
    var e = normalizarClave_(etiquetas[f - 1][1]) || normalizarClave_(etiquetas[f - 1][0]);
    if (!e) continue;
    var promedio = e.indexOf('PROMEDIO') === 0;
    if (/DIA/.test(e)) {
      if (promedio) res.promDias = res.promDias || f;
      else if (/^DIAS?\b/.test(e)) res.dias = res.dias || f;
    } else if (/SEMANA/.test(e)) {
      if (promedio) res.promSemanas = res.promSemanas || f;
      else if (/^SEMANAS?\b/.test(e)) res.semanas = res.semanas || f;
    }
  }
  res.dias = res.dias || FILA_DIAS_TOTALES_;
  res.semanas = res.semanas || FILA_SEMANAS_TOTALES_;
  return res;
}

function escribirPromedioTotales_(hoja, L, filaTotal, fila, formula) {
  var celda = hoja.getRange(L + fila);
  var actual = celda.getFormula();
  if (celda.getValue() === '' || actual.indexOf('=' + L + filaTotal + '/') === 0) celda.setFormula(formula);
}

// Desde el menú: todo el año actual.
function actualizarPromediosTotalesAlbaranes() {
  var hoy = new Date();
  return [actualizarPromediosTotalesAlbaranes_(hoy.getFullYear(), hoy.getMonth())];
}

function actualizarPromediosTotalesAlbaranesDesdeMenu() {
  SpreadsheetApp.getUi().alert('TOTALES: DIAS, SEMANAS y promedios', actualizarPromediosTotalesAlbaranes().join('\n'), SpreadsheetApp.getUi().ButtonSet.OK);
}

// ============================================================================
// Pestaña "INFORME MES": todas las facturas de un mes, para los contables
// ============================================================================
// Pestaña sin proteger en la planilla de Albaranes del año. En B2 se elige
// el mes; la pestaña se rellena sola (también al marcar "Actualizar" en E2)
// con las facturas de ese mes de todas las pestañas de proveedor (menos
// EXTRAS), agrupadas por proveedor con su subtotal: Fecha · Proveedor ·
// Nº factura · Base imponible · IVA · Total. Al final, el total del mes y un
// resumen por proveedor. En G2 hay un enlace que baja solo esta pestaña en
// Excel. Cuando la app guarda una factura del mes elegido, el informe se
// pone al día (como mucho cada 5 minutos, para no hacer lentos los
// guardados).
var INFORME_MES_PESTANA_ = 'INFORME MES';
// GLOVO sí entra (25/11/2026, Luciana): su factura es la comisión de Glovo, un
// gasto como un servicio (los pedidos que nos pagan son ingreso, van aparte).
// 05/12/2026, Luciana: EXTRAS sí entra y FC VYR no.
var INFORME_MES_FUERA_ = ['NOO']; // FC VYR también: el INFORME MES lleva todas las facturas (lo que no es factura no sale)
var INFORME_MES_PRIMERA_FILA_ = 5;
// Dan una factura a fin de mes con todos sus albaranes (como se llaman sus
// pestañas, en mayúsculas y sin tildes).
var INFORME_MES_FACTURA_MENSUAL_ = ['POLLERIA', 'LA JAULA', 'MERCANDALUCIA', 'LAS 3B'];
// De esos, los que mandan la factura cada 3 meses (La Jaula, 25/11/2026): se
// la espera al terminar marzo, junio, septiembre y diciembre, y vale para los
// tres meses. Lo rellena TratamientoProveedores.gs (f = TRIMESTRAL).
var FACTURA_TRIMESTRAL_ = [];
function esTrimestral_(clave) { return FACTURA_TRIMESTRAL_.indexOf(clave) > -1; }

// PDF escaneados como factura (descripción "factura", ver Precios.gs) en
// Facturas proveedores/AAAA/MM/<proveedor> de los proveedores con factura
// mensual: { 'POLLERIA': [{ numero, fecha }] }.
// Base, IVA y total de las facturas del mes, si todas se leyeron; si no, null
// (y se usa la suma de los albaranes, como antes).
function importesFacturasMensuales_(pdfs) {
  if (!pdfs || !pdfs.length || pdfs.some(function (p) { return p.total == null || p.iva == null || p.base == null; })) return null;
  var r = [0, 0, 0];
  pdfs.forEach(function (p) { r[0] += p.base; r[1] += p.iva; r[2] += p.total; });
  return r.map(function (x) { return Math.round(x * 100) / 100; });
}

function facturasMensualesEnDrive_(anio, mesIndex) {
  var r = {};
  try {
    var itAnio = carpetaFacturas_().getFoldersByName(String(anio));
    if (!itAnio.hasNext()) return r;
    var itMes = itAnio.next().getFoldersByName(('0' + (mesIndex + 1)).slice(-2));
    if (!itMes.hasNext()) return r;
    var provs = itMes.next().getFolders();
    while (provs.hasNext()) {
      var prov = provs.next();
      var clave = normalizarClave_(prov.getName());
      if (INFORME_MES_FACTURA_MENSUAL_.indexOf(clave) === -1) continue;
      var archivos = prov.getFiles();
      while (archivos.hasNext()) {
        var a = archivos.next();
        var desc = String(a.getDescription() || '').split('\n');
        if (desc[0] !== 'factura') continue;
        var datos = null;
        try { datos = desc[1] ? JSON.parse(desc[1]) : null; } catch (e) { datos = null; }
        // "2026-10-31 Polleria F-123.pdf" → fecha y nº
        var nombre = a.getName().replace(/\.[a-z0-9]{2,4}$/i, '');
        var m = /^(\d{4})-(\d{2})-(\d{2})\s+(.*)$/.exec(nombre);
        var resto = m ? m[4] : nombre;
        if (resto.toLowerCase().indexOf(prov.getName().toLowerCase()) === 0) resto = resto.slice(prov.getName().length).trim();
        (r[clave] = r[clave] || []).push({
          numero: resto || '(sin nº)', fecha: m ? new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3])) : '',
          // Lo leído de la factura (si se guardó desde "Facturas nuevas" o "Facturas mes"); si no, null.
          total: datos && datos.total != null ? Number(datos.total) : null,
          iva: datos && datos.iva != null ? Number(datos.iva) : null,
          base: datos && datos.base != null ? Number(datos.base) : null,
          url: a.getUrl()
        });
      }
    }
  } catch (err) { Logger.log('Facturas mensuales en Drive: ' + err); }
  return r;
}
ALBARANES_PESTANAS_EXCLUIDAS_.push(INFORME_MES_PESTANA_);

function asegurarPestanaInformeMes_(ss) {
  var hoja = ss.getSheetByName(INFORME_MES_PESTANA_);
  if (hoja) {
    // Que el activador que la rellena al elegir el mes siga instalado
    // (se comprueba como mucho cada 6 horas).
    var cache = CacheService.getScriptCache(), clave = 'informe_mes_trigger_' + ss.getId();
    if (!cache.get(clave)) {
      try { instalarTriggerInformeMes_(ss.getId()); cache.put(clave, '1', 21600); }
      catch (errTrigger) { hoja.getRange('A3').setValue('No se pudo instalar el activador: ' + errTrigger); }
    }
    return hoja;
  }
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    hoja = ss.getSheetByName(INFORME_MES_PESTANA_);
    if (hoja) return hoja;
    hoja = ss.insertSheet(INFORME_MES_PESTANA_, 0);
    var anio = anioDePlanillaAlbaranes_(ss);
    var meses = MESES_MAYUS_.map(function (m) { return m.charAt(0) + m.slice(1).toLowerCase() + ' ' + anio; });
    hoja.getRange('A1').setValue('FACTURAS DEL MES (para los contables)').setFontWeight('bold').setFontSize(13);
    hoja.getRange('A2').setValue('Mes:').setFontWeight('bold');
    var hoy = new Date();
    hoja.getRange('B2').setNumberFormat('@').setValue(meses[hoy.getFullYear() === anio ? hoy.getMonth() : 0]).setFontWeight('bold').setFontSize(12);
    var url = 'https://docs.google.com/spreadsheets/d/' + ss.getId() + '/export?format=xlsx&gid=' + hoja.getSheetId();
    hoja.getRange('G2').setFormula(formulaLocal_(hoja, '=HYPERLINK("' + url + '","Descargar en Excel")')).setFontWeight('bold');
    hoja.getRange('A3').setValue('Para cambiar de mes: menú 📒 Buenas y Santas › Informe del mes. Con "Descargar en Excel" se baja solo esta pestaña.').setFontColor('#666666');
    hoja.setColumnWidth(1, 95); hoja.setColumnWidth(2, 260); hoja.setColumnWidth(3, 130);
    hoja.setColumnWidths(4, 3, 115);
    hoja.setFrozenRows(INFORME_MES_PRIMERA_FILA_ - 1);
    instalarTriggerInformeMes_(ss.getId());
    SpreadsheetApp.flush();
    generarInformeMes_(ss, hoja);
    return hoja;
  } finally {
    lock.releaseLock();
  }
}

function anioDePlanillaAlbaranes_(ss) {
  var m = /(20\d\d)/.exec(ss.getName());
  return m ? Number(m[1]) : new Date().getFullYear();
}

// Las ediciones de cualquier persona en esa planilla llaman a
// alEditarAlbaranes (trigger instalable: corre con la cuenta del script).
function instalarTriggerInformeMes_(idPlanilla) {
  var yaEsta = ScriptApp.getProjectTriggers().some(function (t) {
    return t.getHandlerFunction() === 'alEditarAlbaranes' && t.getTriggerSourceId() === idPlanilla;
  });
  if (!yaEsta) ScriptApp.newTrigger('alEditarAlbaranes').forSpreadsheet(idPlanilla).onEdit().create();
}

function alEditarAlbaranes(e) {
  try {
    if (!e || !e.range) return;
    var hoja = e.range.getSheet();
    if (hoja.getName() === PENDIENTES_PESTANA_) { alEditarPendientes_(e); return; }
    if (hoja.getName() === TRAT_PESTANA_) { alEditarTratamientos_(e); return; }
    if (hoja.getName() === FIN_DE_MES_PESTANA_) { alEditarFinDeMes_(e); return; }
    if (hoja.getName() !== INFORME_MES_PESTANA_) {
      // Un cambio a mano en una pestaña de proveedor (o en TOTALES): que
      // PROVEEDORES de Contabilidad lo refleje.
      if (hoja.getName() === ALBARANES_HOJA_IDS_) return;
      SpreadsheetApp.flush();
      actualizarProveedoresContabilidad_(anioDePlanillaAlbaranes_(hoja.getParent()));
      return;
    }
    if (e.range.getRow() !== 2) return;
    var col = e.range.getColumn();
    if (col === 8 || col === 9) { alPincharHastaAqui_(hoja); return; }
    if (col !== 2 && col !== 5) return;
    if (col === 5) hoja.getRange('E2').setValue(false);
    hoja.getRange('A3').setValue('Generando…');
    SpreadsheetApp.flush();
    generarInformeMes_(hoja.getParent(), hoja);
  } catch (err) {
    Logger.log('INFORME MES: ' + err);
    try { e.range.getSheet().getRange('A3').setValue('No se pudo generar: ' + (err && err.message || err)); } catch (err2) {}
  }
}

// Para correr a mano desde el editor: crea (o regenera) la pestaña en la
// planilla de Albaranes del año actual.
function crearInformeMesAlbaranes() {
  var id = buscarEnIndice_('ALBARANES', String(new Date().getFullYear()));
  if (!id) { Logger.log('No hay planilla de Albaranes de este año en el Índice.'); return; }
  var ss = SpreadsheetApp.openById(id);
  var hoja = asegurarPestanaInformeMes_(ss);
  instalarTriggerInformeMes_(id);
  generarInformeMes_(ss, hoja);
  Logger.log('INFORME MES listo en ' + ss.getName());
}

// Después de guardar albaranes desde la app: si el informe muestra un mes
// que cambió, se rehace (como mucho cada 5 minutos).
function refrescarInformeMesSiToca_(ss, mesesCambiados) {
  var hoja = ss.getSheetByName(INFORME_MES_PESTANA_);
  if (!hoja) return;
  var mes = mesDelInforme_(hoja);
  if (mes === -1 || mesesCambiados.indexOf(mes) === -1) return;
  var cache = CacheService.getScriptCache(), clave = 'informe_mes_' + ss.getId();
  if (cache.get(clave)) return;
  cache.put(clave, '1', 300);
  generarInformeMes_(ss, hoja);
}

// En una planilla en español, "Septiembre 2026" se convierte solo en una
// fecha (1/9/2026): se acepta la fecha, el texto o lo que se ve en la celda.
function mesDelInforme_(hoja) {
  var celda = hoja.getRange('B2');
  var v = celda.getValue();
  if (v instanceof Date) return v.getMonth();
  var textos = [v, celda.getDisplayValue()];
  for (var i = 0; i < textos.length; i++) {
    var n = normalizarClave_(textos[i]);
    for (var m = 0; m < 12; m++) if (n.indexOf(MESES_MAYUS_[m]) > -1 || n.indexOf(MESES_MAYUS_[m].slice(0, 3) + ' ') === 0) return m;
    var f = /^(\d{1,2})[\/\-](\d{1,2})[\/\-]\d{2,4}$/.exec(n);
    if (f) return Number(f[2]) - 1;
  }
  return -1;
}

function generarInformeMes_(ss, hoja) {
  var mes = mesDelInforme_(hoja);
  var anio = anioDePlanillaAlbaranes_(ss);
  var ultima = Math.max(hoja.getLastRow(), INFORME_MES_PRIMERA_FILA_);
  try { quitarControlesEnCeldas_(hoja); } catch (errB) { Logger.log('Quitar casillas: ' + errB); } // todo va por el menú (MenuAlbaranes.gs)
  hoja.getRange(INFORME_MES_PRIMERA_FILA_, 1, ultima - INFORME_MES_PRIMERA_FILA_ + 1, 8).clear();
  if (mes === -1) { hoja.getRange('A3').setValue('Elige un mes en B2.'); return; }

  // Facturas del mes de cada pestaña de proveedor. Lo que no es factura va
  // aparte al final y no suma en los totales:
  //  · Proveedores con factura mensual (INFORME_MES_FACTURA_MENSUAL_): sus
  //    filas son albaranes. Si en Drive (Facturas proveedores/AAAA/MM/
  //    <proveedor>) hay un PDF escaneado como factura, el mes entra en el
  //    listado como una línea (el total = la suma de sus albaranes); si no,
  //    sale en "esperan factura".
  //  · En las demás: "SIN FACTURA" en observaciones/info → sin factura
  //    nunca; "ALBARÁN" o sin nº de factura → espera factura.
  var grupos = [], revisadas = [], saltadas = [], esperan = [], nunca = [], mensuales = [];
  var facturasMensualesDrive = facturasMensualesEnDrive_(anio, mes);
  ss.getSheets().forEach(function (h) {
    var nombre = h.getName();
    if (ALBARANES_PESTANAS_EXCLUIDAS_.indexOf(nombre) > -1 || INFORME_MES_FUERA_.indexOf(normalizarClave_(nombre)) > -1) return;
    var enc = filasEncabezadoAlbaranes_(h);
    if (enc.length < mes + 1) { saltadas.push(nombre + ' (' + enc.length + ' meses)'); return; }
    var mapa = mapaColumnasAlbaranes_(h.getRange(enc[mes], 1, 1, ALBARANES_ANCHO_).getValues()[0]);
    if (mapa.importe == null) { saltadas.push(nombre + ' (sin IMPORTE)'); return; }
    revisadas.push(nombre);
    var esMensual = INFORME_MES_FACTURA_MENSUAL_.indexOf(normalizarClave_(nombre)) > -1;
    var filas = [], albaranesMes = [];
    // Hasta J (DOCUMENTO, DocumentosAlbaranes.gs): en el listado solo lo que es FACTURA.
    h.getRange(enc[mes] + 1, 1, ALBARANES_FILAS_DATOS_, ALBARANES_COL_DOC_).getValues().forEach(function (v) {
      var total = Number(v[mapa.importe]) || 0;
      var fecha = mapa.fecha != null ? v[mapa.fecha] : '';
      if (!total && !(fecha instanceof Date)) return;
      var iva = mapa.iva != null ? (Number(v[mapa.iva]) || 0) : 0;
      var detalle = mapa.detalle != null ? String(v[mapa.detalle] || '').trim() : '';
      var factura = mapa.factura != null ? String(v[mapa.factura] || '').trim() : '';
      var notas = normalizarClave_((mapa.obs != null ? v[mapa.obs] : '') + ' ' + (mapa.info != null ? v[mapa.info] : ''));
      // Columna B: solo el nombre del proveedor (05/12/2026, Luciana): en VARIOS,
      // SUPER, SERVICIOS... el real; en las demás, el de la pestaña.
      var nombreProv = ALBARANES_PESTANAS_CON_PROVEEDOR_.indexOf(normalizarClave_(nombre)) > -1 && detalle ? detalle : nombre;
      var filaInforme = [fecha, nombreProv, factura, Math.round((total - iva) * 100) / 100, iva, total];
      if (esMensual) { filaInforme[2] = factura ? 'albarán ' + factura : 'albarán'; albaranesMes.push(filaInforme); return; }
      // 05/12/2026, Luciana: en el INFORME MES no sale ningún gasto sin factura
      // (ni "sin factura nunca", ni tickets); y lo de Dia, super y VARIOS no
      // necesariamente tiene factura: tampoco "espera factura".
      if (/SIN FACTURA/.test(notas)) return;
      var doc = normalizarClave_(v[ALBARANES_COL_DOC_ - 1]);
      var puedeSinFactura = /^(VARIOS|SUPER|DIA CARNE|EXTRAS)$/.test(normalizarClave_(nombre));
      if (doc === 'ALBARAN' || (!doc && !factura) || (!factura || /ALBARAN/.test(notas.replace(/SIN ALBARAN/g, "")))) {
        if (puedeSinFactura || doc === 'TICKET') return;
        filaInforme[2] = factura ? 'albarán ' + factura : 'sin nº'; esperan.push(filaInforme); return;
      }
      if (doc && doc !== 'FACTURA') return; // TICKET o nada: no es factura
      filas.push(filaInforme);
    });
    if (esMensual && albaranesMes.length) {
      var suma = [0, 0, 0];
      albaranesMes.forEach(function (f) { suma[0] += f[3]; suma[1] += f[4]; suma[2] += f[5]; });
      suma = suma.map(function (x) { return Math.round(x * 100) / 100; });
      var pdfs = facturasMensualesDrive[normalizarClave_(nombre)] || [];
      if (pdfs.length) {
        var deFactura = importesFacturasMensuales_(pdfs) || suma;
        filas.push([pdfs[0].fecha, nombre, pdfs.map(function (p) { return p.numero; }).join(', '), deFactura[0], deFactura[1], deFactura[2]]);
      } else {
        mensuales.push(['', nombre, esTrimestral_(normalizarClave_(nombre)) ? 'FACTURA CADA 3 MESES (llega al acabar el trimestre)' : 'FALTA LA FACTURA DEL MES', suma[0], suma[1], suma[2]]);
      }
    }
    if (!filas.length) return;
    filas.sort(function (a, b) { return (a[0] instanceof Date ? a[0].getTime() : 0) - (b[0] instanceof Date ? b[0].getTime() : 0); });
    grupos.push({ nombre: nombre, filas: filas });
  });
  // FC VYR se llama EXTRAS (05/12/2026, Luciana).
  grupos.forEach(function (g) { if (normalizarClave_(g.nombre) === ALBARANES_PESTANA_FC_VYR_) g.nombre = 'EXTRAS'; });
  grupos.sort(function (a, b) { return a.nombre < b.nombre ? -1 : 1; });

  var salida = [], estilos = [];
  function poner(fila, tipo) { salida.push(fila); estilos.push(tipo); }
  poner(['Fecha', 'Proveedor', 'Nº factura', 'Base imponible', 'IVA', 'Total'], 'cabecera');
  var tot = [0, 0, 0], resumen = [];
  grupos.forEach(function (g) {
    poner([g.nombre, '', '', '', '', ''], 'grupo');
    var sub = [0, 0, 0];
    g.filas.forEach(function (f) { poner(f, 'dato'); sub[0] += f[3]; sub[1] += f[4]; sub[2] += f[5]; });
    sub = sub.map(function (x) { return Math.round(x * 100) / 100; });
    poner(['', 'Subtotal ' + g.nombre + ' (' + g.filas.length + ')', '', sub[0], sub[1], sub[2]], 'subtotal');
    poner(['', '', '', '', '', ''], 'vacia');
    tot[0] += sub[0]; tot[1] += sub[1]; tot[2] += sub[2];
    resumen.push([g.nombre, g.filas.length, sub[0], sub[1], sub[2]]);
  });
  tot = tot.map(function (x) { return Math.round(x * 100) / 100; });
  poner(['', 'TOTAL DEL MES', '', tot[0], tot[1], tot[2]], 'total');
  poner(['', '', '', '', '', ''], 'vacia');
  poner(['RESUMEN', 'Proveedor', 'Facturas', 'Base imponible', 'IVA', 'Total'], 'cabecera');
  resumen.forEach(function (r) { poner(['', r[0], r[1], r[2], r[3], r[4]], 'dato'); });
  var porProveedorYFecha = function (a, b) {
    return a[1] < b[1] ? -1 : a[1] > b[1] ? 1 : (a[0] instanceof Date ? a[0].getTime() : 0) - (b[0] instanceof Date ? b[0].getTime() : 0);
  };
  var nEsperan = mensuales.length + esperan.length;
  if (nEsperan) {
    poner(['', '', '', '', '', ''], 'vacia');
    poner(['ALBARANES QUE ESPERAN FACTURA — no entran en el listado ni en los totales', '', '', '', '', ''], 'aparte');
    poner(['Fecha', 'Proveedor', '', 'Base imponible', 'IVA', 'Total'], 'cabecera');
    mensuales.sort(porProveedorYFecha).forEach(function (f) { poner(f, 'dato'); });
    esperan.sort(porProveedorYFecha).forEach(function (f) { poner(f, 'dato'); });
  }
  if (nunca.length) {
    poner(['', '', '', '', '', ''], 'vacia');
    poner(['SIN FACTURA NUNCA (' + nunca.length + ') — solo para controlar, no va a los contables', '', '', '', '', ''], 'nunca');
    poner(['Fecha', 'Proveedor', '', 'Base imponible', 'IVA', 'Total'], 'cabecera');
    nunca.sort(porProveedorYFecha).forEach(function (f) { poner(f, 'dato'); });
  }

  var f0 = INFORME_MES_PRIMERA_FILA_;
  hoja.getRange(f0, 1, salida.length, 6).setValues(salida);
  hoja.getRange(f0, 1, salida.length, 1).setNumberFormat('dd/mm/yyyy');
  hoja.getRange(f0, 4, salida.length, 3).setNumberFormat('#,##0.00 €');
  estilos.forEach(function (t, i) {
    var r = hoja.getRange(f0 + i, 1, 1, 6);
    if (t === 'cabecera') r.setFontWeight('bold').setBackground('#d9e2f3');
    else if (t === 'grupo') r.setFontWeight('bold').setBackground('#f3f3f3');
    else if (t === 'subtotal') r.setFontWeight('bold');
    else if (t === 'total') r.setFontWeight('bold').setBackground('#fff2cc');
    else if (t === 'aparte') r.setFontWeight('bold').setBackground('#fce5cd');
    else if (t === 'nunca') r.setFontWeight('bold').setBackground('#e7e6e6');
  });
  var nMes = MESES_MAYUS_[mes].charAt(0) + MESES_MAYUS_[mes].slice(1).toLowerCase();
  hoja.getRange('A3').setFontColor('#666666').setValue(grupos.length
    ? nMes + ' ' + anio + ': ' + resumen.reduce(function (s, r) { return s + r[1]; }, 0) + ' facturas de ' + grupos.length + ' proveedores' +
      (nEsperan ? ' · ' + nEsperan + ' esperan factura (al final)' : '') +
      ' · actualizado ' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM HH:mm')
    : 'No hay facturas en ' + nMes.toLowerCase() + ' ' + anio + ' (revisé ' + revisadas.length + ' pestañas de proveedor' +
      (saltadas.length ? '; no pude leer: ' + saltadas.join(', ') : '') + ').');
}
