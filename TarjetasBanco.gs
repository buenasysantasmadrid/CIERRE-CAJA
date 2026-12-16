// ============================================================================
// Tarjetas del banco en Contabilidad (02/12/2026; los 3 TPV desde el 05/12/2026)
// Lo que ingresa el banco de cada datáfono, por día de la venta, se escribe
// en la pestaña del mes de Contabilidad: P = TPV 1 banco (Santander),
// Q = TPV 2 banco, R = TPV 3 banco (BBVA). S:U = diferencia, V:X = %.
//
// De dónde sale: hoja BANCO, pestaña DATÁFONOS, tabla "Día a día" (cierre y
// banco de cada TPV; el ingreso ya va movido al día de la venta).
// El banco a veces junta varios días en un ingreso (Luciana, 05/12/2026): se
// suman días seguidos (hasta 4) hasta que el ingreso cuadra con lo cobrado
// (entre −3 % y +0,5 %) y el ingreso se reparte entre esos días según lo que
// vendió cada uno, con una nota en la celda. Lo que no cuadra va a PENDIENTES.
// Solo se escriben celdas VACÍAS (corregir = también las distintas).
// Corre con actualizarPendientes (cada 2 horas).
// ============================================================================

var TARJETAS_BANCO_COLUMNAS_ = { '1': 'P', '2': 'Q', '3': 'R' }; // TPV del cierre → columna de Contabilidad
var TARJETAS_DUDOSAS_ = 'tarjetas_banco_dudosas';

function tarjetasBancoEnContabilidad() {
  var r = tarjetasBancoEnContabilidad_();
  Logger.log(JSON.stringify(r));
  return r;
}

// Los días de cada TPV agrupados como los pagó el banco.
// dias: [{ k:'AAAA-MM-DD', c, b }] en orden. Devuelve { grupos:[{dias:[k], valores:[], C, B, nota}], dudosos:[...] }
function agruparIngresosTpv_(dias) {
  var grupos = [], dudosos = [], r2 = function (x) { return Math.round(x * 100) / 100; };
  var cuadra = function (C, B) { return C > 0 && B > 0 && B >= C * 0.97 && B <= C * 1.005; };
  var fechas = function (parte) { return parte.map(function (x) { return x.k.slice(8, 10) + '/' + x.k.slice(5, 7); }).join(', '); };
  var diasEntre = function (a, b) { var p = a.split('-'), q = b.split('-'); return Math.round((new Date(+q[0], +q[1] - 1, +q[2]) - new Date(+p[0], +p[1] - 1, +p[2])) / 86400000); };
  // 1) Los días que cuadran solos.
  var resto = [];
  dias.forEach(function (d) {
    if (!d.c && !d.b) return;
    if (cuadra(d.c, d.b)) grupos.push({ dias: [d.k], valores: [r2(d.b)], C: d.c, B: d.b, nota: '' });
    else resto.push(d);
  });
  // 1b) Días seguidos que juntos cuadran EXACTOS (16/12/2026: el Santander no
  //     cobra comisión y, si el datáfono se cierra pasada la medianoche, lo de
  //     esa noche lo apunta al día siguiente: vie 04/12 −814 € y sáb 05/12
  //     +814 €). Primero esos, para no mezclarlos con un día vecino que no cuadra.
  var reparto = function (parte, C, B) {
    var valores = [], acum = 0, n = parte.length;
    parte.forEach(function (x, j) {
      var v = j === n - 1 ? r2(B - acum) : r2(x.c * B / C);
      acum = r2(acum + v); valores.push(v);
    });
    return valores;
  };
  var notaJuntos = function (parte, C, B) {
    return 'El banco ingresó juntos los días ' + fechas(parte) + ': ' + B.toFixed(2).replace('.', ',') + ' € (caja ' + C.toFixed(2).replace('.', ',') + ' €). Repartido según lo vendido cada día.';
  };
  for (var e = 0; e < resto.length; e++) {
    for (var ne = 2; ne <= 4 && e + ne <= resto.length; ne++) {
      var pe = resto.slice(e, e + ne);
      if (diasEntre(pe[0].k, pe[ne - 1].k) > 6) break;
      var Ce = 0, Be = 0;
      pe.forEach(function (x) { Ce += x.c; Be += x.b; });
      if (!(Ce > 0 && Math.abs(Be - Ce) <= 0.05)) continue;
      grupos.push({ dias: pe.map(function (x) { return x.k; }), valores: reparto(pe, r2(Ce), r2(Be)), C: r2(Ce), B: r2(Be), nota: notaJuntos(pe, Ce, Be) });
      resto.splice(e, ne); e--; break;
    }
  }
  // 2) Los demás: se juntan días seguidos de los que quedan (hasta 4, en 6 días
  //    como mucho) hasta que el ingreso cuadra con lo cobrado.
  var i = 0;
  while (i < resto.length) {
    var hecho = false;
    for (var n = 2; n <= 4 && i + n <= resto.length; n++) {
      var parte = resto.slice(i, i + n);
      if (diasEntre(parte[0].k, parte[n - 1].k) > 6) break;
      var C = 0, B = 0;
      parte.forEach(function (x) { C += x.c; B += x.b; });
      if (!cuadra(C, B)) continue;
      var valores = [], acum = 0;
      parte.forEach(function (x, j) {
        var v = j === n - 1 ? r2(B - acum) : r2(x.c * B / C);
        acum = r2(acum + v); valores.push(v);
      });
      grupos.push({ dias: parte.map(function (x) { return x.k; }), valores: valores, C: r2(C), B: r2(B),
        nota: 'El banco ingresó juntos los días ' + fechas(parte) + ': ' + B.toFixed(2).replace('.', ',') + ' € (caja ' + C.toFixed(2).replace('.', ',') + ' €). Repartido según lo vendido cada día.' });
      i += n; hecho = true; break;
    }
    if (hecho) continue;
    var d = resto[i];
    if (d.c && d.b) grupos.push({ dias: [d.k], valores: [r2(d.b)], C: d.c, B: d.b, nota: '' }); // no cuadra: se ve en la diferencia
    else dudosos.push({ k: d.k, c: d.c, b: d.b, texto: d.b ? 'el banco ingresó ' + euros_(d.b) + ' y la caja no tiene nada ese día' : 'la caja cobró ' + euros_(d.c) + ' y no encuentro el ingreso del banco' });
    i++;
  }
  return { grupos: grupos, dudosos: dudosos };
}

// corregir = true: también cambia lo escrito que no coincide con el banco.
function tarjetasBancoEnContabilidad_(soloMirar, corregir) {
  var h = SpreadsheetApp.openById(PENDIENTES_BANCO_ID_).getSheetByName('DATÁFONOS');
  if (!h || h.getLastRow() < 2) return { escritas: [], distintas: [], errores: ['No hay pestaña DATÁFONOS'] };
  var datos = h.getDataRange().getValues();

  // Tabla "Día a día": la fila de títulos empieza con "Día de la venta".
  var ini = -1;
  for (var i = 0; i < datos.length; i++) if (String(datos[i][0]).trim() === 'Día de la venta') { ini = i; break; }
  if (ini < 0) return { escritas: [], distintas: [], errores: ['DATÁFONOS no tiene la tabla "Día a día"'] };
  var colB = {}, colC = {};
  Object.keys(TARJETAS_BANCO_COLUMNAS_).forEach(function (t) { colB[t] = datos[ini].indexOf('TPV ' + t + ' banco'); colC[t] = datos[ini].indexOf('TPV ' + t + ' cierre'); });

  // Solo días de hace 4 días o más: antes el banco puede haber pagado solo una parte.
  var hoy = new Date();
  var limite = Utilities.formatDate(new Date(hoy.getFullYear(), hoy.getMonth(), hoy.getDate() - 4, 12), 'Europe/Madrid', 'yyyy-MM-dd');
  var num = function (v) { return v === '' || v == null || !isFinite(Number(v)) ? 0 : Math.round(Number(v) * 100) / 100; };
  var porTpv = {};
  Object.keys(colB).forEach(function (t) { porTpv[t] = []; });
  for (var f = ini + 1; f < datos.length; f++) {
    var fecha = datos[f][0];
    if (!(fecha instanceof Date)) break;
    var k = Utilities.formatDate(fecha, 'Europe/Madrid', 'yyyy-MM-dd');
    if (k > limite) continue;
    Object.keys(colB).forEach(function (t) {
      if (colB[t] < 0) return;
      porTpv[t].push({ k: k, c: colC[t] < 0 ? 0 : num(datos[f][colC[t]]), b: num(datos[f][colB[t]]) });
    });
  }

  // Por mes: { 'AAAA-MM': [ { dia, t, importe, nota } ] }
  var porMes = {}, dudosos = [];
  Object.keys(porTpv).forEach(function (t) {
    var lista = porTpv[t].sort(function (a, b) { return a.k < b.k ? -1 : 1; });
    // Sin ningún ingreso del banco en ese TPV (no hay movimientos): nada.
    if (!lista.some(function (x) { return x.b; })) return;
    // Desde el primer día con ingreso (antes no hay movimientos cargados).
    var primero = lista.filter(function (x) { return x.b; })[0].k;
    lista = lista.filter(function (x) { return x.k >= primero; });
    var g = agruparIngresosTpv_(lista);
    // Días sin venta con tarjeta ni ingreso: la celda tiene que estar vacía.
    lista.forEach(function (x) { if (!x.c && !x.b) (porMes[x.k.slice(0, 7)] = porMes[x.k.slice(0, 7)] || []).push({ dia: Number(x.k.slice(8, 10)), t: t, vacio: true }); });
    g.grupos.forEach(function (gr) {
      gr.dias.forEach(function (k, j) {
        (porMes[k.slice(0, 7)] = porMes[k.slice(0, 7)] || []).push({ dia: Number(k.slice(8, 10)), t: t, importe: gr.valores[j], nota: gr.nota });
      });
    });
    g.dudosos.forEach(function (x) { dudosos.push({ k: x.k, t: t, texto: 'TPV ' + t + ' del ' + x.k.slice(8, 10) + '/' + x.k.slice(5, 7) + ': ' + x.texto }); });
  });
  if (!soloMirar) PropertiesService.getScriptProperties().setProperty(TARJETAS_DUDOSAS_, JSON.stringify(dudosos.slice(-60)));

  var escritas = [], distintas = [], errores = [], planillas = {};
  Object.keys(porMes).sort().forEach(function (mes) {
    var anio = mes.slice(0, 4), m = Number(mes.slice(5, 7));
    try {
      if (!(anio in planillas)) { var id = buscarEnIndice_('CONTABILIDAD', anio); planillas[anio] = id ? SpreadsheetApp.openById(id) : null; }
      if (!planillas[anio]) { errores.push(mes + ': no hay CONTABILIDAD ' + anio + ' en el Índice'); return; }
      var hoja = planillas[anio].getSheetByName(MESES_MAYUS_[m - 1]);
      if (!hoja) { errores.push(mes + ': no existe la pestaña ' + MESES_MAYUS_[m - 1]); return; }
      // Que las columnas sean las del banco: P2:R2 = "TPV 1", "TPV 2", "TPV 3".
      var enc = hoja.getRange('P2:R2').getValues()[0].map(function (x) { return String(x).replace(/\s+/g, '').replace('TPV', 'TPV '); });
      if (enc.join('|') !== 'TPV 1|TPV 2|TPV 3') { errores.push(mes + ': P2:R2 no dicen TPV 1 / TPV 2 / TPV 3, no se escribe'); return; }
      var bloque = hoja.getRange('A3:R33').getValues(); // fila 3 = día 1
      var notas = hoja.getRange('P3:R33').getNotes();
      porMes[mes].forEach(function (x) {
        var fila = x.dia - 1, col = TARJETAS_BANCO_COLUMNAS_[x.t];
        var ci = { P: 15, Q: 16, R: 17 }[col];
        if (!diaCuadraContabilidad_(bloque[fila][1], x.dia)) { errores.push(mes + '-' + x.dia + ': la fila ' + (fila + 3) + ' no es ese día'); return; }
        var actual = bloque[fila][ci], celda = hoja.getRange(col + (fila + 3));
        if (x.vacio) {
          if (actual !== '' && actual != null && Number(actual) !== 0) {
            distintas.push(('0' + x.dia).slice(-2) + '/' + mes.slice(5, 7) + ' TPV ' + x.t + ': ese día no hay tarjeta ni ingreso (en Contabilidad pone ' + actual + ')' + (corregir && !soloMirar ? ' → borrado' : ''));
            if (corregir && !soloMirar) { celda.clearContent(); celda.setNote(''); }
          }
          return;
        }
        var texto = ('0' + x.dia).slice(-2) + '/' + mes.slice(5, 7) + ' TPV ' + x.t + ': ' + x.importe.toFixed(2).replace('.', ',') + ' €' + (x.nota ? ' (días juntos)' : '');
        var poner = function () { celda.setValue(x.importe); if (x.nota || notas[fila][ci - 15]) celda.setNote(x.nota); };
        if (actual === '' || actual == null) {
          if (!soloMirar) poner();
          escritas.push(texto);
        } else if (Math.abs(Number(actual) - x.importe) > 0.01) {
          distintas.push(texto + ' (en Contabilidad pone ' + actual + ')' + (corregir && !soloMirar ? ' → corregido' : ''));
          if (corregir && !soloMirar) poner();
        } else if (!soloMirar && x.nota && notas[fila][ci - 15] !== x.nota) celda.setNote(x.nota);
      });
    } catch (err) { errores.push(mes + ': ' + (err.message || err)); }
  });
  return { escritas: escritas, distintas: distintas, dudosos: dudosos.map(function (x) { return x.texto; }), errores: errores };
}

// Para PENDIENTES: los días que no se pudieron cuadrar.
function tarjetasDudosas_() {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty(TARJETAS_DUDOSAS_) || '[]'); } catch (e) { return []; }
}

// La columna B dice el día ("martes, 3 de noviembre" o una fecha).
function diaCuadraContabilidad_(b, dia) {
  if (b instanceof Date) return b.getDate() === dia;
  var s = String(b || '');
  if (!s) return true; // día sin nada escrito: la fila es la del día por posición
  return new RegExp('(^|\\D)' + dia + '(\\D|$)').test(s);
}

// ---------------------------------------------------------------------------
// Cambio de columnas (05/12/2026): se añade TPV 1 en los tres grupos del banco.
// Antes: P,Q = TPV 2/3 banco · R,S = diferencia · T,U = %.
// Después: P,Q,R = TPV 1/2/3 banco · S,T,U = diferencia · V,W,X = %.
// Solo en las pestañas con el formato de antes (P2 = "TPV 2", Q2 = "TPV 3", T2 = "TPV 2").
function anadirTpv1BancoContabilidad_(anio, probar) {
  var ss = SpreadsheetApp.openById(buscarEnIndice_('CONTABILIDAD', String(anio)));
  var hechas = [], saltadas = [];
  ss.getSheets().forEach(function (hoja) {
    var nombre = hoja.getName();
    if (MESES_MAYUS_.indexOf(nombre) === -1 && nombre !== 'MASTER') return;
    var enc = hoja.getRange('P2:U2').getValues()[0].map(function (x) { return String(x).replace(/\s+/g, '').replace('TPV', 'TPV '); });
    if (enc.join('|') !== 'TPV 2|TPV 3|TPV 2|TPV 3|TPV 2|TPV 3') { saltadas.push(nombre + ' (' + enc.join(',') + ')'); return; }
    if (probar) { hechas.push(nombre); return; }
    var filas = hoja.getMaxRows();
    // 1) TPV 1 banco en P (formato de Q).
    hoja.insertColumnBefore(16);
    hoja.getRange(1, 17, filas, 1).copyTo(hoja.getRange(1, 16, filas, 1), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    hoja.getRange('P2').setValue('TPV 1');
    var totQ = hoja.getRange('Q34').getFormula();
    if (totQ) hoja.getRange('P34').setFormula(totQ.replace(/Q(\d)/g, 'P$1'));
    hoja.setColumnWidth(16, hoja.getColumnWidth(17));
    // 2) Diferencia TPV 1 en S (copia de T: =J-Q pasa a =I-P).
    hoja.insertColumnBefore(19);
    hoja.getRange(1, 20, filas, 1).copyTo(hoja.getRange(1, 19, filas, 1));
    hoja.getRange('S2').setValue('TPV 1');
    hoja.setColumnWidth(19, hoja.getColumnWidth(20));
    // 3) % TPV 1 en V (copia de W).
    hoja.insertColumnBefore(22);
    hoja.getRange(1, 23, filas, 1).copyTo(hoja.getRange(1, 22, filas, 1));
    hoja.getRange('V2').setValue('TPV 1');
    hoja.setColumnWidth(22, hoja.getColumnWidth(23));
    // Lo que T copió en la fila 1 (títulos de grupo) no se repite.
    colorearDiferenciasTpvContabilidad_(hoja);
    hechas.push(nombre);
  });
  return { ok: true, probar: !!probar, hechas: hechas, saltadas: saltadas };
}
