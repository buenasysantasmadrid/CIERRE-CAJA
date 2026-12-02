// ============================================================================
// Tarjetas del banco en Contabilidad (02/12/2026, Luciana)
// Lo que ingresa el banco de cada datáfono, por día de la venta, se escribe
// en la pestaña del mes de Contabilidad: P = TPV 2 banco, Q = TPV 3 banco
// (las columnas R a U ya calculan la diferencia y el %).
//
// De dónde sale: hoja BANCO, pestaña DATÁFONOS, tabla "Día a día" (columnas
// "TPV 2 banco" y "TPV 3 banco"; el ingreso ya va movido al día de la venta).
// Solo se escriben celdas VACÍAS: lo que ya está (puesto a mano) no se toca.
// Días que el banco todavía no pagó: se dejan vacíos y se rellenan después.
// Corre con actualizarPendientes (cada 2 horas).
// ============================================================================

var TARJETAS_BANCO_COLUMNAS_ = { '2': 'P', '3': 'Q' }; // TPV del cierre → columna de Contabilidad

function tarjetasBancoEnContabilidad() {
  var r = tarjetasBancoEnContabilidad_();
  Logger.log(JSON.stringify(r));
  return r;
}

// corregir = true: también cambia lo escrito a mano que no coincide con el banco
// (Luciana, 02/12/2026: esos son errores al teclear). Solo a mano (?tarjetasBanco=corregir).
function tarjetasBancoEnContabilidad_(soloMirar, corregir) {
  var h = SpreadsheetApp.openById(PENDIENTES_BANCO_ID_).getSheetByName('DATÁFONOS');
  if (!h || h.getLastRow() < 2) return { escritas: [], distintas: [], errores: ['No hay pestaña DATÁFONOS'] };
  var datos = h.getDataRange().getValues();

  // Tabla "Día a día": la fila de títulos empieza con "Día de la venta".
  var ini = -1;
  for (var i = 0; i < datos.length; i++) if (String(datos[i][0]).trim() === 'Día de la venta') { ini = i; break; }
  if (ini < 0) return { escritas: [], distintas: [], errores: ['DATÁFONOS no tiene la tabla "Día a día"'] };
  var cols = {};
  Object.keys(TARJETAS_BANCO_COLUMNAS_).forEach(function (t) { cols[t] = datos[ini].indexOf('TPV ' + t + ' banco'); });

  // Por mes: { 'AAAA-MM': [ { dia, t, importe } ] }
  // Solo días de hace 4 días o más: antes el banco puede haber pagado solo una
  // parte (el 02/12 el 30/11 llevaba 15,22 € de 784,90 €) y la celda quedaría mal.
  var hoy = new Date();
  var limite = Utilities.formatDate(new Date(hoy.getFullYear(), hoy.getMonth(), hoy.getDate() - 4, 12), 'Europe/Madrid', 'yyyy-MM-dd');
  var porMes = {};
  for (var f = ini + 1; f < datos.length; f++) {
    var fecha = datos[f][0];
    if (!(fecha instanceof Date)) break;
    var k = Utilities.formatDate(fecha, 'Europe/Madrid', 'yyyy-MM-dd');
    if (k > limite) continue;
    Object.keys(cols).forEach(function (t) {
      var c = cols[t];
      if (c < 0) return;
      var v = datos[f][c];
      if (v === '' || v == null || !isFinite(Number(v)) || Number(v) === 0) return;
      (porMes[k.slice(0, 7)] = porMes[k.slice(0, 7)] || []).push({ dia: Number(k.slice(8, 10)), t: t, importe: Math.round(Number(v) * 100) / 100 });
    });
  }

  var escritas = [], distintas = [], errores = [], planillas = {};
  Object.keys(porMes).sort().forEach(function (mes) {
    var anio = mes.slice(0, 4), m = Number(mes.slice(5, 7));
    try {
      if (!(anio in planillas)) { var id = buscarEnIndice_('CONTABILIDAD', anio); planillas[anio] = id ? SpreadsheetApp.openById(id) : null; }
      if (!planillas[anio]) { errores.push(mes + ': no hay CONTABILIDAD ' + anio + ' en el Índice'); return; }
      var hoja = planillas[anio].getSheetByName(MESES_MAYUS_[m - 1]);
      if (!hoja) { errores.push(mes + ': no existe la pestaña ' + MESES_MAYUS_[m - 1]); return; }
      // Que las columnas sean las del banco: P2 = "TPV 2", Q2 = "TPV 3".
      var enc = hoja.getRange('P2:Q2').getValues()[0];
      if (String(enc[0]).trim() !== 'TPV 2' || String(enc[1]).trim() !== 'TPV 3') { errores.push(mes + ': P2:Q2 no dicen TPV 2 / TPV 3, no se escribe'); return; }
      var bloque = hoja.getRange('A3:Q33').getValues(); // fila 3 = día 1
      porMes[mes].forEach(function (x) {
        var fila = x.dia - 1, col = TARJETAS_BANCO_COLUMNAS_[x.t];
        var ci = col === 'P' ? 15 : 16;
        if (!diaCuadraContabilidad_(bloque[fila][1], x.dia)) { errores.push(mes + '-' + x.dia + ': la fila ' + (fila + 3) + ' no es ese día'); return; }
        var actual = bloque[fila][ci];
        var texto = ('0' + x.dia).slice(-2) + '/' + mes.slice(5, 7) + ' TPV ' + x.t + ': ' + x.importe.toFixed(2).replace('.', ',') + ' €';
        if (actual === '' || actual == null) {
          if (!soloMirar) hoja.getRange(col + (fila + 3)).setValue(x.importe);
          escritas.push(texto);
        } else if (Math.abs(Number(actual) - x.importe) > 0.01) {
          distintas.push(texto + ' (en Contabilidad pone ' + actual + ')' + (corregir && !soloMirar ? ' → corregido' : ''));
          if (corregir && !soloMirar) hoja.getRange(col + (fila + 3)).setValue(x.importe);
        }
      });
    } catch (err) { errores.push(mes + ': ' + (err.message || err)); }
  });
  return { escritas: escritas, distintas: distintas, errores: errores };
}

// La columna B dice el día ("martes, 3 de noviembre" o una fecha).
function diaCuadraContabilidad_(b, dia) {
  if (b instanceof Date) return b.getDate() === dia;
  var s = String(b || '');
  if (!s) return true; // día sin nada escrito: la fila es la del día por posición
  return new RegExp('(^|\\D)' + dia + '(\\D|$)').test(s);
}
