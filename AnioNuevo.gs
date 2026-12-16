// ============================================================================
// Comprobación del cambio de año (16/12/2026, Luciana se va de vacaciones del
// 18/12 al 04/01 y el restaurante no cierra). SOLO LEE: dice qué está bien y
// qué no en los archivos del año nuevo, para los días desde..hasta.
//   GET ?rutina=CLAVE&anioNuevo=1&desde=2027-01-01&hasta=2027-01-02
//   GET ?claveClaude=CLAVE&anioNuevo=1&desde=...&hasta=...
// La rutina de Claude en la nube lo corre el 2 y el 3 de enero.
// ============================================================================

function comprobarAnioNuevo_(desde, hasta) {
  var bien = [], problemas = [];
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(desde || ''))) return { ok: false, error: 'desde=AAAA-MM-DD' };
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(hasta || ''))) hasta = desde;
  var anio = desde.slice(0, 4), mes = desde.slice(0, 7);
  var dias = [];
  for (var d = new Date(desde + 'T12:00:00'); Utilities.formatDate(d, 'Europe/Madrid', 'yyyy-MM-dd') <= hasta; d = new Date(d.getTime() + 86400000)) {
    dias.push(Utilities.formatDate(d, 'Europe/Madrid', 'yyyy-MM-dd'));
  }
  var paso = function (nombre, fn) {
    try { var r = fn(); if (r) bien.push(nombre + ': ' + r); }
    catch (err) { problemas.push(nombre + ': ' + (err.message || err)); }
  };
  var abrir = function (tipo, periodo) {
    var id = buscarEnIndice_(tipo, periodo);
    if (!id) throw new Error('no está en el Índice (' + tipo + ' ' + periodo + ')');
    return SpreadsheetApp.openById(id);
  };

  // 1) Cajas de esos días (Registro del Cierre de Caja del mes).
  var gastosCaja = 0, glovoCaja = 0;
  paso('Cierre de Caja ' + mes, function () {
    var ss = abrir('CIERRE_CAJA', mes), faltan = [];
    dias.forEach(function (f) {
      var r = obtenerDiaJSON_(ss, f);
      if (!r.encontrado) { faltan.push(f); return; }
      ['mediodia', 'noche'].forEach(function (t) {
        var s = r[t] || {};
        (s.movimientos || []).forEach(function (m) { if (m.tipo === 'gasto') gastosCaja++; });
        glovoCaja += (s.glovo || []).length;
      });
      // Martes y miércoles por la noche está cerrado: basta con que un turno tenga el total.
      if (!(r.mediodia && Number(r.mediodia.totalFacturado)) && !(r.noche && Number(r.noche.totalFacturado))) problemas.push('Caja del ' + f + ': ningún turno tiene "Total facturado" (¿no se hizo el cierre?)');
    });
    if (faltan.length) throw new Error('no están guardados los días ' + faltan.join(', '));
    return 'días ' + dias.join(', ') + ' guardados (' + gastosCaja + ' gastos, ' + glovoCaja + ' tickets de Glovo)';
  });

  // 2) Contabilidad del año: pestaña del mes y una fila con datos por día.
  paso('Contabilidad ' + anio, function () {
    var ss = abrir('CONTABILIDAD', anio);
    var hoja = ss.getSheetByName(MESES_MAYUS_[Number(desde.slice(5, 7)) - 1]);
    if (!hoja) throw new Error('no existe la pestaña ' + MESES_MAYUS_[Number(desde.slice(5, 7)) - 1]);
    var vacios = dias.filter(function (f) {
      var fila = hoja.getRange('C' + (Number(f.slice(8, 10)) + 2) + ':O' + (Number(f.slice(8, 10)) + 2)).getValues()[0];
      return !fila.some(function (v) { return v !== '' && v !== 0 && v != null; });
    });
    if (vacios.length) throw new Error('pestaña ' + hoja.getName() + ' sin datos los días ' + vacios.join(', '));
    return 'pestaña ' + hoja.getName() + ' con datos';
  });

  // 3) Albaranes del año: filas de esos días en las pestañas de proveedores.
  paso('Albaranes ' + anio, function () {
    var ss = abrir('ALBARANES', anio), n = 0;
    ss.getSheets().forEach(function (h) {
      if (h.getLastRow() < 2) return;
      var enc = String(h.getRange(1, 1).getValue()).trim().toUpperCase();
      var filaIni = enc === 'FECHA' ? 2 : 1;
      h.getRange(filaIni, 1, h.getLastRow() - filaIni + 1, 1).getValues().forEach(function (v) {
        if (v[0] instanceof Date) {
          var k = Utilities.formatDate(v[0], 'Europe/Madrid', 'yyyy-MM-dd');
          if (k >= desde && k <= hasta) n++;
        }
      });
    });
    if (gastosCaja && !n) throw new Error('la caja tiene ' + gastosCaja + ' gastos esos días y en Albaranes no hay ninguna fila de esas fechas');
    var pend = ss.getSheetByName('PENDIENTES');
    if (!pend) problemas.push('Albaranes ' + anio + ': no tiene pestaña PENDIENTES');
    return n + ' filas de esos días' + (pend ? ', PENDIENTES existe' : '');
  });

  // 4) Glovo y Comparativa del año (que existan).
  paso('Glovo ' + anio, function () { abrir('GLOVO', anio); return 'existe' + (glovoCaja ? ' (' + glovoCaja + ' tickets en la caja)' : ''); });
  paso('Comparativa carne ' + anio, function () { abrir('COMPARATIVA_CARNE', anio); return 'existe'; });

  // 5) BANCO: movimientos del año y datáfonos leyendo el cierre del año.
  paso('BANCO', function () {
    var ss = SpreadsheetApp.openById(PENDIENTES_BANCO_ID_);
    var mov = ss.getSheetByName('MOVIMIENTOS'), n = 0;
    mov.getRange(2, 1, Math.max(1, mov.getLastRow() - 1), 1).getValues().forEach(function (v) {
      if (v[0] instanceof Date && Utilities.formatDate(v[0], 'Europe/Madrid', 'yyyy') === anio) n++;
    });
    var dat = ss.getSheetByName('DATÁFONOS').getDataRange().getValues(), conCierre = [];
    dat.forEach(function (f) {
      if (!(f[0] instanceof Date)) return;
      var k = Utilities.formatDate(f[0], 'Europe/Madrid', 'yyyy-MM-dd');
      if (k >= desde && k <= hasta && (f[1] !== '' || f[4] !== '' || f[7] !== '')) conCierre.push(k);
    });
    if (!n) problemas.push('BANCO: todavía no hay movimientos de ' + anio + ' (normal el día 1; el banco suele ingresar al día siguiente)');
    if (!conCierre.length) problemas.push('BANCO › DATÁFONOS: no lee los TPV del cierre de ' + dias.join(', ') + ' (¿no encuentra Cierre de Caja ' + mes + '?)');
    return n + ' movimientos de ' + anio + '; DATÁFONOS lee el cierre de ' + (conCierre.join(', ') || 'ningún día');
  });

  // 6) Errores de la app desde el primer día y salud.
  paso('Errores', function () {
    var r = leerRegistroErrores_(desde + 'T00:00:00+01:00');
    if (!r.ok) throw new Error(r.error);
    if (r.errores.length) problemas.push('Errores de la app desde el ' + desde + ': ' + r.errores.map(function (e) { return e.fecha.slice(0, 16) + ' ' + e.asunto; }).join(' | '));
    return r.errores.length + ' errores desde el ' + desde;
  });
  paso('Salud', function () {
    var s = comprobarSalud_();
    if (!s.ok) s.problemas.forEach(function (p) { problemas.push('Salud: ' + p); });
    return s.ok ? 'la app guarda bien' : '';
  });

  return { ok: true, desde: desde, hasta: hasta, todoBien: problemas.length === 0, problemas: problemas, bien: bien };
}
