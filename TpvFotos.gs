// ============================================================================
// Fotos de la pantalla del TPV 1 (16/12/2026, Luciana)
// El Santander junta y separa los cobros a su manera, así que en el cierre se
// sacan fotos de la lista de operaciones que enseña el datáfono del turno
// (pueden ser varias pantallas). Aquí se lee cada foto; la app junta las
// operaciones de todas las fotos (sin repetir), las suma y pone el total en TPV 1.
// No guarda nada.
// ============================================================================

var ESQUEMA_TPV_FOTO_ = {
  type: 'object',
  properties: {
    es_pantalla_tpv: { type: 'boolean' },
    operaciones: {
      type: 'array',
      items: {
        type: 'object',
        properties: {
          fecha: { type: 'string' },
          hora: { type: 'string' },
          importe: { type: 'string' },
          tipo: { type: 'string', enum: ['venta', 'devolucion', 'anulada'] },
          referencia: { type: 'string' },
          tarjeta: { type: 'string' }
        },
        required: ['fecha', 'hora', 'importe', 'tipo', 'referencia', 'tarjeta'],
        additionalProperties: false
      }
    },
    total_pantalla: { type: 'string' }
  },
  required: ['es_pantalla_tpv', 'operaciones', 'total_pantalla'],
  additionalProperties: false
};

function leerFotoTpv_(data) {
  if (!data.imageBase64) return { ok: false, error: 'No llegó la foto' };
  var instrucciones =
    'Es una foto de la pantalla de un datáfono (TPV) de un restaurante con la lista de operaciones con tarjeta.\n' +
    '- es_pantalla_tpv: false si la foto no es eso.\n' +
    '- operaciones: TODAS las operaciones que se ven en la foto, de arriba abajo, también las cortadas si se lee el importe. Para cada una:\n' +
    '  fecha (YYYY-MM-DD si se ve, si no vacío), hora (HH:MM o HH:MM:SS tal como sale, si no vacío), importe (en euros, con punto decimal, sin signo, ej. 23.50), ' +
    'tipo (venta; devolucion si es una devolución o abono; anulada si pone anulada, cancelada, denegada o rechazada) y referencia (número de operación, ticket o autorización si se ve; si no, vacío) y tarjeta (los 4 últimos números de la tarjeta, solo las 4 cifras, ej. 4821; si no se ven, vacío).\n' +
    '- total_pantalla: si la pantalla enseña un total, ese importe (punto decimal); si no, vacío.\n' +
    'No inventes operaciones: solo lo que se lee.';
  var contenido = [
    { type: 'image', source: { type: 'base64', media_type: data.mediaType || 'image/jpeg', data: data.imageBase64 } },
    { type: 'text', text: instrucciones }
  ];
  var r = pedirJsonAClaude_(contenido, ESQUEMA_TPV_FOTO_, 'low');
  if (r.ok && r.es_pantalla_tpv && !(r.operaciones || []).length) r = pedirJsonAClaude_(contenido, ESQUEMA_TPV_FOTO_, 'medium');
  return r;
}
