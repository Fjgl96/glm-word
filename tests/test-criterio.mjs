import test from 'node:test';
import assert from 'node:assert/strict';
import { leerSolicitud, leerRespuesta, reintentable, notaReintento, mensajes } from '../acciones.mjs';

function w(id, original, salida, correcto = false, accion = 'reescribir') {
  test(id, () => {
    const j = accion === 'resumir' ? { bloques: [{ tipo: 'parrafo', texto: salida }] } : { texto: salida };
    const { avisos } = leerRespuesta(leerSolicitud({ accion, texto: original }), JSON.stringify(j));
    if (correcto) return assert.deepEqual(avisos, []);
    assert.ok(reintentable(avisos));
    assert.ok(notaReintento(null, avisos).length);
  });
}

w('W01 intercambio', 'Ventas S/ 100 millones y costos S/ 80 millones', 'Ventas S/ 80 millones y costos S/ 100 millones');
w('W02 moneda', 'US$ 2,500', 'S/ 2,500');
w('W03 dirección', 'El margen creció 5 %', 'El margen cayó 5 %', false, 'resumir');
w('W03 negación', 'La deuda no supera 1,2 millones', 'La deuda supera 1,2 millones', false, 'resumir');
w('W04 pago perdido', 'Pago de S/ 2,500 en enero y pago de S/ 2,500 en febrero', 'Pago de S/ 2,500 en enero', false, 'resumir');
w('W04 repetición', 'S/ 2,500 en enero y S/ 2,500 en febrero', 'S/ 2,500 en enero');
w('puntos básicos', 'Subió 10 %', 'Subió 10 pb');
w('decimal', 'Tasa de 0,125', 'Tasa de 125');
w('signo', 'Resultado de -250', 'Resultado de 250');
w('negación sin importe', 'El saldo no supera el umbral', 'El saldo supera el umbral');
w('formato decimal', 'Tasa de 0,125', 'Tasa de 0.125', true);
w('misma escala', 'Ventas S/ 1,2 millones', 'Las ventas fueron S/ 1.200.000', true);
w('orden de conceptos', 'Ventas S/ 100 y costos S/ 80', 'Costos S/ 80 y ventas S/ 100', true);
w('resumen selectivo', 'Ventas de 120 y margen de 10 %', 'Ventas de 120', true, 'resumir');
w('variación de estilo', 'El margen creció 5 %', 'El margen aumentó 5 %', true);
w('meses invertidos', 'Enero S/ 200, febrero S/ 500', 'Enero S/ 500, febrero S/ 200');
w('moneda equivalente', 'Deuda US$ 1,000', 'Deuda USD 1.000', true);
w('importe sin escala', 'Deuda US$ 3 millones', 'Deuda US$ 3');
w('fechas permutadas', 'El crédito vence en 2027 y el bono en 2029', 'El crédito vence en 2029 y el bono en 2027');
w('conceptos cercanos', 'Capex S/ 400 y opex S/ 800', 'Capex S/ 800 y opex S/ 400');
w('sinónimo', 'La deuda disminuyó 3 %', 'La deuda se redujo 3 %', true);

for (const correcto of [true, false]) {
  test('W05 cita ' + (correcto ? 'pertinente' : 'ajena'), () => {
    const sol = leerSolicitud({ accion: 'preguntar', texto: 'La penalidad es 2 %. El interés es 8 %.', pedido: '¿Qué penalidad aplica?' });
    const citas = [correcto ? 'La penalidad es 2 %.' : 'El interés es 8 %.'];
    const { avisos } = leerRespuesta(sol, JSON.stringify({ respuesta: 'Es de 2 %.', citas }));
    assert.deepEqual(avisos.map(a => a.tipo), correcto ? [] : ['sin_cita']);
  });
}

test('descarta una sugerencia que cambia una decisión', () => {
  const texto = 'El comité no aprobó la propuesta.';
  const sugerencias = [{ original: texto, sugerencia: 'El comité aprobó la propuesta.' }];
  assert.throws(() => leerRespuesta({ accion: 'revisar', texto }, JSON.stringify({ sugerencias })), { regla: 'sin_coincidencias' });
});

for (const [perfil, pista] of [['credito', 'fuente de repago'], ['gestion', 'ventas y cobranzas'], ['acta', 'disensos']]) {
  test('perfil de redacción ' + perfil, () => {
    const sol = leerSolicitud({ accion: 'redactar', pedido: 'Redactar para comité', perfil });
    assert.ok(mensajes(sol)[0].content.includes(pista));
  });
}
