// Pruebas del panel (panel.js) con Word y servidor simulados: qué se lee, qué se pide y qué se escribe.
import test from 'node:test';
import assert from 'node:assert/strict';
import { panelSimulado, documentoFalso } from './word-falso.mjs';

const ok = json => () => ({ status: 200, json: { avisos: [], ...json } });
async function generar(p, pedido = 'Hazlo') { p.el('pedido').value = pedido; await p.el('generar').onclick(); await p.vaciar(); }

test('al abrir: muestra el modelo, registra la versión de Word y espera un pedido', async () => {
  const p = panelSimulado({ servidor: ok({}) });
  await p.vaciar();
  assert.equal(p.el('estado').textContent, 'glm-prueba · api.prueba');
  assert.equal(p.el('aviso-api').hidden, true);
  const ev = p.eventos.find(e => e.tipo === 'panel_abierto');
  assert.equal(ev.word_api_1_3, true); assert.equal(ev.word_api_1_4, true);
});

test('redactar: pide con el pedido, muestra el borrador editable y solo escribe al insertar, con estilos de Word', async () => {
  const doc = documentoFalso(['Informe de cierre', 'Texto previo.'], { seleccion: [0, 0, 0] });
  const p = panelSimulado({ doc, servidor: ok({ accion: 'redactar', bloques: [
    { tipo: 'titulo', texto: 'Conclusiones' }, { tipo: 'parrafo', texto: 'Ventas de S/ 4,8 millones.' }, { tipo: 'vineta', texto: 'Margen de 31 %' }] }) });
  await p.el('generar').onclick();
  assert.match(p.el('status').textContent, /Escribe qué necesitas/);
  assert.equal(p.pedidos.length, 0);
  await generar(p, 'Conclusiones del cierre 2026');
  assert.deepEqual(p.pedidos[0], { pedido: 'Conclusiones del cierre 2026', historial: [], alcance: 'documento', texto: 'Informe de cierre\nTexto previo.', recortado: false });
  assert.equal(p.el('pedido').value, '', 'la caja queda libre para seguir');
  assert.equal(p.el('borrador').value, '# Conclusiones\nVentas de S/ 4,8 millones.\n- Margen de 31 %');
  assert.equal(p.el('vista-texto').hidden, false);
  assert.equal(p.el('reemplazar').hidden, true);
  assert.deepEqual(doc.textos(), ['Informe de cierre', 'Texto previo.'], 'nada se escribe antes de revisar');
  p.el('borrador').value += '\n## Próximos pasos';
  await p.el('insertar').onclick();
  assert.deepEqual(doc.textos(), ['Informe de cierre', 'Conclusiones', 'Ventas de S/ 4,8 millones.', 'Margen de 31 %', 'Próximos pasos', 'Texto previo.']);
  assert.deepEqual(doc.parrafos.slice(1, 5).map(x => x.estilo), ['Heading1', 'Normal', 'ListParagraph', 'Heading2']);
  assert.match(p.el('status').textContent, /después del cursor/);
  await p.vaciar();
  assert.ok(p.eventos.some(e => e.tipo === 'insertar' && e.ok && e.bloques === 4));
});

test('sin selección trabaja con todo el documento; con selección, solo con ella, y lo dice', async () => {
  const doc = documentoFalso(['Primera parte.', 'Segunda parte.']);
  const p = panelSimulado({ doc, servidor: ok({ accion: 'redactar', bloques: [{ tipo: 'parrafo', texto: 'Listo.' }] }) });
  await generar(p, 'Un cierre');
  assert.equal(p.pedidos[0].texto, 'Primera parte.\nSegunda parte.');
  assert.equal(p.pedidos[0].alcance, 'documento');
  doc.seleccion = { p: doc.parrafos[1], inicio: 0, fin: 7 };
  await generar(p, 'Otro cierre');
  assert.equal(p.pedidos[1].texto, 'Segunda');
  assert.equal(p.pedidos[1].alcance, 'seleccion');
  assert.equal(p.hilo.at(-1).nota, 'Sobre la selección');
});

test('conversación: «más corto» manda el borrador tal como lo dejó la persona y el anterior queda en el hilo', async () => {
  const respuestas = ['Texto largo del aviso.', 'Aviso corto.'];
  const p = panelSimulado({ doc: documentoFalso(['']), servidor: () => ({ status: 200, json: { accion: 'redactar', avisos: [], bloques: [{ tipo: 'parrafo', texto: respuestas.shift() }] } }) });
  await generar(p, 'Redacta un aviso');
  p.el('borrador').value = 'Texto largo del aviso, editado.';
  await generar(p, 'Más corto');
  const h = p.pedidos[1].historial;
  assert.deepEqual(h.map(m => m.rol), ['usuario', 'asistente']);
  assert.equal(h[0].texto, 'Redacta un aviso');
  assert.deepEqual(JSON.parse(h[1].texto), { accion: 'redactar', bloques: [{ tipo: 'parrafo', texto: 'Texto largo del aviso, editado.' }] });
  assert.equal(p.el('borrador').value, 'Aviso corto.');
  assert.deepEqual(p.hilo.map(x => x.texto), ['Redacta un aviso', 'Texto largo del aviso, editado.', 'Más corto']);
  p.ctx.yupanaNueva();
  await generar(p, 'Otra cosa');
  assert.deepEqual(p.pedidos[2].historial, [], 'una conversación nueva empieza sin historial');
});

test('si un pedido falla, el borrador anterior y el pedido no se pierden', async () => {
  let n = 0;
  const p = panelSimulado({ doc: documentoFalso(['']), servidor: () => n++ ? { status: 502, json: { error: 'El proveedor respondió con HTTP 500.' } } : { status: 200, json: { accion: 'redactar', avisos: [], bloques: [{ tipo: 'parrafo', texto: 'Borrador.' }] } } });
  await generar(p, 'Redacta');
  await generar(p, 'Más corto');
  assert.equal(p.el('pedido').value, 'Más corto');
  assert.equal(p.el('vista-texto').hidden, false);
  assert.equal(p.el('borrador').value, 'Borrador.');
  assert.equal(p.hilo.length, 1);
  await generar(p, 'Más corto');
  assert.equal(p.pedidos[2].historial.length, 2, 'el intento fallido no deja un turno repetido');
});

test('viñetas: cada tramo es una lista nativa y no continúa la lista donde estaba el cursor', async () => {
  const doc = documentoFalso(['Punto de la persona'], { seleccion: [0, 0, 0] });
  const suya = { id: 99 };
  doc.parrafos[0].lista = suya;
  const v = texto => ({ tipo: 'vineta', texto });
  const p = panelSimulado({ doc, servidor: ok({ accion: 'redactar', bloques: [{ tipo: 'titulo', texto: 'T' }, v('a'), v('b'), { tipo: 'parrafo', texto: 'x' }, v('c')] }) });
  await generar(p, 'Redacta');
  await p.el('insertar').onclick();
  const [persona, t, a, b, x, c] = doc.parrafos.map(q => q.lista);
  assert.equal(persona, suya);
  assert.equal(t, undefined); assert.equal(x, undefined);
  assert.ok(a && a === b && c && c !== a && a !== suya);
  assert.equal(a.marca, 'Solid');
});

test('conversar: una respuesta sin acción no ofrece insertar nada', async () => {
  const p = panelSimulado({ doc: documentoFalso(['']), servidor: ok({ accion: 'conversar', respuesta: '¿Sobre qué tema?', citas: [] }) });
  await generar(p, 'Hola');
  assert.equal(p.el('respuesta').textContent, '¿Sobre qué tema?');
  assert.equal(p.el('vista-texto').hidden, true);
  assert.equal(p.el('status').textContent, '');
});

test('reescribir la selección con control de cambios: reemplaza solo la selección y deja el modo como estaba', async () => {
  const doc = documentoFalso(['Título', 'Las ventas subieron un 8 % y eso es bueno. Fin.'], { seleccion: [1, 0, 42] });
  const p = panelSimulado({ doc, servidor: ok({ accion: 'reescribir', texto: 'Las ventas crecieron 8 %, una buena señal.' }) });
  p.el('cambios').checked = true;
  await generar(p);
  assert.equal(p.pedidos[0].texto, 'Las ventas subieron un 8 % y eso es bueno.');
  assert.equal(p.el('reemplazar').hidden, false);
  assert.equal(p.el('insertar').textContent, 'Insertar debajo');
  await p.el('reemplazar').onclick();
  assert.deepEqual(doc.textos(), ['Título', 'Las ventas crecieron 8 %, una buena señal. Fin.']);
  assert.equal(doc.escrituras[0].seguimiento, 'TrackAll');
  assert.equal(doc.changeTrackingMode, 'Off');
  assert.match(p.el('status').textContent, /control de cambios/);
});

test('reescribir: si la selección cambió después de generar, no reemplaza otro texto', async () => {
  const doc = documentoFalso(['Texto original aquí.', 'Otro párrafo.'], { seleccion: [0, 0, 20] });
  const p = panelSimulado({ doc, servidor: ok({ accion: 'reescribir', texto: 'Texto nuevo.' }) });
  await generar(p);
  doc.seleccion = { p: doc.parrafos[1], inicio: 0, fin: 13 };
  await p.el('reemplazar').onclick();
  assert.deepEqual(doc.textos(), ['Texto original aquí.', 'Otro párrafo.']);
  assert.match(p.el('status').textContent, /La selección cambió/);
  assert.equal(p.el('status').className, 'mal');
});

test('reescribir todo el documento no ofrece reemplazar: se inserta al final como versión nueva', async () => {
  const doc = documentoFalso(['Uno.', 'Dos.']);
  const p = panelSimulado({ doc, servidor: ok({ accion: 'reescribir', texto: 'Uno bien.\nDos bien.' }) });
  await generar(p);
  assert.equal(p.el('reemplazar').hidden, true);
  assert.equal(p.el('insertar').hidden, true);
  assert.equal(p.el('insertar-final').hidden, false);
  await p.el('insertar-final').onclick();
  assert.deepEqual(doc.textos(), ['Uno.', 'Dos.', 'Uno bien.', 'Dos bien.']);
});

test('resumir: los avisos del servidor se muestran y el resumen se puede insertar al inicio', async () => {
  const doc = documentoFalso(['Ventas S/ 1.200.', 'Gastos S/ 800.']);
  const p = panelSimulado({ doc, servidor: () => ({ status: 200, json: { accion: 'resumir', bloques: [{ tipo: 'vineta', texto: 'Utilidad S/ 400' }],
    avisos: [{ tipo: 'cifras_nuevas', cifras: ['400'], mensaje: 'Aparecen cifras que no están en el documento.' }] } }) });
  await generar(p);
  assert.match(p.el('avisos').textContent, /cifras que no están.*\(400\)/);
  assert.equal(p.el('insertar-inicio').hidden, false);
  await p.el('insertar-inicio').onclick();
  assert.deepEqual(doc.textos(), ['Utilidad S/ 400', 'Ventas S/ 1.200.', 'Gastos S/ 800.']);
  assert.equal(doc.parrafos[0].estilo, 'ListParagraph');
});

test('revisar: cada sugerencia se aplica, se comenta o se descarta; «Aplicar todas» avisa las que ya no están', async () => {
  const doc = documentoFalso(['La empresa a crecido 8 %.', 'Haber si lo aprueban.', 'Hay que revisar la la tabla.']);
  const p = panelSimulado({ doc, servidor: ok({ accion: 'revisar', sugerencias: [
    { original: 'La empresa a crecido', sugerencia: 'La empresa ha crecido', tipo: 'ortografia', motivo: '«ha» es del verbo haber.', veces: 1 },
    { original: 'Haber si', sugerencia: 'A ver si', tipo: 'gramatica', motivo: 'Expresión correcta.', veces: 1 },
    { original: 'la la tabla', sugerencia: 'la tabla', tipo: 'ortografia', motivo: 'Palabra repetida.', veces: 1 },
    { original: 'texto que ya no está', sugerencia: 'x', tipo: 'estilo', motivo: '', veces: 1 },
  ] }) });
  await generar(p);
  assert.match(p.el('resumen-revision').textContent, /4 sugerencias/);
  let t = p.tarjetas();
  assert.equal(t.length, 4);
  assert.deepEqual(Object.keys(t[0].botones), ['Aplicar', 'Comentar', 'Ver', 'Descartar']);
  assert.ok(Object.values(t[0].botones).every(b => !b.disabled), 'los botones quedan activos al terminar');
  assert.deepEqual(doc.textos()[0], 'La empresa a crecido 8 %.', 'nada cambia antes de aplicar');
  await t[0].botones.Aplicar.onclick();
  assert.equal(doc.textos()[0], 'La empresa ha crecido 8 %.');
  t = p.tarjetas();
  assert.match(t[0].texto, /Aplicada/);
  await t[1].botones.Comentar.onclick();
  assert.equal(doc.comentarios[0].sobre, 'Haber si');
  assert.match(doc.comentarios[0].texto, /Yupana · Gramática: «A ver si»/);
  assert.equal(doc.textos()[1], 'Haber si lo aprueban.', 'comentar no cambia el texto');
  await p.el('aplicar-todas').onclick();
  assert.equal(doc.textos()[2], 'Hay que revisar la tabla.');
  assert.match(p.el('status').textContent, /Apliqué 1 sugerencia\. 1 ya no estaba/);
  assert.match(p.tarjetas()[3].texto, /Ya no está en el documento/);
  assert.equal(p.el('aplicar-todas').disabled, true);
  await p.vaciar();
  assert.ok(p.eventos.some(e => e.tipo === 'sugerencia' && e.que === 'aplicar' && e.hechas === 1 && e.no_encontradas === 1));
});

test('revisar con control de cambios: la corrección queda marcada', async () => {
  const doc = documentoFalso(['Esto esta mal.']);
  const p = panelSimulado({ doc, servidor: ok({ accion: 'revisar', sugerencias: [{ original: 'esta mal', sugerencia: 'está mal', tipo: 'ortografia', motivo: 'Tilde.', veces: 1 }] }) });
  p.el('cambios').checked = true;
  await generar(p);
  await p.tarjetas()[0].botones.Aplicar.onclick();
  assert.equal(doc.textos()[0], 'Esto está mal.');
  assert.equal(doc.escrituras.at(-1).seguimiento, 'TrackAll');
  assert.equal(doc.changeTrackingMode, 'Off');
});

test('preguntar: muestra la respuesta y sus citas; «Ir a la cita» la selecciona', async () => {
  const doc = documentoFalso(['Cláusula 1. El pago se hace a 30 días.', 'Cláusula 2. Penalidad de 2 %.']);
  const p = panelSimulado({ doc, servidor: ok({ accion: 'preguntar', respuesta: 'A 30 días.', citas: ['El pago se hace a 30 días.'] }) });
  await generar(p);
  assert.equal(p.el('respuesta').textContent, 'A 30 días.');
  const cita = p.el('citas').children[0];
  assert.match(cita.textContent, /«El pago se hace a 30 días\.»/);
  await cita.children[1].onclick();
  assert.equal(doc.seleccion.p, doc.parrafos[0]);
  assert.equal(doc.parrafos[0].texto.slice(doc.seleccion.inicio, doc.seleccion.fin), 'El pago se hace a 30 días.');
});

test('un texto muy largo se recorta, se avisa al servidor y no se puede reemplazar entero', async () => {
  const doc = documentoFalso(['x'.repeat(61000)], { seleccion: [0, 0, 61000] });
  const p = panelSimulado({ doc, servidor: ok({ accion: 'reescribir', texto: 'Corto.' }) });
  await generar(p);
  assert.equal(p.pedidos[0].texto.length, 60000);
  assert.equal(p.pedidos[0].recortado, true);
  assert.equal(p.el('reemplazar').hidden, true, 'reemplazar borraría lo que no se leyó');
});

test('error del servidor: muestra ayuda, ofrece Reintentar y lo registra', async () => {
  const p = panelSimulado({ doc: documentoFalso(['Texto.']), servidor: () => ({ status: 502, json: { error: 'El proveedor respondió con HTTP 401.' } }) });
  await generar(p);
  assert.equal(p.el('status').className, 'mal');
  assert.match(p.el('status').textContent, /HTTP 401.*Revisa la key/);
  assert.equal(p.el('reintentar').hidden, false);
  assert.equal(p.el('generar').disabled, false);
  await p.vaciar();
  assert.ok(p.eventos.some(e => e.tipo === 'accion' && e.ok === false && e.nivel === 'error'));
});

test('Word sin WordApi 1.3: avisa y deja copiar, pero no insertar; sin 1.4 no hay comentarios ni control de cambios', async () => {
  const p = panelSimulado({ doc: documentoFalso(['Texto.']), api13: false, api14: false, servidor: ok({ accion: 'redactar', bloques: [{ tipo: 'parrafo', texto: 'Hola.' }] }), portapapeles: [] });
  assert.equal(p.el('aviso-api').hidden, false);
  assert.equal(p.el('cambios').disabled, true);
  await generar(p);
  assert.equal(p.el('insertar').disabled, true);
  await p.el('copiar').onclick();
  assert.match(p.el('status').textContent, /Copiado/);
  const q = panelSimulado({ doc: documentoFalso(['Esto esta.']), api14: false, servidor: ok({ accion: 'revisar', sugerencias: [{ original: 'esta', sugerencia: 'está', tipo: 'ortografia', veces: 1 }] }) });
  await generar(q);
  assert.equal(q.tarjetas()[0].botones.Comentar.disabled, true);
  assert.equal(q.tarjetas()[0].botones.Aplicar.disabled, false);
  assert.equal(q.el('comentar-todas').disabled, true);
});

test('cada elemento que usa panel.js existe en panel.html, con su etiqueta', async () => {
  const fs = await import('node:fs');
  const js = fs.readFileSync(new URL('../panel.js', import.meta.url), 'utf8');
  const html = fs.readFileSync(new URL('../panel.html', import.meta.url), 'utf8');
  const ids = new Set([...js.matchAll(/el\('([\w-]+)'\)/g)].map(m => m[1]));
  assert.ok(ids.size > 25);
  for (const id of ids) assert.match(html, new RegExp(`id="${id}"`), id);
  for (const id of ['pedido', 'borrador']) assert.match(html, new RegExp(`for="${id}"`), 'etiqueta de ' + id);
  assert.doesNotMatch(html, /<select/, 'se pide con palabras, sin desplegables');
  assert.doesNotMatch(html + js, /GLM para|Asistente GLM/, 'el nombre visible es Yupana');
});
