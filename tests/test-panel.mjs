// Pruebas del panel (panel.js) con Word y servidor simulados: qué se lee, qué se pide y qué se escribe.
import test from 'node:test';
import assert from 'node:assert/strict';
import { panelSimulado, documentoFalso } from './word-falso.mjs';

const ok = json => () => ({ status: 200, json: { avisos: [], ...json } });
function elegir(p, accion, alcance) {
  p.el('accion').value = accion;
  p.el('accion').onchange();
  if (alcance) p.el('alcance').value = alcance;
}
async function generar(p) { await p.el('generar').onclick(); await p.vaciar(); }

test('al abrir: muestra el modelo, registra la versión de Word y empieza en Redactar sin contexto', async () => {
  const p = panelSimulado({ servidor: ok({}) });
  await p.vaciar();
  assert.equal(p.el('estado').textContent, 'glm-prueba · api.prueba');
  assert.equal(p.el('aviso-api').hidden, true);
  assert.equal(p.el('alcance').value, 'ninguno');
  assert.equal(p.el('bloque-tono').hidden, true);
  const ev = p.eventos.find(e => e.tipo === 'panel_abierto');
  assert.equal(ev.word_api_1_3, true); assert.equal(ev.word_api_1_4, true);
});

test('redactar: pide con el pedido, muestra el borrador editable y solo escribe al insertar, con estilos de Word', async () => {
  const doc = documentoFalso(['Informe de cierre', 'Texto previo.'], { seleccion: [0, 0, 0] });
  const p = panelSimulado({ doc, servidor: ok({ accion: 'redactar', bloques: [
    { tipo: 'titulo', texto: 'Conclusiones' }, { tipo: 'parrafo', texto: 'Ventas de S/ 4,8 millones.' }, { tipo: 'vineta', texto: 'Margen de 31 %' }] }) });
  await p.el('generar').onclick();
  assert.match(p.el('status').textContent, /Escribe qué quieres/);
  assert.equal(p.pedidos.length, 0);
  p.el('pedido').value = 'Conclusiones del cierre 2026';
  await generar(p);
  assert.deepEqual(p.pedidos[0], { accion: 'redactar', texto: '', contexto: '', pedido: 'Conclusiones del cierre 2026', tono: 'formal', formato: 'vinetas' });
  assert.equal(p.el('borrador').value, '# Conclusiones\nVentas de S/ 4,8 millones.\n- Margen de 31 %');
  assert.equal(p.el('vista-texto').hidden, false);
  assert.equal(p.el('reemplazar').hidden, true);
  assert.deepEqual(doc.textos(), ['Informe de cierre', 'Texto previo.'], 'nada se escribe antes de revisar');
  p.el('borrador').value += '\n## Próximos pasos';
  await p.el('insertar').onclick();
  assert.deepEqual(doc.textos(), ['Informe de cierre', 'Conclusiones', 'Ventas de S/ 4,8 millones.', 'Margen de 31 %', 'Próximos pasos', 'Texto previo.']);
  assert.deepEqual(doc.parrafos.slice(1, 5).map(x => x.estilo), ['Heading1', 'Normal', 'ListBullet', 'Heading2']);
  assert.match(p.el('status').textContent, /después del cursor/);
  await p.vaciar();
  assert.ok(p.eventos.some(e => e.tipo === 'insertar' && e.ok && e.bloques === 4));
});

test('redactar con el documento como contexto manda el texto como contexto, no como texto a cambiar', async () => {
  const doc = documentoFalso(['Primera parte.', 'Segunda parte.']);
  const p = panelSimulado({ doc, servidor: ok({ bloques: [{ tipo: 'parrafo', texto: 'Listo.' }] }) });
  p.el('alcance').value = 'documento';
  p.el('pedido').value = 'Un cierre';
  await generar(p);
  assert.equal(p.pedidos[0].contexto, 'Primera parte.\nSegunda parte.');
  assert.equal(p.pedidos[0].texto, '');
});

test('reescribir la selección con control de cambios: reemplaza solo la selección y deja el modo como estaba', async () => {
  const doc = documentoFalso(['Título', 'Las ventas subieron un 8 % y eso es bueno. Fin.'], { seleccion: [1, 0, 42] });
  const p = panelSimulado({ doc, servidor: ok({ accion: 'reescribir', texto: 'Las ventas crecieron 8 %, una buena señal.' }) });
  elegir(p, 'reescribir', 'seleccion');
  p.el('tono').value = 'ejecutivo';
  p.el('cambios').checked = true;
  await generar(p);
  assert.equal(p.pedidos[0].texto, 'Las ventas subieron un 8 % y eso es bueno.');
  assert.equal(p.pedidos[0].tono, 'ejecutivo');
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
  const p = panelSimulado({ doc, servidor: ok({ texto: 'Texto nuevo.' }) });
  elegir(p, 'reescribir', 'seleccion');
  await generar(p);
  doc.seleccion = { p: doc.parrafos[1], inicio: 0, fin: 13 };
  await p.el('reemplazar').onclick();
  assert.deepEqual(doc.textos(), ['Texto original aquí.', 'Otro párrafo.']);
  assert.match(p.el('status').textContent, /La selección cambió/);
  assert.equal(p.el('status').className, 'mal');
});

test('reescribir todo el documento no ofrece reemplazar: se inserta al final como versión nueva', async () => {
  const doc = documentoFalso(['Uno.', 'Dos.']);
  const p = panelSimulado({ doc, servidor: ok({ texto: 'Uno bien.\nDos bien.' }) });
  elegir(p, 'reescribir', 'documento');
  await generar(p);
  assert.equal(p.el('reemplazar').hidden, true);
  assert.equal(p.el('insertar').hidden, true);
  assert.equal(p.el('insertar-final').hidden, false);
  await p.el('insertar-final').onclick();
  assert.deepEqual(doc.textos(), ['Uno.', 'Dos.', 'Uno bien.', 'Dos bien.']);
});

test('resumir: los avisos del servidor se muestran y el resumen se puede insertar al inicio', async () => {
  const doc = documentoFalso(['Ventas S/ 1.200.', 'Gastos S/ 800.']);
  const p = panelSimulado({ doc, servidor: () => ({ status: 200, json: { bloques: [{ tipo: 'vineta', texto: 'Utilidad S/ 400' }],
    avisos: [{ tipo: 'cifras_nuevas', cifras: ['400'], mensaje: 'Aparecen cifras que no están en el documento.' }] } }) });
  elegir(p, 'resumir', 'documento');
  p.el('formato').value = 'ejecutivo';
  await generar(p);
  assert.equal(p.pedidos[0].formato, 'ejecutivo');
  assert.match(p.el('avisos').textContent, /cifras que no están.*\(400\)/);
  assert.equal(p.el('insertar-inicio').hidden, false);
  await p.el('insertar-inicio').onclick();
  assert.deepEqual(doc.textos(), ['Utilidad S/ 400', 'Ventas S/ 1.200.', 'Gastos S/ 800.']);
  assert.equal(doc.parrafos[0].estilo, 'ListBullet');
});

test('revisar: cada sugerencia se aplica, se comenta o se descarta; «Aplicar todas» avisa las que ya no están', async () => {
  const doc = documentoFalso(['La empresa a crecido 8 %.', 'Haber si lo aprueban.', 'Hay que revisar la la tabla.']);
  const p = panelSimulado({ doc, servidor: ok({ sugerencias: [
    { original: 'La empresa a crecido', sugerencia: 'La empresa ha crecido', tipo: 'ortografia', motivo: '«ha» es del verbo haber.', veces: 1 },
    { original: 'Haber si', sugerencia: 'A ver si', tipo: 'gramatica', motivo: 'Expresión correcta.', veces: 1 },
    { original: 'la la tabla', sugerencia: 'la tabla', tipo: 'ortografia', motivo: 'Palabra repetida.', veces: 1 },
    { original: 'texto que ya no está', sugerencia: 'x', tipo: 'estilo', motivo: '', veces: 1 },
  ] }) });
  elegir(p, 'revisar', 'documento');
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
  const p = panelSimulado({ doc, servidor: ok({ sugerencias: [{ original: 'esta mal', sugerencia: 'está mal', tipo: 'ortografia', motivo: 'Tilde.', veces: 1 }] }) });
  elegir(p, 'revisar', 'documento');
  p.el('cambios').checked = true;
  await generar(p);
  await p.tarjetas()[0].botones.Aplicar.onclick();
  assert.equal(doc.textos()[0], 'Esto está mal.');
  assert.equal(doc.escrituras.at(-1).seguimiento, 'TrackAll');
  assert.equal(doc.changeTrackingMode, 'Off');
});

test('preguntar: muestra la respuesta y sus citas; «Ir a la cita» la selecciona', async () => {
  const doc = documentoFalso(['Cláusula 1. El pago se hace a 30 días.', 'Cláusula 2. Penalidad de 2 %.']);
  const p = panelSimulado({ doc, servidor: ok({ respuesta: 'A 30 días.', citas: ['El pago se hace a 30 días.'] }) });
  elegir(p, 'preguntar', 'documento');
  p.el('pedido').value = '¿Cuál es el plazo de pago?';
  await generar(p);
  assert.equal(p.el('respuesta').textContent, 'A 30 días.');
  const cita = p.el('citas').children[0];
  assert.match(cita.textContent, /«El pago se hace a 30 días\.»/);
  await cita.children[1].onclick();
  assert.equal(doc.seleccion.p, doc.parrafos[0]);
  assert.equal(doc.parrafos[0].texto.slice(doc.seleccion.inicio, doc.seleccion.fin), 'El pago se hace a 30 días.');
});

test('sin selección pide seleccionar; un texto muy largo se rechaza; en ninguno de los dos se llama al servidor', async () => {
  const p = panelSimulado({ doc: documentoFalso(['Algo.']), servidor: ok({}) });
  elegir(p, 'resumir', 'seleccion');
  await generar(p);
  assert.match(p.el('status').textContent, /Selecciona el texto/);
  const largo = panelSimulado({ doc: documentoFalso(['x'.repeat(61000)]), servidor: ok({}) });
  elegir(largo, 'revisar', 'documento');
  await generar(largo);
  assert.match(largo.el('status').textContent, /límite es 60/);
  assert.equal(p.pedidos.length + largo.pedidos.length, 0);
});

test('error del servidor: muestra ayuda, ofrece Reintentar y lo registra', async () => {
  const p = panelSimulado({ doc: documentoFalso(['Texto.']), servidor: () => ({ status: 502, json: { error: 'El proveedor respondió con HTTP 401.' } }) });
  elegir(p, 'resumir', 'documento');
  await generar(p);
  assert.equal(p.el('status').className, 'mal');
  assert.match(p.el('status').textContent, /HTTP 401.*LLM_API_KEY/);
  assert.equal(p.el('reintentar').hidden, false);
  assert.equal(p.el('generar').disabled, false);
  await p.vaciar();
  assert.ok(p.eventos.some(e => e.tipo === 'accion' && e.ok === false && e.nivel === 'error'));
});

test('Word sin WordApi 1.3: avisa y deja copiar, pero no insertar; sin 1.4 no hay comentarios ni control de cambios', async () => {
  const p = panelSimulado({ doc: documentoFalso(['Texto.']), api13: false, api14: false, servidor: ok({ bloques: [{ tipo: 'parrafo', texto: 'Hola.' }] }), portapapeles: [] });
  assert.equal(p.el('aviso-api').hidden, false);
  assert.equal(p.el('cambios').disabled, true);
  p.el('pedido').value = 'Saludo';
  await generar(p);
  assert.equal(p.el('insertar').disabled, true);
  await p.el('copiar').onclick();
  assert.match(p.el('status').textContent, /Copiado/);
  const q = panelSimulado({ doc: documentoFalso(['Esto esta.']), api14: false, servidor: ok({ sugerencias: [{ original: 'esta', sugerencia: 'está', tipo: 'ortografia', veces: 1 }] }) });
  elegir(q, 'revisar', 'documento');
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
  assert.ok(ids.size > 30);
  for (const id of ids) assert.match(html, new RegExp(`id="${id}"`), id);
  for (const id of ['accion', 'alcance', 'tono', 'formato', 'pedido', 'borrador']) assert.match(html, new RegExp(`for="${id}"`), 'etiqueta de ' + id);
  assert.doesNotMatch(html + js, /GLM para|Asistente GLM/, 'el nombre visible es Yupana');
});

test('redactar envía el perfil seleccionado y resumir oculta el selector', async () => {
  const p = panelSimulado({ servidor: ok({ accion: 'redactar', bloques: [{ tipo: 'parrafo', texto: 'Pendiente' }] }) });
  await p.vaciar();
  p.el('perfil').value = 'credito';
  p.el('pedido').value = 'Preparar un memo para el comité';
  await generar(p);
  assert.equal(p.pedidos[0].perfil, 'credito');
  elegir(p, 'resumir');
  assert.equal(p.el('bloque-perfil').hidden, true);
});
