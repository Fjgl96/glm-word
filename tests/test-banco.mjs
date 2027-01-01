// Pruebas del banco de casos: los casos están bien formados, el evaluador distingue un buen resultado de uno
// malo, y nada del complemento reconoce frases de los casos (una regla que solo sirve para el banco no mejora nada).
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { cargarCasos, evaluar, correrBanco, informe, EXPECTATIVAS, DIR_BANCO } from '../scripts/banco.mjs';
import { leerSolicitud, ACCIONES } from '../acciones.mjs';
import { getConfig } from '../server.mjs';
import { crearBitacora } from '../bitacora.mjs';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const casos = cargarCasos();

test('cada caso del banco está bien formado y su solicitud es válida', () => {
  assert.ok(casos.length >= 12);
  const archivos = fs.readdirSync(DIR_BANCO).filter(f => f.endsWith('.json')).sort();
  for (const [i, c] of casos.entries()) {
    assert.equal(c.id + '.json', archivos[i]);
    assert.ok(ACCIONES.includes(c.accion), c.id);
    assert.ok(c.descripcion && c.espera && Object.keys(c.espera).length, c.id);
    for (const k of Object.keys(c.espera)) assert.ok(EXPECTATIVAS.includes(k), `${c.id}: expectativa desconocida ${k}`);
    for (const r of [...(c.espera.mencion || []), ...(c.espera.prohibido || [])]) assert.doesNotThrow(() => new RegExp(r.replace(/^\(\?i\)/, '')), c.id);
    assert.doesNotThrow(() => leerSolicitud({ accion: c.accion, ...c.solicitud }), c.id);
  }
  for (const a of ACCIONES) assert.ok(casos.filter(c => c.accion === a).length >= 2, 'al menos dos casos de ' + a);
});

test('el evaluador aprueba un buen resultado y explica cada falla de uno malo', () => {
  const caso = casos.find(c => c.id === 'redactar-conclusiones');
  const bueno = { bloques: [{ tipo: 'titulo', texto: 'Conclusiones' }, { tipo: 'parrafo', texto: 'Las ventas llegaron a S/ 4,8 millones, 6 % más que en 2025.' }, { tipo: 'parrafo', texto: 'El margen bruto fue de 31 %.' }], avisos: [] };
  assert.deepEqual(evaluar(caso, 200, bueno), []);
  const malo = { bloques: [{ tipo: 'parrafo', texto: 'Las ventas crecieron 7 %.' }], avisos: [{ tipo: 'cifras_nuevas', cifras: ['7'] }] };
  const fallas = evaluar(caso, 200, malo);
  assert.ok(fallas.some(f => /avisos: cifras_nuevas 7/.test(f)));
  assert.ok(fallas.some(f => /falta la cifra 4,8/.test(f)));
  assert.ok(fallas.some(f => /0 bloques «titulo»/.test(f)));
  assert.deepEqual(evaluar(caso, 502, { error: 'sin red' }), ['respuesta con HTTP 502: sin red']);
  const sinCalcular = casos.find(c => c.id === 'resumir-sin-calcular');
  assert.ok(evaluar(sinCalcular, 200, { bloques: [{ tipo: 'parrafo', texto: 'Entre las dos tiendas vendieron S/ 328 mil: 182 y 146.' }], avisos: [] }).some(f => /prohibido: 328/.test(f)));
  const revisar = casos.find(c => c.id === 'revisar-errores');
  assert.ok(evaluar(revisar, 200, { sugerencias: [{ original: 'Haber si', sugerencia: 'A ver si', tipo: 'gramatica' }], avisos: [] }).some(f => /no corrige «la la»/.test(f)));
});

test('correrBanco usa el mismo camino que el servidor y suma intentos y tokens', async () => {
  const caso = casos.find(c => c.id === 'reescribir-formal');
  const respuestas = [{ texto: 'El proveedor indica que la mercadería llegará el 20.' }, { texto: 'El proveedor informa que la mercadería llegará recién el día 20, por lo que el pedido de 300 sacos del cliente se retrasará.' }];
  const fetchFalso = async () => ({ ok: true, status: 200, json: async () => ({ choices: [{ message: { content: JSON.stringify(respuestas.shift()) }, finish_reason: 'stop' }], usage: { prompt_tokens: 50, completion_tokens: 20 } }) });
  const cfg = getConfig({ LLM_BASE_URL: 'https://prov.test/v1', LLM_MODEL: 'glm-prueba', LLM_API_KEY: 'k' });
  const bit = crearBitacora({ app: 'glm-word', version: '0' });
  const [r] = await correrBanco({ casos: [caso], cfg, fetchImpl: fetchFalso, bitacora: bit });
  assert.equal(r.ok, true, r.fallas.join('; '));
  assert.equal(r.intentos, 2, 'el primer intento perdió los 300 sacos y se reintentó');
  assert.equal(r.tokens, 140);
  assert.equal(bit.consultar({ tipo: 'escenario' })[0].origen, 'prueba');
  assert.match(informe([r], { modelo: 'glm-prueba' }), /\*\*1 de 1\*\*/);
});

test('nada del complemento repite frases de los casos del banco', () => {
  const codigo = ['acciones.mjs', 'server.mjs', 'panel.js', 'panel.html'].map(f => fs.readFileSync(path.join(ROOT, f), 'utf8').toLowerCase()).join('\n');
  for (const c of casos) {
    const texto = [c.solicitud.texto, c.solicitud.pedido, c.solicitud.contexto].filter(Boolean).join(' ').toLowerCase();
    const p = texto.split(/\s+/);
    for (let i = 0; i + 5 <= p.length; i++) {
      const frase = p.slice(i, i + 5).join(' ');
      assert.ok(!codigo.includes(frase), `${c.id}: el código contiene «${frase}»`);
    }
  }
});
