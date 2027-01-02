// Pruebas del servidor de Yupana para Word sin Word ni modelo: rutas, seguridad, acciones, reintentos,
// configuración y bitácora.
import test from 'node:test';
import assert from 'node:assert/strict';
import http from 'node:http';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { createHandler, getConfig, cargarEntorno, mismoOrigen, ORIGEN } from '../server.mjs';

const CFG = getConfig({ LLM_BASE_URL: 'https://prov.test/v1', LLM_MODEL: 'glm-prueba', LLM_API_KEY: 'k-secreta' });
const respuesta = (content, extra = {}) => ({ choices: [{ message: { content: typeof content === 'string' ? content : JSON.stringify(content) }, finish_reason: 'stop' }], usage: { prompt_tokens: 100, completion_tokens: 30 }, ...extra });

// Proveedor simulado: devuelve las respuestas en orden y guarda cada llamada.
function proveedor(...respuestas) {
  const llamadas = [];
  const f = async (url, init) => {
    llamadas.push({ url, init, cuerpo: JSON.parse(init.body) });
    const r = respuestas.length > 1 ? respuestas.shift() : respuestas[0];
    const status = r.status || 200;
    return { ok: status < 400, status, json: async () => r.json ?? r };
  };
  f.llamadas = llamadas;
  return f;
}
async function servidor(cfg, fetchImpl) {
  const handler = createHandler(cfg, fetchImpl);
  const s = await new Promise(ok => { const x = http.createServer(handler); x.listen(0, '127.0.0.1', () => ok(x)); });
  const pedir = (ruta, { method = 'GET', headers = {}, body } = {}) => new Promise((ok, mal) => {
    const req = http.request({ host: '127.0.0.1', port: s.address().port, path: ruta, method, headers: { host: 'localhost:3012', ...headers } }, res => {
      let d = ''; res.setEncoding('utf8'); res.on('data', c => d += c);
      res.on('end', () => ok({ status: res.statusCode, texto: d, tipo: res.headers['content-type'], json: (() => { try { return JSON.parse(d); } catch { return null; } })() }));
    });
    req.on('error', mal); if (body) req.write(typeof body === 'string' ? body : JSON.stringify(body)); req.end();
  });
  const accion = cuerpo => pedir('/api/accion', { method: 'POST', headers: { origin: ORIGEN, 'content-type': 'application/json' }, body: cuerpo });
  return { pedir, accion, bit: handler.bitacora, cerrar: () => s.close() };
}

test('sirve el panel y los íconos aunque Office agregue ?_host_Info, y bloquea lo demás', async () => {
  const x = await servidor(CFG, proveedor({}));
  try {
    const panel = await x.pedir('/?_host_Info=Word$Win32$16.01$es-ES$$$$0');
    assert.equal(panel.status, 200); assert.match(panel.texto, /Yupana para Word/);
    assert.equal((await x.pedir('/panel.js')).status, 200);
    const icono = await x.pedir('/icono-32.png');
    assert.equal(icono.status, 200); assert.equal(icono.tipo, 'image/png');
    assert.equal((await x.pedir('/icono.svg')).tipo, 'image/svg+xml');
    assert.equal((await x.pedir('/otra')).status, 403);
    assert.equal((await x.pedir('/.env')).status, 403);
    assert.equal((await x.pedir('/api/salud', { headers: { origin: 'https://otra-pagina.com' } })).status, 403);
    assert.equal((await x.pedir('/api/salud', { headers: { host: 'evil.com:3012' } })).status, 403);
    assert.equal((await x.pedir('/api/salud', { headers: { 'sec-fetch-site': 'cross-site' } })).status, 403);
    assert.equal((await x.pedir('/api/accion', { method: 'POST', body: { accion: 'redactar', pedido: 'x' } })).status, 403, 'la acción exige el origen del panel');
    assert.ok(x.bit.consultar({ tipo: 'bloqueado' }).length >= 4);
  } finally { x.cerrar(); }
});

test('el manifiesto apunta al puerto 3012 y a archivos que el servidor sirve', () => {
  const m = fs.readFileSync(new URL('../manifest.xml', import.meta.url), 'utf8');
  assert.match(m, /<Host Name="Document"\/>/);
  const urls = [...m.matchAll(/https:\/\/localhost:(\d+)(\/[^"]*)/g)];
  assert.ok(urls.length >= 5);
  for (const [, puerto, ruta] of urls) {
    assert.equal(puerto, '3012');
    assert.ok(['/', '/icono-16.png', '/icono-32.png', '/icono-64.png', '/icono-80.png'].includes(ruta.split('?')[0]), ruta);
  }
  assert.doesNotMatch(m, /GLM para|Asistente GLM/, 'el nombre visible es Yupana');
});

test('mismoOrigen: acepta el panel y rechaza otros hosts u orígenes', () => {
  assert.equal(mismoOrigen({ host: 'localhost:3012' }), true);
  assert.equal(mismoOrigen({ host: 'localhost:3012', origin: ORIGEN, 'sec-fetch-site': 'same-origin' }), true);
  assert.equal(mismoOrigen({ host: 'localhost:3011' }), false);
  assert.equal(mismoOrigen({ host: 'localhost:3012', origin: 'https://localhost:3011' }), false);
});

test('/api/salud informa versión, modelo y si hay key, sin mostrar la key', async () => {
  const x = await servidor(CFG, proveedor({}));
  try {
    const r = await x.pedir('/api/salud');
    assert.equal(r.json.app, 'glm-word'); assert.equal(r.json.modelo, 'glm-prueba'); assert.equal(r.json.key, true); assert.equal(r.json.proveedor, 'prov.test');
    assert.ok(!r.texto.includes('k-secreta'));
  } finally { x.cerrar(); }
});

test('redactar: llama al proveedor con el pedido y devuelve bloques; la bitácora no guarda el texto', async () => {
  const prov = proveedor(respuesta({ bloques: [{ tipo: 'titulo', texto: 'Conclusiones' }, { tipo: 'parrafo', texto: 'Las ventas llegaron a S/ 4,8 millones, 6 % más.' }] }));
  const x = await servidor(CFG, prov);
  try {
    const r = await x.accion({ accion: 'redactar', pedido: 'Conclusiones: ventas S/ 4,8 millones (+6 %).', contexto: 'Informe confidencial de Acme' });
    assert.equal(r.status, 200);
    assert.deepEqual(r.json.bloques.map(b => b.tipo), ['titulo', 'parrafo']);
    assert.deepEqual(r.json.avisos, []);
    const { url, init, cuerpo } = prov.llamadas[0];
    assert.equal(url, 'https://prov.test/v1/chat/completions');
    assert.equal(init.headers.Authorization, 'Bearer k-secreta');
    assert.equal(cuerpo.model, 'glm-prueba'); assert.equal(cuerpo.max_tokens, 8192);
    assert.match(cuerpo.messages[1].content, /Informe confidencial de Acme/);
    const ev = x.bit.consultar({ tipo: 'llamada_modelo' })[0];
    assert.equal(ev.ok, true); assert.equal(ev.accion, 'redactar'); assert.equal(ev.tokens_entrada, 100);
    const todo = JSON.stringify(x.bit.consultar());
    assert.ok(!todo.includes('k-secreta')); assert.ok(!todo.includes('Acme'), 'sin texto del documento con el nivel info');
  } finally { x.cerrar(); }
});

test('un fallo de conexión que repite la key no la deja en la bitácora', async () => {
  const KEY = 'k-marcador-secreto-777';
  const falla = async () => { throw new Error('connect ECONNREFUSED con Authorization: Bearer ' + KEY); };
  const x = await servidor({ ...CFG, apiKey: KEY, esperar: async () => {} }, falla);
  try {
    const r = await x.accion({ accion: 'redactar', pedido: 'Un párrafo' });
    assert.equal(r.status, 502);
    assert.ok(!r.texto.includes(KEY), 'la key no llega al panel');
    const todo = JSON.stringify(x.bit.consultar());
    assert.ok(todo.includes('ECONNREFUSED'), 'el diagnóstico útil sigue en la bitácora');
    assert.ok(!todo.includes(KEY), 'la key no llega a la bitácora: ' + todo);
  } finally { x.cerrar(); }
});

test('el reintento ante 503 libera la respuesta anterior y el segundo intento responde', async () => {
  let liberada = false, n = 0;
  const f = async () => {
    n++;
    if (n === 1) return { ok: false, status: 503, headers: new Headers(), body: { cancel: async () => { liberada = true; } }, json: async () => ({}) };
    return { ok: true, status: 200, json: async () => respuesta({ bloques: [{ tipo: 'parrafo', texto: 'Listo.' }] }) };
  };
  const x = await servidor({ ...CFG, esperar: async () => {} }, f);
  try {
    const r = await x.accion({ accion: 'redactar', pedido: 'Un párrafo' });
    assert.equal(r.status, 200);
    assert.equal(n, 2);
    assert.ok(liberada, 'el cuerpo del 503 se liberó antes de reintentar');
    assert.equal(x.bit.consultar({ tipo: 'reintento_proveedor' }).length, 1);
  } finally { x.cerrar(); }
});

test('reescribir: si pierde una cifra reintenta con una nota; si la recupera no hay avisos', async () => {
  const prov = proveedor(respuesta({ texto: 'Las ventas crecieron con fuerza.' }), respuesta({ texto: 'Las ventas crecieron 8 % y llegaron a S/ 1,2 millones.' }));
  const x = await servidor(CFG, prov);
  try {
    const r = await x.accion({ accion: 'reescribir', tono: 'ejecutivo', texto: 'Las ventas subieron un 8 % hasta S/ 1,2 millones.' });
    assert.equal(r.status, 200);
    assert.equal(r.json.texto, 'Las ventas crecieron 8 % y llegaron a S/ 1,2 millones.');
    assert.deepEqual(r.json.avisos, []);
    assert.equal(prov.llamadas.length, 2);
    assert.match(prov.llamadas[1].cuerpo.messages[0].content, /Omitiste o cambiaste estas cifras del original: 8; 1,2 millones/);
    assert.match(prov.llamadas[0].cuerpo.messages[1].content, /ejecutivo|primero la conclusión/);
  } finally { x.cerrar(); }
});

test('reescribir: si el reintento tampoco conserva las cifras, entrega el borrador con el aviso', async () => {
  const prov = proveedor(respuesta({ texto: 'Las ventas crecieron con fuerza.' }));
  const x = await servidor(CFG, prov);
  try {
    const r = await x.accion({ accion: 'reescribir', texto: 'Las ventas subieron 8 %.' });
    assert.equal(r.status, 200);
    assert.equal(r.json.avisos[0].tipo, 'cifras_perdidas');
    assert.deepEqual(r.json.avisos[0].cifras, ['8']);
    assert.equal(prov.llamadas.length, 2);
  } finally { x.cerrar(); }
});

test('respuesta sin JSON: reintenta y, si sigue mal, explica el error sin filtrar el texto del modelo', async () => {
  const bien = respuesta({ bloques: [{ tipo: 'vineta', texto: 'Cierre de caja conciliado' }] });
  const x = await servidor(CFG, proveedor(respuesta('Claro, aquí tienes tu resumen: ...'), bien));
  try {
    const r = await x.accion({ accion: 'resumir', texto: 'Se concilió el cierre de caja.' });
    assert.equal(r.status, 200); assert.equal(r.json.bloques[0].texto, 'Cierre de caja conciliado');
    assert.deepEqual(x.bit.consultar({ tipo: 'llamada_modelo' }).map(e => [e.intento, e.ok, e.regla]), [[1, false, 'json'], [2, true, undefined]]);
  } finally { x.cerrar(); }
  const y = await servidor(CFG, proveedor(respuesta('no es json')));
  try {
    const r = await y.accion({ accion: 'resumir', texto: 'Texto.' });
    assert.equal(r.status, 502); assert.match(r.json.error, /formato esperado/); assert.equal(r.json.regla, 'json');
  } finally { y.cerrar(); }
});

test('revisar: si ninguna sugerencia coincide con el texto dos veces, lo explica', async () => {
  const x = await servidor(CFG, proveedor(respuesta({ sugerencias: [{ original: 'texto inventado', sugerencia: 'otro' }] })));
  try {
    const r = await x.accion({ accion: 'revisar', texto: 'Un texto real.' });
    assert.equal(r.status, 502); assert.match(r.json.error, /no coinciden con el texto/);
  } finally { x.cerrar(); }
});

test('respuesta cortada por largo: el reintento pide el doble de salida', async () => {
  const prov = proveedor(respuesta('{"texto":"Las ve', { choices: [{ message: { content: '{"texto":"Las ve' }, finish_reason: 'length' }] }), respuesta({ texto: 'Las ventas subieron.' }));
  const x = await servidor(CFG, prov);
  try {
    const r = await x.accion({ accion: 'reescribir', texto: 'Las ventas subieron.' });
    assert.equal(r.status, 200);
    assert.deepEqual(prov.llamadas.map(l => l.cuerpo.max_tokens), [8192, 16384]);
  } finally { x.cerrar(); }
});

test('errores del proveedor: HTTP 401 se informa tal cual y sin reintento', async () => {
  const prov = proveedor({ status: 401, json: { error: 'x' } });
  const x = await servidor(CFG, prov);
  try {
    const r = await x.accion({ accion: 'redactar', pedido: 'hola' });
    assert.equal(r.status, 502); assert.match(r.json.error, /HTTP 401/);
    assert.equal(prov.llamadas.length, 1);
    assert.equal(x.bit.consultar({ nivel: 'error' })[0].status, 401);
  } finally { x.cerrar(); }
});

test('errores del proveedor: 429 y 5xx se reintentan con espera y el pedido sigue', async () => {
  const esperas = [];
  const prov = proveedor({ status: 429, json: { error: 'rate' } }, { status: 503, json: { error: 'caído' } }, respuesta({ bloques: [{ tipo: 'parrafo', texto: 'Listo.' }] }));
  const x = await servidor({ ...CFG, esperar: async ms => { esperas.push(ms); } }, prov);
  try {
    const r = await x.accion({ accion: 'redactar', pedido: 'hola' });
    assert.equal(r.status, 200);
    assert.equal(r.json.bloques[0].texto, 'Listo.');
    assert.equal(prov.llamadas.length, 3);
    assert.deepEqual(esperas, [1000, 3000]);
    assert.equal(x.bit.consultar({ tipo: 'reintento_proveedor' }).length, 2);
  } finally { x.cerrar(); }
});

test('errores del proveedor: respeta Retry-After (hasta 20 s) y se rinde tras tres intentos', async () => {
  const { pedirConReintento } = await import('../server.mjs');
  const esperas = [];
  let n = 0;
  const r = await pedirConReintento(async () => { n++; return { status: 429, headers: { get: h => h === 'retry-after' ? '90' : null } }; }, { esperar: async ms => { esperas.push(ms); } });
  assert.equal(r.status, 429); assert.equal(n, 3); assert.deepEqual(esperas, [20000, 20000]);
  n = 0;
  await assert.rejects(pedirConReintento(async () => { n++; const e = Error('fetch failed'); throw e; }, { esperar: async () => {} }), /fetch failed/);
  assert.equal(n, 3);
  n = 0;
  await assert.rejects(pedirConReintento(async () => { n++; const e = Error('se acabó el tiempo'); e.name = 'TimeoutError'; throw e; }, { esperar: async () => {} }));
  assert.equal(n, 1, 'un tiempo de espera agotado no se repite');
});

test('solicitudes inválidas, sin configuración o demasiado grandes se rechazan con un mensaje útil', async () => {
  const x = await servidor(CFG, proveedor({}));
  try {
    assert.match((await x.accion({ accion: 'borrar-todo' })).json.error, /Acción desconocida/);
    assert.match((await x.accion({ accion: 'resumir', texto: '   ' })).json.error, /selecciona una parte/);
    assert.match((await x.accion({ accion: 'preguntar', texto: 'Doc' })).json.error, /pregunta/);
    assert.equal((await x.pedir('/api/accion', { method: 'POST', headers: { origin: ORIGEN }, body: '{mal' })).status, 400);
    assert.equal((await x.accion({ accion: 'resumir', texto: 'x'.repeat(310000) })).status, 413);
    assert.match((await x.accion({ accion: 'resumir', texto: 'x'.repeat(70000) })).json.error, /60/);
  } finally { x.cerrar(); }
  const y = await servidor(getConfig({}), proveedor({}));
  try {
    const r = await y.accion({ accion: 'redactar', pedido: 'hola' });
    assert.equal(r.status, 500); assert.match(r.json.error, /LLM_API_KEY/);
  } finally { y.cerrar(); }
});

test('configuración: usa el .env de glm-excel (carpeta hermana o carpeta de arriba) si aquí no hay key', () => {
  const base = fs.mkdtempSync(path.join(os.tmpdir(), 'yupana-word-'));
  // Carpetas hermanas: glm-excel/ y glm-word/
  fs.mkdirSync(path.join(base, 'glm-excel')); fs.mkdirSync(path.join(base, 'glm-word'));
  fs.writeFileSync(path.join(base, 'glm-excel', '.env'), 'LLM_API_KEY=k-excel\nLLM_MODEL=glm-5.4\n');
  let env = cargarEntorno({ raiz: path.join(base, 'glm-word'), entorno: {} });
  assert.equal(env.LLM_API_KEY, 'k-excel'); assert.equal(env.LLM_BASE_URL, 'https://api.z.ai/api/paas/v4'); assert.equal(env.fuenteKey, 'glm-excel');
  // Dentro de glm-excel: glm-excel/word/
  const dentro = path.join(base, 'dentro');
  fs.mkdirSync(path.join(dentro, 'word'), { recursive: true });
  fs.writeFileSync(path.join(dentro, 'package.json'), JSON.stringify({ name: 'glm-excel' }));
  fs.writeFileSync(path.join(dentro, '.env'), 'LLM_API_KEY=k-dentro\nLLM_BASE_URL=http://localhost:11434/v1\nLLM_MODEL=qwen2.5:14b\n');
  env = cargarEntorno({ raiz: path.join(dentro, 'word'), entorno: {} });
  assert.equal(env.LLM_API_KEY, 'k-dentro'); assert.equal(env.LLM_MODEL, 'qwen2.5:14b');
  // El .env propio manda, y la carpeta de arriba solo cuenta si es glm-excel.
  fs.writeFileSync(path.join(dentro, 'word', '.env'), 'LLM_API_KEY=k-propia\n');
  env = cargarEntorno({ raiz: path.join(dentro, 'word'), entorno: {} });
  assert.equal(env.LLM_API_KEY, 'k-propia'); assert.equal(env.fuenteKey, 'propio');
  const otra = path.join(base, 'otra', 'word');
  fs.mkdirSync(otra, { recursive: true });
  fs.writeFileSync(path.join(base, 'otra', '.env'), 'LLM_API_KEY=k-ajena\n');
  assert.equal(cargarEntorno({ raiz: otra, entorno: {} }).LLM_API_KEY, undefined);
});

test('bitácora: el panel manda eventos; se guardan en JSONL sin secretos y sin textos salvo en debug', async () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'glm-word-logs-'));
  const x = await servidor({ ...CFG, logsDir: dir }, proveedor({}));
  try {
    const r = await x.pedir('/api/log', { method: 'POST', body: { eventos: [{ tipo: 'accion', ok: true, texto: 'contrato privado', api_key: 'k' }, { sin: 'tipo' }] } });
    assert.equal(r.json.registrados, 1);
    const archivo = fs.readdirSync(dir).find(f => f.startsWith('glm-word-'));
    const linea = fs.readFileSync(path.join(dir, archivo), 'utf8');
    assert.match(linea, /"origen":"panel"/);
    assert.ok(!linea.includes('contrato privado')); assert.ok(!linea.includes('api_key'));
  } finally { x.cerrar(); }
});

test('resumen de logs: cuenta acciones, reintentos, avisos y errores', async () => {
  const { resumir } = await import('../scripts/resumen-logs.mjs');
  const r = resumir([
    { tipo: 'accion', accion: 'resumir', ok: true, ms: 1000 }, { tipo: 'accion', accion: 'resumir', ok: false, nivel: 'error', error: 'HTTP 401', ms: 200 },
    { tipo: 'accion', accion: 'resumir', ok: false, cancelado: true },
    { tipo: 'llamada_modelo', accion: 'reescribir', intento: 1, ok: true, avisos: ['cifras_perdidas'], ms: 900 },
    { tipo: 'llamada_modelo', accion: 'reescribir', intento: 2, ok: false, regla: 'json', ms: 800 },
    { tipo: 'sugerencia', que: 'aplicar', ok: true },
  ]);
  assert.deepEqual(r.acciones.resumir, { n: 2, ok: 1, ms_promedio: 600 });
  assert.equal(r.modelo['reescribir (reintento)'].n, 1);
  assert.deepEqual(r.avisos, { cifras_perdidas: 1, 'regla:json': 1 });
  assert.equal(r.escrituras['sugerencia:aplicar'].ok, 1);
  assert.deepEqual(r.errores, ['1× accion: HTTP 401']);
});

test('un finish_reason inventado por el proveedor no llega a la bitácora', async () => {
  const x = await servidor(CFG, proveedor(respuesta({ bloques: [{ tipo: 'parrafo', texto: 'Listo.' }] }, { choices: [{ message: { content: JSON.stringify({ bloques: [{ tipo: 'parrafo', texto: 'Listo.' }] }) }, finish_reason: 'marcador-confidencial-fin' }] })));
  try {
    assert.equal((await x.accion({ accion: 'redactar', pedido: 'Un párrafo' })).status, 200);
    const todo = JSON.stringify(x.bit.consultar());
    assert.ok(!todo.includes('marcador-confidencial-fin') && todo.includes('"fin":"otro"'), todo);
  } finally { x.cerrar(); }
});
