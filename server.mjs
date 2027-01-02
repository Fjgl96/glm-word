// Servidor local de Yupana para Word: sirve el panel por HTTPS (puerto 3012), pide al proveedor
// OpenAI-compatible cada acción (la key queda en .env) y escribe la bitácora en logs/ (ver AGENTS.md).
import https from 'node:https';
import { readFileSync, existsSync } from 'node:fs';
import { homedir } from 'node:os';
import { join, resolve, dirname } from 'node:path';
import { fileURLToPath } from 'node:url';
import { crearBitacora } from './bitacora.mjs';
import { leerEnv, cargarEntorno as cargarEntornoCore } from './core/env-node.mjs';
import { REINTENTABLES, pedirConReintento } from './core/reintento.mjs';
import { errorDiagnostico } from './core/errores.mjs';
import { normalizarFin } from './core/proveedor.mjs';
import { atenderConfig } from './core/config-node.mjs';
import { leerSolicitud, leerTurno, mensajes, leerRespuesta, notaReintento, reintentable } from './acciones.mjs';

const ROOT = dirname(fileURLToPath(import.meta.url));
export const VERSION = JSON.parse(readFileSync(join(ROOT, 'package.json'), 'utf8')).version;
export const PUERTO = 3012;
export const ORIGEN = 'https://localhost:' + PUERTO;
const HOSTS = new Set(['localhost:' + PUERTO, '127.0.0.1:' + PUERTO]);
const ARCHIVOS = new Map([
  ['/', ['panel.html', 'text/html; charset=utf-8']],
  ['/panel.js', ['panel.js', 'text/javascript; charset=utf-8']],
  ['/panel.css', ['core/panel.css', 'text/css; charset=utf-8']],
  ['/panel-config.js', ['core/panel-config.js', 'text/javascript; charset=utf-8']],
  ['/panel-chat.js', ['core/panel-chat.js', 'text/javascript; charset=utf-8']],
  ['/icono.svg', ['img/icono.svg', 'image/svg+xml']],
  ['/icono-16.png', ['img/icono-16.png', 'image/png']],
  ['/icono-32.png', ['img/icono-32.png', 'image/png']],
  ['/icono-64.png', ['img/icono-64.png', 'image/png']],
  ['/icono-80.png', ['img/icono-80.png', 'image/png']],
]);

// Configuración: el entorno manda; luego el .env de esta carpeta; y si aquí no hay key, el de Yupana para Excel:
// ../glm-excel/.env (carpetas hermanas) o ../.env cuando esta carpeta vive dentro de glm-excel.
// Así los complementos usan la misma key sin copiarla. La key nunca sale del servidor ni va a la bitácora.
// La lógica vive en yupana-core (core/env-node.mjs), igual para las cuatro apps.
export { leerEnv };
export function cargarEntorno({ raiz = ROOT, entorno = process.env } = {}) {
  return cargarEntornoCore({ raiz, entorno, avanzado: false });
}

// Límite de salida por llamada: holgado para un documento reescrito y para modelos que razonan antes de
// responder. Se cambia con LLM_MAX_SALIDA. Si la respuesta se corta, el reintento pide el doble.
export const SALIDA = 8192;

export function getConfig(env = cargarEntorno()) {
  return {
    baseUrl: String(env.LLM_BASE_URL || '').replace(/\/+$/, ''), model: env.LLM_MODEL || '', apiKey: env.LLM_API_KEY || '',
    logsDir: env.LOGS_DIR ? resolve(ROOT, env.LOGS_DIR) : process.env.NODE_TEST_CONTEXT ? '' : join(ROOT, 'logs'),
    logNivel: env.LOG_NIVEL || 'info',
    fuenteKey: env.fuenteKey || '', keyProtegida: !!env.keyProtegida,
    sinKeyPorProveedor: !!env.sinKeyPorProveedor, urlInvalida: !!env.urlInvalida,
    salida: Math.min(Math.max(Math.trunc(Number(env.LLM_MAX_SALIDA)) || SALIDA, 1024), 65536),
    temperatura: env.LLM_TEMPERATURE === undefined || env.LLM_TEMPERATURE === '' ? undefined : Number(env.LLM_TEMPERATURE),
  };
}
const proveedor = cfg => { try { return new URL(cfg.baseUrl).host; } catch { return ''; } };

// Mismo origen: el host es este servidor y, si el navegador declara de dónde viene el pedido, es el panel.
export function mismoOrigen(h = {}) {
  if (!HOSTS.has(String(h.host || '').toLowerCase())) return false;
  if (h.origin !== undefined && h.origin !== ORIGEN) return false;
  const sitio = h['sec-fetch-site'];
  return !sitio || sitio === 'same-origin' || sitio === 'none';
}

async function leerCuerpo(req, max) {
  let input = '';
  req.setEncoding('utf8');
  for await (const chunk of req) { input += chunk; if (input.length > max) return null; }
  return input;
}

// Reintento ante límites y caídas del proveedor (429, 5xx o fallo de red): viene de yupana-core (core/reintento.mjs).
export { REINTENTABLES, pedirConReintento };

// Llama al proveedor con dos intentos: el segundo recibe una nota con lo que falló (formato o cifras) y el
// doble de espacio si la respuesta se cortó. Devuelve { status, cuerpo } para responder al panel.
export async function ejecutarAccion(sol, cfg, fetchImpl, bit) {
  let limite = cfg.salida || SALIDA;
  let nota = '';
  let mejor = null;
  for (let intento = 1; intento <= 2; intento++) {
    const t0 = Date.now();
    let status = 0, usage, fin, validar = false;
    try {
      const cuerpo = { model: cfg.model, messages: mensajes(sol, nota), max_tokens: limite };
      if (Number.isFinite(cfg.temperatura)) cuerpo.temperature = cfg.temperatura;
      const response = await pedirConReintento(() => fetchImpl(cfg.baseUrl + '/chat/completions', {
        method: 'POST', signal: AbortSignal.timeout(180000),
        headers: { Authorization: 'Bearer ' + cfg.apiKey, 'Content-Type': 'application/json' },
        body: JSON.stringify(cuerpo),
      }), { esperar: cfg.esperar, alReintentar: x => bit.escribir({ tipo: 'reintento_proveedor', nivel: 'aviso', accion: sol.accion, intento: x.intento, motivo: x.motivo }) });
      status = response.status;
      if (!response.ok) throw Error(`El proveedor respondió con HTTP ${status}.`);
      validar = true;
      const j = await response.json();
      usage = j.usage;
      fin = normalizarFin(j.choices?.[0]?.finish_reason);   // a la bitácora solo van motivos conocidos
      if (fin === 'length') { const e = Error('La respuesta se cortó por el límite de salida.'); e.regla = 'cortada'; throw e; }
      const { resultado, avisos } = leerRespuesta(sol, j.choices?.[0]?.message?.content);
      bit.escribir({ tipo: 'llamada_modelo', modelo: cfg.model, ms: Date.now() - t0, status, ok: true, intento, accion: sol.accion,
        tokens_entrada: usage?.prompt_tokens, tokens_salida: usage?.completion_tokens, fin, caracteres_texto: sol.texto.length,
        avisos: avisos.length ? avisos.map(a => a.tipo) : undefined, pedido: bit.debug ? sol.pedido.slice(0, 500) : undefined });
      if (intento === 1 && reintentable(avisos)) { mejor = { resultado, avisos }; nota = notaReintento(null, avisos); continue; }
      return { status: 200, cuerpo: { accion: sol.accion, ...resultado, avisos } };
    } catch (error) {
      const regla = validar ? error.regla || 'otra' : undefined;
      const reintenta = validar && intento === 1;
      if (regla === 'cortada') limite = Math.min(limite * 2, 65536);
      // El texto del documento no se escribe en la bitácora; solo la regla que falló.
      bit.escribir({ tipo: 'llamada_modelo', nivel: reintenta || mejor ? 'aviso' : 'error', modelo: cfg.model, ms: Date.now() - t0, status, ok: false, intento,
        accion: sol.accion, regla, fin, error: validar ? 'Respuesta fuera del contrato' : errorDiagnostico(error, { secretos: cfg.apiKey, stack: false, largo: 200 }),
        tokens_entrada: usage?.prompt_tokens, tokens_salida: usage?.completion_tokens });
      if (reintenta) { nota = notaReintento(error); continue; }
      // El segundo intento falló, pero el primero dejó un resultado con avisos: se entrega ese, con sus avisos.
      if (mejor) return { status: 200, cuerpo: { accion: sol.accion, ...mejor.resultado, avisos: mejor.avisos } };
      const detalle = regla === 'cortada' ? 'La respuesta del modelo se cortó por largo. Prueba con menos texto o sube LLM_MAX_SALIDA.'
        : regla === 'sin_coincidencias' ? 'Las sugerencias del modelo no coinciden con el texto del documento. Vuelve a intentar o prueba con una parte más corta.'
        : validar ? 'El modelo no devolvió el formato esperado. Vuelve a intentar o prueba otro modelo.'
        : status ? error.message : 'No se pudo conectar con el proveedor.';
      return { status: 502, cuerpo: { error: detalle, regla } };
    }
  }
  // Los dos intentos respondieron, pero el segundo también con avisos: se entrega el mejor de los dos.
  return { status: 200, cuerpo: { accion: sol.accion, ...mejor.resultado, avisos: mejor.avisos } };
}

export function createHandler(cfg, fetchImpl = globalThis.fetch) {
  const bit = cfg.bitacora || crearBitacora({ dir: cfg.logsDir, app: 'glm-word', version: VERSION, nivel: cfg.logNivel });
  const json = (res, status, obj) => { res.writeHead(status, { 'Content-Type': 'application/json; charset=utf-8' }); res.end(JSON.stringify(obj)); };
  const listo = () => cfg.baseUrl && cfg.model && cfg.apiKey;
  // Relee la configuración antes de usarla: un cambio hecho en Excel o PowerPoint vale aquí sin reiniciar. Si no se
  // puede leer o quedó incompleta, sigue la anterior.
  const refrescar = () => {
    if (typeof cfg.recargar !== 'function') return;
    try {
      const n = cfg.recargar();
      if (!n.urlInvalida && !n.sinKeyPorProveedor && n.baseUrl && n.model && n.apiKey) Object.assign(cfg, n);
    } catch (error) { bit.escribir({ tipo: 'config_recarga', nivel: 'aviso', motivo: errorDiagnostico(error, { secretos: cfg.apiKey, stack: false, largo: 200 }) }); }
  };

  async function handler(req, res) {
    let ruta = '/';
    try {
      // Office abre el panel con parámetros (?_host_Info=Word$Win32…): se compara solo la ruta.
      const url = new URL(req.url, ORIGEN);
      ruta = url.pathname;
      if (req.method === 'GET' && ARCHIVOS.has(ruta)) {
        const [file, type] = ARCHIVOS.get(ruta);
        if (!existsSync(join(ROOT, file))) { res.writeHead(404); return res.end(); }
        res.setHeader('Content-Type', type);
        // Office no muestra en la cinta los íconos servidos con no-store.
        res.setHeader('Cache-Control', /^\/icono[-.]/.test(ruta) ? 'public, max-age=3600' : 'no-store');
        return res.end(readFileSync(join(ROOT, file)));
      }
      if (!mismoOrigen(req.headers)) {
        bit.escribir({ tipo: 'bloqueado', nivel: 'aviso', de_prueba: !!req.headers['x-glm-prueba'] || undefined, ruta, origen_pedido: String(req.headers.origin || req.headers.host || '?').slice(0, 80) });
        res.writeHead(403); return res.end();
      }
      // Conexión con el modelo: la misma configuración de Excel. Cambiarla exige además el origen del panel.
      if ((ruta === '/api/config' && ['GET', 'POST'].includes(req.method)) || (ruta === '/api/config/probar' && req.method === 'POST')) {
        if (req.method === 'POST' && req.headers.origin !== ORIGEN) { res.writeHead(403); return res.end(); }
        let input = {};
        if (req.method === 'POST') { try { input = JSON.parse((await leerCuerpo(req, 10000)) || 'null'); } catch { return json(res, 400, { error: 'JSON inválido' }); } }
        else refrescar();
        const r = await atenderConfig({ metodo: req.method, ruta, input, cfg, raiz: cfg.raiz || ROOT, llavero: cfg.llavero, version: VERSION, fetchImpl, anotar: e => bit.escribir(e),
          leer: () => (cfg.recargar ? cfg.recargar() : getConfig()) });
        return json(res, r.status, r.cuerpo);
      }
      if (req.method === 'GET' && ruta === '/api/salud') {
        refrescar();
        return json(res, 200, { app: 'glm-word', version: VERSION, modelo: cfg.model, proveedor: proveedor(cfg), key: !!cfg.apiKey, sesion: bit.sesion });
      }
      if (req.method === 'GET' && ruta === '/api/logs') {
        return json(res, 200, { app: 'glm-word', version: VERSION, sesion: bit.sesion, nivel: bit.nivel, carpeta: bit.dir || null, eventos: bit.consultar(Object.fromEntries(url.searchParams)) });
      }
      if (req.method === 'POST' && ruta === '/api/log') {
        const t = await leerCuerpo(req, 500000);
        let cuerpo; try { cuerpo = JSON.parse(t || '{}'); } catch { return json(res, 400, { error: 'JSON inválido' }); }
        return json(res, 200, { ok: true, registrados: bit.desdePanel(cuerpo) });
      }
      // Las acciones solo las pide el panel (el navegador siempre declara el origen en un POST).
      if (req.method !== 'POST' || !['/api/accion', '/api/chat'].includes(ruta) || req.headers.origin !== ORIGEN) {
        bit.escribir({ tipo: 'bloqueado', nivel: 'aviso', de_prueba: !!req.headers['x-glm-prueba'] || undefined, ruta, metodo: req.method });
        res.writeHead(403); return res.end();
      }
      const t = await leerCuerpo(req, 300000);
      if (t === null) return json(res, 413, { error: 'El texto supera el tamaño permitido. Selecciona una parte más corta.' });
      let sol;
      try { sol = (ruta === '/api/chat' ? leerTurno : leerSolicitud)(JSON.parse(t || 'null')); }
      catch (error) { return json(res, 400, { error: error instanceof SyntaxError ? 'JSON inválido' : error.message }); }
      refrescar();
      if (!listo()) return json(res, 500, { error: 'Completa LLM_BASE_URL, LLM_MODEL y LLM_API_KEY en el archivo .env y reinicia el servidor.' });
      // Cada pedido termina con la configuración con la que empezó, aunque cambie mientras tanto.
      const r = await ejecutarAccion(sol, { ...cfg }, fetchImpl, bit);
      return json(res, r.status, r.cuerpo);
    } catch (error) {
      bit.escribir({ tipo: 'error_servidor', nivel: 'error', ruta, error: errorDiagnostico(error, { secretos: cfg.apiKey, largo: 800 }) });
      if (!res.headersSent) res.writeHead(500);
      res.end();
    }
  }
  handler.bitacora = bit;
  return handler;
}

// Arranque: revisa la configuración y los certificados, y escucha en el puerto 3012. Lo usan «npm start» y
// el lanzador de Yupana (glm-excel/yupana.mjs), que abre Excel, Word y PowerPoint en un solo proceso, cada
// uno en su puerto: así cada panel sigue en su propio origen y no puede usar la API de otra app.
// Nunca cierra el proceso: devuelve { error } con el mensaje para la persona, o { server, handler } al escuchar.
export function revisarArranque(entorno) {
  const cfg = getConfig(entorno);
  if (entorno.urlInvalida) return { error: 'La URL del proveedor (LLM_BASE_URL) no es válida: tiene que empezar con https:// (o http://localhost para un modelo en tu PC).' };
  if (entorno.sinKeyPorProveedor) return { error: 'El .env de esta carpeta apunta a otro proveedor que el de Yupana para Excel, así que no uso la key de Excel.\n' +
    'Pon LLM_API_KEY en el .env de esta carpeta, o borra LLM_BASE_URL para usar el mismo proveedor que Excel.' };
  if (!cfg.baseUrl || !cfg.model || !cfg.apiKey) return { error: 'Falta la configuración del proveedor. Si ya usas Yupana para Excel (carpeta glm-excel), su .env basta.\n' +
    'Si no, copia .env.example como .env y completa LLM_BASE_URL, LLM_MODEL y LLM_API_KEY.' };
  return { cfg };
}

export function leerCerts(dir = join(homedir(), '.office-addin-dev-certs')) {
  if (!existsSync(join(dir, 'localhost.key')) || !existsSync(join(dir, 'localhost.crt'))) return null;
  return { key: readFileSync(join(dir, 'localhost.key')), cert: readFileSync(join(dir, 'localhost.crt')) };
}

// «releer» devuelve el entorno vigente antes de cada pedido (por defecto, el de los .env; con un «entorno» dado, ese).
export function arrancar({ entorno, releer, certs, puerto = PUERTO, crearServidor, dirCerts, log = console.log } = {}) {
  const fijo = entorno;
  if (!entorno) {
    try { entorno = cargarEntorno(); }
    catch (error) { return Promise.resolve({ error: error.message + '. Revisa que el archivo no esté abierto en otro programa ni bloqueado.' }); }
  }
  const { cfg, error } = revisarArranque(entorno);
  if (error) return Promise.resolve({ error });
  cfg.recargar = () => getConfig(releer ? releer() : fijo || cargarEntorno());
  // Un certificado ilegible o dañado, o un puerto inválido, lanzan al leer, crear o escuchar: también vuelven como { error }.
  let handler, server;
  try {
    if (certs === undefined) certs = dirCerts ? leerCerts(dirCerts) : leerCerts();
    if (!certs && !crearServidor) return Promise.resolve({ error: 'Faltan los certificados HTTPS de desarrollo. Ejecuta «npm run certs».' });
    handler = createHandler(cfg);
    server = crearServidor ? crearServidor(handler) : https.createServer(certs, handler);
  } catch (e) { return Promise.resolve({ error: 'No pude abrir el servidor de Word (¿certificado dañado? Ejecuta «npm run certs»): ' + String(e && e.message || e).split('\n')[0] }); }
  return new Promise(resolver => {
    server.once('error', e => resolver({ error: e.code === 'EADDRINUSE'
      ? `El puerto ${puerto} ya está en uso: probablemente Yupana ya está abierto en otra ventana (la ventana «Yupana» atiende Excel, Word y PowerPoint).\n` +
        'Usa esa ventana, o ciérrala con Ctrl+C y vuelve a abrir Yupana.'
      : 'No pude abrir el servidor de Word: ' + e.message }));
    try { server.listen(puerto, 'localhost', escuchando); }
    catch (e) { resolver({ error: 'No pude abrir el servidor de Word: ' + String(e && e.message || e).split('\n')[0] }); }
    function escuchando() {
      log(`Yupana para Word v${VERSION} listo en ${ORIGEN}`);
      log(`Proveedor: ${proveedor(cfg)} · modelo: ${cfg.model}`);
      if (cfg.fuenteKey === 'glm-excel') log('Configuración: la misma de Yupana para Excel (su .env).');
      if (handler.bitacora.dir) log(`Logs: ${handler.bitacora.dir} (nivel ${handler.bitacora.nivel})`);
      handler.bitacora.escribir({ tipo: 'inicio', puerto, proveedor: proveedor(cfg), modelo: cfg.model, key: true, fuente_key: cfg.fuenteKey || undefined, node: process.version, plataforma: process.platform });
      resolver({ server, handler });
    }
  });
}

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  arrancar().then(r => { if (r.error) { console.error(r.error); process.exit(1); } });
}
