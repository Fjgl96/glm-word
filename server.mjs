// Servidor local de Yupana para Word: sirve el panel por HTTPS (puerto 3012), pide al proveedor
// OpenAI-compatible cada acción (la key queda en .env) y escribe la bitácora en logs/ (ver AGENTS.md).
import https from 'node:https';
import { readFileSync, existsSync } from 'node:fs';
import { homedir } from 'node:os';
import { join, resolve, dirname } from 'node:path';
import { fileURLToPath } from 'node:url';
import { crearBitacora } from './bitacora.mjs';
import { leerSolicitud, mensajes, leerRespuesta, notaReintento, reintentable } from './acciones.mjs';

const ROOT = dirname(fileURLToPath(import.meta.url));
export const VERSION = JSON.parse(readFileSync(join(ROOT, 'package.json'), 'utf8')).version;
export const PUERTO = 3012;
export const ORIGEN = 'https://localhost:' + PUERTO;
const HOSTS = new Set(['localhost:' + PUERTO, '127.0.0.1:' + PUERTO]);
const ARCHIVOS = new Map([
  ['/', ['panel.html', 'text/html; charset=utf-8']],
  ['/panel.js', ['panel.js', 'text/javascript; charset=utf-8']],
  ['/icono.svg', ['img/icono.svg', 'image/svg+xml']],
  ['/icono-16.png', ['img/icono-16.png', 'image/png']],
  ['/icono-32.png', ['img/icono-32.png', 'image/png']],
  ['/icono-64.png', ['img/icono-64.png', 'image/png']],
  ['/icono-80.png', ['img/icono-80.png', 'image/png']],
]);

// Configuración: el entorno manda; luego el .env de esta carpeta; y si aquí no hay key, el de Yupana para Excel:
// ../glm-excel/.env (carpetas hermanas) o ../.env cuando esta carpeta vive dentro de glm-excel.
// Así los complementos usan la misma key sin copiarla. La key nunca sale del servidor ni va a la bitácora.
export function leerEnv(archivo) {
  const out = {};
  if (!existsSync(archivo)) return out;
  for (const linea of readFileSync(archivo, 'utf8').replace(/^\uFEFF/, '').split(/\r?\n/)) {
    const m = /^\s*([\w.]+)\s*=\s*(.*?)\s*$/.exec(linea);
    if (m && !linea.trim().startsWith('#')) out[m[1]] = m[2].replace(/^(["'])(.*)\1$/, '$2');
  }
  return out;
}
function envDeExcel(raiz) {
  const hermano = join(raiz, '..', 'glm-excel', '.env');
  if (existsSync(hermano)) return leerEnv(hermano);
  try {
    if (JSON.parse(readFileSync(join(raiz, '..', 'package.json'), 'utf8')).name === 'glm-excel') return leerEnv(join(raiz, '..', '.env'));
  } catch { /* no está dentro de glm-excel */ }
  return {};
}
export function cargarEntorno({ raiz = ROOT, entorno = process.env } = {}) {
  const propio = leerEnv(join(raiz, '.env'));
  const deExcel = envDeExcel(raiz);
  const base = {};
  let fuente = propio.LLM_API_KEY || entorno.LLM_API_KEY ? 'propio' : '';
  if (!fuente && deExcel.LLM_API_KEY) {
    // Mismos valores por defecto que Yupana para Excel cuando su .env no fija la URL o el modelo.
    const url = deExcel.LLM_BASE_URL || 'https://api.z.ai/api/paas/v4';
    let zai = false; try { zai = /(^|\.)z\.ai$|bigmodel\.cn$/.test(new URL(url).host); } catch { /* URL inválida */ }
    Object.assign(base, { LLM_BASE_URL: url, LLM_API_KEY: deExcel.LLM_API_KEY, LLM_MODEL: deExcel.LLM_MODEL || (zai ? 'glm-5.4' : '') });
    fuente = 'glm-excel';
  }
  const env = { ...base, ...propio, ...entorno };
  Object.defineProperty(env, 'fuenteKey', { value: fuente, enumerable: false });
  return env;
}

// Límite de salida por llamada: holgado para un documento reescrito y para modelos que razonan antes de
// responder. Se cambia con LLM_MAX_SALIDA. Si la respuesta se corta, el reintento pide el doble.
export const SALIDA = 8192;

export function getConfig(env = cargarEntorno()) {
  return {
    baseUrl: String(env.LLM_BASE_URL || '').replace(/\/+$/, ''), model: env.LLM_MODEL || '', apiKey: env.LLM_API_KEY || '',
    logsDir: env.LOGS_DIR ? resolve(env.LOGS_DIR) : process.env.NODE_TEST_CONTEXT ? '' : join(ROOT, 'logs'),
    logNivel: env.LOG_NIVEL || 'info',
    fuenteKey: env.fuenteKey || '',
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

// Reintento ante límites y caídas del proveedor: 429 y 5xx, o un fallo de red, se reintentan hasta 2 veces más,
// esperando lo que pida Retry-After (máximo 20 s) o 1 s y luego 3 s. Un 4xx distinto de 429 no se reintenta: no se arregla solo.
// (Irá a core/ en la etapa 2; hoy es igual en los tres servidores.)
export const REINTENTABLES = new Set([429, 500, 502, 503, 504]);
export async function pedirConReintento(pedir, { esperar = ms => new Promise(r => setTimeout(r, ms)), intentos = 3, alReintentar } = {}) {
  for (let i = 1; ; i++) {
    let r;
    try { r = await pedir(); }
    catch (error) {
      if (i >= intentos || error?.name === 'AbortError' || error?.name === 'TimeoutError') throw error;
      if (alReintentar) alReintentar({ intento: i, motivo: 'red' });
      await esperar(i === 1 ? 1000 : 3000);
      continue;
    }
    if (!REINTENTABLES.has(r.status) || i >= intentos) return r;
    const pide = Number(r.headers?.get?.('retry-after'));
    if (alReintentar) alReintentar({ intento: i, motivo: 'http ' + r.status });
    await esperar(Number.isFinite(pide) && pide > 0 ? Math.min(pide, 20) * 1000 : i === 1 ? 1000 : 3000);
  }
}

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
      fin = j.choices?.[0]?.finish_reason;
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
        accion: sol.accion, regla, fin, error: validar ? 'Respuesta fuera del contrato' : String(error.message).slice(0, 200),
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
        res.setHeader('Cache-Control', 'no-store');
        return res.end(readFileSync(join(ROOT, file)));
      }
      if (!mismoOrigen(req.headers)) {
        bit.escribir({ tipo: 'bloqueado', nivel: 'aviso', de_prueba: !!req.headers['x-glm-prueba'] || undefined, ruta, origen_pedido: String(req.headers.origin || req.headers.host || '?').slice(0, 80) });
        res.writeHead(403); return res.end();
      }
      if (req.method === 'GET' && ruta === '/api/salud') {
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
      if (req.method !== 'POST' || ruta !== '/api/accion' || req.headers.origin !== ORIGEN) {
        bit.escribir({ tipo: 'bloqueado', nivel: 'aviso', de_prueba: !!req.headers['x-glm-prueba'] || undefined, ruta, metodo: req.method });
        res.writeHead(403); return res.end();
      }
      const t = await leerCuerpo(req, 300000);
      if (t === null) return json(res, 413, { error: 'El texto supera el tamaño permitido. Selecciona una parte más corta.' });
      let sol;
      try { sol = leerSolicitud(JSON.parse(t || 'null')); }
      catch (error) { return json(res, 400, { error: error instanceof SyntaxError ? 'JSON inválido' : error.message }); }
      if (!listo()) return json(res, 500, { error: 'Completa LLM_BASE_URL, LLM_MODEL y LLM_API_KEY en el archivo .env y reinicia el servidor.' });
      const r = await ejecutarAccion(sol, cfg, fetchImpl, bit);
      return json(res, r.status, r.cuerpo);
    } catch (error) {
      bit.escribir({ tipo: 'error_servidor', nivel: 'error', ruta, error: String(error.stack || error.message).slice(0, 800) });
      if (!res.headersSent) res.writeHead(500);
      res.end();
    }
  }
  handler.bitacora = bit;
  return handler;
}

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const cfg = getConfig();
  if (!cfg.baseUrl || !cfg.model || !cfg.apiKey) {
    console.error('Falta la configuración del proveedor. Si ya usas Yupana para Excel (carpeta glm-excel), su .env basta.\n' +
      'Si no, copia .env.example como .env y completa LLM_BASE_URL, LLM_MODEL y LLM_API_KEY.');
    process.exit(1);
  }
  const dirCerts = join(homedir(), '.office-addin-dev-certs');
  if (!existsSync(join(dirCerts, 'localhost.key'))) { console.error('Faltan los certificados HTTPS de desarrollo. Ejecuta «npm run certs».'); process.exit(1); }
  const handler = createHandler(cfg);
  https.createServer({ key: readFileSync(join(dirCerts, 'localhost.key')), cert: readFileSync(join(dirCerts, 'localhost.crt')) }, handler)
    .on('error', error => {
      if (error.code !== 'EADDRINUSE') throw error;
      console.error('El puerto 3012 ya está en uso: probablemente Yupana para Word ya está corriendo en otra ventana.\n' +
        'Ciérrala (Ctrl+C) o, en PowerShell: Get-NetTCPConnection -LocalPort 3012 -State Listen | ForEach-Object { Stop-Process -Id $_.OwningProcess -Force }');
      process.exit(1);
    })
    .listen(PUERTO, 'localhost', () => {
      console.log(`Yupana para Word v${VERSION} listo en ${ORIGEN}`);
      console.log(`Proveedor: ${proveedor(cfg)} · modelo: ${cfg.model}`);
      if (cfg.fuenteKey === 'glm-excel') console.log('Configuración: la misma de Yupana para Excel (su .env).');
      if (handler.bitacora.dir) console.log(`Logs: ${handler.bitacora.dir} (nivel ${handler.bitacora.nivel})`);
      handler.bitacora.escribir({ tipo: 'inicio', puerto: PUERTO, proveedor: proveedor(cfg), modelo: cfg.model, key: true, fuente_key: cfg.fuenteKey || undefined, node: process.version, plataforma: process.platform });
    });
}
