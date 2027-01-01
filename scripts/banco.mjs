// Banco de casos de Yupana para Word con el modelo REAL: corre cada caso de banco/*.json por el mismo camino
// que el servidor (ejecutarAccion) y revisa sus expectativas. No necesita Word ni el servidor encendido.
//
// Uso:  npm run banco                              todos los casos, una repetición
//       npm run banco -- --repeticiones 3          tres repeticiones por caso (la medición normal)
//       npm run banco -- --caso revisar-errores    un caso; --accion resumir filtra por acción
//       npm run banco -- --guardar                 además escribe docs/pruebas/AAAA-MM-DD-banco.md
// La key se lee del .env (propio o el de Yupana para Excel) y no se escribe en el informe ni en la bitácora.
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { ejecutarAccion, getConfig, cargarEntorno, VERSION } from '../server.mjs';
import { leerSolicitud, cifras, numeros } from '../acciones.mjs';
import { crearBitacora, fechaLocal } from '../bitacora.mjs';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
export const DIR_BANCO = path.join(ROOT, 'banco');
export const EXPECTATIVAS = ['sinAvisos', 'cifras', 'sinCifras', 'tipos', 'maxPalabras', 'maxPalabrasRelativo', 'mencion', 'prohibido',
  'minSugerencias', 'maxSugerencias', 'originales', 'sinTipos', 'minCitas'];

export function cargarCasos(dir = DIR_BANCO) {
  return fs.readdirSync(dir).filter(f => f.endsWith('.json')).sort().map(f => JSON.parse(fs.readFileSync(path.join(dir, f), 'utf8')));
}

const palabras = t => (String(t).match(/\S+/g) || []).length;
// Texto visible del resultado, para revisar menciones, cifras y prohibiciones.
export function textoResultado(cuerpo) {
  if (cuerpo.bloques) return cuerpo.bloques.map(b => b.texto).join('\n');
  if (typeof cuerpo.texto === 'string') return cuerpo.texto;
  if (cuerpo.sugerencias) return cuerpo.sugerencias.map(s => s.sugerencia).join('\n');
  return String(cuerpo.respuesta || '');
}

// Devuelve la lista de expectativas que no se cumplieron (vacía si el caso pasó).
export function evaluar(caso, status, cuerpo) {
  if (status !== 200) return ['respuesta con HTTP ' + status + ': ' + (cuerpo?.error || '')];
  const e = caso.espera || {};
  const fallas = [];
  const t = textoResultado(cuerpo);
  if (e.sinAvisos && cuerpo.avisos?.length) fallas.push('avisos: ' + cuerpo.avisos.map(a => a.tipo + (a.cifras ? ' ' + a.cifras.join(',') : '')).join('; '));
  // Por valor: «1,2 millones» cumple «1.200.000», pero «25» no cumple «2,500». Una expectativa sin escala («4,8»)
  // también se cumple con la cifra escrita con su escala («4,8 millones»).
  const hay = new Set(numeros(t).flatMap(n => [n.valor, n.base]));
  for (const c of e.cifras || []) if (!numeros(c).every(n => hay.has(n.valor))) fallas.push('falta la cifra ' + c);
  if (e.sinCifras && cifras(t).length) fallas.push('trae cifras que nadie dio: ' + cifras(t).join(', '));
  for (const [tipo, [min, max]] of Object.entries(e.tipos || {})) {
    const n = (cuerpo.bloques || []).filter(b => b.tipo === tipo).length;
    if (n < min || n > max) fallas.push(`${n} bloques «${tipo}» (se esperaban ${min === max ? min : min + ' a ' + max})`);
  }
  if (e.maxPalabras && palabras(t) > e.maxPalabras) fallas.push(`${palabras(t)} palabras (máximo ${e.maxPalabras})`);
  if (e.maxPalabrasRelativo && palabras(t) > e.maxPalabrasRelativo * palabras(caso.solicitud.texto)) fallas.push(`${palabras(t)} palabras: no es más corto que el original (${palabras(caso.solicitud.texto)})`);
  const re = s => { const m = /^\(\?i\)/.test(s); return new RegExp(m ? s.slice(4) : s, m ? 'i' : ''); };
  for (const m of e.mencion || []) if (!re(m).test(t)) fallas.push('no menciona ' + m);
  for (const p of e.prohibido || []) {
    const r = re(p);
    if (/^\d+(?:,\d+)?$/.test(p) ? hay.has(numeros(p)[0].valor) : r.test(t)) fallas.push('trae lo prohibido: ' + p);
  }
  if (cuerpo.sugerencias) {
    const s = cuerpo.sugerencias;
    if (e.minSugerencias && s.length < e.minSugerencias) fallas.push(`${s.length} sugerencias (mínimo ${e.minSugerencias})`);
    if (e.maxSugerencias !== undefined && s.length > e.maxSugerencias) fallas.push(`${s.length} sugerencias (máximo ${e.maxSugerencias})`);
    for (const o of e.originales || []) if (!s.some(x => x.original.includes(o))) fallas.push('no corrige «' + o + '»');
    for (const tipo of e.sinTipos || []) if (s.some(x => x.tipo === tipo)) fallas.push('marca errores de ' + tipo + ' que no hay');
  }
  if (e.minCitas && (cuerpo.citas || []).length < e.minCitas) fallas.push(`${(cuerpo.citas || []).length} citas (mínimo ${e.minCitas})`);
  return fallas;
}

// Corre los casos y devuelve los resultados. fetchImpl y bitacora se pueden simular en las pruebas.
export async function correrBanco({ casos, cfg, fetchImpl = globalThis.fetch, repeticiones = 1, bitacora, alAvanzar = () => {} }) {
  const bit = bitacora || crearBitacora({ dir: cfg.logsDir, app: 'glm-word', version: VERSION, nivel: cfg.logNivel });
  const resultados = [];
  for (const caso of casos) {
    for (let r = 1; r <= repeticiones; r++) {
      const antes = bit.consultar({ n: 1000, tipo: 'llamada_modelo' }).length;
      const t0 = Date.now();
      let status, cuerpo;
      try { ({ status, cuerpo } = await ejecutarAccion(leerSolicitud({ accion: caso.accion, ...caso.solicitud }), cfg, fetchImpl, bit)); }
      catch (error) { status = 0; cuerpo = { error: error.message }; }
      const llamadas = bit.consultar({ n: 1000, tipo: 'llamada_modelo' }).slice(antes);
      const tokens = llamadas.reduce((s, e) => s + (e.tokens_entrada || 0) + (e.tokens_salida || 0), 0);
      const fallas = evaluar(caso, status, cuerpo);
      const res = { id: caso.id, accion: caso.accion, repeticion: r, ok: !fallas.length, fallas, ms: Date.now() - t0, intentos: llamadas.length, tokens };
      bit.escribir({ tipo: 'escenario', origen: 'prueba', caso: caso.id, accion: caso.accion, ok: res.ok, fallas: fallas.length ? fallas : undefined, intentos: res.intentos, tokens });
      resultados.push(res);
      alAvanzar(res);
    }
  }
  return resultados;
}

export function informe(resultados, { modelo, proveedor } = {}) {
  const ok = resultados.filter(r => r.ok).length;
  const porAccion = {};
  for (const r of resultados) { const a = (porAccion[r.accion] ||= { n: 0, ok: 0 }); a.n++; if (r.ok) a.ok++; }
  const L = [`# Banco de Yupana para Word, ${fechaLocal()}`, '', `Versión ${VERSION} · modelo ${modelo || '?'}${proveedor ? ' · ' + proveedor : ''}`, '',
    `**${ok} de ${resultados.length}** corridas cumplieron todas sus expectativas. Tokens: ${resultados.reduce((s, r) => s + r.tokens, 0).toLocaleString('es-PE')}.`, '',
    '| Acción | Aciertos |', '|---|---|', ...Object.entries(porAccion).map(([a, x]) => `| ${a} | ${x.ok} de ${x.n} |`), '',
    '| Caso | Rep. | Resultado | Intentos | Detalle |', '|---|---|---|---|---|',
    ...resultados.map(r => `| ${r.id} | ${r.repeticion} | ${r.ok ? 'ok' : 'falla'} | ${r.intentos} | ${r.fallas.join('<br>').replace(/\|/g, '\\|')} |`)];
  return L.join('\n') + '\n';
}

if (process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const args = process.argv.slice(2);
  const opt = n => { const i = args.indexOf('--' + n); return i < 0 ? undefined : (args[i + 1] && !args[i + 1].startsWith('--') ? args[i + 1] : true); };
  const cfg = getConfig(cargarEntorno());
  if (!cfg.baseUrl || !cfg.model || !cfg.apiKey) { console.error('Falta la configuración del proveedor (.env propio o el de Yupana para Excel).'); process.exit(1); }
  let casos = cargarCasos();
  if (opt('caso')) casos = casos.filter(c => c.id === opt('caso'));
  if (opt('accion')) casos = casos.filter(c => c.accion === opt('accion'));
  if (!casos.length) { console.error('Ningún caso coincide con el filtro.'); process.exit(1); }
  const repeticiones = Math.max(1, Number(opt('repeticiones')) || 1);
  console.log(`Banco: ${casos.length} casos × ${repeticiones} con ${cfg.model}`);
  const resultados = await correrBanco({ casos, cfg, repeticiones, alAvanzar: r => console.log(`${r.ok ? 'ok   ' : 'FALLA'} ${r.id} #${r.repeticion}${r.fallas.length ? ' · ' + r.fallas.join(' · ') : ''}`) });
  let proveedor = ''; try { proveedor = new URL(cfg.baseUrl).host; } catch { /* sin URL */ }
  const md = informe(resultados, { modelo: cfg.model, proveedor });
  console.log('\n' + md.split('\n').slice(4, 5).join(''));
  if (opt('guardar')) {
    const f = path.join(ROOT, 'docs', 'pruebas', fechaLocal() + '-banco.md');
    fs.mkdirSync(path.dirname(f), { recursive: true });
    fs.writeFileSync(f, md);
    console.log('Informe: ' + path.relative(ROOT, f));
  }
  process.exit(resultados.every(r => r.ok) ? 0 : 1);
}
