// Resumen de los logs de Yupana para Word: acciones, llamadas al modelo, reintentos, avisos y errores.
// Uso:  npm run logs  |  npm run logs -- --dias 7  |  npm run logs -- --json
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { leerLogs } from '../bitacora.mjs';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const prom = xs => xs.length ? Math.round(xs.reduce((a, b) => a + b, 0) / xs.length) : null;

export function resumir(eventos) {
  const r = { total: eventos.length, desde: eventos[0]?.ts, hasta: eventos.at(-1)?.ts, acciones: {}, modelo: {}, escrituras: {}, avisos: {}, errores: [] };
  const sumar = (obj, clave, e) => { const x = (obj[clave] ||= { n: 0, ok: 0, ms: [] }); x.n++; if (e.ok !== false) x.ok++; if (Number.isFinite(e.ms)) x.ms.push(e.ms); };
  for (const e of eventos) {
    if (e.tipo === 'accion' && !e.cancelado) sumar(r.acciones, e.accion || '?', e);
    if (e.tipo === 'llamada_modelo') { sumar(r.modelo, (e.accion || '?') + (e.intento > 1 ? ' (reintento)' : ''), e); for (const a of e.avisos || []) r.avisos[a] = (r.avisos[a] || 0) + 1; if (e.regla) r.avisos['regla:' + e.regla] = (r.avisos['regla:' + e.regla] || 0) + 1; }
    if (e.tipo === 'insertar' || e.tipo === 'sugerencia') sumar(r.escrituras, e.tipo + ':' + (e.donde || e.que || '?'), e);
    if (e.nivel === 'error') r.errores.push(`${e.tipo}: ${String(e.error || '').slice(0, 120)}`);
  }
  for (const grupo of [r.acciones, r.modelo, r.escrituras]) for (const x of Object.values(grupo)) { x.ms_promedio = prom(x.ms); delete x.ms; }
  r.errores = Object.entries(r.errores.reduce((m, x) => (m[x] = (m[x] || 0) + 1, m), {})).sort((a, b) => b[1] - a[1]).slice(0, 10).map(([x, n]) => `${n}× ${x}`);
  return r;
}

if (process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const args = process.argv.slice(2);
  const i = args.indexOf('--dias');
  const r = resumir(leerLogs(path.join(ROOT, 'logs'), { dias: i >= 0 ? Number(args[i + 1]) || 1 : 1 }));
  if (args.includes('--json')) { console.log(JSON.stringify(r, null, 2)); process.exit(0); }
  console.log(`Eventos: ${r.total}${r.desde ? ` (${r.desde} a ${r.hasta})` : ''}`);
  const tabla = (titulo, g) => { if (!Object.keys(g).length) return; console.log('\n' + titulo); for (const [k, x] of Object.entries(g)) console.log(`  ${k}: ${x.ok} de ${x.n} bien${x.ms_promedio != null ? ` · ${x.ms_promedio} ms en promedio` : ''}`); };
  tabla('Acciones desde el panel', r.acciones);
  tabla('Llamadas al modelo', r.modelo);
  tabla('Escrituras en Word', r.escrituras);
  if (Object.keys(r.avisos).length) console.log('\nAvisos y reglas: ' + Object.entries(r.avisos).map(([k, n]) => `${k} ${n}`).join(' · '));
  if (r.errores.length) console.log('\nErrores más frecuentes:\n  ' + r.errores.join('\n  '));
}
