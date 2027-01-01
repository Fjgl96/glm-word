// Prueba rápida con el servidor REAL corriendo en esta PC («npm start», puerto 3012): salud, seguridad y,
// salvo con --sin-modelo, una acción real contra el modelo (gasta pocos tokens).
// Uso:  npm run prueba-real            |  npm run prueba-real -- --sin-modelo
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import https from 'node:https';

const SIN_MODELO = process.argv.includes('--sin-modelo');
const BASE = 'https://localhost:3012';
const DIR_CERTS = path.join(os.homedir(), '.office-addin-dev-certs');
const CA = ['ca.crt', 'localhost.crt'].map(f => path.join(DIR_CERTS, f)).find(f => fs.existsSync(f));

function pedir(ruta, { method = 'GET', headers = {}, body } = {}) {
  return new Promise(ok => {
    const t0 = Date.now();
    const req = https.request(BASE + ruta, { method, headers: { 'X-Glm-Prueba': '1', ...headers }, timeout: 180000, ...(CA ? { ca: fs.readFileSync(CA) } : { rejectUnauthorized: false }) }, res => {
      let d = ''; res.setEncoding('utf8'); res.on('data', c => d += c);
      res.on('end', () => { let json = null; try { json = JSON.parse(d); } catch { /* texto */ } ok({ status: res.statusCode, json, texto: d, ms: Date.now() - t0 }); });
    });
    req.on('timeout', () => req.destroy(Error('tiempo agotado')));
    req.on('error', e => ok({ status: 0, error: e.message, ms: Date.now() - t0 }));
    if (body) req.write(body);
    req.end();
  });
}

let fallas = 0;
const ver = (nombre, bien, detalle = '') => { if (!bien) fallas++; console.log(`${bien ? 'ok   ' : 'FALLA'} ${nombre}${detalle ? ' · ' + detalle : ''}`); };

const salud = await pedir('/api/salud');
if (!salud.status) { console.log(`FALLA servidor · no responde en ${BASE} (${salud.error}). Abre Abrir-Yupana-Word.cmd o ejecuta npm start.`); process.exit(1); }
ver('servidor', salud.status === 200, salud.json ? `v${salud.json.version} · ${salud.json.modelo} · ${salud.json.proveedor}` : 'HTTP ' + salud.status);
ver('API key configurada', salud.json?.key === true, salud.json?.key ? '' : 'falta LLM_API_KEY');
ver('certificado de desarrollo', !!CA, CA ? '' : 'ejecuta npm run certs');
ver('panel', (await pedir('/')).status === 200);
ver('ícono de la cinta', (await pedir('/icono-32.png')).status === 200);
ver('bloquea otros orígenes', (await pedir('/api/salud', { headers: { Origin: 'https://otra-pagina.com' } })).status === 403);
ver('bloquea acciones sin el origen del panel', (await pedir('/api/accion', { method: 'POST', body: '{}' })).status === 403);
if (!SIN_MODELO) {
  const texto = 'Las ventas de noviembre llegaron a S/ 540 mil, 12 % más que en octubre. El margen bajó de 28 % a 26 % por descuentos.';
  const r = await pedir('/api/accion', { method: 'POST', headers: { Origin: BASE, 'Content-Type': 'application/json' }, body: JSON.stringify({ accion: 'reescribir', tono: 'ejecutivo', texto }) });
  ver('reescribir con el modelo real', r.status === 200 && !!r.json?.texto, r.status === 200 ? `${r.ms} ms · avisos: ${(r.json.avisos || []).map(a => a.tipo).join(', ') || 'ninguno'}` : (r.json?.error || 'HTTP ' + r.status));
  if (r.json?.texto) console.log('      ' + r.json.texto);
}
process.exit(fallas ? 1 : 0);
