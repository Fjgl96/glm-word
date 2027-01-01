// bitacora.mjs es el mismo archivo en Yupana para Excel, PowerPoint y Word. Si el repositorio hermano está
// al lado (o esta carpeta vive dentro de glm-excel), se comprueba que no se haya desviado.
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const propio = fs.readFileSync(path.join(ROOT, 'bitacora.mjs'), 'utf8');
const candidatos = [path.join(ROOT, '..', 'glm-excel', 'bitacora.mjs'), path.join(ROOT, '..', 'glm-ppt', 'bitacora.mjs')];
try { if (JSON.parse(fs.readFileSync(path.join(ROOT, '..', 'package.json'), 'utf8')).name === 'glm-excel') candidatos.push(path.join(ROOT, '..', 'bitacora.mjs')); } catch { /* no está dentro de glm-excel */ }
const hermanos = candidatos.filter(f => fs.existsSync(f));

test('bitacora.mjs es igual al de los otros complementos', { skip: hermanos.length ? false : 'no hay otro complemento al lado' }, () => {
  for (const f of hermanos) assert.equal(propio, fs.readFileSync(f, 'utf8'), f + ' es distinto: copia el archivo, no lo marques como hecho');
});
