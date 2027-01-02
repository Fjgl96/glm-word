// Panel de Yupana para Word: lee la selección o el documento, pide la acción al servidor local y, después de
// que la persona revisa el borrador, lo lleva al documento con Word.run (WordApi 1.3; comentarios y control
// de cambios con WordApi 1.4). Nada se escribe en el documento sin un clic de la persona.
const el = id => document.getElementById(id);
const statusText = (message, clase = '') => { el('status').textContent = message; el('status').className = clase; };
const MAX_TEXTO = 60000;
// Ayuda según el error, con el mismo criterio que Yupana para Excel y PowerPoint.
function ayudaPara(msg) {
  if (/Failed to fetch|NetworkError|Load failed/i.test(msg)) return 'El servidor local no responde. Abre «Abrir-Yupana-Word.cmd» (o ejecuta npm start en esta carpeta) y pulsa Reintentar.';
  if (/LLM_API_KEY|\b40[13]\b|api[ _-]?key|unauthori|authenticat/i.test(msg)) return 'Revisa la key en el botón del modelo, abajo.';
  if (/\b429\b|rate|quota|insufficient|balance|saldo|cuota/i.test(msg)) return 'El proveedor limitó las llamadas o no hay saldo. Espera un momento o revisa tu cuenta.';
  if (/formato esperado/i.test(msg)) return 'Suele pasar con modelos pequeños: prueba de nuevo o cambia de modelo en el botón de abajo.';
  if (/model/i.test(msg) && /not|exist|invalid|no existe/i.test(msg)) return 'Revisa el modelo en el botón de abajo: tiene que ser el nombre exacto que da tu proveedor.';
  return '';
}
const mostrarError = (prefijo, msg) => { const ayuda = ayudaPara(msg); statusText(prefijo + msg + (ayuda ? ' ' + ayuda : ''), 'mal'); };

// Bitácora: eventos del panel al servidor (logs/glm-word-AAAA-MM-DD.jsonl). Ver AGENTS.md.
const panelId = 'w' + Math.random().toString(36).slice(2, 10);
const cola = [];
let timer = null;
function bitacora(tipo, datos = {}) {
  cola.push({ tipo, ts: new Date().toISOString(), panel: panelId, ...datos });
  if (cola.length > 200) cola.shift();
  if (!timer) timer = setTimeout(vaciar, 1500);
}
function vaciar(alCerrar) {
  clearTimeout(timer); timer = null;
  if (!cola.length) return;
  const body = JSON.stringify({ eventos: cola.splice(0) });
  try {
    if (alCerrar && navigator.sendBeacon) navigator.sendBeacon('/api/log', new Blob([body], { type: 'application/json' }));
    else fetch('/api/log', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body, keepalive: true }).catch(() => {});
  } catch { /* sin servidor */ }
}
const textoError = e => String(e?.message || e?.reason?.message || e || '').slice(0, 500);
addEventListener('error', e => bitacora('error_panel', { nivel: 'error', error: textoError(e), donde: (e.filename || '').split('/').pop() + ':' + (e.lineno || '') }));
addEventListener('unhandledrejection', e => bitacora('error_panel', { nivel: 'error', error: textoError(e.reason) }));
addEventListener('pagehide', () => vaciar(true));

let escribe = false;      // WordApi 1.3: insertar y reemplazar
let extra = false;        // WordApi 1.4: comentarios y control de cambios
let ocupado = false;
let controlador = null;
let ultimo = null;        // { accion, alcance, texto, cuerpo }: lo último que volvió del servidor
let historial = [];       // turnos anteriores: { rol: 'usuario' | 'asistente', texto }
const SIN_HILO = { usuario() {}, archivar() {}, nota() {}, quitarUltimo() {}, limpiar() {}, bajar() {} };
const hilo = () => globalThis.YupanaHilo || SIN_HILO;

async function verSalud() {
  const e = el('estado');
  try {
    const r = await fetch('/api/salud', { cache: 'no-store' });
    const j = await r.json();
    if (globalThis.yupanaSalud) globalThis.yupanaSalud(j);
    if (j.key) { e.textContent = (j.modelo || 'modelo') + (j.proveedor ? ' · ' + j.proveedor : ''); e.className = 'estado ok'; }
    else { e.textContent = 'falta conectar tu modelo'; e.className = 'estado mal'; }
    e.title = 'Yupana para Word' + (j.version ? ' v' + j.version : '');
  } catch {
    e.textContent = 'servidor local apagado: ábrelo con Abrir-Yupana-Word.cmd'; e.className = 'estado mal';
  }
}

Office.onReady(info => {
  const req = Office.context?.requirements;
  const enWord = info.host === Office.HostType.Word;
  escribe = enWord && !!req && req.isSetSupported('WordApi', '1.3');
  extra = escribe && req.isSetSupported('WordApi', '1.4');
  el('aviso-api').hidden = escribe;
  el('cambios').disabled = !extra;
  if (!extra) el('bloque-cambios').title = 'Necesita WordApi 1.4 (Word de Microsoft 365).';
  verSalud();
  const d = Office.context?.diagnostics || {};
  bitacora('panel_abierto', { nivel: escribe ? 'info' : 'aviso', host: String(info.host || ''), plataforma: d.platform, version_office: d.version, word_api_1_3: escribe, word_api_1_4: extra });
  mirarSeleccion();
});
globalThis.yupanaRefrescar = verSalud;

// Dice sobre qué se va a trabajar: la selección si hay una; si no, todo el documento.
function mirarSeleccion() {
  const doc = Office.context?.document;
  if (!escribe || !doc?.addHandlerAsync) return;
  let espera = null;
  const ver = async () => {
    if (ocupado) return;
    try { const { alcance } = await leerTexto(); el('detalleY').textContent = alcance === 'seleccion' ? 'Trabajaré sobre la selección' : ''; } catch { /* se lee de nuevo al enviar */ }
  };
  doc.addHandlerAsync(Office.EventType.DocumentSelectionChanged, () => { clearTimeout(espera); espera = setTimeout(ver, 400); });
  ver();
}

function ocultarResultados() {
  for (const id of ['vista-texto', 'vista-revision', 'vista-respuesta']) el(id).hidden = true;
  el('avisos').textContent = '';
}

function ocupacion(estado) {
  ocupado = estado;
  for (const id of ['generar']) el(id).disabled = estado;
  for (const id of ['reemplazar', 'insertar', 'insertar-inicio', 'insertar-final', 'aplicar-todas', 'comentar-todas']) el(id).disabled = estado || !escribe;
  el('comentar-todas').disabled = estado || !extra;
  // Las tarjetas de sugerencias se pintan con el estado de ocupación: se repintan cuando cambia.
  if (!el('vista-revision').hidden) pintarSugerencias();
}

// ---------- Leer el documento ----------
const normalizar = t => String(t || '').replace(/\r\n?|\u000b/g, '\n').replace(/[\u0007\u000c]/g, '').replace(/\n{3,}/g, '\n\n').trim();
async function leerTexto() {
  return Word.run(async context => {
    const sel = context.document.getSelection(), body = context.document.body;
    sel.load('text'); body.load('text');
    await context.sync();
    const elegido = normalizar(sel.text), todo = normalizar(body.text);
    return elegido ? { alcance: 'seleccion', texto: elegido } : { alcance: todo ? 'documento' : 'ninguno', texto: todo };
  });
}

// ---------- Conversación ----------
// El último resultado, tal como lo dejó la persona, para que el modelo pueda corregirlo en el turno siguiente.
function comoAsistente() {
  const { accion, cuerpo } = ultimo;
  if (accion === 'redactar' || accion === 'resumir') return { accion, bloques: deTexto(el('borrador').value) };
  if (accion === 'reescribir') return { accion, texto: el('borrador').value };
  if (accion === 'revisar') return { accion, sugerencias: cuerpo.sugerencias.map(({ original, sugerencia, tipo, motivo }) => ({ original, sugerencia, tipo, motivo })) };
  return { accion, respuesta: cuerpo.respuesta, citas: cuerpo.citas };
}
const TITULOS = { redactar: 'Borrador', resumir: 'Resumen', reescribir: 'Versión nueva', revisar: 'Revisión', preguntar: 'Respuesta', conversar: 'Respuesta' };
function textoPrevio() {
  const { accion, cuerpo } = ultimo;
  if (accion === 'revisar') return sugerencias.map(s => s.original + ' → ' + s.sugerencia + (ESTADOS[s.estado] ? ' (' + ESTADOS[s.estado].toLowerCase() + ')' : '')).join('\n') || 'Sin observaciones.';
  return cuerpo.respuesta || el('borrador').value;
}

el('generar').onclick = async () => {
  if (ocupado) return;
  const pedido = el('pedido').value.trim();
  if (!pedido) return statusText('Escribe qué necesitas.');
  const previo = ultimo && { rol: 'asistente', texto: JSON.stringify(comoAsistente()) };
  const avisosPrevios = ultimo?.cuerpo.avisos;
  if (previo) hilo().archivar(TITULOS[ultimo.accion], textoPrevio());
  hilo().usuario(pedido);
  el('pedido').value = '';
  ocultarResultados();
  ocupacion(true);
  el('reintentar').hidden = true;
  const t0 = Date.now();
  let leido = { alcance: 'ninguno', texto: '' }, listo = false;
  try {
    statusText('Leyendo el documento…', 'trabajando');
    try { leido = await leerTexto(); }
    catch (e) { throw Error('Word no dejó leer el texto: ' + textoError(e)); }
    const recortado = leido.texto.length > MAX_TEXTO;
    if (leido.alcance === 'seleccion') hilo().nota('Sobre la selección');
    controlador = typeof AbortController === 'function' ? new AbortController() : null;
    el('cancelar').hidden = !controlador;
    statusText('Pensando…', 'trabajando');
    hilo().bajar();
    const reloj = () => { if (ocupado && el('status').className === 'trabajando') { statusText('Pensando… ' + Math.round((Date.now() - t0) / 1000) + ' s', 'trabajando'); setTimeout(reloj, 1000); } };
    setTimeout(reloj, 1000);
    const turnos = previo ? [...historial, previo] : historial;
    const solicitud = { method: 'POST', headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ pedido, historial: turnos, alcance: leido.alcance, texto: leido.texto.slice(0, MAX_TEXTO), recortado }) };
    if (controlador) solicitud.signal = controlador.signal;
    const r = await fetch('/api/chat', solicitud);
    let cuerpo = null;
    try { cuerpo = await r.json(); } catch { /* sin JSON */ }
    if (!r.ok) throw Error((cuerpo && cuerpo.error) || 'El servidor respondió con HTTP ' + r.status + '.');
    historial = [...turnos, { rol: 'usuario', texto: pedido }];
    ultimo = { accion: cuerpo.accion, alcance: leido.alcance, texto: leido.texto, recortado, cuerpo };
    listo = true;
    mostrarResultado();
    bitacora('accion', { ok: true, accion: cuerpo.accion, alcance: leido.alcance, turno: historial.length, ms: Date.now() - t0, caracteres: leido.texto.length,
      avisos: cuerpo.avisos && cuerpo.avisos.length ? cuerpo.avisos.map(a => a.tipo) : undefined });
  } catch (error) {
    // Nada se pierde: el pedido vuelve a la caja y el borrador anterior sigue ahí.
    hilo().quitarUltimo();
    if (previo) hilo().quitarUltimo();
    el('pedido').value = pedido;
    if (ultimo && !listo) { mostrarVista(); mostrarAvisos(avisosPrevios); }
    if (error.name === 'AbortError') statusText('Cancelado. No se cambió nada en el documento.');
    else { mostrarError('No pude completar el pedido. ', error.message); el('reintentar').hidden = false; }
    bitacora('accion', { nivel: error.name === 'AbortError' ? 'info' : 'error', ok: false, accion: 'chat', alcance: leido.alcance, ms: Date.now() - t0,
      cancelado: error.name === 'AbortError' || undefined, error: textoError(error) });
  } finally {
    controlador = null;
    el('cancelar').hidden = true;
    const reintentar = !el('reintentar').hidden;
    ocupacion(false);
    el('reintentar').hidden = !reintentar;
    hilo().bajar();
  }
};
globalThis.yupanaNueva = () => {
  historial = []; ultimo = null; sugerencias = [];
  ocultarResultados(); statusText(''); el('reintentar').hidden = true;
  hilo().limpiar();
};
el('cancelar').onclick = () => { if (controlador) controlador.abort(); };
el('reintentar').onclick = () => { el('reintentar').hidden = true; el('generar').onclick(); };

function mostrarAvisos(avisos) {
  const caja = el('avisos');
  caja.textContent = '';
  for (const a of avisos || []) {
    const p = document.createElement('p');
    p.className = 'aviso';
    p.textContent = a.mensaje + (a.cifras && a.cifras.length ? ' (' + a.cifras.join('; ') + ')' : '');
    caja.appendChild(p);
  }
}

// ---------- Resultados ----------
const MARCAS = { titulo: '# ', subtitulo: '## ', vineta: '- ', parrafo: '' };
function aTexto(bloques) { return bloques.map(b => MARCAS[b.tipo] + b.texto).join('\n'); }
function deTexto(t) {
  const bloques = [];
  for (const linea of String(t || '').split('\n')) {
    const l = linea.trim();
    if (!l) continue;
    let m;
    if ((m = /^##\s+(.+)$/.exec(l))) bloques.push({ tipo: 'subtitulo', texto: m[1].trim() });
    else if ((m = /^#\s+(.+)$/.exec(l))) bloques.push({ tipo: 'titulo', texto: m[1].trim() });
    else if ((m = /^[-•*]\s+(.+)$/.exec(l))) bloques.push({ tipo: 'vineta', texto: m[1].trim() });
    else bloques.push({ tipo: 'parrafo', texto: l });
  }
  return bloques;
}

const VISTAS = { revisar: 'vista-revision', preguntar: 'vista-respuesta', conversar: 'vista-respuesta' };
function mostrarVista() { el(VISTAS[ultimo.accion] || 'vista-texto').hidden = false; }

function mostrarResultado() {
  const { accion, alcance, recortado, cuerpo } = ultimo;
  mostrarAvisos(cuerpo.avisos);
  if (accion === 'revisar') return mostrarSugerencias();
  if (accion === 'preguntar' || accion === 'conversar') return mostrarRespuesta();
  el('borrador').value = accion === 'reescribir' ? cuerpo.texto : aTexto(cuerpo.bloques);
  el('ayuda-marcas').hidden = accion === 'reescribir';
  el('titulo-texto').textContent = TITULOS[accion];
  // Reemplazar solo tiene sentido si lo que se reescribió fue la selección.
  el('reemplazar').hidden = !(accion === 'reescribir' && alcance === 'seleccion' && !recortado);
  el('insertar').hidden = accion === 'reescribir' && alcance === 'documento';
  el('insertar').textContent = accion === 'reescribir' ? 'Insertar debajo' : 'Insertar en el cursor';
  el('insertar-inicio').hidden = accion !== 'resumir';
  el('insertar-final').hidden = !(accion === 'reescribir' && alcance === 'documento');
  el('vista-texto').hidden = false;
  statusText('Revísalo antes de llevarlo al documento, o pide un cambio abajo.');
}

// ---------- Escribir en Word ----------
const ESTILOS = { titulo: 'Heading1', subtitulo: 'Heading2', parrafo: 'Normal', vineta: 'ListParagraph' };
// Word interpreta «^» como código especial en la búsqueda: se duplica para buscarlo literal.
const buscable = t => t.replace(/\^/g, '^^');

// Activa el control de cambios solo mientras dura la escritura, si la persona lo pidió, y deja el modo como estaba.
async function conCambios(context, fn) {
  if (!(extra && el('cambios').checked)) return fn();
  const doc = context.document;
  doc.load('changeTrackingMode');
  await context.sync();
  const antes = doc.changeTrackingMode;
  doc.changeTrackingMode = 'TrackAll';
  try { return await fn(); } finally { doc.changeTrackingMode = antes; await context.sync(); }
}

// Viñetas nativas de Word: cada tramo seguido de viñetas es una lista. Si el cursor estaba dentro de una lista, los
// párrafos nuevos la heredan: primero se sueltan, para no continuar la lista de la persona.
async function ponerVinetas(context, puestos) {
  for (const x of puestos) x.p.load('isListItem');
  await context.sync();
  for (const x of puestos) if (x.p.isListItem) { x.p.detachFromList(); x.p.leftIndent = 0; x.p.firstLineIndent = 0; }
  const listas = [];
  puestos.forEach((x, i) => {
    if (!x.vineta) return;
    if (i && puestos[i - 1].vineta) return listas[listas.length - 1].resto.push(x.p);
    const lista = x.p.startNewList();
    lista.load('id');
    listas.push({ lista, resto: [] });
  });
  if (!listas.length) return context.sync();
  await context.sync();
  for (const { lista, resto } of listas) {
    lista.setLevelBullet(0, 'Solid');
    for (const p of resto) p.attachToList(lista.id, 0);
  }
  await context.sync();
}

async function insertarBloques(bloques, donde) {
  await Word.run(async context => {
    const sel = context.document.getSelection();
    const body = context.document.body;
    await conCambios(context, async () => {
      let previo = null;
      const puestos = [];
      for (const b of bloques) {
        const p = previo ? previo.insertParagraph(b.texto, 'After')
          : donde === 'inicio' ? body.insertParagraph(b.texto, 'Start')
          : donde === 'final' ? body.insertParagraph(b.texto, 'End')
          : sel.insertParagraph(b.texto, 'After');
        p.styleBuiltIn = ESTILOS[b.tipo] || 'Normal';
        previo = p;
        puestos.push({ p, vineta: b.tipo === 'vineta' });
      }
      await context.sync();
      await ponerVinetas(context, puestos);
    });
  });
}

async function llevarAlDocumento(donde) {
  if (ocupado || !escribe || !ultimo) return;
  const { accion } = ultimo;
  const contenido = el('borrador').value.trim();
  if (!contenido) return statusText('El borrador está vacío.', 'mal');
  const bloques = accion === 'reescribir'
    ? contenido.split('\n').map(t => t.trim()).filter(Boolean).map(t => ({ tipo: 'parrafo', texto: t }))
    : deTexto(contenido);
  ocupacion(true);
  const t0 = Date.now();
  try {
    if (donde === 'reemplazar') {
      await Word.run(async context => {
        const sel = context.document.getSelection();
        sel.load('text');
        await context.sync();
        // Si la persona movió la selección después de generar, no se reemplaza otro texto por error.
        if (normalizar(sel.text) !== ultimo.texto) { const e = Error('SELECCION_CAMBIO'); e.code = 'SeleccionCambio'; throw e; }
        await conCambios(context, async () => { sel.insertText(contenido, 'Replace'); await context.sync(); });
      });
    } else await insertarBloques(bloques, donde);
    const lugar = { reemplazar: 'Reemplacé la selección', cursor: 'Agregué el texto después del cursor', inicio: 'Agregué el texto al inicio del documento', final: 'Agregué el texto al final del documento' }[donde];
    statusText(lugar + (extra && el('cambios').checked ? ', con control de cambios.' : '. Si no te convence, Ctrl+Z lo deshace.'));
    bitacora('insertar', { ok: true, accion, donde, ms: Date.now() - t0, bloques: bloques.length, control_cambios: extra && el('cambios').checked });
  } catch (error) {
    if (error.code === 'SeleccionCambio') statusText('La selección cambió desde que generé la versión nueva. Vuelve a seleccionar el texto original, o usa «Insertar debajo».', 'mal');
    else statusText('Word: ' + textoError(error), 'mal');
    bitacora('insertar', { nivel: error.code === 'SeleccionCambio' ? 'aviso' : 'error', ok: false, accion, donde, ms: Date.now() - t0, error: textoError(error), codigo: error.code });
  } finally { ocupacion(false); }
}
el('reemplazar').onclick = () => llevarAlDocumento('reemplazar');
el('insertar').onclick = () => llevarAlDocumento('cursor');
el('insertar-inicio').onclick = () => llevarAlDocumento('inicio');
el('insertar-final').onclick = () => llevarAlDocumento('final');

async function copiar(texto) {
  try {
    if (navigator.clipboard && navigator.clipboard.writeText) { await navigator.clipboard.writeText(texto); return true; }
  } catch { /* el portapapeles puede estar bloqueado en el panel */ }
  return false;
}
el('copiar').onclick = async () => {
  if (await copiar(el('borrador').value)) return statusText('Copiado.');
  if (el('borrador').select) el('borrador').select();
  statusText('Seleccioné el texto: cópialo con Ctrl+C.');
};

// ---------- Revisión ----------
const NOMBRE_TIPO = { ortografia: 'Ortografía', gramatica: 'Gramática', puntuacion: 'Puntuación', estilo: 'Estilo', claridad: 'Claridad' };
let sugerencias = [];

function mostrarSugerencias() {
  sugerencias = ultimo.cuerpo.sugerencias.map((s, i) => ({ ...s, i, estado: 'pendiente' }));
  el('vista-revision').hidden = false;
  el('acciones-todas').hidden = !sugerencias.length;
  el('resumen-revision').textContent = sugerencias.length
    ? sugerencias.length + (sugerencias.length === 1 ? ' sugerencia. ' : ' sugerencias. ') + 'Aplica o comenta cada una, o todas a la vez.'
    : 'No encontré nada que corregir.';
  pintarSugerencias();
  statusText(sugerencias.length ? 'Revisa cada sugerencia: nada cambia en el documento hasta que la apliques.' : '');
}

function boton(texto, clase, onclick, deshabilitado) {
  const b = document.createElement('button');
  b.textContent = texto;
  b.className = clase;
  b.onclick = onclick;
  b.disabled = !!deshabilitado;
  return b;
}
function parrafo(clase, texto) { const p = document.createElement('div'); p.className = clase; p.textContent = texto; return p; }

const ESTADOS = { aplicada: 'Aplicada', comentada: 'Comentario agregado', descartada: 'Descartada', no_encontrada: 'Ya no está en el documento' };
function pintarSugerencias() {
  const caja = el('sugerencias');
  caja.textContent = '';
  for (const s of sugerencias) {
    const t = document.createElement('div');
    t.className = 'tarjeta' + (s.estado === 'pendiente' ? '' : ' hecha');
    t.appendChild(parrafo('tipo', NOMBRE_TIPO[s.tipo] || 'Estilo'));
    t.appendChild(parrafo('antes', s.original));
    t.appendChild(parrafo('despues', s.sugerencia));
    if (s.motivo) t.appendChild(parrafo('motivo', s.motivo));
    if (s.veces > 1 && s.estado === 'pendiente') t.appendChild(parrafo('nota', 'Aparece ' + s.veces + ' veces: se cambia la primera.'));
    if (s.estado === 'pendiente') {
      const fila = document.createElement('div');
      fila.className = 'fila';
      fila.appendChild(boton('Aplicar', 'mini', () => actuar([s], 'aplicar'), ocupado || !escribe));
      fila.appendChild(boton('Comentar', 'mini secundario', () => actuar([s], 'comentar'), ocupado || !extra));
      fila.appendChild(boton('Ver', 'mini secundario', () => irA(s.original), ocupado || !escribe));
      fila.appendChild(boton('Descartar', 'mini secundario', () => { s.estado = 'descartada'; bitacora('sugerencia', { que: 'descartar', ok: true, tipo_sugerencia: s.tipo }); pintarSugerencias(); }, ocupado));
      t.appendChild(fila);
    } else t.appendChild(parrafo('nota', ESTADOS[s.estado]));
    caja.appendChild(t);
  }
  const quedan = sugerencias.filter(s => s.estado === 'pendiente').length;
  el('aplicar-todas').disabled = ocupado || !escribe || !quedan;
  el('comentar-todas').disabled = ocupado || !extra || !quedan;
}

// Aplica o comenta varias sugerencias en una sola pasada. Cada una busca su texto original en el documento
// (no en la selección, que pudo moverse) y actúa sobre la primera coincidencia.
async function actuar(lista, que) {
  const pendientes = lista.filter(s => s.estado === 'pendiente');
  if (ocupado || !pendientes.length) return;
  ocupacion(true);
  const t0 = Date.now();
  let hechas = 0, perdidas = 0;
  try {
    await Word.run(async context => {
      const body = context.document.body;
      const busquedas = pendientes.map(s => { const r = body.search(buscable(s.original), { matchCase: true }); r.load('items'); return r; });
      await context.sync();
      await conCambios(context, async () => {
        pendientes.forEach((s, k) => {
          const rango = busquedas[k].items[0];
          if (!rango) { s.estado = 'no_encontrada'; perdidas++; return; }
          if (que === 'aplicar') { rango.insertText(s.sugerencia, 'Replace'); s.estado = 'aplicada'; }
          else { rango.insertComment('Yupana · ' + (NOMBRE_TIPO[s.tipo] || 'Estilo') + ': «' + s.sugerencia + '»' + (s.motivo ? '. ' + s.motivo : '')); s.estado = 'comentada'; }
          hechas++;
        });
        await context.sync();
      });
    });
    const verbo = que === 'aplicar' ? (hechas === 1 ? 'Apliqué 1 sugerencia' : 'Apliqué ' + hechas + ' sugerencias') : (hechas === 1 ? 'Dejé 1 comentario' : 'Dejé ' + hechas + ' comentarios');
    statusText(verbo + (perdidas ? '. ' + perdidas + ' ya no estaba' + (perdidas === 1 ? '' : 'n') + ' en el documento.' : '.'));
    bitacora('sugerencia', { que, ok: true, ms: Date.now() - t0, hechas, no_encontradas: perdidas || undefined, control_cambios: que === 'aplicar' && extra && el('cambios').checked });
  } catch (error) {
    statusText('Word: ' + textoError(error), 'mal');
    bitacora('sugerencia', { nivel: 'error', que, ok: false, ms: Date.now() - t0, error: textoError(error), codigo: error.code });
  } finally { ocupacion(false); }
}
el('aplicar-todas').onclick = () => actuar(sugerencias, 'aplicar');
el('comentar-todas').onclick = () => actuar(sugerencias, 'comentar');

// Selecciona en el documento la primera aparición del texto (para ver una sugerencia o una cita).
async function irA(fragmento) {
  if (!escribe) return;
  try {
    const encontrado = await Word.run(async context => {
      const r = context.document.body.search(buscable(fragmento), { matchCase: true });
      r.load('items');
      await context.sync();
      if (!r.items.length) return false;
      r.items[0].select();
      await context.sync();
      return true;
    });
    statusText(encontrado ? '' : 'Ese texto ya no está en el documento.', encontrado ? '' : 'mal');
    bitacora('sugerencia', { que: 'ver', ok: encontrado });
  } catch (error) { statusText('Word: ' + textoError(error), 'mal'); }
}

// ---------- Respuesta ----------
function mostrarRespuesta() {
  const { respuesta, citas = [], calculo } = ultimo.cuerpo;
  el('respuesta').textContent = respuesta + (calculo ? '\n\nCálculo: ' + calculo : '');
  const lista = el('citas');
  lista.textContent = '';
  for (const c of citas) {
    const li = document.createElement('li');
    li.appendChild(parrafo('', '«' + c + '»'));
    li.appendChild(boton('Ir a la cita', 'mini secundario', () => irA(c), !escribe));
    lista.appendChild(li);
  }
  el('vista-respuesta').hidden = false;
  statusText(ultimo.accion === 'conversar' ? '' : citas.length ? 'Las citas vienen del documento: «Ir a la cita» las selecciona.' : 'Respuesta sin citas del documento: verifícala antes de usarla.');
}
el('copiar-respuesta').onclick = async () => {
  statusText(await copiar(el('respuesta').textContent) ? 'Copiado.' : 'No pude copiar: selecciona el texto de la respuesta y usa Ctrl+C.');
};
