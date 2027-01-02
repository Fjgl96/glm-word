// Word y página simulados para probar panel.js en Node. El documento es una lista de párrafos; la selección
// es un tramo de un párrafo. Solo implementa lo que usa el panel (WordApi 1.3 y 1.4).
import fs from 'node:fs';
import vm from 'node:vm';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');

// Nombres que acepta styleBuiltIn en Word (Word.BuiltInStyleName). «ListBullet» no existe: Word responde InvalidArgument.
const ESTILOS_WORD = new Set(['Normal', 'Heading1', 'Heading2', 'Heading3', 'Title', 'Subtitle', 'ListParagraph', 'Quote', 'NoSpacing']);

export function documentoFalso(textos = [], { seleccion } = {}) {
  const doc = {
    parrafos: textos.map(t => ({ texto: t, estilo: 'Normal' })),
    comentarios: [], escrituras: [], changeTrackingMode: 'Off',
    seleccion: null, listas: 0,
  };
  const idx = p => { const i = doc.parrafos.indexOf(p); if (i < 0) throw Error('Párrafo eliminado'); return i; };
  const registrar = (que, texto) => doc.escrituras.push({ que, texto, seguimiento: doc.changeTrackingMode });
  function nuevoParrafo(texto, posicion) {
    const partes = String(texto).split('\n');
    const nuevos = partes.map(t => ({ texto: t, estilo: 'Normal' }));
    doc.parrafos.splice(posicion, 0, ...nuevos);
    return nuevos;
  }
  // Rango dentro de un párrafo (inicio..fin). Un rango de párrafo completo cubre todo su texto.
  function rango(p, inicio, fin) {
    const r = {
      get text() { return fin === undefined ? p.texto : p.texto.slice(inicio, fin); },
      load() { return r; },
      set styleBuiltIn(v) { if (!ESTILOS_WORD.has(v)) throw Object.assign(Error('InvalidArgument'), { code: 'InvalidArgument' }); p.estilo = v; }, get styleBuiltIn() { return p.estilo; },
      insertParagraph(texto, lugar) {
        if (!['Before', 'After'].includes(lugar)) throw Error('InvalidArgument');
        const [np] = nuevoParrafo(texto, idx(p) + (lugar === 'After' ? 1 : 0));
        np.lista = p.lista;
        registrar('parrafo', texto);
        return rango(np);
      },
      get isListItem() { return !!p.lista; },
      detachFromList() { if (!p.lista) throw Error('GeneralException'); p.lista = undefined; },
      startNewList() {
        if (p.lista) throw Error('GeneralException');
        const lista = { id: ++doc.listas, load() {}, setLevelBullet(nivel, tipo) { lista.marca = tipo; } };
        p.lista = lista;
        return lista;
      },
      attachToList(id) {
        const q = doc.parrafos.find(x => x.lista && x.lista.id === id);
        if (!q) throw Error('ItemNotFound');
        p.lista = q.lista;
      },
      insertText(texto, lugar) {
        if (lugar !== 'Replace') throw Error('Solo Replace en la simulación');
        const a = inicio ?? 0, b = fin ?? p.texto.length;
        const lineas = String(texto).split('\n');
        const cola = p.texto.slice(b);
        p.texto = p.texto.slice(0, a) + lineas[0] + (lineas.length === 1 ? cola : '');
        if (lineas.length > 1) {
          const extras = nuevoParrafo(lineas.slice(1).join('\n'), idx(p) + 1);
          extras[extras.length - 1].texto += cola;
        }
        fin = a + lineas[0].length; inicio = a;
        registrar('reemplazo', texto);
        return r;
      },
      insertComment(texto) { doc.comentarios.push({ sobre: r.text, texto, seguimiento: doc.changeTrackingMode }); return {}; },
      select() { doc.seleccion = { p, inicio: inicio ?? 0, fin: fin ?? p.texto.length }; },
    };
    return r;
  }
  const body = {
    get text() { return doc.parrafos.map(p => p.texto).join('\r'); },
    load() { return body; },
    insertParagraph(texto, lugar) {
      const [np] = nuevoParrafo(texto, lugar === 'Start' ? 0 : doc.parrafos.length);
      registrar('parrafo', texto);
      return rango(np);
    },
    search(q, opciones = {}) {
      const literal = q.replace(/\^\^/g, '^');
      const items = [];
      for (const p of doc.parrafos) {
        const h = opciones.matchCase ? p.texto : p.texto.toLowerCase(), n = opciones.matchCase ? literal : literal.toLowerCase();
        let i = -1;
        while ((i = h.indexOf(n, i + 1)) >= 0) items.push(rango(p, i, i + literal.length));
      }
      return { items, load() {} };
    },
  };
  if (seleccion) {
    const [i, inicio, fin] = seleccion;
    doc.seleccion = { p: doc.parrafos[i], inicio, fin };
  }
  doc.contexto = () => ({
    document: {
      body,
      getSelection: () => doc.seleccion ? rango(doc.seleccion.p, doc.seleccion.inicio, doc.seleccion.fin) : rango(doc.parrafos[0] || nuevoParrafo('', 0)[0], 0, 0),
      load() {},
      get changeTrackingMode() { return doc.changeTrackingMode; },
      set changeTrackingMode(v) { doc.changeTrackingMode = v; },
    },
    sync: async () => {},
  });
  doc.textos = () => doc.parrafos.map(p => p.texto);
  return doc;
}

function nodoFalso(id, tag = 'div') {
  const n = {
    id, tag, value: '', hidden: false, disabled: false, checked: false, onclick: null, onchange: null, className: '', title: '', placeholder: '',
    children: [], _texto: '', options: [],
    get textContent() { return n._texto + n.children.map(c => c.textContent).join(' '); },
    set textContent(v) { n._texto = String(v); n.children = []; },
    appendChild(c) { n.children.push(c); return c; },
    setAttribute() {}, removeAttribute() {}, select() { n.seleccionado = true; }, focus() {},
  };
  return n;
}

// Corre panel.js con un Word simulado y un servidor simulado (servidor(cuerpo) → { status, json }).
export function panelSimulado({ doc = documentoFalso(['']), servidor, api13 = true, api14 = true, portapapeles } = {}) {
  const nodos = {};
  const el = id => (nodos[id] ||= nodoFalso(id));
  const eventos = [], pedidos = [];
  const fetchFalso = async (url, init) => {
    if (url === '/api/log') { eventos.push(...JSON.parse(init.body).eventos); return { ok: true, json: async () => ({}) }; }
    if (url === '/api/salud') return { ok: true, json: async () => ({ app: 'glm-word', version: '0', modelo: 'glm-prueba', proveedor: 'api.prueba', key: true }) };
    if (url === '/api/chat') {
      const cuerpo = JSON.parse(init.body);
      pedidos.push(cuerpo);
      const r = await servidor(cuerpo, init);
      return { ok: r.status < 400, status: r.status, json: async () => r.json };
    }
    throw Error('ruta inesperada ' + url);
  };
  const Word = { run: async fn => fn(doc.contexto()) };
  let listo;
  const Office = {
    HostType: { Word: 'Word' }, onReady: f => { listo = f; },
    context: { requirements: { isSetSupported: (_s, v) => v === '1.3' ? api13 : v === '1.4' ? api14 : true }, diagnostics: { platform: 'PC', version: '16.0' } },
  };
  const hilo = [];
  const YupanaHilo = { usuario: x => hilo.push({ rol: 'usuario', texto: x }), archivar: (titulo, x) => hilo.push({ rol: 'previa', titulo, texto: x }), nota: x => { hilo.at(-1).nota = x; }, quitarUltimo: () => hilo.pop(), limpiar: () => { hilo.length = 0; }, bajar() {} };
  const timers = [];
  const ctx = {
    document: { getElementById: el, createElement: tag => nodoFalso('', tag) }, Office, Word, YupanaHilo, fetch: fetchFalso,
    navigator: portapapeles ? { clipboard: { writeText: async t => { portapapeles.push(t); } } } : {},
    Blob, JSON, Date, Math, String, Number, Array, Object, Error, Promise, Map, Set, RegExp, AbortController,
    setTimeout: f => { timers.push(f); return timers.length; }, clearTimeout: () => {}, addEventListener: () => {},
  };
  vm.runInNewContext(fs.readFileSync(path.join(ROOT, 'panel.js'), 'utf8'), ctx);
  listo({ host: 'Word' });
  const esperar = () => new Promise(r => setTimeout(r, 0));
  const vaciar = async () => { await esperar(); while (timers.length) timers.shift()(); await esperar(); };
  // Recorre las tarjetas de sugerencias y devuelve sus botones por etiqueta.
  const tarjetas = () => el('sugerencias').children.map(t => {
    const fila = t.children.find(c => c.className === 'fila');
    const botones = Object.fromEntries((fila ? fila.children : []).map(b => [b._texto, b]));
    return { texto: t.textContent, botones };
  });
  // Hilo simulado: lo que la persona ve arriba del resultado.
  return { el, hilo, doc, eventos, pedidos, vaciar, esperar, tarjetas, ctx };
}
