/* A small stand-in for Word, built on the browser's own ranges. Reading a property before load + sync, or changing a locked control, throws as Word does. */
(() => {
  const page = document.createElement('div'); page.id = 'doc'; page.hidden = true; addEventListener('DOMContentLoaded', () => document.body.append(page));
  let pending = []; const err = (c, m) => Object.assign(new Error(m || c), { code: c });
  let cursor = null, handler = null, nextId = 1; const settings = {}, tick = {};
  const lockCheck = n => { for (let e = n; e && e !== page; e = e.parentNode) if (e.dataset && e.dataset.locked === '1') throw err('AccessDenied', 'locked'); };
  const loadable = (o, props) => { const got = {}; o.load = () => { pending.push(() => { for (const k in props) got[k] = props[k](); }); return o; }; for (const k in props) Object.defineProperty(o, k, { get() { if (!(k in got)) throw err('PropertyNotLoaded', k + ' not loaded'); return got[k]; }, set(v) { o['$' + k](v); }, configurable: true }); return o; };
  const font = els => new Proxy({}, { set(t, k, v) { els().forEach(e => { lockCheck(e); if (k === 'superscript' && v) e.dataset.subscript = 'false'; e.dataset[k] = v; }); return true; } });
  const span = t => { const s = document.createElement('span'); s.textContent = t; return s; };
  const text = r => { const f = r.cloneContents(); return [...f.childNodes].some(n => n.localName === 'p') ? [...f.querySelectorAll('p')].map(p => p.textContent).join('\r') : f.textContent; };
  const rangeOf = n => { const r = document.createRange(); r.selectNode(n); return r; };
  const closest = (r, q) => { let n = r.commonAncestorContainer; if (n.nodeType === 3) n = n.parentNode; return n.closest(q); };
  function R(r) {
    const o = loadable({}, { text: () => text(r) }); o._r = r;
    o.getRange = w => { const c = r.cloneRange(); if (w === 'Start') c.collapse(true); if (w === 'End' || w === 'After') c.collapse(false); return R(c); };
    o.expandTo = x => { const c = r.cloneRange(); c.setEnd(x._r.endContainer, x._r.endOffset); return R(c); };
    o.compareLocationWith = x => { const res = {}; pending.push(() => { res.value = r.compareBoundaryPoints(Range.START_TO_START, x._r) < 0 ? 'Before' : 'After'; }); return res; };
    o.insertText = (t, w) => { lockCheck(r.commonAncestorContainer); if (w === 'Replace') r.deleteContents(); const s = span(t), c = r.cloneRange(); c.collapse(false); c.insertNode(s); return R2(rangeOf(s), [s]); };
    o.insertContentControl = () => { const c = document.createElement('cc'); c.dataset.id = nextId++; r.surroundContents(c); return CC(c); };
    o.select = w => { cursor = r.cloneRange(); if (w === 'Start') cursor.collapse(true); };
    Object.defineProperty(o, 'parentContentControlOrNullObject', { get: () => { const c = closest(r, 'cc'); if (!c) { const n = {}; n.load = () => (pending.push(() => { n.isNullObject = true; }), n); return n; } const x = CC(c); x.isNullObject = false; return x; } });
    Object.defineProperty(o, 'parentBody', { get: () => loadable({}, { type: () => window.mock.where || 'MainDoc' }) });
    Object.defineProperty(o, 'paragraphs', { get: () => ({ getFirst: () => P(closest(r, 'p')), getLast: () => P(closest(r, 'p')) }) }); return o;
  }
  const R2 = (r, els) => Object.assign(R(r), { font: font(() => els) });
  function P(p) { const r = document.createRange(); r.selectNodeContents(p); const o = R(r); delete o.insertText;
    o.insertText = (t, w) => { lockCheck(p); const s = span(t); p.append(s); return R2(rangeOf(s), [s]); }; o.font = font(() => [...p.querySelectorAll('span')]);
    o.insertParagraph = (t, w) => { const n = document.createElement('p'); if (t) n.append(span(t)); p.after(n); return P(n); };
    o.insertContentControl = () => { const c = document.createElement('cc'); c.dataset.id = nextId++; p.replaceWith(c); c.append(p); return CC(c); };
    for (const k of ['styleBuiltIn', 'leftIndent', 'firstLineIndent']) Object.defineProperty(o, k, { set(v) { lockCheck(p); p.dataset[k] = v; } }); return o; }
  function CC(c) { const inner = () => { const r = document.createRange(); r.selectNodeContents(c); return r; };
    const o = loadable({}, { id: () => +c.dataset.id, tag: () => c.dataset.tag || '', text: () => text(inner()), title: () => c.dataset.title }); o.$tag = v => { c.dataset.tag = v; }; o.$title = v => { c.dataset.title = v; }; Object.defineProperty(o, 'appearance', { set() {} }); Object.defineProperty(o, 'cannotEdit', { set(v) { c.dataset.locked = v ? '1' : '0'; } });
    o.getRange = w => { const r = w === 'Content' ? inner() : rangeOf(c); if (w === 'After' || w === 'End') r.collapse(false); if (w === 'Start') r.collapse(true); return R(r); };
    o.insertText = (t, w) => { lockCheck(c); const s = span(t); const ps = c.querySelectorAll('p'); if (ps.length) { if (w === 'Replace') { [...ps].slice(1).forEach(p => p.remove()); ps[0].replaceChildren(s); } else ps[ps.length - 1].append(s); } else if (w === 'Replace') c.replaceChildren(s); else c.append(s); window.mock.writes++; return R2(rangeOf(s), [s]); };
    o.insertParagraph = t => { lockCheck(c); const p = document.createElement('p'); if (t) p.append(span(t)); c.append(p); return P(p); };
    Object.defineProperty(o, 'paragraphs', { get: () => ({ getFirst: () => P(c.querySelector('p')) }) });
    o.delete = keep => { lockCheck(c); keep ? c.replaceWith(...c.childNodes) : c.remove(); }; return o; }
  const list = f => { const o = loadable({}, { items: () => { const l = f(); l.forEach(x => x.load && x.load()); pending.splice(0).forEach(p => p()); return l; } }); return o; };
  const body = { get contentControls() { const o = list(() => { const l = [...page.querySelectorAll('cc')].map(CC); return window.mock.shuffle ? l.reverse() : l; }); o.getByTag = t => list(() => [...page.querySelectorAll('cc')].filter(c => c.dataset.tag === t).map(CC)); return o; },
    get paragraphs() { return list(() => [...page.querySelectorAll('p')].map(P)); },
    insertParagraph: t => { const p = document.createElement('p'); if (t) p.append(span(t)); page.append(p); return P(p); },
    search: q => list(() => { const out = [], re = q[0] === ' ' ? / \{[^{}]*\}/g : /\{[^{}]*\}/g; const w = document.createTreeWalker(page, 4); for (let n; (n = w.nextNode());) for (const m of n.data.matchAll(re)) { const r = document.createRange(); r.setStart(n, m.index); r.setEnd(n, m.index + m[0].length); out.push(R(r)); } return out; }) };
  const doc = loadable({ body, getSelection: () => R(cursor.cloneRange()) }, { changeTrackingMode: () => window.mock.track }); doc.$changeTrackingMode = v => { window.mock.track = v; window.mock.modes.push(v); };
  window.Word = { run: async f => { const ctx = { document: doc, sync: async () => { pending.splice(0).forEach(p => p()); } }; const r = await f(ctx); await ctx.sync(); return r; } };
  window.Office = { onReady: async () => ({ host: 'Word' }), EventType: { DocumentSelectionChanged: 'sel' }, context: { requirements: { isSetSupported: () => true }, document: { settings: { get: k => settings[k] ?? JSON.parse(localStorage.doc || '{}')[k], set: (k, v) => { settings[k] = v; }, saveAsync: cb => { localStorage.doc = JSON.stringify(settings); cb(); } }, addHandlerAsync: (e, h) => { handler = h; } } } };
  window.mock = { track: 'TrackAll', modes: [], writes: 0, set: ps => { page.replaceChildren(...ps.map(t => { const p = document.createElement('p'); p.textContent = t; return p; })); },
    after: s => { const w = document.createTreeWalker(page, 4); for (let n; (n = w.nextNode());) { const i = n.data.indexOf(s); if (i >= 0) { cursor = document.createRange(); cursor.setStart(n, i + s.length); cursor.collapse(true); return handler && handler(); } } throw new Error('no text ' + s); },
    on: n => { const c = page.querySelectorAll('cc')[n]; cursor = document.createRange(); cursor.selectNodeContents(c); cursor.collapse(true); handler(); }, cut: n => { page.querySelectorAll('cc')[n].remove(); handler(); },
    text: () => [...page.querySelectorAll('p')].map(p => p.textContent).join('\n'), sup: () => [...page.querySelectorAll('cc')].filter(c => /^refdesk:/.test(c.dataset.tag)).map(c => c.querySelector('span').dataset.superscript) };
})();
