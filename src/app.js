const $ = s => document.querySelector(s), h = s => String(s ?? '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
const richH = s => h(s).replace(/&lt;(\/?(?:i|sup|sub))&gt;/g, '<$1>');
Object.assign(LOCALES, DATA.locales);
const INDEX = DATA.index, SHORT = /variable="container-title"[^>]*form="short"|form="short"[^>]*variable="container-title"|container-title-short|journalAbbreviation/;
const QUICK = [['apa', 'APA'], ['american-medical-association', 'AMA'], ['nlm-citation-sequence', 'Vancouver'], ['nature', 'Nature'], ['ieee', 'IEEE'], ['modern-language-association', 'MLA'], ['chicago-author-date', 'Chicago author-date'], ['harvard-cite-them-right', 'Harvard'], ['elsevier-harvard', 'Elsevier Harvard']];
const SAMPLES = [
  { id: 's1', type: 'article-journal', title: 'Molecular structure of nucleic acids: a structure for deoxyribose nucleic acid', author: [{ family: 'Watson', given: 'James D.' }, { family: 'Crick', given: 'Francis H. C.' }], issued: { 'date-parts': [[1953, 4, 25]] }, 'container-title': 'Nature', 'container-title-short': 'Nature', volume: '171', issue: '4356', page: '737-738', DOI: '10.1038/171737a0' },
  { id: 's2', type: 'book', title: 'The structure of scientific revolutions', author: [{ family: 'Kuhn', given: 'Thomas S.' }], issued: { 'date-parts': [[1962]] }, publisher: 'University of Chicago Press', 'publisher-place': 'Chicago' },
  { id: 's3', type: 'chapter', title: 'Sample chapter title', author: [{ family: 'Garcia', given: 'Maria L.' }, { family: 'Chen', given: 'Wei' }, { family: 'Okafor', given: 'Ngozi' }], editor: [{ family: 'Novak', given: 'Petra' }], 'container-title': 'Sample handbook', issued: { 'date-parts': [[2018]] }, publisher: 'Sample Press', 'publisher-place': 'London', page: '45-67' },
  { id: 's4', type: 'webpage', title: 'Sample guidance page', author: [{ literal: 'World Health Organization' }], 'container-title': 'World Health Organization', issued: { 'date-parts': [[2021, 3, 9]] }, accessed: { 'date-parts': [[2024, 1, 15]] }, URL: 'https://www.who.int/example' },
  { id: 's5', type: 'article-journal', title: 'Sample article with many authors', author: 'Adams Baker Clark Davis Evans Foster Green Hughes'.split(' ').map((f, i) => ({ family: f, given: 'JKLMNPRS'[i] + '. ' + 'ABCDEFGH'[i] + '.' })), issued: { 'date-parts': [[2022, 6]] }, 'container-title': 'Journal of Sample Studies', 'container-title-short': 'J Sample Stud', volume: '14', issue: '2', page: '1123-1131', DOI: '10.1000/sample' }];
const DEFAULT = { src: 'csl', id: 'nlm-citation-sequence', name: 'Vancouver' };
let S = { items: [], styles: [], current: { ...DEFAULT }, cache: {}, lastBackup: 0 };
let sel = null, picked = new Set(), shown = 200, editing = null, tplKind = 'article', paper = null;

/* ---------- storage ---------- */
const db = new Promise((ok, no) => { const r = indexedDB.open('refdesk', 1); r.onupgradeneeded = () => r.result.createObjectStore('kv'); r.onsuccess = () => ok(r.result); r.onerror = () => no(r.error); });
const load = async () => { const d = await db; return new Promise((ok, no) => { const r = d.transaction('kv').objectStore('kv').get('state'); r.onsuccess = () => ok(r.result); r.onerror = () => no(r.error); }); };
const chan = 'BroadcastChannel' in window ? new BroadcastChannel('refdesk') : null; let saveT;
const persist = async () => { clearTimeout(saveT); saveT = null; try { const d = await db; await new Promise((ok, no) => { const t = d.transaction('kv', 'readwrite'); t.objectStore('kv').put(S, 'state'); t.oncomplete = ok; t.onerror = t.onabort = () => no(t.error); }); chan && chan.postMessage(1); } catch (e) { toast("Couldn't save to this browser. Use Back up now so you don't lose changes."); } };
const save = () => { clearTimeout(saveT); saveT = setTimeout(persist, 250); };
addEventListener('pagehide', () => { if (saveT) persist(); }); document.addEventListener('visibilitychange', () => { if (document.hidden && saveT) persist(); });
if (chan) chan.onmessage = async () => { const s = await load(); if (s) { S = s; if (IN_WORD) adoptDocStyle(); editing = editing && S.styles.find(x => x.id === editing.id) || null; renderAll(); } };
let toastT; function toast(m) { $('#toast').textContent = m; $('#toast').classList.add('show'); clearTimeout(toastT); toastT = setTimeout(() => $('#toast').classList.remove('show'), 4500); }
function ask(msg, yes) { const d = $('#ask'); d.querySelector('p').textContent = msg; d.querySelector('.primary').textContent = yes; d.showModal(); return new Promise(ok => { d.onclick = e => { if (e.target.value) { d.close(); ok(e.target.value === 'yes'); } }; d.oncancel = () => ok(false); }); }
const plural = (n, w) => `${n} ${w}${n === 1 ? '' : 's'}`;
function download(blob, name) { const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name; a.click(); setTimeout(() => URL.revokeObjectURL(a.href), 30000); }
async function copy(t) { try { await navigator.clipboard.writeText(t); } catch (e) { const x = document.createElement('textarea'); x.value = t; document.body.append(x); x.select(); document.execCommand('copy'); x.remove(); } toast(`Copied ${t}. Paste it into your paper in Word.`); }

/* ---------- styles: text for the current one ---------- */
async function cslText(c) {
  if (c.src === 'mine') { const s = S.styles.find(x => x.id === c.id); if (!s) throw new Error('That style was deleted. Choose another one.'); const t = s.csl || styleToCsl(s.spec); await ensureLocale(t); return t; }
  if (DATA.csl[c.id]) return DATA.csl[c.id];
  if (!S.cache[c.id]) { let r; try { r = await fetch(`https://raw.githubusercontent.com/citation-style-language/styles/master/${c.id}.csl`); } catch (e) { throw new Error(`Couldn't download the style for ${c.name}. You need to be online the first time you use a journal's style.`); } if (!r.ok) throw new Error(`The style for ${c.name} is no longer in the library. Search for it again.`); S.cache[c.id] = await r.text(); save(); }
  await ensureLocale(S.cache[c.id]); return S.cache[c.id];
}
async function choose(c) { try { await cslText(c); } catch (e) { return toast(e.message); } S.current = c; save(); renderAll(); if (IN_WORD) await setDocStyle(); toast(`Now using ${c.name}`); }

/* ---------- library ---------- */
const people = it => { const l = it.author || it.editor || []; const n = l.map(a => a.literal || a.family || a.given); return n.length > 3 ? `${n[0]} et al.` : n.join(', '); };
function visible() {
  const q = $('#search').value.trim().toLowerCase().split(/\s+/).filter(Boolean).map(norm), by = $('#sort').value;
  let l = S.items; if (q.length) l = l.filter(i => { const t = norm([(i.author || []).map(a => (a.family || '') + (a.literal || '')).join(' '), i.title, i['container-title'], yearOf(i), i.keyword, i.DOI, i.note, i.num].join(' ')); return q.every(w => t.includes(w)); });
  const k = { author: i => norm(leadName(i)), year: i => yearOf(i) }[by];
  return [...l].sort((a, b) => by === 'num' ? a.num - b.num : by === 'added' ? (b.added || 0) - (a.added || 0) || b.num - a.num : by === 'year' ? k(b).localeCompare(k(a)) : k(a).localeCompare(k(b)));
}
function renderList() {
  const l = visible(), el = $('#list');
  if (!S.items.length) el.innerHTML = `<div class="empty"><h2>Bring your EndNote library over</h2><ol><li>In EndNote, select all your references.</li><li>Choose File, then Export, and set the file type to <b>XML</b>.</li><li>Import that file here.</li></ol><p>Reference numbers are kept, so codes like <span class="code">{Smith, 2020 #12}</span> in papers you've already started will keep working.</p><button class="primary" data-act="import">Import EndNote file</button><p class="soft" style="margin-top:18px">Starting fresh? Paste a DOI into the box at the top.</p></div>`;
  else if (!l.length) el.innerHTML = `<div class="empty soft">Nothing matches “${h($('#search').value)}”.</div>`;
  else el.innerHTML = l.slice(0, shown).map(i => `<div class="row ${sel === i.id ? 'on' : ''}" data-id="${i.id}"><input type="checkbox" ${picked.has(i.id) ? 'checked' : ''} aria-label="Select ${h(codeName(i))}"><div><button class="link t" style="text-decoration:none;color:inherit;font-size:inherit" data-act="open">${richH(i.title) || 'Untitled'}</button><div class="m">${h(people(i) || 'No author')}, ${h(yearOf(i) || 'no date')}${i['container-title'] ? ', ' + h(i['container-title']) : ''}</div></div>${IN_WORD ? '<button data-act="cite">Cite</button>' : `<button data-act="copy" title="${h('{' + codeFor(i) + '}')}">Copy code</button>`}</div>`).join('') + (l.length > shown ? `<div class="empty"><button data-act="more">Show more (${l.length - shown} left)</button></div>` : '');
  const sb = $('#selbar'), n = picked.size; sb.hidden = !n; if (n) sb.innerHTML = `<span>${n} selected</span><button data-act="${IN_WORD ? 'citesel' : 'copysel'}" class="primary">${IN_WORD ? 'Cite' + (n > 1 ? ' together' : '') : n > 1 ? 'Copy as one citation' : 'Copy code'}</button><button data-act="delsel">Delete</button><button data-act="clearsel">Clear</button>`;
}
const FIELDS = { 'container-title': 'Journal', 'container-title-short': 'Journal abbreviation', volume: 'Volume', issue: 'Issue', page: 'Pages', edition: 'Edition', publisher: 'Publisher', 'publisher-place': 'Place', DOI: 'DOI', URL: 'Web address', PMID: 'PubMed ID', ISBN: 'ISBN' };
const SHOW = { 'article-journal': ['container-title', 'container-title-short', 'volume', 'issue', 'page', 'DOI', 'PMID', 'URL'], book: ['publisher', 'publisher-place', 'edition', 'volume', 'ISBN', 'DOI'], chapter: ['container-title', 'publisher', 'publisher-place', 'edition', 'page', 'ISBN', 'DOI'], webpage: ['container-title', 'URL'], thesis: ['publisher', 'publisher-place', 'URL', 'DOI'], report: ['publisher', 'publisher-place', 'page', 'URL', 'DOI'] };
function renderDetail() {
  const it = S.items.find(i => i.id === sel), el = $('#detail');
  document.body.classList.toggle('detail', !!it);
  if (!it) { el.innerHTML = `<h2>How citing works</h2><ol><li>Copy a reference's code from the list.</li><li>Paste it into your Word paper where the citation goes. You can also type it yourself: <span class="code">{Smith, 2020}</span> is enough when only one reference matches.</li><li>When you're ready, save the paper and open it under <b>Format a paper</b>. You get back a copy with finished citations and a reference list.</li></ol><p class="soft">You can reformat the finished copy as often as you like, including for a different journal.</p><p class="small soft">Page number: <span class="code">{Smith, 2020 #12, p. 45}</span><br>Leave out the author: <span class="code">{, 2020 #12}</span><br>Several at once: <span class="code">{Smith, 2020 #12; Jones, 2019 #4}</span><br>Words before: <span class="code">{see \\Smith, 2020 #12}</span></p>`; return; }
  const used = SHOW[it.type] || Object.keys(FIELDS), show = [...used, ...Object.keys(FIELDS).filter(k => !used.includes(k) && it[k])], d = it.issued && it.issued['date-parts'] ? it.issued['date-parts'][0].join('-') : (it.issued && it.issued.literal) || '';
  const ta = (k, l, v, r, hint) => `<label class="f">${l}${hint ? ` <span>(${hint})</span>` : ''}<textarea data-k="${k}" rows="${r}">${h(v)}</textarea></label>`;
  el.innerHTML = `<div class="page" id="refPrev"></div><div class="actions"><button class="primary" data-act="${IN_WORD ? 'cite' : 'copy'}">${IN_WORD ? 'Cite' : 'Copy code'}</button><button data-act="del" class="danger">Delete</button><button data-act="close">Close</button></div><p class="code soft">{${h(codeFor(it))}}</p>
  <label class="f">Type<select data-k="type">${Object.entries(TYPES).map(([k, v]) => `<option value="${k}" ${k === it.type ? 'selected' : ''}>${v}</option>`).join('')}</select></label>
  ${ta('title', 'Title', it.title, 2, 'use &lt;i&gt; and &lt;/i&gt; for italics')}${ta('author', 'Authors', (it.author || []).map(nameToText).join('\n'), Math.min(6, Math.max(2, (it.author || []).length)), 'one per line, Smith, Jane A. End an organization with a comma')}
  ${it.type === 'chapter' || it.type === 'book' || it.type === 'paper-conference' || it.editor ? ta('editor', 'Editors', (it.editor || []).map(nameToText).join('\n'), 2, 'one per line') : ''}
  <div class="g2"><label class="f">Date<input data-k="issued" value="${h(d)}" placeholder="2020 or 2020-03-15"></label>${show.map(k => `<label class="f">${k === 'container-title' ? (it.type === 'chapter' ? 'Book title' : it.type === 'webpage' ? 'Website name' : FIELDS[k]) : k === 'publisher' && it.type === 'thesis' ? 'University' : FIELDS[k]}<input data-k="${k}" value="${h(it[k])}"></label>`).join('')}</div>
  ${ta('note', 'Your notes', it.note, 3)}${it.abstract ? `<details><summary>Abstract</summary><p class="small">${h(it.abstract)}</p></details>` : ''}`;
  previewRef(it);
}
async function previewRef(it) { const el = $('#refPrev'); if (!el) return; try { const f = formatAll(await cslText(S.current), S.items, [[{ id: it.id }]]); if (sel === it.id) el.innerHTML = f.bib[0] || ''; } catch (e) { el.textContent = e.message; } }
function setField(it, k, v) {
  v = v.trim();
  if (k === 'author' || k === 'editor') it[k] = namesFromText(v); else if (k === 'issued') { it.issued = parseDate(v, v); } else if (k === 'DOI') it.DOI = cleanDoi(v) || v; else it[k] = v;
  tidy(it); save(); renderList(); if (k === 'type') renderDetail(); else { previewRef(it); const c = $('#detail p.code'); if (c) c.textContent = '{' + codeFor(it) + '}'; }
}
function open(id) { sel = id; renderList(); renderDetail(); if (id && innerWidth < 861) $('#detail').scrollIntoView(); }
function addItems(list) { const r = mergeItems(S.items, list); save(); if (r.added.length) sel = r.added[r.added.length - 1].id; renderList(); renderDetail(); return r; }
let hits = [];
function showHits(html, label) { $('#hits').innerHTML = html ? `<div class="hh"><b>${label}</b><button data-act="closehits">Close</button></div>${html}` : ''; }
async function addFrom(text) {
  const bits = text.split(/\s*[\n]\s*|(?:\s*[;]\s*|\s+)(?=(?:https?:\/\/|doi:|pmid:|10\.\d{4,}\/|\d{7,8}(?:\s|$)))/i).filter(Boolean), ds = bits.map(detect), btn = $('#addForm button'); btn.disabled = true; btn.textContent = 'Looking up…';
  try {
    if (ds.length === 1 && ds[0].kind === 'title') { hits = await searchTitles(ds[0].id); showHits(hits.length ? hits.map((i, n) => `<div class="row" data-hit="${n}" style="grid-template-columns:minmax(0,1fr) auto"><div><div class="t">${richH(i.title)}</div><div class="m">${h(people(i) || 'No author')}, ${h(yearOf(i) || 'no date')}${i['container-title'] ? ', ' + h(i['container-title']) : ''}</div></div><button data-act="addhit">Add</button></div>`).join('') : '<div class="empty soft">No matches. Try fewer words, or use Enter by hand.</div>', 'Pick the right one'); return; }
    let ok = 0, dup = 0; const bad = [];
    for (const d of ds) { try { if (d.kind === 'url') { const it = addItems([{ type: 'webpage', title: new URL(d.id).hostname, URL: d.id }]); ok += it.added.length; toast('Added as a web page. Fill in its title and author on the right.'); if (ds.length === 1) { $('#addBox').value = ''; return; } continue; } if (d.kind === 'title') throw new Error(`Couldn't recognize "${d.id}"`); const r = addItems([await lookup(d)]); if (IN_WORD) { open(null); $('#sort').value = 'added'; $('#search').value = ''; renderList(); } ok += r.added.length; dup += r.skipped.length; if (!r.added.length) { const x = r.skipped[0], e = S.items.find(i => norm(i.title) === norm(x.title) || (x.DOI && i.DOI === x.DOI)); if (e) open(e.id); } } catch (e) { bad.push([d.id, e.message]); } }
    $('#addBox').value = bad.map(b => b[0]).join(' ');
    toast([ok && `Added ${plural(ok, 'reference')}`, dup && `${plural(dup, 'reference')} already in your library`, bad.length && bad[0][1]].filter(Boolean).join('. '));
  } catch (e) { toast(e.message); } finally { btn.disabled = false; btn.textContent = 'Add'; }
}
async function importFiles(files) {
  for (const f of files) try { const t = await f.text(), l = importAny(f.name, t); let extra = 0;
    if (/^\s*\{/.test(t)) { const j = JSON.parse(t); (j.styles || []).forEach(s => { if (!S.styles.some(x => x.id === s.id)) { S.styles.push(s); extra++; } }); }
    const r = addItems(l); sel = null; $('#sort').value = 'author'; renderAll(); toast(`Imported ${plural(r.added.length, 'reference')}${extra ? ` and ${plural(extra, 'style')}` : ''}${r.skipped.length ? `. Skipped ${r.skipped.length} already in your library` : ''}`); } catch (e) { toast(e instanceof SyntaxError ? `${f.name} is damaged and can't be read.` : e.message); }
}
$('#addForm').onsubmit = e => { e.preventDefault(); const v = $('#addBox').value.trim(); if (v) addFrom(v); };
$('#importBtn').onclick = () => $('#importFile').click(); $('#importFile').onchange = e => { importFiles([...e.target.files]); e.target.value = ''; };
$('#manualBtn').onclick = () => { const n = Math.max(0, ...S.items.map(i => i.num)) + 1, it = { id: 'r' + n, uid: newId(), num: n, type: 'article-journal', title: '', added: Date.now() }; S.items.push(it); save(); open(it.id); $('[data-k=title]').focus(); };
$('#backupBtn').onclick = () => { download(new Blob([JSON.stringify({ refdesk: 1, items: S.items, styles: S.styles }, null, 1)], { type: 'application/json' }), `refdesk-backup-${new Date().toISOString().slice(0, 10)}.json`); S.lastBackup = Date.now(); save(); toast('Backup saved to your downloads. Use Import file to restore it.'); };
$('#search').oninput = () => { shown = 200; renderList(); }; $('#sort').onchange = renderList;
async function remove(ids) { if (!await ask(`Delete ${plural(ids.length, 'reference')} from your library?`, 'Delete')) return; S.items = S.items.filter(i => !ids.includes(i.id)); picked.clear(); sel = null; save(); renderList(); renderDetail(); }
$('#library').onclick = e => {
  const a = e.target.dataset.act, row = e.target.closest('.row[data-id]'), id = row ? row.dataset.id : e.target.closest('#detail') ? sel : null, it = S.items.find(i => i.id === id);
  if (e.target.type === 'checkbox' && row) { picked.has(id) ? picked.delete(id) : picked.add(id); return renderList(); }
  if (a === 'cite') return citeIds([id]); if (a === 'citesel') return citeIds([...picked]); if (a === 'copy') return copy('{' + codeFor(it) + '}'); if (a === 'import') return $('#importFile').click(); if (a === 'more') { shown += 300; return renderList(); }
  if (a === 'copysel') return copy('{' + [...picked].map(x => codeFor(S.items.find(i => i.id === x))).join('; ') + '}'); if (a === 'clearsel') { picked.clear(); return renderList(); } if (a === 'delsel') return remove([...picked]);
  if (a === 'del') return remove([id]); if (a === 'close') return open(null); if (a === 'closehits') return showHits('');
  if (a === 'addhit') { const r = addItems([hits[e.target.closest('[data-hit]').dataset.hit]]); e.target.disabled = true; e.target.textContent = r.added.length ? 'Added' : 'Already have it'; $('#addBox').value = ''; return; }
  if (row) open(id);
};
$('#detail').onchange = e => { const k = e.target.dataset.k, it = S.items.find(i => i.id === sel); if (k && it) setField(it, k, e.target.value); };

/* ---------- styles tab ---------- */
let styleQ = '';
function searchStyles(q) {
  const w = q.toLowerCase().replace(/&/g, 'and').split(/\s+/).filter(Boolean), hit = t => { t = t.toLowerCase().replace(/&/g, 'and'); return w.every(x => t.includes(x)); }, out = [];
  INDEX.i.forEach(([id, t, n]) => { if (hit(t)) out.push({ id, name: t, n }); }); INDEX.d.forEach(([t, p]) => { if (hit(t)) out.push({ id: INDEX.i[p][0], name: t, n: INDEX.i[p][2] }); });
  const l = q.toLowerCase(); return out.sort((a, b) => (b.name.toLowerCase() === l) - (a.name.toLowerCase() === l) || b.name.toLowerCase().startsWith(l) - a.name.toLowerCase().startsWith(l) || a.name.length - b.name.length).slice(0, 60);
}
function renderStyles() {
  const el = $('#styles'); if (editing) return renderBuilder(el);
  el.innerHTML = `<div class="cols"><div><h1>Find your journal</h1><p class="soft">Over 10,000 journals already have a ready-made style. Search before building your own.</p><input id="styleSearch" type="search" placeholder="Journal name, such as The Lancet" aria-label="Search journals" value="${h(styleQ)}"><div id="styleHits"></div>
  <h2 style="margin-top:22px">Common styles</h2><div class="chips">${QUICK.map(([id, n]) => `<button data-quick="${id}">${n}</button>`).join('')}</div>
  <h2 style="margin-top:22px">Your styles</h2>${S.styles.length ? `<div class="results">${S.styles.map(s => `<div style="display:flex;gap:6px;align-items:center;padding:6px 10px;border-bottom:1px solid var(--line)"><span style="flex:1">${h(s.name)}</span><span style="display:flex;gap:6px" data-sid="${s.id}">${['Use', ...(s.csl ? [] : ['Edit']), 'Save file', 'Delete'].map(x => `<button style="width:auto;border:1px solid var(--line);border-radius:6px;padding:4px 9px" data-s="${x}">${x}</button>`).join('')}</span></div>`).join('')}</div>` : '<p class="soft">None yet.</p>'}
  <h2 style="margin-top:22px">Build a style</h2><p class="soft">For a journal that isn't listed. Start from whichever is closest, then adjust it to match the journal's instructions.</p><div class="chips">${Object.keys(PRESETS).map(p => `<button data-preset="${p}">${p}</button>`).join('')}</div>
  <p class="small"><button class="link" id="cslBtn">Open a .csl style file</button> if the journal gives you one.</p><input type="file" id="cslFile" accept=".csl,.xml" hidden></div>
  <div class="sticky"><h2>${h(S.current.name)}</h2><p class="soft">${S.items.length ? 'Shown with references from your library.' : 'Shown with sample references.'}</p><div id="stylePrev"></div></div></div>`;
  $('#styleSearch').oninput = e => { styleQ = e.target.value; renderStyleHits(); }; renderStyleHits(); previewStyle($('#stylePrev'), () => cslText(S.current), !!S.items.length);
  $('#cslBtn').onclick = () => $('#cslFile').click();
  $('#cslFile').onchange = async e => { const f = e.target.files[0]; if (!f) return; const t = await f.text(), n = /<title[^>]*>([^<]+)/.exec(t); try { if (/rel="independent-parent"/.test(t) && !/<citation/.test(t)) throw new Error('That file only points to another style. Search for the journal by name instead.'); if (/class="note"/.test(t)) throw new Error('That is a footnote style, which Refdesk can\'t format yet.'); formatAll(t, SAMPLES, [[{ id: 's1' }]]); const s = { id: 'm' + Date.now(), name: n ? n[1].trim() : f.name, csl: t }; S.styles.push(s); choose({ src: 'mine', id: s.id, name: s.name }); } catch (x) { toast(/^That/.test(x.message) ? x.message : "That file isn't a working CSL style."); } };
}
function renderStyleHits() { const q = styleQ.trim(), r = q.length > 1 ? searchStyles(q) : []; $('#styleHits').innerHTML = q.length < 2 ? '' : r.length ? `<div class="results">${r.map(x => `<button data-j="${h(x.id)}" data-name="${h(x.name)}" ${x.n ? 'disabled' : ''}>${h(x.name)}${x.n ? '<br><small>Footnote style, not supported yet</small>' : ''}</button>`).join('')}</div>` : '<p class="soft" style="margin-top:8px">No journal by that name. Check whether the publisher has a shared style, or build one below.</p>'; }
async function previewStyle(el, getCsl, mine) {
  try { const lib = mine ? S.items.slice(0, 400) : SAMPLES, csl = await getCsl(); let ids = lib.map(i => i.id); if (mine) { const by = {}; lib.forEach(i => { (by[i.type] = by[i.type] || []).push(i.id); }); ids = Object.values(by).map(l => l[0]).concat(...Object.values(by).map(l => l.slice(1))).slice(0, 5); }
    const one = [[{ id: ids[0] }]]; if (ids[1]) one.push([{ id: ids[0] }, { id: ids[1] }]); if (ids[2]) one.push(ids.slice(0, 3).map(id => ({ id }))); ids.slice(3).forEach(id => one.push([{ id }]));
    const f = formatAll(csl, lib, one), sp = f.cites[0].startsWith('<sup') ? '' : ' '; el.innerHTML = `<div class="page ${f.opts.hanging ? 'hang' : ''}"><p>One source${sp}${f.cites[0]}.${f.cites[1] ? ` Two sources${sp}${f.cites[1]}.` : ''}${f.cites[2] ? ` Several${sp}${f.cites[2]}.` : ''}${f.cites.slice(3).length ? ` Others${sp}${f.cites.slice(3).join(sp ? ' ' : ', ')}.` : ''}</p>${f.bib.join('')}</div>`; } catch (e) { el.innerHTML = `<div class="note">${h(e.message || e)}</div>`; }
}
function renderBuilder(el) {
  const s = editing.spec, num = s.kind === 'numeric', o = (k, l, opts) => `<label class="f">${l}<select data-b="${k}">${opts.map(x => { const [v, t] = Array.isArray(x) ? x : [x, x]; return `<option value="${h(v)}" ${String(s[k]) === String(v) ? 'selected' : ''}>${h(t)}</option>`; }).join('')}</select></label>`, n = (k, l, min) => `<label class="f">${l}<input type="number" min="${min || 1}" max="99" data-b="${k}" value="${s[k]}"></label>`;
  el.innerHTML = `<div class="cols"><div><h1>Build a style</h1><label class="f">Name<input data-b="name" value="${h(s.name)}"></label>
  <fieldset><legend>In the text</legend><div class="g2">${o('kind', 'Citations show', [['numeric', 'Numbers'], ['author-date', 'Author and year']])}${o('wrap', 'Set in', num ? [['square', '[1]'], ['round', '(1)'], ['super', 'Superscript'], ['none', 'Plain 1']] : [['round', '(Smith 2020)'], ['square', '[Smith 2020]'], ['none', 'Smith 2020']])}
  ${o('cluster', 'Between citations', [[',', 'Comma'], [';', 'Semicolon']])}${num ? '' : o('citeSep', 'Between author and year', [[' ', 'Smith 2020'], [', ', 'Smith, 2020']]) + o('citeAnd', 'Two authors', [['text', 'Smith and Jones'], ['symbol', 'Smith & Jones']]) + n('citeEtAl', 'Use et al. from this many authors', 2)}</div>
  ${num ? `<label class="check"><input type="checkbox" data-b="collapse" ${s.collapse ? 'checked' : ''}> Shorten runs, so 1, 2, 3 becomes 1–3</label>` : ''}</fieldset>
  <fieldset><legend>Reference list</legend><div class="g2">${o('order', 'Order', [['cited', 'As cited in the text'], ['alpha', 'Alphabetical']])}${num ? o('label', 'Numbering', ['1.', '[1]', '(1)', '1', ['none', 'No numbers']]) : ''}
  ${o('nameForm', 'Author names', NAME_FORMS)}${o('nameSep', 'Between authors', [[', ', 'Comma'], ['; ', 'Semicolon']])}${o('lastSep', 'Before the last author', [['none', 'Nothing extra'], ['text', 'and'], ['text-comma', ', and'], ['symbol', '&'], ['symbol-comma', ', &']])}
  ${n('etAlMax', 'List every author up to')}${n('etAlShow', 'If more, show the first')}${o('titleCase', 'Titles', [['none', 'As entered'], ['sentence', 'Sentence case'], ['title', 'Title Case']])}${o('journalForm', 'Journal names', [['abbr', 'Abbreviated'], ['full', 'In full']])}${o('pageForm', 'Page ranges', [['full', '737–738'], ['short', '737–8'], ['asis', 'As entered']])}</div></fieldset>
  <fieldset><legend>Layout of each reference</legend><div class="tabs">${Object.entries(TEMPLATE_KINDS).map(([k, v]) => `<button data-tk="${k}" aria-pressed="${k === tplKind}">${v[0]}</button>`).join('')}</div><textarea class="code" id="tpl" aria-label="Reference layout" spellcheck="false">${h(s.templates[tplKind])}</textarea><div id="tplErr"></div><div class="chips">${Object.entries(TOKENS).map(([k, v]) => `<button data-tok="${k}">${v}</button>`).join('')}</div>
  <p class="small soft">Type punctuation exactly as the journal wants it. Use *stars* for italic and **double stars** for bold. Put anything that may be missing in [square brackets], with its punctuation: <span class="code">[({issue})]</span> disappears when there is no issue. For a real square bracket, type it twice.</p></fieldset></div>
  <div class="sticky"><div class="actions" style="margin-top:0"><button class="primary" id="useStyle">Save and use this style</button><button id="backStyle">Back to styles</button></div><h2>Preview</h2><div id="bPrev"></div><label class="f" style="margin-top:14px">The journal's own example, to compare against<textarea data-b="example" rows="4" placeholder="Paste an example reference from the author instructions">${h(s.example)}</textarea></label></div></div>`;
  refreshBuilder();
}
let bT; function refreshBuilder() { clearTimeout(bT); bT = setTimeout(() => { if (!editing || !$('#bPrev')) return; const er = parseTemplate(editing.spec.templates[tplKind]).errors; $('#tplErr').innerHTML = er.length ? `<div class="note">${er.map(h).join('<br>')}</div>` : ''; previewStyle($('#bPrev'), async () => styleToCsl(editing.spec), false); }, 80); }
$('#styles').addEventListener('input', e => { const b = e.target.dataset.b; if (!editing) return; if (e.target.id === 'tpl') editing.spec.templates[tplKind] = e.target.value; else if (b) { const v = e.target.type === 'checkbox' ? e.target.checked : e.target.type === 'number' ? Math.max(+e.target.min, Math.floor(+e.target.value) || +e.target.min) : e.target.value; editing.spec[b] = v; if (b === 'name') { editing.name = v.trim() || 'Untitled style'; if (S.current.id === editing.id) S.current.name = editing.name; } if (b === 'kind') { Object.assign(editing.spec, v === 'numeric' ? { wrap: 'square', label: '1.', order: 'cited', cluster: ',' } : { wrap: 'round', label: 'none', order: 'alpha', cluster: ';' }); renderBuilder($('#styles')); } } save(); refreshBuilder(); });
$('#styles').addEventListener('click', e => {
  const d = e.target.dataset, t = e.target.closest('button'); if (!t) return;
  if (d.quick) return choose({ src: 'csl', id: d.quick, name: QUICK.find(q => q[0] === d.quick)[1] }); if (t.dataset.j) return choose({ src: 'csl', id: t.dataset.j, name: t.dataset.name });
  if (d.preset) { const base = styleQ.trim() || 'My journal style'; let name = base, k = 2; while (S.styles.some(s => s.name === name)) name = `${base} ${k++}`; editing = { id: 'm' + Date.now(), name, spec: newStyle(d.preset, name) }; S.styles.push(editing); tplKind = 'article'; save(); renderStyles(); $('#styles').scrollTop = 0; return; }
  if (d.s) { const s = S.styles.find(x => x.id === t.parentNode.dataset.sid); if (d.s === 'Use') choose({ src: 'mine', id: s.id, name: s.name }); if (d.s === 'Edit') { editing = s; renderStyles(); } if (d.s === 'Save file') download(new Blob([s.csl || styleToCsl(s.spec)], { type: 'application/xml' }), s.name.replace(/[^\w -]+/g, '') + '.csl'); if (d.s === 'Delete' && confirm(`Delete the style "${s.name}"?`)) { S.styles = S.styles.filter(x => x !== s); if (S.current.id === s.id) { S.current = { ...DEFAULT }; if (IN_WORD) setDocStyle(); } save(); renderAll(); } return; }
  if (d.tk) { tplKind = d.tk; document.querySelectorAll('[data-tk]').forEach(b => b.setAttribute('aria-pressed', b.dataset.tk === tplKind)); $('#tpl').value = editing.spec.templates[tplKind]; return refreshBuilder(); }
  if (d.tok) { const x = $('#tpl'); x.setRangeText(`{${d.tok}}`, x.selectionStart, x.selectionEnd, 'end'); x.focus(); x.dispatchEvent(new Event('input', { bubbles: true })); return; }
  if (t.id === 'useStyle') { const s = editing; editing = null; return choose({ src: 'mine', id: s.id, name: s.name }); } if (t.id === 'backStyle') { editing = null; renderStyles(); }
});

/* ---------- format a paper ---------- */
function renderPaper() {
  const el = $('#paper'); el.innerHTML = `<div class="narrow"><h1>Format a paper</h1><p class="soft">Citations will follow <b>${h(S.current.name)}</b>. <button class="link" data-p="style">Change style</button></p><div class="drop" id="drop"><p><b>Drop your Word paper here</b></p><p class="soft">Your original isn't changed. The file stays on this computer.</p><button class="primary" data-p="pick">Choose a .docx file</button><input type="file" id="docFile" accept=".docx" hidden></div><div id="paperOut" style="margin-top:20px"></div></div>`;
  $('#docFile').onchange = e => { const f = e.target.files[0]; e.target.value = ''; if (f) runPaper(f); };
  const d = $('#drop'); d.ondragover = e => { e.preventDefault(); d.classList.add('over'); }; d.ondragleave = () => d.classList.remove('over'); d.ondrop = e => { e.preventDefault(); d.classList.remove('over'); if (e.dataTransfer.files[0]) runPaper(e.dataTransfer.files[0]); };
  if (paper) runPaper(paper.file);
}
async function runPaper(file) {
  const out = $('#paperOut'); out.innerHTML = '<p>Formatting…</p>'; await new Promise(r => setTimeout(r, 20));
  try {
    const buf = await file.arrayBuffer(), csl = await cslText(S.current), d = await openDocx(buf), r = formatXml(d.doc, d.styles, S.items, csl); paper = { file, buf, name: file.name.replace(/\.docx$/i, '') };
    const warn = []; if (r.endnote) warn.push(`This paper still has ${plural(r.endnote, 'field')} controlled by EndNote, left alone here. In Word's EndNote tab choose Convert Citations and Bibliography, then Convert to Unformatted Citations, save, and open the paper here again.`);
    if (d.notes) warn.push(`${plural(d.notes, 'code')} in footnotes or endnotes ${d.notes === 1 ? 'was' : 'were'} not formatted. Only the main text is supported so far.`);
    const used = r.ids.map(i => S.items.find(x => x.id === i)), gaps = []; const abbrs = new Set(S.items.filter(i => i['container-title-short']).map(i => norm(i['container-title'])));
    used.forEach(i => { const m = []; if (!(i.author || i.editor)) m.push('author'); if (!yearOf(i)) m.push('year'); if (!i.title) m.push('title'); if (i.type === 'article-journal') { if (!i['container-title']) m.push('journal'); else if (SHORT.test(csl) && !abbrs.has(norm(i['container-title'])) && /\s/.test(i['container-title'])) m.push('journal abbreviation'); if (!i.page && !i.DOI) m.push('pages'); } if (m.length) gaps.push([i, m]); });
    const blob = r.clusters.length ? await saveDocx(d) : null; paper.blob = blob;
    out.innerHTML = `${r.clusters.length ? `<h2>${plural(r.clusters.length, 'citation')} formatted, ${plural(r.bib.length, 'reference')} listed</h2><div class="actions"><button class="primary" data-p="save">Download formatted paper</button><button data-p="unformat">Download with codes instead</button></div>` : `<h2>No citations to format</h2><p>${r.problems.length ? 'None of the codes matched your library.' : 'This paper has no citation codes yet. Copy a code from your library, such as <span class="code">{Smith, 2020 #12}</span>, and paste it where the citation goes.'}</p>`}
    ${warn.map(w => `<div class="note">${h(w)}</div>`).join('')}
    ${r.problems.length ? `<h2>${plural(r.problems.length, 'code')} couldn't be matched</h2><p class="soft">Left as they are in the paper.</p>${r.problems.map(p => `<div class="problem"><div class="code">${h(p.code)}</div><div>${h(p.why)}</div><div class="small soft">${h(p.where)}</div></div>`).join('')}<br>` : ''}
    ${gaps.length ? `<h2>Missing details</h2><p class="soft">These references will look incomplete until you fill them in.</p>${gaps.map(([i, m]) => `<div class="problem"><button class="link" data-ref="${i.id}">${h(codeName(i))}, ${h(yearOf(i) || 'no date')}</button> needs: ${m.join(', ')}</div>`).join('')}<br>` : ''}
    ${r.bib.length ? `<h2>Reference list</h2><div class="page">${r.bib.join('')}</div>` : ''}`;
  } catch (e) { console.error(e); paper = null; out.innerHTML = `<div class="note">${h(e.message)}</div>`; }
}
$('#paper').onclick = async e => { const p = e.target.dataset.p, r = e.target.dataset.ref, base = paper && paper.name.replace(/ \((formatted|codes)\)$/, '');
  if (p === 'pick') $('#docFile').click(); if (p === 'style') tab('styles'); if (p === 'save') download(paper.blob, `${base} (formatted).docx`);
  if (p === 'unformat') { const d = await openDocx(paper.buf); unformatXml(d.doc); download(await saveDocx(d), `${base} (codes).docx`); } if (r) { tab('library'); open(r); } };

/* ---------- shell ---------- */
function tab(t) { document.querySelectorAll('nav button').forEach(b => b.setAttribute('aria-selected', b.dataset.tab === t)); ['library', 'styles', 'paper'].forEach(x => { $('#' + x).hidden = x !== t; }); if (t === 'styles') renderStyles(); if (t === 'paper') renderPaper(); if (t === 'library') { renderList(); renderDetail(); } }
function renderAll() { $('#curStyle').textContent = S.current.name; tab((document.querySelector('nav [aria-selected=true]') || { dataset: { tab: 'library' } }).dataset.tab); }
document.querySelector('nav').onclick = e => { if (e.target.dataset.tab) { tab(e.target.dataset.tab); } }; $('#curStyle').onclick = () => { editing = null; tab('styles'); };
addEventListener('dragover', e => e.preventDefault()); addEventListener('drop', e => { e.preventDefault(); if (!$('#library').hidden && e.dataTransfer.files.length) importFiles([...e.dataTransfer.files]); });
