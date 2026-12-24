/* The live side panel in Word.
   Each citation is a content control tagged refdesk:<id>. What it cites, and a copy of each cited
   reference, is stored inside the document, so a paper still works on another computer. */
const CTAG = 'refdesk:';
let IN_WORD = false, D = { v: 1, clusters: {}, items: {}, style: null, sup: null, bib: '' };
let lastSeq = null, currentCite = null, wordStats = { cites: 0, refs: 0, unknown: 0 }, chain = Promise.resolve();
const lock = f => { const p = chain.then(f, f); chain = p.catch(() => {}); return p; };

function loadDocState() { const raw = Office.context.document.settings.get('refdesk'); if (raw) try { D = { ...D, ...JSON.parse(raw) }; } catch (e) { /* start clean */ } }
const saveDocState = () => new Promise(ok => { const s = Office.context.document.settings; s.set('refdesk', JSON.stringify(D)); s.set('Office.AutoShowTaskpaneWithDocument', true); s.saveAsync(() => ok()); });
const itemByUid = u => S.items.find(i => i.uid === u) || D.items[u] || null;
function docLib(uids) { return [...uids].map(u => { const i = itemByUid(u); if (!i) return null; const abbr = i['container-title-short'] || (S.items.find(x => x['container-title-short'] && norm(x['container-title']) === norm(i['container-title'])) || {})['container-title-short']; return tidy({ ...i, id: u, 'container-title-short': abbr }); }).filter(Boolean); }

/* citeproc HTML -> [{ text, i, b, sup, sub, sc }] */
function segments(html) {
  const out = []; const walk = (n, f) => { for (const c of n.childNodes) {
    if (c.nodeType === 3) { if (!c.data) continue; const l = out[out.length - 1]; if (l && ['i', 'b', 'sup', 'sub', 'sc'].every(k => !!l[k] === !!f[k])) l.text += c.data; else out.push({ text: c.data, ...f }); continue; }
    if (c.nodeType !== 1) continue; const g = { ...f }, t = c.localName, st = c.getAttribute('style') || ''; if (t === 'i' || t === 'em') g.i = true; if (t === 'b' || t === 'strong') g.b = true; if (t === 'sup') g.sup = true; if (t === 'sub') g.sub = true; if (/small-caps/.test(st)) g.sc = true; if (/font-style:\s*normal/.test(st)) g.i = false; walk(c, g); } };
  walk(parseHtml(html), {}); return out;
}
function bibSegments(html) {
  const root = parseHtml(html), e = root.querySelector('.csl-entry') || root, left = e.querySelector('.csl-left-margin'), right = e.querySelector('.csl-right-inline');
  const clean = (right || e).innerHTML.replace(/\s+/g, ' ').trim(), s = segments(clean); return { segs: left ? [{ text: left.textContent.trim() + '\t' }, ...s] : s, hang: !!left };
}
const paint = (range, s, all) => { const f = range.font; f.superscript = !!s.sup; if (!s.sup) f.subscript = !!s.sub; if (all || s.i !== undefined) f.italic = !!s.i; if (all || s.b) f.bold = !!s.b; };

/* Citations in reading order. Word normally returns them that way; check, and sort if not. */
async function orderedCites(ctx) {
  const ccs = ctx.document.body.contentControls; ccs.load('items/id,items/tag,items/text'); await ctx.sync();
  let c = ccs.items.filter(x => (x.tag || '').startsWith(CTAG)); const bib = ccs.items.filter(x => x.tag === BIBTAG);
  if (c.length > 1) {
    const rel = c.slice(1).map((x, i) => c[i].getRange('Whole').compareLocationWith(x.getRange('Whole'))); await ctx.sync();
    if (rel.some(r => /After/.test(r.value))) { const out = []; for (const x of c) { let lo = 0, hi = out.length; while (lo < hi) { const m = (lo + hi) >> 1, r = out[m].getRange('Whole').compareLocationWith(x.getRange('Whole')); await ctx.sync(); if (/After/.test(r.value)) hi = m; else lo = m + 1; } out.splice(lo, 0, x); } c = out; }
  }
  return { cites: c, bib };
}
async function withoutTracking(ctx, f) { // renumbering shouldn't fill the paper with tracked changes
  let mode = null; if (Office.context.requirements.isSetSupported('WordApi', '1.4')) { ctx.document.load('changeTrackingMode'); await ctx.sync(); mode = ctx.document.changeTrackingMode; if (mode !== 'Off') ctx.document.changeTrackingMode = 'Off'; }
  try { return await f(); } finally { if (mode && mode !== 'Off') { ctx.document.changeTrackingMode = mode; await ctx.sync(); } }
}

async function refresh(ctx, force) {
  const csl = await cslText(S.current), { cites, bib } = await orderedCites(ctx);
  const known = cites.filter(c => D.clusters[c.tag.slice(CTAG.length)]), cl = known.map(c => D.clusters[c.tag.slice(CTAG.length)]);
  const uids = new Set(cl.flatMap(c => c.items.map(i => i.u))), lib = docLib(uids), have = new Set(lib.map(i => i.id));
  lib.forEach(i => { const { abstract, note, keyword, ...x } = i; D.items[i.id] = { ...x, uid: i.id }; });
  const usable = cl.map(c => c.items.filter(i => have.has(i.u)).map(({ u, ...r }) => ({ id: u, ...r })));
  const live = known.map((c, i) => ({ c, d: cl[i], items: usable[i] })).filter(x => x.items.length);
  const f = live.length ? formatAll(csl, lib, live.map(x => x.items)) : { cites: [], bib: [], opts: {} };
  const segs = f.cites.map(segments), sup = segs.length ? !!segs[0][0]?.sup : null, restyle = force || D.sup !== sup;
  live.forEach(({ c, d }, i) => {
    const s = d.sp && !segs[i][0]?.sup ? [{ text: ' ' }, ...segs[i]] : segs[i]; if (!restyle && c.text === s.map(x => x.text).join('')) return;
    c.cannotEdit = false; const mixed = s.some(x => x.i || x.b); s.forEach((x, n) => paint(c.insertText(x.text, n ? 'End' : 'Replace'), x, mixed || force)); c.cannotEdit = true; });
  await writeBib(ctx, bib, f, force); await ctx.sync();
  D.sup = sup; lastSeq = cites.map(c => c.tag).join(); wordStats = { cites: cites.length, refs: f.bib.length, unknown: cites.length - live.length };
  await saveDocState();
}
async function writeBib(ctx, bibs, f, force) {
  const sig = JSON.stringify([f.bib, f.opts.hanging]); let cc = bibs[0];
  if (!f.bib.length) { if (cc && D.bib) { cc.cannotEdit = false; cc.insertText('Your references will appear here.', 'Replace'); cc.cannotEdit = true; } D.bib = ''; return; }
  if (cc && !force && sig === D.bib && cc.text.trim()) return;
  if (!cc) {
    const ps = ctx.document.body.paragraphs; ps.load('items/text'); await ctx.sync(); let k = ps.items.length - 1; while (k > 0 && !ps.items[k].text.trim()) k--;
    let head = ps.items[k]; if (!/^(\d+\.?\s*)?(references|bibliography|works cited|literature cited|reference list)$/i.test((head.text || '').trim())) { head = ctx.document.body.insertParagraph('References', 'End'); head.styleBuiltIn = 'Heading1'; }
    const p = head.insertParagraph('', 'After'); p.styleBuiltIn = 'Normal'; cc = p.insertContentControl(); cc.tag = BIBTAG; cc.title = 'Reference list'; cc.appearance = 'BoundingBox';
  }
  cc.cannotEdit = false;
  f.bib.forEach((h, n) => { const { segs, hang } = bibSegments(h); let p;
    if (!n) { paint(cc.insertText(segs[0].text, 'Replace'), segs[0], true); p = cc.paragraphs.getFirst(); segs.slice(1).forEach(s => paint(cc.insertText(s.text, 'End'), s, true)); }
    else { p = cc.insertParagraph(segs[0].text, 'End'); paint(p, segs[0], true); segs.slice(1).forEach(s => paint(p.insertText(s.text, 'End'), s, true)); }
    const ind = hang || f.opts.hanging ? 28.35 : 0; p.leftIndent = ind; p.firstLineIndent = -ind; });
  cc.cannotEdit = true; D.bib = sig;
}

const cleanCite = i => tidy({ u: i.u, locator: i.locator, label: i.locator ? 'page' : '', prefix: i.prefix, suffix: i.suffix, 'suppress-author': i['suppress-author'] || undefined });
const inWord = f => lock(async () => { try { return await Word.run(f); } catch (e) { console.error(e); if (/^(Couldn't|The style|That style)/.test(e.message)) throw e; throw new Error(/InvalidArgument|GeneralException|AccessDenied|NotAllowed/i.test(e.code || '') ? "Word wouldn't allow a change there. Click in the main text of the paper and try again." : e.message || 'Word reported a problem. Try again.'); } });

/* Put references at the cursor, or add them to the citation the cursor is on. */
const cite = ids => inWord(ctx => withoutTracking(ctx, async () => {
  const items = ids.map(id => S.items.find(i => i.id === id)).filter(Boolean), sel = ctx.document.getSelection(), parent = sel.parentContentControlOrNullObject, body = sel.parentBody;
  parent.load('tag'); body.load('type'); await ctx.sync();
  if (/Header|Footer|note/i.test(body.type)) throw new Error('Citations go in the main text, not in headers, footers or footnotes. Click in the text and try again.');
  const tag = parent.isNullObject ? '' : parent.tag || '';
  if (tag === BIBTAG) throw new Error('The cursor is in the reference list. Click where the citation should go first.');
  const old = tag.startsWith(CTAG) && D.clusters[tag.slice(CTAG.length)];
  if (old) { const has = new Set(old.items.map(i => i.u)), add = items.filter(i => !has.has(i.uid)); if (!add.length) throw new Error('That reference is already in this citation.'); old.items.push(...add.map(i => ({ u: i.uid }))); await refresh(ctx); return 'added'; }
  const at = sel.getRange('End'), before = sel.paragraphs.getLast().getRange('Start').expandTo(at); before.load('text'); await ctx.sync();
  const id = newId(), ch = before.text.slice(-1); D.clusters[id] = { items: items.map(i => ({ u: i.uid })), ...(ch && !/[\s([{\u2014]/.test(ch) ? { sp: 1 } : {}) };
  const cc = at.insertText('[…]', 'End').insertContentControl(); cc.tag = CTAG + id; cc.title = 'Citation'; cc.appearance = 'BoundingBox'; await ctx.sync();
  try { await refresh(ctx); } catch (e) { cc.cannotEdit = false; cc.delete(false); delete D.clusters[id]; await ctx.sync(); throw e; }
  cc.getRange('After').select('Start'); await ctx.sync(); return 'new';
}));
/* Change or remove an existing citation from the panel. */
const editCite = (id, change) => inWord(ctx => withoutTracking(ctx, async () => {
  const d = D.clusters[id]; d.items = change(d.items.map(x => ({ ...x }))).map(cleanCite);
  if (!d.items.length) { const ccs = ctx.document.body.contentControls.getByTag(CTAG + id); ccs.load('items'); await ctx.sync(); ccs.items.forEach(c => { c.cannotEdit = false; c.delete(false); }); await ctx.sync(); }
  await refresh(ctx);
}));
const updateAll = force => inWord(ctx => withoutTracking(ctx, () => refresh(ctx, force)));
/* {Smith, 2020 #12} codes already in the paper -> live citations */
const convertCodes = () => inWord(ctx => withoutTracking(ctx, async () => {
  let n = 0; const bad = [];
  for (const sp of [1, 0]) {
    const r = ctx.document.body.search((sp ? ' ' : '') + '\\{*\\}', { matchWildcards: true }); r.load('items/text'); await ctx.sync();
    for (const x of r.items) { const res = resolveCode(S.items, x.text.trim().slice(1, -1)); if (!res) continue; if (res.errors.length) { if (!sp) bad.push(x.text.trim()); continue; }
      const id = newId(); D.clusters[id] = { items: res.items.map(({ id: i, ...rest }) => cleanCite({ ...rest, u: S.items.find(y => y.id === i).uid })), ...(sp ? { sp: 1 } : {}) };
      const cc = x.insertText('[…]', 'Replace').insertContentControl(); cc.tag = CTAG + id; cc.title = 'Citation'; cc.appearance = 'BoundingBox'; n++; }
    await ctx.sync();
  }
  if (n) await refresh(ctx); return { n, bad };
}));

/* Follow the cursor, and renumber when a citation was deleted, moved or pasted. */
let watchT; const watch = () => { clearTimeout(watchT); watchT = setTimeout(() => inWord(async ctx => {
  const p = ctx.document.getSelection().parentContentControlOrNullObject; p.load('tag'); const { cites } = await orderedCites(ctx);
  const t = p.isNullObject ? '' : p.tag || '', id = t.startsWith(CTAG) ? t.slice(CTAG.length) : null, moved = cites.map(c => c.tag).join() !== lastSeq;
  if (moved) await withoutTracking(ctx, () => refresh(ctx)); if (id !== currentCite || moved) { currentCite = id; renderWordBar(); }
}).catch(() => {}), 500); };

function renderWordBar() {
  const el = $('#wordbar'); if (!IN_WORD) return; el.hidden = false; const d = currentCite && D.clusters[currentCite], s = wordStats;
  el.innerHTML = d ? `<div class="card"><b>Editing this citation</b>${d.items.map((i, n) => { const it = itemByUid(i.u); return `<div class="citeitem"><span>${h(it ? `${codeName(it)}, ${yearOf(it) || 'no date'}` : 'Missing reference')}</span><label>Page <input data-page="${n}" value="${h(i.locator)}" aria-label="Page number"></label><button data-w="drop" data-n="${n}">Remove</button></div>`; }).join('')}<p class="small soft">Use Cite below to add another source to it.</p></div>`
    : `<p class="small soft">${s.cites ? `${plural(s.cites, 'citation')}, ${plural(s.refs, 'reference')}.` : 'Click a spot in your paper, then press Cite next to a source.'} <button class="link" data-w="update">Update now</button> · <button class="link" data-w="codes">Convert {codes}</button></p>${s.unknown ? `<div class="note">${plural(s.unknown, 'citation')} came from another paper or lost its source. Delete and cite again.</div>` : ''}`;
}
async function doWord(f, ok) { document.body.classList.add('busy'); try { const r = await f(); const m = ok && ok(r); if (m) toast(m); } catch (e) { toast(e.message); } finally { document.body.classList.remove('busy'); renderWordBar(); } }
const citeIds = ids => doWord(() => cite(ids), r => { picked.clear(); renderList(); return r === 'added' ? 'Added to this citation' : ''; });
$('#wordbar').onclick = e => { const w = e.target.dataset.w; if (w === 'update') doWord(() => updateAll(true), () => 'Everything is up to date'); if (w === 'drop') { const n = +e.target.dataset.n, id = currentCite; if (D.clusters[id].items.length === 1) currentCite = null; doWord(() => editCite(id, l => l.filter((x, i) => i !== n))); }
  if (w === 'codes') doWord(convertCodes, r => r.n || r.bad.length ? `Converted ${plural(r.n, 'code')}${r.bad.length ? `. Not matched: ${r.bad.slice(0, 3).join(' ')}` : ''}` : 'No codes like {Smith, 2020 #12} found'); };
$('#wordbar').onchange = e => { const n = e.target.dataset.page, v = e.target.value.trim(); if (n !== undefined) { const id = currentCite; doWord(() => editCite(id, l => l.map((x, i) => i === +n ? { ...x, locator: v.replace(/-/g, '–') } : x))); } };

async function setDocStyle() { D.style = { ...S.current }; if (S.current.src === 'mine') D.style.def = S.styles.find(s => s.id === S.current.id); await doWord(() => updateAll(true)); }
function adoptDocStyle() { if (!D.style) return; const { def, ...c } = D.style; if (def && !S.styles.some(s => s.id === def.id)) S.styles.push(def); S.current = c; }
async function startWord() {
  if (!window.Office) return; const info = await Promise.race([Office.onReady(), new Promise(r => setTimeout(() => r({}), 8000))]); if (info.host !== 'Word') return;
  IN_WORD = true; document.body.classList.add('inword'); loadDocState(); adoptDocStyle(); document.querySelector('[data-tab=library]').textContent = 'Cite'; document.querySelector('[data-tab=paper]').hidden = true;
  if (!Office.context.requirements.isSetSupported('WordApi', '1.3')) toast('This version of Word is too old for Refdesk. Word 2019 or later, Microsoft 365 or Word on the web will work.');
  Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, watch); watch();
}
