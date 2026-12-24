/* Reads a .docx, turns {codes} into live fields plus a reference list, and back again.
   Only citations and the list are touched; the rest of the file is left as it was. */
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main', XML = 'http://www.w3.org/XML/1998/namespace';
const FIELD = 'ADDIN REFDESK', BIBTAG = 'refdesk-bibliography';
const isW = (n, name) => n && n.nodeType === 1 && n.namespaceURI === W && n.localName === name;
const kids = (e, name) => [...e.children].filter(c => isW(c, name));
const wq = (e, name) => [...e.getElementsByTagNameNS(W, name)];
const wat = (e, a) => e.getAttributeNS(W, a) || e.getAttribute('w:' + a) || '';
function mk(doc, name, attrs, ...children) { const e = doc.createElementNS(W, 'w:' + name); for (const k in attrs || {}) e.setAttributeNS(W, 'w:' + k, attrs[k]); children.forEach(c => c && e.appendChild(c)); return e; }
function mkText(doc, s, tag) { const t = mk(doc, tag || 't'); t.setAttributeNS(XML, 'xml:space', 'preserve'); t.textContent = s; return t; }
const RPR = ['rStyle', 'rFonts', 'b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps', 'strike', 'dstrike', 'outline', 'shadow', 'emboss', 'imprint', 'noProof', 'snapToGrid', 'vanish', 'webHidden', 'color', 'spacing', 'w', 'kern', 'position', 'sz', 'szCs', 'highlight', 'u', 'effect', 'bdr', 'shd', 'fitText', 'vertAlign', 'rtl', 'cs', 'em', 'lang', 'eastAsianLayout', 'specVanish', 'oMath'];
function run(doc, rPr, fmt, ...content) {
  const p = rPr ? rPr.cloneNode(true) : mk(doc, 'rPr');
  const set = (n, a) => { kids(p, n).forEach(x => x.remove()); const e = mk(doc, n, a), at = [...p.children].find(c => RPR.indexOf(c.localName) > RPR.indexOf(n) || RPR.indexOf(c.localName) < 0); p.insertBefore(e, at || null); };
  if (fmt.i !== undefined) set('i', fmt.i ? {} : { val: '0' }); if (fmt.b) set('b', {}); if (fmt.sc) set('smallCaps', {}); if (fmt.u) set('u', { val: 'single' }); if (fmt.v) set('vertAlign', { val: fmt.v });
  return mk(doc, 'r', null, p.children.length ? p : null, ...content);
}
/* citeproc's HTML -> Word runs */
function htmlRuns(doc, node, rPr, fmt, out) {
  for (const n of node.childNodes) {
    if (n.nodeType === 3) { if (n.data) n.data.split('\t').forEach((s, i) => { if (i) out.push(run(doc, rPr, fmt, mk(doc, 'tab'))); if (s) out.push(run(doc, rPr, fmt, mkText(doc, s))); }); continue; }
    if (n.nodeType !== 1) continue; const f = { ...fmt }, t = n.localName, st = n.getAttribute('style') || '';
    if (t === 'i' || t === 'em') f.i = true; if (t === 'b' || t === 'strong') f.b = true; if (t === 'sup') f.v = 'superscript'; if (t === 'sub') f.v = 'subscript';
    if (/small-caps/.test(st)) f.sc = true; if (/font-style:\s*normal/.test(st)) f.i = false; if (/underline/.test(st)) f.u = true;
    htmlRuns(doc, n, rPr, f, out);
  } return out;
}
const parseHtml = h => new DOMParser().parseFromString(`<body>${h}</body>`, 'text/html').body;
const rprOf = r => kids(r, 'rPr')[0] || null;
const ownPara = r => { let e = r.parentNode; while (e && !isW(e, 'p')) e = e.parentNode; return e; };

/* formatted -> codes */
function unformatXml(doc) {
  let count = 0, endnote = 0; const stack = [];
  for (const r of wq(doc, 'r')) {
    if (!r.parentNode) continue;
    const fc = kids(r, 'fldChar')[0], type = fc && wat(fc, 'fldCharType');
    if (type === 'begin') stack.push({ runs: [], instr: '' });
    stack.forEach(f => f.runs.push(r)); const top = stack[stack.length - 1];
    if (top) kids(r, 'instrText').forEach(t => { top.instr += t.textContent; });
    if (type === 'end' && stack.length) {
      const f = stack.pop(), instr = f.instr.trim();
      if (/^ADDIN EN\.(CITE|REFLIST)/.test(instr) && !/^ADDIN EN\.CITE\.DATA/.test(instr)) endnote++;
      if (!instr.startsWith(FIELD)) continue;
      let d; try { d = JSON.parse(decodeURIComponent(instr.slice(FIELD.length).trim())); } catch (e) { continue; }
      const first = f.runs[0]; first.parentNode.insertBefore(run(doc, rprOf(first), {}, mkText(doc, (d.sp ? ' ' : '') + '{' + d.t + '}')), first);
      f.runs.forEach(x => x.remove()); count++;
    }
  }
  for (const s of wq(doc, 'sdt')) {
    const tag = wq(s, 'tag')[0]; if (!tag || wat(tag, 'val') !== BIBTAG) continue;
    const p = mk(doc, 'p'), old = wq(s, 'p')[0], pPr = old && kids(old, 'pPr')[0];
    if (pPr) { const c = pPr.cloneNode(true); if (!kids(c, 'pStyle').length) ['tabs', 'ind'].forEach(n => kids(c, n).forEach(x => x.remove())); if (c.children.length) p.appendChild(c); }
    p.appendChild(mk(doc, 'r', null, mkText(doc, '{bibliography}'))); s.parentNode.replaceChild(p, s);
  }
  return { count, endnote };
}

/* text of a paragraph with a map back to its runs */
function paraMap(p) {
  const segs = []; let text = '', depth = 0;
  for (const r of wq(p, 'r')) { if (ownPara(r) !== p) continue;
    for (const c of [...r.children]) {
      if (isW(c, 'fldChar')) { const t = wat(c, 'fldCharType'); if (t === 'begin') depth++; else if (t === 'end') depth = Math.max(0, depth - 1); text += '\u0000'; }
      else if (isW(c, 't') && !depth) { segs.push({ t: c, r, start: text.length, end: text.length + c.textContent.length }); text += c.textContent; }
      else if (isW(c, 'noBreakHyphen') && !depth) { segs.push({ t: null, r, start: text.length, end: text.length + 1 }); text += '-'; }
      else if (!isW(c, 'rPr') && !isW(c, 'lastRenderedPageBreak')) text += '\u0000';
    } }
  return { text, segs };
}
/* splits a run before character `pos`; returns the first run at or after it */
function splitAt(doc, seg, pos) {
  const k = pos - seg.start, r = seg.r;
  const firstContent = [...r.children].find(c => !isW(c, 'rPr') && !isW(c, 'lastRenderedPageBreak'));
  if (k === 0 && firstContent === seg.t) return r;
  const right = mk(doc, 'r'); const rp = rprOf(r); if (rp) right.appendChild(rp.cloneNode(true));
  const s = seg.t.textContent; const after = []; for (let n = seg.t.nextSibling; n; n = n.nextSibling) after.push(n);
  if (k < s.length) right.appendChild(mkText(doc, s.slice(k)));
  after.forEach(n => right.appendChild(n));
  if (k > 0) { seg.t.textContent = s.slice(0, k); seg.t.setAttributeNS(XML, 'xml:space', 'preserve'); } else seg.t.remove();
  r.parentNode.insertBefore(right, r.nextSibling); return right;
}
const contextOf = (text, a, b) => ((a > 35 ? '…' : '') + text.slice(Math.max(0, a - 35), a) + text.slice(a, b)).replace(/\u0000/g, ' ').trim();

function formatXml(doc, stylesDoc, lib, csl) {
  const before = unformatXml(doc), clusters = [], fields = [], problems = [];
  for (const p of wq(doc, 'p')) {
    const { text, segs } = paraMap(p); if (!text.includes('{')) continue; const here = [];
    const ms = [...text.matchAll(/\{([^{}\u0000]+)\}/g)].filter(m => !/^bibliography$/i.test(m[1].trim())).reverse();
    for (const m of ms) {
      const res = resolveCode(lib, m[1]); if (!res) continue; const a = m.index, b = a + m[0].length;
      if (res.errors.length) { here.push({ problem: { code: m[0], why: res.errors.join('. '), where: contextOf(text, a, b) } }); continue; }
      const segE = segs.find(s => s.t && b > s.start && b <= s.end), segS = segs.find(s => s.t && a >= s.start && a < s.end); if (!segE || !segS) continue;
      let stop = null; if (b < segE.end || segE.t !== [...segE.r.children].pop()) stop = splitAt(doc, segE, b);
      const start = splitAt(doc, segS, a), rPr = rprOf(start);
      const all = wq(p, 'r').filter(r => ownPara(r) === p); let i = all.indexOf(start); const doomed = [];
      const lastRun = segE.r === segS.r ? start : segE.r;
      for (; i < all.length && all[i] !== stop; i++) { doomed.push(all[i]); if (all[i] === lastRun) break; }
      const mark = doc.createElementNS(W, 'w:r'); start.parentNode.insertBefore(mark, start); doomed.forEach(r => r.remove());
      here.push({ cluster: res.items, field: { mark, rPr: rPr && rPr.cloneNode(true), t: m[1] } });
    }
    here.reverse().forEach(h => { if (h.problem) problems.push(h.problem); else { clusters.push(h.cluster); fields.push(h.field); } });
  }
  if (!clusters.length) return { clusters, problems, endnote: before.endnote, bib: [], ids: [] };
  const out = formatAll(csl, lib, clusters);
  fields.forEach((f, i) => {
    const html = parseHtml(out.cites[i]), d = { t: f.t }; const m = f.mark;
    if (html.firstElementChild && html.firstChild === html.firstElementChild && html.firstElementChild.localName === 'sup') {
      const prev = m.previousElementSibling, t = prev && isW(prev, 'r') && prev.lastElementChild; // superscripts sit tight against the word
      if (isW(t, 't') && / $/.test(t.textContent)) { t.textContent = t.textContent.slice(0, -1); t.setAttributeNS(XML, 'xml:space', 'preserve'); d.sp = 1; } }
    const fc = type => run(doc, f.rPr, {}, mk(doc, 'fldChar', { fldCharType: type }));
    [fc('begin'), run(doc, f.rPr, {}, mkText(doc, ` ${FIELD} ${encodeURIComponent(JSON.stringify(d))} `, 'instrText')), fc('separate'), ...htmlRuns(doc, html, f.rPr, {}, []), fc('end')].forEach(r => m.parentNode.insertBefore(r, m)); m.remove();
  });
  if (out.bib.length) placeBibliography(doc, stylesDoc, out);
  return { clusters, problems, endnote: before.endnote, bib: out.bib, ids: out.ids };
}
function placeBibliography(doc, stylesDoc, out) {
  const body = wq(doc, 'body')[0], paras = wq(doc, 'p'), textOf = p => paraMap(p).text.trim();
  let slot = paras.find(p => /^\{bibliography\}$/i.test(textOf(p)));
  if (!slot) {
    slot = mk(doc, 'p'); const top = kids(body, 'p'), head = top.filter(p => /^(\d+\.?\s*)?(references|bibliography|works cited|literature cited|reference list)$/i.test(textOf(p))).pop();
    if (head) head.after(slot); else {
      const sect = kids(body, 'sectPr')[0] || null, h1 = stylesDoc && wq(stylesDoc, 'style').find(s => { const n = kids(s, 'name')[0]; return n && /^heading 1$/i.test(wat(n, 'val')); });
      const h = mk(doc, 'p', null, h1 ? mk(doc, 'pPr', null, mk(doc, 'pStyle', { val: wat(h1, 'styleId') })) : null, run(doc, null, h1 ? {} : { b: true }, mkText(doc, 'References')));
      body.insertBefore(h, sect); body.insertBefore(slot, sect); }
  }
  const own = kids(slot, 'pPr')[0], styled = own && kids(own, 'pStyle').length, firstRun = wq(slot, 'r')[0], rPr = firstRun ? rprOf(firstRun) : null;
  const content = mk(doc, 'sdtContent');
  out.bib.forEach(h => {
    const root = parseHtml(h), entry = root.querySelector('.csl-entry') || root, left = entry.querySelector('.csl-left-margin'), right = entry.querySelector('.csl-right-inline');
    const p = mk(doc, 'p'), pPr = own ? own.cloneNode(true) : mk(doc, 'pPr'); kids(pPr, 'sectPr').forEach(x => x.remove());
    if (!styled) {
      kids(pPr, 'ind').forEach(x => x.remove()); const AFTER = ['contextualSpacing', 'mirrorIndents', 'suppressOverlap', 'jc', 'textDirection', 'textAlignment', 'textboxTightWrap', 'outlineLvl', 'divId', 'cnfStyle', 'rPr', 'sectPr', 'pPrChange'];
      if (out.opts.hanging || left) pPr.insertBefore(mk(doc, 'ind', { left: '567', hanging: '567' }), [...pPr.children].find(c => AFTER.includes(c.localName)) || null);
    }
    if (pPr.children.length) p.appendChild(pPr);
    if (left) { left.textContent = left.textContent.trim(); htmlRuns(doc, left, rPr, {}, []).forEach(r => p.appendChild(r)); p.appendChild(run(doc, rPr, {}, mk(doc, 'tab'))); }
    const main = right || entry; if (main.firstChild && main.firstChild.nodeType === 3) main.firstChild.data = main.firstChild.data.trimStart(); if (main.lastChild && main.lastChild.nodeType === 3) main.lastChild.data = main.lastChild.data.trimEnd();
    htmlRuns(doc, main, rPr, {}, []).forEach(r => p.appendChild(r)); content.appendChild(p);
  });
  slot.parentNode.replaceChild(mk(doc, 'sdt', null, mk(doc, 'sdtPr', null, mk(doc, 'alias', { val: 'References (Refdesk)' }), mk(doc, 'tag', { val: BIBTAG })), content), slot);
}

async function openDocx(buf) {
  let zip; try { zip = await JSZip.loadAsync(buf); } catch (e) { throw new Error("That file isn't a Word .docx. If it's an older .doc, open it in Word and save it as .docx first."); }
  if (!zip.file('word/document.xml')) throw new Error("That file isn't a Word .docx document.");
  const px = async n => zip.file(n) ? new DOMParser().parseFromString(await zip.file(n).async('string'), 'text/xml') : null;
  const doc = await px('word/document.xml'), styles = await px('word/styles.xml'); let notes = 0;
  for (const n of ['word/footnotes.xml', 'word/endnotes.xml']) { const d = await px(n); if (d) wq(d, 'p').forEach(p => { for (const m of paraMap(p).text.matchAll(/\{([^{}]+)\}/g)) if (m[1].split(';').some(parsePart)) notes++; }); }
  return { zip, doc, styles, notes };
}
async function saveDocx(d) {
  const xml = new XMLSerializer().serializeToString(d.doc).replace(/^<\?xml[^>]*\?>\s*/, '');
  d.zip.file('word/document.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + xml);
  return d.zip.generateAsync({ type: 'blob', compression: 'DEFLATE', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' });
}
