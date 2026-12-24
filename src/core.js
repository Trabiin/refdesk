/* Reference data: matching, importing, looking up. */
const TYPES = {
  'article-journal': 'Journal article', 'book': 'Book', 'chapter': 'Book chapter',
  'paper-conference': 'Conference paper', 'thesis': 'Thesis', 'report': 'Report',
  'webpage': 'Web page', 'article-newspaper': 'Newspaper article', 'article-magazine': 'Magazine article',
  'article': 'Preprint', 'dataset': 'Dataset', 'software': 'Software', 'legislation': 'Law or statute', 'document': 'Other'
};
const newId = () => Array.from(crypto.getRandomValues(new Uint8Array(6)), b => b.toString(16).padStart(2, '0')).join('');
const norm = s => (s || '').replace(/<[^>]+>/g, '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().replace(/[^\p{L}\p{N}]+/gu, '');
const stripTags = s => (s || '').replace(/<[^>]+>/g, '');
const yearOf = it => { const d = it.issued; if (!d) return ''; if (d['date-parts'] && d['date-parts'][0] && d['date-parts'][0][0]) return String(d['date-parts'][0][0]); return d.literal || ''; };
const leadName = it => { const a = (it.author && it.author[0]) || (it.editor && it.editor[0]); if (a) return a.literal || [a['non-dropping-particle'], a.family].filter(Boolean).join(' ') || a.given || ''; return stripTags(it.title).split(/\s+/).slice(0, 4).join(' '); };
const codeName = it => leadName(it).replace(/[{}\\;#,@]/g, ' ').replace(/\s+/g, ' ').trim();
const codeFor = it => { const y = yearOf(it); return `${codeName(it)}${/^\d{4}$/.test(y) ? ', ' + y : ''} #${it.num}`; };

/* ---------- names and dates ---------- */
function parseName(s) {
  s = (s || '').trim(); if (!s) return null;
  if (/,$/.test(s)) return { literal: s.replace(/,+$/, '') };           // EndNote marks organisations with a trailing comma
  const p = s.split(',').map(x => x.trim());
  if (p.length > 1) { const n = { family: p[0], given: spaceInitials(p[p.length - 1]) }; if (p.length > 2) { n.given = spaceInitials(p[1]); n.suffix = p[2]; } return n; }
  const w = s.split(/\s+/);
  if (w.length === 1) return { literal: s };
  if (w.length > 4 || /\b(of|for|and|group|organi[sz]ation|university|institute|association|committee|consortium|ministry|department|society)\b/i.test(s)) return { literal: s };
  if (/^[A-Z]{1,3}$/.test(w[w.length - 1])) return { family: w.slice(0, -1).join(' '), given: spaceInitials(w[w.length - 1]) };
  return { family: w[w.length - 1], given: spaceInitials(w.slice(0, -1).join(' ')) };
}
const spaceInitials = g => /^[A-Z]{2,3}$/.test(g) ? g.split('').join('. ') + '.' : g.replace(/\.(?=\p{Lu})/gu, '. ');
const nameToText = n => n.literal ? n.literal + ',' : [[n['non-dropping-particle'], n.family].filter(Boolean).join(' '), [n.given, n['dropping-particle']].filter(Boolean).join(' '), n.suffix].filter(Boolean).join(', ');
const namesFromText = t => t.split('\n').map(parseName).filter(Boolean);
const MONTHS = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];
function parseDate(y, rest) {
  const m = /(\d{4})/.exec(y || ''); if (!m) return (y || '').trim() ? { literal: y.trim() } : undefined;
  const parts = [+m[1]]; rest = rest || '';
  const iso = /^\d{4}[-/](\d{1,2})(?:[-/](\d{1,2}))?/.exec(rest);
  if (iso) { if (+iso[1] >= 1 && +iso[1] <= 12) { parts.push(+iso[1]); if (+iso[2]) parts.push(+iso[2]); } }
  else { const mm = /\b(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\.?/i.exec(rest);
    if (mm) { parts.push(MONTHS.indexOf(mm[1].toLowerCase()) + 1); const d = /\b(\d{1,2})\b(?!\d)/.exec(rest.replace(/\d{4}/g, '')); if (d && +d[1] <= 31 && +d[1] > 0) parts.push(+d[1]); } }
  return { 'date-parts': [parts] };
}
const cleanDoi = s => { const m = /10\.\d{4,9}\/[^\s"<>]+/i.exec(s || ''); return m ? m[0].replace(/[.,;)\]]+$/, m0 => m[0].includes('(') && m0.startsWith(')') ? ')' : '') : ''; };
function tidy(it) { for (const k of Object.keys(it)) { const v = it[k]; if (v === undefined || v === null || v === '' || (Array.isArray(v) && !v.length)) delete it[k]; } return it; }

/* ---------- EndNote XML ---------- */
const EN_TYPES = { 'journal article': 'article-journal', 'electronic article': 'article-journal', 'book': 'book', 'edited book': 'book', 'electronic book': 'book', 'book section': 'chapter', 'electronic book section': 'chapter', 'conference paper': 'paper-conference', 'conference proceedings': 'paper-conference', 'thesis': 'thesis', 'report': 'report', 'government document': 'report', 'web page': 'webpage', 'blog': 'webpage', 'newspaper article': 'article-newspaper', 'magazine article': 'article-magazine', 'dataset': 'dataset', 'computer program': 'software', 'statute': 'legislation', 'bill': 'legislation', 'preprint': 'article', 'unpublished work': 'article', 'manuscript': 'article' };
function importEndNote(text) {
  const doc = new DOMParser().parseFromString(text.replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, ''), 'text/xml');
  if (doc.querySelector('parsererror')) throw new Error('That XML file is damaged or incomplete. Try exporting it from EndNote again.');
  const at = (r, path) => { let e = r; for (const p of path.split('/')) { e = e && [...e.children].find(c => c.nodeName === p); } return e || null; };
  const txt = e => e ? e.textContent.replace(/\r/g, '\n').trim() : '';
  const esc = s => s.replace(/&/g, '&amp;').replace(/</g, '&lt;');
  const rich = e => { if (!e) return ''; if (!e.children.length) return txt(e);
    return [...e.childNodes].map(n => { const t = n.textContent; if (n.nodeType !== 1 || !t.trim()) return t; const f = n.getAttribute('face') || '';
      const tag = f.includes('italic') ? 'i' : f.includes('superscript') ? 'sup' : f.includes('subscript') ? 'sub' : ''; return tag ? `<${tag}>${t}</${tag}>` : t; }).join('').replace(/\s+/g, ' ').trim(); };
  const people = e => e ? [...e.children].map(a => parseName(txt(a))).filter(Boolean) : [];
  return [...doc.querySelectorAll('record')].map(r => {
    const g = p => txt(at(r, p)), rt = at(r, 'ref-type');
    const tn = ((rt && rt.getAttribute('name')) || '').toLowerCase(), type = EN_TYPES[tn] || 'document';
    const sec = rich(at(r, 'titles/secondary-title')) || g('periodical/full-title');
    const url = txt(at(r, 'urls/related-urls') && at(r, 'urls/related-urls').children[0]) || txt(at(r, 'urls/web-urls') && at(r, 'urls/web-urls').children[0]);
    const y = g('dates/year'), pd = txt(at(r, 'dates/pub-dates'));
    const isbn = g('isbn').split(/\n/)[0].trim();
    const it = { type, num: +g('rec-number') || undefined, enNum: +g('rec-number') || undefined,
      title: rich(at(r, 'titles/title')), author: people(at(r, 'contributors/authors')), issued: parseDate(y, pd),
      volume: g('volume'), issue: type === 'article-journal' || type.startsWith('article') ? g('number') || g('issue') : '', page: g('pages').replace(/\s/g, ''),
      publisher: g('publisher'), 'publisher-place': g('pub-location'), edition: g('edition'),
      DOI: cleanDoi(g('electronic-resource-num')), URL: url, abstract: g('abstract'), note: g('research-notes'),
      keyword: at(r, 'keywords') ? [...at(r, 'keywords').children].map(txt).filter(Boolean).join('; ') : '' };
    const ed2 = people(at(r, 'contributors/secondary-authors'));
    if (type === 'chapter' || type === 'paper-conference') { it['container-title'] = sec; it.editor = ed2; }
    else if (tn === 'edited book') { it.editor = it.author; delete it.author; }
    else if (type === 'book') { it['collection-title'] = sec; it.editor = ed2; }
    else if (type === 'thesis') { it.genre = g('work-type'); }
    else if (type !== 'report') it['container-title'] = sec;
    const ab = g('periodical/abbr-1') || g('titles/alt-title'); if (ab && type === 'article-journal' && ab !== sec) it['container-title-short'] = ab;
    if (isbn) it[type === 'article-journal' ? 'ISSN' : 'ISBN'] = isbn.replace(/\s*\(.*$/, '');
    const ac = g('accession-num'); if (/^\d{5,9}$/.test(ac)) it.PMID = ac;
    return tidy(it);
  });
}

/* ---------- RIS and CSL-JSON ---------- */
const RIS_TYPES = { JOUR: 'article-journal', EJOUR: 'article-journal', JFULL: 'article-journal', BOOK: 'book', EBOOK: 'book', EDBOOK: 'book', CHAP: 'chapter', ECHAP: 'chapter', CONF: 'paper-conference', CPAPER: 'paper-conference', THES: 'thesis', RPRT: 'report', GOVDOC: 'report', ELEC: 'webpage', BLOG: 'webpage', NEWS: 'article-newspaper', MGZN: 'article-magazine', DATA: 'dataset', COMP: 'software', STAT: 'legislation', UNPB: 'article' };
function importRis(text) {
  const out = []; let cur = null, last = null;
  for (const line of text.replace(/^\uFEFF/, '').split(/\r?\n/)) {
    const m = /^([A-Z][A-Z0-9]) {2}- ?(.*)$/.exec(line);
    if (!m) { if (cur && last && line.trim()) cur[last][cur[last].length - 1] += ' ' + line.trim(); continue; }
    if (m[1] === 'TY') { cur = { TY: [m[2].trim()] }; last = null; continue; }
    if (!cur) continue;
    if (m[1] === 'ER') { out.push(cur); cur = null; continue; }
    if (m[2].trim()) { (cur[m[1]] = cur[m[1]] || []).push(m[2].trim()); last = m[1]; }
  }
  if (cur) out.push(cur);
  return out.map(r => { const f = (...k) => { for (const x of k) if (r[x]) return r[x][0]; return ''; }, type = RIS_TYPES[r.TY[0]] || 'document';
    const sp = f('SP'), ep = f('EP'), date = f('PY', 'Y1', 'DA'), full = f('DA') || date;
    const it = { type, title: f('TI', 'T1', 'CT'), author: [...(r.AU || []), ...(r.A1 || [])].map(parseName).filter(Boolean), editor: [...(r.ED || []), ...(type === 'chapter' ? r.A2 || [] : [])].map(parseName).filter(Boolean),
      issued: parseDate(date, full), 'container-title': type === 'book' || type === 'thesis' ? '' : f('JF', 'T2', 'JO', 'BT'), 'container-title-short': f('J2', 'JA'),
      volume: f('VL'), issue: f('IS'), page: sp && ep && !sp.includes('-') ? `${sp}-${ep}` : sp, publisher: f('PB'), 'publisher-place': f('CY'), edition: f('ET'), DOI: cleanDoi(f('DO')), URL: f('UR'), abstract: f('AB', 'N2'), keyword: (r.KW || []).join('; ') };
    const sn = f('SN'); if (sn) it[type.startsWith('article') ? 'ISSN' : 'ISBN'] = sn;
    return tidy(it); });
}
function importAny(name, text) {
  const t = text.trimStart();
  if (/^<\?xml|^<xml|^<records/i.test(t.replace(/^\uFEFF/, ''))) { if (!/<record[\s>]/.test(t)) throw new Error('No references found. In EndNote choose File, Export, and set the type to XML.'); return importEndNote(t.replace(/^\uFEFF/, '')); }
  if (/^\uFEFF?TY {2}-/m.test(t)) return importRis(t);
  if (/^[\[{]/.test(t)) { const j = JSON.parse(t); return (Array.isArray(j) ? j : j.items || []).map(x => ({ ...x })); }
  throw new Error(`${name} isn't a format Refdesk reads. Use EndNote XML, RIS, or a Refdesk backup.`);
}
/* Adds to the library, keeping EndNote record numbers so old {Smith, 2020 #12} codes still work. */
function mergeItems(lib, incoming) {
  const used = new Set(lib.map(i => i.num)), dois = new Set(lib.map(i => (i.DOI || '').toLowerCase()).filter(Boolean)), keys = new Set(lib.map(i => norm(i.title) + yearOf(i)));
  let next = Math.max(0, ...lib.map(i => i.num), ...incoming.map(i => i.num || 0)) + 1; const added = [], skipped = [];
  for (const raw of incoming) {
    if ((raw.DOI && dois.has(raw.DOI.toLowerCase())) || (raw.title && keys.has(norm(raw.title) + yearOf(raw)))) { skipped.push(raw); continue; }
    const it = { ...raw }; if (!it.num || used.has(it.num)) it.num = next++;
    used.add(it.num); it.id = 'r' + it.num; it.uid = it.uid || newId(); it.added = it.added || Date.now(); lib.push(it); added.push(it);
  }
  return { added, skipped };
}

/* ---------- lookups ---------- */
/* A busy service's "slow down" reply often looks like a dropped connection to a browser, so wait and retry both. */
async function getJson(url, headers) {
  const host = new URL(url).hostname; let status = 0;
  for (const wait of [0, 1500, 4000]) {
    if (wait) await new Promise(r => setTimeout(r, wait));
    let r; try { r = await fetch(url, { headers }); } catch (e) { if (navigator.onLine === false) throw new Error("You're offline. Connect to the internet to look up references."); status = 0; continue; }
    if (r.status === 404) return null; if (r.ok) return r.json(); status = r.status; if (status !== 429 && status < 500) break;
  }
  throw new Error(`${host} isn't answering right now${status ? ` (error ${status})` : ''}. Wait a minute and try again.`);
}
function fromCrossref(m) {
  const one = v => Array.isArray(v) ? v[0] : v, t = m.type || '';
  const type = TYPES[t] ? t : ({ 'journal-article': 'article-journal', 'book-chapter': 'chapter', 'proceedings-article': 'paper-conference', monograph: 'book', 'edited-book': 'book', 'reference-book': 'book', dissertation: 'thesis', 'posted-content': 'article', 'report-component': 'report' })[t] || 'document';
  const nm = l => (l || []).map(a => a.family ? tidy({ family: a.family, given: a.given, suffix: a.suffix, 'non-dropping-particle': a['non-dropping-particle'], 'dropping-particle': a['dropping-particle'] }) : { literal: a.name || a.literal || a.given });
  const d = [m.issued, m['published-print'], m['published-online'], m.published].find(x => x && x['date-parts'] && x['date-parts'][0] && x['date-parts'][0][0]);
  const title = one(m.title), sub = one(m.subtitle);
  return tidy({ type, title: (title && sub && !title.includes(sub) ? `${title}: ${sub}` : title || '').replace(/<\/?(?!\/?(i|sup|sub)>)[^>]+>/g, '').replace(/\s+/g, ' ').trim(), author: nm(m.author), editor: nm(m.editor), issued: d ? { 'date-parts': [d['date-parts'][0].map(Number)] } : undefined,
    'container-title': one(m['container-title']) || (type === 'article' ? m.publisher : ''), 'container-title-short': one(m['container-title-short']) || one(m['short-container-title']), volume: m.volume, issue: m.issue, page: m.page || m['article-number'],
    publisher: type.startsWith('article') ? '' : m.publisher, 'publisher-place': m['publisher-place'] || m['publisher-location'], edition: m.edition || m['edition-number'], DOI: m.DOI, URL: m.DOI ? '' : m.URL, ISSN: one(m.ISSN), ISBN: one(m.ISBN), abstract: stripTags(m.abstract) });
}
const isIsbn = s => { const d = s.replace(/[-\s]/g, ''); return /^(97[89]\d{10}|\d{9}[\dXx])$/.test(d) ? d : ''; };
async function lookupDoi(doi) {
  const path = encodeURIComponent(doi).replace(/%2F/g, '/'), c = await getJson('https://api.crossref.org/works/' + path); // most journals and books
  const j = c ? c.message : await getJson('https://doi.org/' + path, { Accept: 'application/vnd.citationstyles.csl+json' }); // arXiv, Zenodo and others
  if (!j) throw new Error(`No record exists for DOI ${doi}. Check for a typo.`); const it = fromCrossref(j); it.DOI = it.DOI || doi; return it;
}
async function lookupPmid(id) {
  const j = await getJson(`https://eutils.ncbi.nlm.nih.gov/entrez/eutils/esummary.fcgi?db=pubmed&id=${id}&retmode=json`);
  const r = j && j.result && j.result[id]; if (!r || r.error) throw new Error(`PubMed has no record ${id}.`);
  const doi = ((r.articleids || []).find(a => a.idtype === 'doi') || {}).value;
  return tidy({ type: 'article-journal', title: r.title.replace(/<\/?(?!\/?(i|sup|sub)>)[^>]+>/g, '').replace(/\.$/, ''), author: (r.authors || []).map(a => a.authtype === 'CollectiveName' ? { literal: a.name } : parseName(a.name)), issued: parseDate(r.pubdate, r.pubdate),
    'container-title': r.fulljournalname, 'container-title-short': r.source, volume: r.volume, issue: r.issue, page: expandPages(r.pages || r.elocationid && !/doi/.test(r.elocationid) && r.elocationid || ''), DOI: doi, PMID: String(id), ISSN: r.issn || r.essn });
}
const expandPages = p => p.replace(/^(\d+)-(\d+)$/, (m, a, b) => b.length < a.length ? `${a}-${a.slice(0, a.length - b.length)}${b}` : m);
async function lookupIsbn(isbn) {
  const j = await getJson(`https://openlibrary.org/api/books?bibkeys=ISBN:${isbn}&jscmd=data&format=json`), b = j && j['ISBN:' + isbn];
  if (!b) throw new Error(`Open Library has no book with ISBN ${isbn}.`);
  return tidy({ type: 'book', title: b.title + (b.subtitle ? ': ' + b.subtitle : ''), author: (b.authors || []).map(a => parseName(a.name)), issued: parseDate(b.publish_date, ''), publisher: b.publishers && b.publishers[0].name, 'publisher-place': b.publish_places && b.publish_places[0].name, ISBN: isbn });
}
async function searchTitles(q) {
  const j = await getJson(`https://api.crossref.org/works?rows=8&query.bibliographic=${encodeURIComponent(q)}`);
  return ((j && j.message.items) || []).map(fromCrossref).filter(i => i.title);
}
function detect(s) {
  s = s.trim(); const doi = cleanDoi(s); if (doi) return { kind: 'doi', id: doi };
  let m = /pubmed\.ncbi\.nlm\.nih\.gov\/(\d+)|ncbi\.nlm\.nih\.gov\/pubmed\/(\d+)|^(?:pmid:?\s*)?(\d{5,8})$/i.exec(s); if (m) return { kind: 'pmid', id: m[1] || m[2] || m[3] };
  m = /arxiv\.org\/(?:abs|pdf)\/(\d{4}\.\d{4,5})|^arxiv:?\s*(\d{4}\.\d{4,5})/i.exec(s); if (m) return { kind: 'doi', id: '10.48550/arXiv.' + (m[1] || m[2]) };
  const isbn = isIsbn(s.replace(/^isbn[:\s]*/i, '')); if (isbn) return { kind: 'isbn', id: isbn };
  return /^https?:/i.test(s) ? { kind: 'url', id: s } : { kind: 'title', id: s };
}
const lookup = d => ({ doi: lookupDoi, pmid: lookupPmid, isbn: lookupIsbn })[d.kind](d.id);

/* ---------- {Smith, 2020 #12} codes ---------- */
function parsePart(s) {
  let prefix = ''; const b = s.indexOf('\\'); if (b >= 0) { prefix = s.slice(0, b); s = s.slice(b + 1); }
  s = s.trim();
  const m = /^([^#]*?)(?:,\s*(\d{4}|n\.d\.)(?:,?\s*#(\d+))?|,?\s*#(\d+))((?:\s*[,@]\s*|\s+)\S.*)?$/i.exec(s); if (!m) return null;
  const p = { name: m[1].trim(), year: m[2] || '', num: +(m[3] || m[4]) || 0, prefix, suffix: '', locator: '' };
  p.suppress = !p.name && s.startsWith(',');
  if (!p.name && !p.num) return null;
  const rest = m[5] || '', l = /^[,\s]*(?:@|pp?\.?\s*)(\d[\d\s,–-]*)$/i.exec(rest);
  if (l) p.locator = l[1].trim().replace(/-/g, '–'); else p.suffix = rest.replace(/^\s*@/, ', ');
  return p;
}
function findItem(lib, p) {
  const n = norm(p.name), nameOk = i => !n || norm(codeName(i)) === n || norm(leadName(i)) === n, yearOk = i => !p.year || yearOf(i) === p.year || !/^\d/.test(p.year);
  if (p.num) { for (const k of ['enNum', 'num']) { const h = lib.find(i => i[k] === p.num && nameOk(i) && yearOk(i)); if (h) return { item: h }; } }
  if (!n) return { error: `No reference numbered #${p.num} in your library` };
  const c = lib.filter(i => nameOk(i) && yearOk(i));
  if (c.length === 1) return { item: c[0] };
  if (c.length) return { error: `${c.length} references match. Use one of: ${c.slice(0, 4).map(i => '{' + codeFor(i) + '}').join('  ')}` };
  return { error: 'Not in your library' };
}
/* null when the braces aren't a citation at all */
function resolveCode(lib, inner) {
  const parts = inner.split(';').map(parsePart); if (parts.every(p => !p)) return null;
  const items = [], errors = [];
  parts.forEach((p, i) => { if (!p) return errors.push(`Couldn't read "${inner.split(';')[i].trim()}"`); const r = findItem(lib, p); if (r.error) return errors.push(r.error);
    items.push(tidy({ id: r.item.id, prefix: p.prefix, suffix: p.suffix, locator: p.locator, label: p.locator ? 'page' : '', 'suppress-author': p.suppress || undefined })); });
  return { items, errors };
}
