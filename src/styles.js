/* Citation styles: the engine wrapper, and turning builder settings into a CSL style. */
const TOKENS = {
  authors: 'Authors', editors: 'Editors', title: 'Title', journal: 'Journal or book title', year: 'Year', date: 'Full date', volume: 'Volume', issue: 'Issue', pages: 'Pages',
  publisher: 'Publisher', place: 'Place', edition: 'Edition', doi: 'DOI', url: 'Web address', accessed: 'Date accessed', pmid: 'PubMed ID'
};
const TEMPLATE_KINDS = { article: ['Journal article', 'article-journal article-magazine article-newspaper article'], book: ['Book, report or thesis', 'book report thesis'], chapter: ['Book chapter or conference paper', 'chapter paper-conference'], web: ['Web page', 'webpage post-weblog post'] };
const BASE = {
  name: 'My journal style', kind: 'numeric', wrap: 'square', cluster: ',', collapse: true, order: 'cited', label: '1.', citeSep: ' ', citeAnd: 'text', citeEtAl: 3,
  nameForm: 'Smith JA', nameSep: ', ', lastSep: 'none', etAlMax: 6, etAlShow: 3, titleCase: 'none', journalForm: 'abbr', pageForm: 'full', example: '',
  templates: { article: '{authors}. {title}. *{journal}*. {year}[;{volume}][({issue})][:{pages}].[ doi:{doi}]', book: '{authors}. *{title}*.[ {edition} ed.][ {place}:][ {publisher};] {year}.', chapter: '{authors}. {title}. In:[ {editors}, ed.] *{journal}*.[ {place}:][ {publisher};] {year}[:{pages}].', web: '{authors}. {title}. *{journal}*.[ {date}.][ Accessed {accessed}.][ {url}]' }
};
const PRESETS = {
  'Numbered, medical': {},
  'Numbered, superscript': { wrap: 'super', order: 'cited', nameForm: 'Smith, J. A.', lastSep: 'symbol', etAlMax: 5, etAlShow: 1, label: '1.', templates: { article: '{authors}. {title}. *{journal}*[ **{volume}**][, {pages}] ({year}).', book: '{authors}. *{title}*. ({publisher}, {year}).', chapter: '{authors}. {title}. in *{journal}*[ (ed. {editors})][ {pages}] ({publisher}, {year}).', web: '{authors}. {title}. *{journal}*[ {url}] ({year}).' } },
  'Numbered, engineering': { label: '[1]', nameForm: 'J. A. Smith', lastSep: 'text-comma', etAlMax: 6, etAlShow: 1, templates: { article: '{authors}, “{title},” *{journal}*[, vol. {volume}][, no. {issue}][, pp. {pages}], {date}.[ doi: {doi}.]', book: '{authors}, *{title}*[, {edition} ed].[ {place}:][ {publisher},] {year}.', chapter: '{authors}, “{title},” in *{journal}*[, {editors}, Ed.][, {place}:][ {publisher}], {year}[, pp. {pages}].', web: '{authors}, “{title},” *{journal}*.[ {url}][ (accessed {accessed})].' } },
  'Author and year, social science': { kind: 'author-date', wrap: 'round', cluster: ';', order: 'alpha', label: 'none', citeSep: ', ', citeAnd: 'symbol', citeEtAl: 3, nameForm: 'Smith, J. A.', lastSep: 'symbol-comma', etAlMax: 20, etAlShow: 19, titleCase: 'sentence', journalForm: 'full', templates: { article: '{authors}. ({year}). {title}. *{journal}*[, *{volume}*][({issue})][, {pages}].[ https://doi.org/{doi}]', book: '{authors}. ({year}). *{title}*[ ({edition} ed.)].[ {publisher}.]', chapter: '{authors}. ({year}). {title}. In[ {editors} (Ed.),] *{journal}*[ (pp. {pages})].[ {publisher}.]', web: '{authors}. ({date}). *{title}*.[ {journal}.][ {url}]' } },
  'Author and year, Harvard': { kind: 'author-date', wrap: 'round', cluster: ';', order: 'alpha', label: 'none', citeSep: ', ', citeAnd: 'text', citeEtAl: 3, nameForm: 'Smith, J.A.', lastSep: 'text', etAlMax: 10, etAlShow: 3, journalForm: 'full', templates: { article: '{authors}, {year}. {title}. *{journal}*[ {volume}][({issue})][, {pages}].[ https://doi.org/{doi}]', book: '{authors}, {year}. *{title}*[, {edition} ed].[ {publisher}][, {place}].', chapter: '{authors}, {year}. {title}, in:[ {editors} (Ed.),] *{journal}*.[ {publisher}][, {place}][, pp. {pages}].', web: '{authors}, {year}. {title} [[online]]. {journal}.[ {url}][ (accessed {accessed})].' } }
};
const newStyle = (preset, name) => { const p = structuredClone({ ...BASE, ...PRESETS[preset] }); p.name = name || BASE.name; return p; };

/* ---------- template text -> tree ----------
   {field}  *italic*  **bold**  [only if the fields inside have data]  [[ and ]] for real square brackets */
function parseTemplate(src) {
  let i = 0; const errs = [];
  const seq = stop => { const out = []; let lit = ''; const flush = () => { if (lit) out.push({ lit }); lit = ''; };
    while (i < src.length) {
      if (stop && src.startsWith(stop, i) && !(stop === '*' && src.startsWith('**', i)) && !(stop === ']' && src.startsWith(']]', i) && !src.startsWith(']]]', i) && closesLiteral())) { flush(); i += stop.length; return out; }
      if (src.startsWith('[[', i)) { lit += '['; i += 2; litDepth++; continue; }
      if (src.startsWith(']]', i) && litDepth > 0) { lit += ']'; i += 2; litDepth--; continue; }
      if (src.startsWith('**', i)) { flush(); i += 2; out.push({ b: seq('**') }); continue; }
      if (src[i] === '*') { flush(); i++; out.push({ i: seq('*') }); continue; }
      if (src[i] === '[') { flush(); i++; const d = litDepth; litDepth = 0; out.push({ opt: seq(']') }); litDepth = d; continue; }
      if (src[i] === '{') { const e = src.indexOf('}', i), t = e > 0 ? src.slice(i + 1, e).trim().toLowerCase() : ''; if (!TOKENS[t]) { errs.push(e > 0 ? `{${src.slice(i + 1, e)}} isn't a field` : 'A { is never closed'); lit += src[i++]; continue; } flush(); out.push({ tok: t }); i = e + 1; continue; }
      if (src[i] === ']') errs.push('There is a ] with no matching [');
      lit += src[i++];
    }
    if (stop) errs.push(stop === ']' ? 'A [ is never closed' : 'A * is never closed'); flush(); return out; };
  let litDepth = 0; const closesLiteral = () => litDepth > 0;
  return { tree: seq(null), errors: [...new Set(errs)] };
}
const xa = s => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;');
function nameAttrs(form) {
  const F = { 'Smith JA': ['family', '', ' '], 'Smith J.A.': ['family', '.', ' '], 'Smith, J. A.': ['family', '. ', ', '], 'Smith, J.A.': ['family', '.', ', '], 'J. A. Smith': ['given', '. ', ''], 'J.A. Smith': ['given', '.', ''], 'JA Smith': ['given', '', ''], 'Smith, Jane A.': ['full', '', ', '], 'Jane A. Smith': ['fullgiven', '', ''] }[form];
  let a = ''; if (F[0] === 'family') a = `name-as-sort-order="all" initialize-with="${F[1]}" sort-separator="${F[2]}"`; else if (F[0] === 'given') a = `initialize-with="${F[1]}"`; else if (F[0] === 'full') a = 'name-as-sort-order="all" sort-separator=", "';
  return a;
}
const NAME_FORMS = ['Smith JA', 'Smith J.A.', 'Smith, J. A.', 'Smith, J.A.', 'J. A. Smith', 'J.A. Smith', 'JA Smith', 'Smith, Jane A.', 'Jane A. Smith'];
function styleToCsl(s) {
  const [conj, comma] = s.lastSep.split('-');
  const last = conj === 'none' ? '' : `and="${conj}" delimiter-precedes-last="${!comma ? 'never' : conj === 'text' ? 'contextual' : 'always'}"`;
  const names = v => `<names variable="${v}"><name ${nameAttrs(s.nameForm)} delimiter="${xa(s.nameSep)}" ${last}/>${v === 'author' ? '<substitute><names variable="editor"/><text variable="title"/></substitute>' : ''}</names>`;
  const tc = s.titleCase === 'none' ? '' : ` text-case="${s.titleCase}"`;
  const token = t => ({ authors: names('author'), editors: names('editor'), title: `<text variable="title"${tc}/>`, journal: `<text variable="container-title"${s.journalForm === 'abbr' ? ' form="short"' : ''}/>`,
    year: '<date variable="issued"><date-part name="year"/></date>', date: '<date variable="issued" form="text"/>', volume: '<text variable="volume"/>', issue: '<text variable="issue"/>', pages: '<text variable="page"/>',
    publisher: '<text variable="publisher"/>', place: '<text variable="publisher-place"/>', edition: '<number variable="edition" form="ordinal"/>', doi: '<text variable="DOI"/>', url: '<text variable="URL"/>', accessed: '<date variable="accessed" form="text"/>', pmid: '<text variable="PMID"/>' })[t];
  // Punctuation attaches to the field before it, so an empty field takes its punctuation with it.
  // Punctuation after an [optional] part belongs to everything since the last fixed field, so it survives when the part is empty.
  const emit = nodes => { const done = []; let pre = '', base = 0;
    for (let k = 0; k < nodes.length; k++) { const n = nodes[k];
      if (n.lit !== undefined) { pre += n.lit; continue; }
      let suf = ''; if (nodes[k + 1] && nodes[k + 1].lit !== undefined) { suf = nodes[k + 1].lit; k++; }
      let carry = ''; const open = /\s*(?:in:?\s*)?[(\[“"‘]+$/i.exec(suf); if (open && nodes[k + 1]) { carry = open[0]; suf = suf.slice(0, suf.length - carry.length); }
      const fmt = n.i ? ' font-style="italic"' : n.b ? ' font-weight="bold"' : '', inner = n.tok ? token(n.tok) : emit(n.i || n.b || n.opt);
      const at = (pr, sf) => (pr ? ` prefix="${xa(pr)}"` : '') + (sf ? ` suffix="${xa(sf)}"` : '');
      if (!n.opt) base = done.length;
      if (n.opt && suf && base < done.length) { done.push(`<group${at(pre, '')}>${inner}</group>`); const seg = done.splice(base).join(''); done.push(`<group${at('', suf)}>${seg}</group>`); }
      else done.push(`<group${fmt}${at(pre, suf)}>${inner}</group>`);
      pre = carry; }
    if (pre) done.push(`<text value="${xa(pre)}"/>`); return done.join(''); };
  const T = {}; for (const k in TEMPLATE_KINDS) T[k] = emit(parseTemplate(s.templates[k] || '').tree);
  const W = { square: ['[', ']'], round: ['(', ')'], super: ['', ''], none: ['', ''] }[s.wrap], num = s.kind === 'numeric';
  const layAttr = s.wrap === 'super' ? ' vertical-align="sup"' : `${W[0] ? ` prefix="${W[0]}" suffix="${W[1]}"` : ''}`;
  const cd = s.cluster + (s.wrap === 'super' ? '' : ' ');
  const cite = num ? `<group delimiter=", "><text variable="citation-number"/><group><label variable="locator" form="short" suffix=" "/><text variable="locator"/></group></group>`
    : `<group delimiter=", "><group delimiter="${xa(s.citeSep)}"><names variable="author"><name form="short" and="${s.citeAnd}" delimiter=", " initialize-with=". "/><substitute><names variable="editor"/><text variable="title" form="short" font-style="italic"/></substitute></names><choose><if variable="issued"><group><date variable="issued"><date-part name="year"/></date><text variable="year-suffix"/></group></if><else><text term="no date" form="short"/></else></choose></group><group><label variable="locator" form="short" suffix=" "/><text variable="locator"/></group></group>`;
  const lab = !num || s.label === 'none' ? '' : `<text variable="citation-number" ${{ '1.': 'suffix="."', '[1]': 'prefix="[" suffix="]"', '(1)': 'prefix="(" suffix=")"', '1': '' }[s.label]}/>`;
  const sort = s.order === 'alpha' ? '<sort><key macro="sortname"/><key variable="issued"/><key variable="title"/></sort>' : '';
  const branches = Object.keys(TEMPLATE_KINDS).filter(k => k !== 'book').map((k, n) => `<${n ? 'else-if' : 'if'} type="${TEMPLATE_KINDS[k][1]}">${T[k]}</${n ? 'else-if' : 'if'}>`).join('') + `<else>${T.book}</else>`;
  return `<?xml version="1.0" encoding="utf-8"?>
<style xmlns="http://purl.org/net/xbiblio/csl" class="in-text" version="1.0" default-locale="en-US"${s.pageForm === 'short' ? ' page-range-format="minimal"' : s.pageForm === 'full' ? ' page-range-format="expanded"' : ''} demote-non-dropping-particle="never">
<info><title>${xa(s.name)}</title><id>http://refdesk.local/${xa(encodeURIComponent(s.name))}</id><category citation-format="${s.kind}"/><updated>2026-01-01T00:00:00+00:00</updated></info>
<macro name="sortname"><names variable="author"><name name-as-sort-order="all"/><substitute><names variable="editor"/><text variable="title"/></substitute></names></macro>
<citation${num ? (s.collapse ? ' collapse="citation-number"' : '') : ` et-al-min="${s.citeEtAl}" et-al-use-first="1" disambiguate-add-year-suffix="true"`}>${num ? '<sort><key variable="citation-number"/></sort>' : ''}<layout${layAttr} delimiter="${xa(cd)}">${cite}</layout></citation>
<bibliography et-al-min="${+s.etAlMax + 1}" et-al-use-first="${Math.min(s.etAlShow, s.etAlMax)}"${lab ? ' second-field-align="flush"' : num ? '' : ' hanging-indent="true"'} entry-spacing="0">${sort}<layout>${lab}<group${lab ? ' prefix=" "' : ''}><choose>${branches}</choose></group></layout></bibliography>
</style>`;
}

/* ---------- engine ---------- */
const LOCALES = {}; // filled in at start-up
async function ensureLocale(csl) {
  const m = /default-locale="([^"]+)"/.exec(csl); if (!m || LOCALES[m[1]]) return; const map = { de: 'de-DE', fr: 'fr-FR', es: 'es-ES', it: 'it-IT', pt: 'pt-PT', nl: 'nl-NL', en: 'en-US' }, l = map[m[1]] || m[1];
  if (!LOCALES[l]) { try { const r = await fetch(`https://raw.githubusercontent.com/citation-style-language/locales/master/locales-${l}.xml`); if (r.ok) LOCALES[l] = await r.text(); } catch (e) { /* falls back to English terms */ } }
  if (LOCALES[l]) LOCALES[m[1]] = LOCALES[l];
}
function engineFor(csl, lib) {
  const by = new Map(lib.map(i => [i.id, i])), abbr = new Map(); lib.forEach(i => { if (i['container-title-short']) abbr.set(norm(i['container-title']), i['container-title-short']); });
  const sys = { retrieveLocale: l => LOCALES[l] || LOCALES['en-US'], retrieveItem: id => { const { abstract, note, keyword, added, num, enNum, uid, ...it } = structuredClone(by.get(id));
    if (!it['container-title-short'] && abbr.has(norm(it['container-title']))) it['container-title-short'] = abbr.get(norm(it['container-title']));
    if (it['container-title-short']) it.journalAbbreviation = it['container-title-short'];
    if (it.type === 'webpage' && it.URL && !it.accessed && it.added) { const d = new Date(added); it.accessed = { 'date-parts': [[d.getFullYear(), d.getMonth() + 1, d.getDate()]] }; } return it; } };
  const e = new CSL.Engine(sys, csl); e.setOutputFormat('html'); return e;
}
/* clusters: [[{id, locator…}], …] in document order -> formatted citations and list */
function formatAll(csl, lib, clusters) {
  const e = engineFor(csl, lib); e.updateItems([...new Set(clusters.flat().map(c => c.id))]);
  const cites = e.rebuildProcessorState(clusters.map((c, i) => ({ citationID: 'c' + i, citationItems: c.map(x => ({ ...x })), properties: { noteIndex: 0 } })), 'html').map(r => r[2]);
  const b = e.makeBibliography();
  return { cites, bib: b ? b[1].map(h => h.trim()) : [], ids: b ? b[0].entry_ids.map(x => x[0]) : [], opts: b ? { hanging: !!b[0].hangingindent, second: b[0]['second-field-align'] } : {} };
}
