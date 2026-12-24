// node test/run.js  (needs Playwright, python-docx)
const { chromium } = require('playwright'), { execFileSync } = require('child_process'), fs = require('fs'), path = require('path'), os = require('os'), assert = require('assert');
const T = process.argv[2] || fs.mkdtempSync(path.join(os.tmpdir(), 'refdesk-')); fs.mkdirSync(T, { recursive: true });
execFileSync('python3', [path.join(__dirname, 'make_fixtures.py'), T]);
const docText = f => execFileSync('python3', ['-c', `
import docx,sys
from docx.oxml.ns import qn
d=docx.Document(sys.argv[1])
for p in d.element.body.iter(qn('w:p')): print(''.join('\\t' if t.tag==qn('w:tab') else t.text or '' for t in p.iter(qn('w:t'),qn('w:tab')) if t.getparent().tag==qn('w:r')))`, f], { encoding: 'utf8' });
(async () => {
  const b = await chromium.launch(), ctx = await b.newContext({ viewport: { width: 1280, height: 860 }, acceptDownloads: true }), p = await ctx.newPage(), errs = [];
  p.on('pageerror', e => errs.push(e.message)); p.on('dialog', d => d.accept());
  const shot = n => p.screenshot({ path: path.join(T, n + '.png') }), url = 'file://' + path.join(__dirname, '..', 'Refdesk.html');
  // stand-ins for the lookup services
  await ctx.route(/doi\.org|eutils|openlibrary|crossref/, r => { const u = r.request().url(), j = (o, s = 200) => r.fulfill({ status: s, headers: { 'access-control-allow-origin': '*' }, contentType: 'application/json', body: JSON.stringify(o) });
    if (u.includes('missing')) return j({}, 404);
    if (/crossref.org\/works\//.test(u)) return j({}, 404);
    if (u.includes('doi.org')) return j({ type: 'journal-article', title: 'Found by DOI', author: [{ family: 'Lee', given: 'Ann' }], issued: { 'date-parts': [[2023, 5]] }, 'container-title': 'Test Journal', DOI: '10.1234/found', volume: '1', page: '1-2' });
    if (u.includes('eutils')) return j({ result: { 12345678: { title: 'Found by PMID.', authors: [{ name: 'van der Berg AB', authtype: 'Author' }], pubdate: '2019 Mar 4', fulljournalname: 'Some Journal', source: 'Some J', volume: '9', issue: '1', pages: '1123-31', articleids: [{ idtype: 'doi', value: '10.1/x' }] } } });
    if (u.includes('openlibrary')) return j({ 'ISBN:9780140328721': { title: 'Found by ISBN', authors: [{ name: 'Roald Dahl' }], publish_date: 'October 1, 1988', publishers: [{ name: 'Puffin' }] } });
    return j({ message: { items: [{ type: 'journal-article', title: ['Search hit'], author: [{ family: 'Hit', given: 'A' }], issued: { 'date-parts': [[2001]] }, 'container-title': ['J'], DOI: '10.9/hit' }] } }); });
  await p.goto(url); await p.waitForSelector('body[data-ready]'); await shot('1-empty');
  const items = () => p.evaluate(() => S.items);
  await p.setInputFiles('#importFile', path.join(T, 'endnote.xml')); await p.waitForSelector('.row');
  let l = await items(); assert.deepEqual(l.map(i => i.num), [12, 15, 33, 40]); assert.equal(l[1].title, 'Resistance in <i>Escherichia coli</i> isolates'); assert.equal(l[0].DOI, '10.1000/abc(1)2'); assert.equal(l[3].author[0].literal, 'World Health Organization'); assert.equal(l[0]['container-title-short'], 'N Engl J Med');
  for (const [q, t] of [['https://doi.org/10.1234/found', 'Found by DOI'], ['12345678', 'Found by PMID'], ['978-0-14-032872-1', 'Found by ISBN']]) { await p.fill('#addBox', q); await p.click('#addForm button'); await p.waitForFunction(t => S.items.some(i => i.title === t), t); await p.waitForFunction(() => !document.querySelector('#addForm button').disabled); }
  l = await items(); assert.equal(l[5].page, '1123-1131'); assert.equal(l[5].author[0].family, 'van der Berg'); assert.equal(l[4].num, 41);
  await p.fill('#addBox', '10.1234/missing'); await p.click('#addForm button'); await p.waitForFunction(() => /No record exists/.test(document.querySelector('#toast').textContent));
  await p.fill('#addBox', 'some title words'); await p.click('#addForm button'); await p.click('[data-act=addhit]'); assert.equal((await items()).length, 8); await p.click('[data-act=closehits]');
  await p.fill('#search', 'coli'); assert.equal(await p.locator('.row').count(), 1); await p.click('.row [data-act=open]'); await p.waitForSelector('#refPrev .csl-entry'); await p.fill('#search', ''); await shot('2-library');
  await p.fill('[data-k=volume]', '396'); await p.press('[data-k=volume]', 'Tab'); assert.equal((await items())[1].volume, '396');
  await p.waitForTimeout(400); await p.reload(); await p.waitForSelector('.row'); assert.equal((await items()).length, 8, 'library survives a reload');
  // styles
  await p.click('[data-tab=styles]'); await p.fill('#styleSearch', 'New England Journal'); await p.waitForSelector('#styleHits button'); await shot('3-styles');
  const fmt = async (f, out) => { await p.click('[data-tab=paper]'); await p.setInputFiles('#docFile', f); await p.waitForSelector('[data-p=save]'); const [d] = await Promise.all([p.waitForEvent('download'), p.click('[data-p=save]')]); await d.saveAs(path.join(T, out)); return docText(path.join(T, out)); };
  const use = async id => { await p.click('[data-tab=styles]'); await p.click(`[data-quick=${id}]`); await p.waitForFunction(i => S.current.id === i, id); };
  const src = path.join(T, 'paper.docx'); await use('nlm-citation-sequence'); let t = await fmt(src, 'van.docx'); console.log(t); await shot('4-paper');
  assert(/First claim \(1\)\. Second claim \(1,2\) and third \(3\)/.test(t)); assert(/\{Smith, 2020\} and unknown \{Nobody, 1999 #77\} and plain \{braces\}/.test(t)); assert(/\(Old, 1990\)/.test(t)); assert(t.indexOf('Appendix') > t.indexOf('N Engl J Med'));
  await use('apa'); t = await fmt(path.join(T, 'van.docx'), 'apa.docx'); console.log(t); assert(/First claim \(J\. A\. Smith & Jones, 2020\)|First claim \(Smith & Jones, 2020\)/.test(t)); assert.equal(t.split('Glucose').length, 2);
  await use('nature'); t = await fmt(path.join(T, 'apa.docx'), 'nat.docx'); console.log(t); assert(/First claim1\. Second claim1,2/.test(t));
  const [d2] = await Promise.all([p.waitForEvent('download'), p.click('[data-p=unformat]')]); await d2.saveAs(path.join(T, 'codes.docx')); assert.equal(docText(path.join(T, 'codes.docx')), docText(src), 'removing formatting restores the original text');
  // build a style and use it
  await p.click('[data-tab=styles]'); await p.click('[data-preset="Numbered, medical"]'); await p.selectOption('[data-b=wrap]', 'round'); await p.fill('#tpl', '{authors}: {title}. **{journal}** {year}[, {volume}]'); await p.waitForTimeout(300); await shot('5-builder'); await p.click('#useStyle');
  t = await fmt(path.join(T, 'nat.docx'), 'mine.docx'); console.log(t); assert(/Smith JA, Jones B: Glucose & growth\. N Engl J Med 2020, 382/.test(t));
  // backup and restore
  await p.click('[data-tab=library]'); const [d3] = await Promise.all([p.waitForEvent('download'), p.click('#backupBtn')]); const bk = path.join(T, 'backup.json'); await d3.saveAs(bk);
  const c2 = await b.newContext({ viewport: { width: 390, height: 800 } }), q = await c2.newPage(); await q.goto(url); await q.waitForSelector('body[data-ready]'); await q.setInputFiles('#importFile', bk); await q.waitForFunction(() => S.items.length === 8 && S.styles.length === 1); await q.screenshot({ path: path.join(T, '6-phone.png') });
  assert(await q.evaluate(() => document.documentElement.scrollWidth <= innerWidth), 'no sideways scroll on a phone');
  assert.deepEqual(errs, []); console.log('ALL PASSED', T); await b.close();
})().catch(e => { console.error('FAILED', e); process.exit(1); });
