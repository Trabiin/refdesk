// node test/word.js : drives the side panel against the simulated Word
const { chromium } = require('playwright'), path = require('path'), fs = require('fs'), assert = require('assert');
(async () => {
  const b = await chromium.launch(), ctx = await b.newContext({ viewport: { width: 350, height: 760 }, deviceScaleFactor: 2 }), p = await ctx.newPage(), errs = []; p.on('pageerror', e => errs.push(e.message)); p.on('console', m => m.type() === 'error' && errs.push(m.text()));
  await ctx.route('http://t.local/**', r => { const f = path.join(__dirname, '..', 'docs', new URL(r.request().url()).pathname); r.fulfill(fs.existsSync(f) ? { path: f } : { status: 404 }); });
  await ctx.route(/office\.js/, r => r.fulfill({ contentType: 'text/javascript', body: fs.readFileSync(path.join(__dirname, 'mock-office.js'), 'utf8') }));
  const boot = async () => { await p.goto('http://t.local/word.html'); await p.waitForSelector('body[data-ready]'); }; await boot();
  await p.evaluate(() => { mock.set(['Alpha one. Beta two. Gamma three.', 'Delta four, epsilon five.', 'Old {Kuhn, 1962} code.']); addItems(SAMPLES.map(({ id, ...x }) => x)); open(null); });
  const out = process.argv[2]; const cite = async (at, who) => { await p.evaluate(s => mock.after(s), at); await p.click(`.row:has-text("${who}") [data-act=cite]`); await p.waitForTimeout(80); await p.waitForFunction(() => !document.body.classList.contains('busy')); };
  const text = () => p.evaluate(() => mock.text()), settle = () => p.waitForTimeout(800);
  await cite('Gamma three', 'Molecular'); let t = await text(); assert(/Gamma three \(1\)\./.test(t), t); assert(/References\n1\.\tWatson/.test(t), t);
  await cite('Alpha one', 'many authors'); t = await text(); assert(/Alpha one \(1\)\. Beta two\. Gamma three \(2\)/.test(t), 'inserting earlier renumbers later: ' + t); assert(/1\.\tAdams[^\n]*\n2\.\tWatson/.test(t), 'list reorders');
  await cite('Beta two', 'Kuhn'); await cite('epsilon five', 'many authors'); t = await text(); assert(/one \(1\)\. Beta two \(2\)\. Gamma three \(3\)\.\nDelta four, epsilon five \(1\)/.test(t), 'repeat source keeps its number: ' + t); assert.equal(t.split('References').length, 2);
  await p.evaluate(() => mock.on(0)); await p.waitForSelector('.citeitem'); if (out) await p.screenshot({ path: out + '/w1.png' });
  await p.click('.row:has-text("chapter") [data-act=cite]'); await settle(); t = await text(); assert(/one \(1,2\)\. Beta two \(3\)\. Gamma three \(4\)/.test(t), 'add to a citation: ' + t);
  await p.click('.citeitem >> nth=0 >> button'); await settle(); t = await text(); assert(/one \(1\)\. Beta two \(2\)\. Gamma three \(3\)\.\nDelta four, epsilon five \(4\)/.test(t), 'remove from a citation: ' + t);
  await p.evaluate(() => mock.cut(1)); await settle(); t = await text(); assert(/Beta two\. Gamma three \(2\)\.\nDelta four, epsilon five \(3\)/.test(t), 'deleting renumbers: ' + t); assert(!/Kuhn TS/.test(t));
  await p.evaluate(() => mock.after('Beta two')); await settle(); assert(await p.locator('.citeitem').count() === 0);
  await p.click('[data-w=codes]'); await settle(); t = await text(); assert(/Old \(4\) code/.test(t), 'converts codes: ' + t);
  await p.evaluate(() => { mock.shuffle = true; }); await cite('Alpha', 'guidance'); t = await text(); assert(/^Alpha \(1\) one \(2\)/.test(t), 'sorts citations itself: ' + t);
  await p.click('[data-tab=styles]'); await p.click('[data-quick=nature]'); await settle(); t = await text(); assert(/^Alpha1 one2\. Beta two\. Gamma three3/.test(t), 'superscript, spacing tightens: ' + t); assert((await p.evaluate(() => mock.sup())).every(x => x === 'true')); if (out) await p.screenshot({ path: out + '/w2.png' });
  await p.click('[data-quick=apa]'); await settle(); t = await text(); assert(/^Alpha \(World Health Organization, 2021\) one \(Garcia et al\., 2018\)/.test(t), t); assert((await p.evaluate(() => mock.sup())).every(x => x === 'false'));
  await p.click('[data-quick=ieee]'); await settle(); await p.click('[data-tab=library]'); const w0 = await p.evaluate(() => mock.writes); await p.evaluate(() => mock.after('Beta two')); await settle(); assert.equal(await p.evaluate(() => mock.writes), w0, 'moving the cursor changes nothing');
  assert.equal(await p.evaluate(() => mock.track), 'TrackAll', 'track changes restored');
  await p.evaluate(() => { mock.where = 'Footnote'; }); await cite('Beta two', 'Kuhn'); assert(/main text/.test(await p.textContent('#toast'))); await p.evaluate(() => { mock.where = null; });
  // the paper opened on a computer whose library is empty
  const saved = await p.evaluate(() => ({ s: JSON.parse(localStorage.doc), html: document.querySelector('#doc').innerHTML })); await p.waitForTimeout(400); await p.evaluate(async () => { S.items = []; S.current = { ...DEFAULT }; await persist(); }); await boot(); await p.evaluate(h => { mock.shuffle = false; document.querySelector('#doc').innerHTML = h; }, saved.html);
  assert.equal(await p.evaluate(() => S.current.id), 'ieee', 'paper remembers its style'); await p.evaluate(() => mock.after('Beta two')); await p.evaluate(() => mock.cut(0)); await settle(); t = await text(); assert(/^Alpha one \[1\]\./.test(t) && /M\. L\. Garcia/.test(t), 'works from the copy inside the paper: ' + t);
  await p.screenshot({ path: (out || '/tmp') + '/w3.png' }); assert.deepEqual(errs.filter(e => !/404|Citations go in the main text/.test(e)), []); console.log('WORD PANEL PASSED\n' + t); await b.close();
})().catch(e => { console.error('FAILED', e); process.exit(1); });
