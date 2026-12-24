"""python3 build.py [https://address-where-it-will-be-hosted]
Writes Refdesk.html (stand-alone) and, in docs/, the Word add-in."""
import json, re, pathlib, sys
from xml.sax.saxutils import escape
R = pathlib.Path(__file__).parent; rd = lambda p: (R / p).read_text(encoding='utf8')
idx = json.loads(rd('vendor/styles-index.json')); csl = {p.stem: p.read_text(encoding='utf8') for p in sorted((R / 'vendor/styles').glob('*.csl'))}
data = dict(index=idx, csl=csl, titles={i: t for i, t, _ in idx['i'] if i in csl}, locales={l: rd(f'vendor/locales-{l}.xml') for l in ('en-US', 'en-GB')})
js = lambda s: re.sub(r'</(script)', r'<\\/\1', s, flags=re.I).replace('<!--', '<\\!--')
parts = {'CSS': rd('src/app.css'), 'DATA': 'const DATA=' + json.dumps(data, ensure_ascii=False, separators=(',', ':')).replace('</', '<\\/').replace('<!--', '\\u003c!--') + ';', 'JSZIP': js(rd('vendor/jszip.min.js')), 'CITEPROC': 'var CSL=(function(){var module={exports:{}},exports=module.exports;' + js(rd('vendor/citeproc.js')) + '\n;return module.exports})();'}
for f in ('core', 'styles', 'docx', 'app', 'word', 'start'): parts[f.upper()] = js(rd(f'src/{f}.js'))
out = re.sub(r'/\*(CSS|DATA|JSZIP|CITEPROC|CORE|STYLES|DOCX|APP|WORD|START)\*/', lambda m: parts[m[1]], rd('src/index.html'))
(R / 'Refdesk.html').write_text(out, encoding='utf8'); S = R / 'docs'; S.mkdir(exist_ok=True)
(S / 'word.html').write_text(out.replace('<style>', '<script src="https://appsforoffice.microsoft.com/lib/1/hosted/office.js"></script><style>', 1), encoding='utf8')
base = (sys.argv[1] if len(sys.argv) > 1 else 'https://localhost:3000').rstrip('/')
(S / 'manifest.xml').write_text(rd('src/manifest.xml').replace('@BASE@', escape(base)), encoding='utf8')
(S / 'index.html').write_text(rd('src/install.html'), encoding='utf8')
(S / 'install-windows.bat').write_bytes(rd('src/install-windows.bat').replace('@BASE@', base).replace('\n', '\r\n').encode())
(S / '.nojekyll').write_text('')
from PIL import Image, ImageDraw
for n in (16, 32, 64, 80, 128):
    k = n * 8; im = Image.new('RGBA', (k, k)); d = ImageDraw.Draw(im); d.rounded_rectangle((0, 0, k - 1, k - 1), k // 6, fill='#8a2846'); w = k // 11
    for x, s in ((.24, 1), (.76, -1)): X = int(k * x); d.rectangle((X - w // 2, k * .2, X + w // 2, k * .8), fill='white'); [d.rectangle(sorted((X, X + s * k * .13)) [0:1] + [y] + sorted((X, X + s * k * .13))[1:] + [y + w], fill='white') for y in (k * .2, k * .8 - w)]
    d.rectangle((k * .47, k * .32, k * .55, k * .68), fill='white'); im.resize((n, n), Image.LANCZOS).save(S / f'icon-{n}.png')
print('built for', base)
