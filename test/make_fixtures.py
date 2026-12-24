"""Writes an EndNote-style XML export and a Word paper with awkwardly split codes."""
import sys, pathlib, docx
from docx.shared import Pt
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
O = pathlib.Path(sys.argv[1])
def rec(n, t, tn, authors, title, sec, year, extra='', ab=''):
    st = lambda s: f'<style face="normal" font="default" size="100%">{s}</style>'
    return f'''<record><database name="lib.enl" path="x">lib.enl</database><source-app name="EndNote" version="20.0">EndNote</source-app><rec-number>{n}</rec-number><foreign-keys><key app="EN" db-id="abc">{n}</key></foreign-keys><ref-type name="{tn}">{t}</ref-type><contributors><authors>{''.join(f"<author>{st(a)}</author>" for a in authors)}</authors></contributors><titles><title>{title if '<style' in title else st(title)}</title>{f"<secondary-title>{st(sec)}</secondary-title>" if sec else ''}</titles>{f"<periodical><full-title>{st(sec)}</full-title><abbr-1>{st(ab)}</abbr-1></periodical>" if ab else ''}<dates><year>{st(year)}</year></dates>{extra}</record>'''
sty = lambda f, s: f'<style face="{f}" font="default" size="100%">{s}</style>'
R = [rec(12, 17, 'Journal Article', ['Smith, Jane A.', 'Jones, Bob'], 'Glucose &amp; growth', 'New England Journal of Medicine', '2020', '<pages>100-9</pages><volume>382</volume><number>2</number><electronic-resource-num>10.1000/abc(1)2</electronic-resource-num>', 'N Engl J Med'),
     rec(15, 17, 'Journal Article', ['Smith, Karl'], sty('normal', 'Resistance in ') + sty('italic', 'Escherichia coli') + sty('normal', ' isolates'), 'The Lancet', '2020', '<pages>55-61</pages><volume>395</volume>', 'Lancet'),
     rec(33, 6, 'Book', ['García Márquez, G.'], 'A sample book', '', '2011', '<publisher>Sample Press</publisher><pub-location>London</pub-location>'),
     rec(40, 27, 'Report', ['World Health Organization,'], 'World report', '', '2019', '<publisher>WHO</publisher>')]
(O / 'endnote.xml').write_text('<?xml version="1.0" encoding="UTF-8" ?><xml><records>' + ''.join(R) + '</records></xml>', encoding='utf8')
d = docx.Document(); d.add_heading('Test paper', 1)
p = d.add_paragraph('First claim '); 
for bit, b in [('{Smi', 0), ('th, 20', 1), ('20 #12}', 0)]: p.add_run(bit).bold = bool(b)
p.add_run('. Second claim {Smith, 2020 #12; Smith, 2020 #15} and third {García Márquez, 2011}, on a page {Smith, 2020 #15, p. 57}.')
r = d.add_paragraph().add_run('Styled run {World Health Organization, 2019 #40} end.'); r.font.name = 'Arial'; r.font.size = Pt(13)
d.add_paragraph('Ambiguous {Smith, 2020} and unknown {Nobody, 1999 #77} and plain {braces} stay.')
t = d.add_table(1, 1); t.cell(0, 0).text = 'Table cell {Garcia Marquez, 2011 #33}'
p = d.add_paragraph('Old EndNote: ')
def fc(k): r = p.add_run(); e = OxmlElement('w:fldChar'); e.set(qn('w:fldCharType'), k); r._r.append(e)
fc('begin'); r = p.add_run(); e = OxmlElement('w:instrText'); e.text = ' ADDIN EN.CITE <EndNote></EndNote>'; r._r.append(e); fc('separate'); p.add_run('(Old, 1990)'); fc('end')
d.add_heading('References', 1); d.add_paragraph('{bibliography}'); d.add_heading('Appendix', 1); d.add_paragraph('After.')
d.save(O / 'paper.docx')
