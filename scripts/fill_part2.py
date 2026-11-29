# -*- coding: utf-8 -*-
"""Part 2: sections 3/7/13 placeholders, 14.1-14.6, 15, 16, 17, 18 + clean 10.7 table."""
import sys
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.table import Table
from docx.text.paragraph import Paragraph
sys.path.insert(0, 'scripts')
from vdp_lib import cell_set, para_set, insert_paragraph_after, body_paragraph_after

OUT = 'VDP Format SINHALA - GINIKARAWA 771 - පුරවන ලද.docx'
doc = Document(OUT)
W = qn

def el_text(el):
    return ''.join(t.text or '' for t in el.iter(qn('w:t')))

def body_tables():
    return [(i, el) for i, el in enumerate(list(doc.element.body)) if el.tag.endswith('}tbl')]

def table_by_first(*keys, nth=0):
    hits = [(i, el) for i, el in body_tables() if all(k in el_text(el) for k in keys)]
    return Table(hits[nth][1], doc)

# ------------------------------------------------ 3 / 7 / 13 map placeholders
def add_map_box(heading_prefix, caption):
    for el in list(doc.element.body):
        if el.tag.endswith('}p') and el_text(el).strip().startswith(heading_prefix):
            p = Paragraph(el, doc)
            nxt = body_paragraph_after(p)
            if nxt is not None and not nxt.text.strip():
                para_set(nxt, caption, highlight=True)
                nxt.alignment = WD_ALIGN_PARAGRAPH.CENTER
                for r in nxt.runs:
                    r.font.size = Pt(11)
                return True
    return False

add_map_box('3. වසමේ සිතියම', '〔 රූපය 3.1 – වසමේ සිතියම (GN මායිම් සහිත) මෙහි ඇතුළත් කරන්න 〕')
add_map_box('7. වසමේ සම්පත් සිතියම', '〔 රූපය 7.1 – ප්‍රජා සම්පත් සිතියම (PRA) මෙහි ඇතුළත් කරන්න 〕')
add_map_box('13. සමාජ සිතියම', '〔 රූපය 13.1 – සමාජ සිතියම (PRA) මෙහි ඇතුළත් කරන්න 〕')

# ------------------------------------------------ clean 10.7 education table
old = None
for i, el in body_tables():
    if 'රජයේ පාසල්' in el_text(el):
        old = el
        break
if old is not None:
    header = ['අධ්‍යාපන පහසුකම', 'සංඛ්‍යාව']
    rows = [['රජයේ පාසල් (1–5 ශ්‍රේණි)', '1'],
            ['රජයේ පාසල් (1–8 / 1–11 / 6–11 ශ්‍රේණි)', '1'],
            ['රජයේ අනුමත පෞද්ගලික පාසල්', '1'],
            ['පෞද්ගලික පාසල් (ජාතික)', '0'],
            ['පෞද්ගලික පාසල් (පළාත්)', '0'],
            ['පිරිවෙන්', '0'],
            ['විශේෂිත පාසල්', '0'],
            ['උසස් අධ්‍යාපන ආයතන', '0'],
            ['වෘත්තීය අධ්‍යාපන ආයතන', '1'],
            ['පෙර පාසල්', '4'],
            ['දහම් පාසල්', '3']]
    new = doc.add_table(rows=len(rows) + 1, cols=2)
    new.style = 'Table Grid'
    new.alignment = WD_TABLE_ALIGNMENT.CENTER
    for j, h in enumerate(header):
        c = new.rows[0].cells[j]; c.text = ''
        r = c.paragraphs[0].add_run(h)
        r.bold = True; r.font.size = Pt(9.5); r.font.name = 'Iskoola Pota'
        tcPr = c._tc.get_or_add_tcPr()
        tcPr.append(tcPr.makeelement(qn('w:shd'), {qn('w:fill'): 'DCE7F3'}))
    for i2, row in enumerate(rows):
        for j2, v in enumerate(row):
            c = new.rows[i2 + 1].cells[j2]; c.text = ''
            r = c.paragraphs[0].add_run(v)
            r.font.size = Pt(9.5); r.font.name = 'Iskoola Pota'
            if j2 == 1:
                from vdp_lib import _mk_rpr_highlight
                _mk_rpr_highlight(r)
    for r_ in new.rows:
        r_.cells[0].width = Cm(11)
        r_.cells[1].width = Cm(4)
    old.addprevious(new._tbl)
    old.getparent().remove(old)

# ------------------------------------------------ 10.5 telecom total
t = table_by_first('අංශය', 'සම්බන්ධතා')
if t is not None:
    tot = ['13', '12', '16', '2', '4', '5']
    for j, v in enumerate(tot):
        cell_set(t.rows[-1].cells[j + 1], v, bold=True, highlight=True)

# ------------------------------------------------ 14.1 - 14.6
def fill_proposals(keys, items, nth=0):
    t = table_by_first(*keys, nth=nth)
    if t is None:
        print('!! table not found', keys); return
    for row, item in zip(t.rows[1:], items):
        cell_set(row.cells[0], item[0], bold=False)
        cell_set(row.cells[1], item[1], bold=False, highlight=True)
        cell_set(row.cells[2], item[2], bold=False, highlight=True)
        cell_set(row.cells[3], item[3], bold=False, highlight=True)
        if len(row.cells) > 4:
            cell_set(row.cells[4], item[4], bold=False, highlight=True)

def money(n):
    return f'{n:,}'

fill_proposals(('යෝජනාව',), [
    ['01', 'කිරි ගව පාලනය සඳහා කුඩා ගොවිපළ 10ක් සංවර්ධනය හා කිරි එකතු කිරීමේ මධ්‍යස්ථානයක් ස්ථාපිත කිරීම', money(850000), '45', '1'],
    ['02', 'කාන්තාවන් සඳහා මහන මැෂින් හා ගෘහස්ථ අත්කම් පුහුණු මධ්‍යස්ථානයක්', money(600000), '60', '2'],
    ['03', 'පොල් අගය එකතු කිරීමේ කුඩා ව්‍යාපාරයක් (පොල් තෙල්/කොප්පරා)', money(1200000), '35', '3'],
    ['04', 'තරුණයන් සඳහා ඩිජිටල් හා ව්‍යාපාරික පුහුණු වැඩසටහන', money(450000), '40', '4'],
], nth=0)
fill_proposals(('යෝජනාව',), [
    ['01', 'කුඩා වැව් හා පොකුණු ප්‍රතිසංස්කරණය කර වී අක්කර 20කට වාරි ජලය සැපයීම', money(1500000), '120', '1'],
    ['02', 'ගෙවතු වගා නංවා ලෑල්ල: බීජ හා උපකරණ සැපයුම', money(350000), '341', '2'],
    ['03', 'පසු අස්වනු හානි අවම කිරීමට ගබඩා හා වියළන පහසුකම්', money(600000), '85', '3'],
], nth=1)
fill_proposals(('යෝජනාව',), [
    ['01', 'ගම් මාර්ග කි.මී. 1.2ක් ප්‍රතිසංස්කරණය කර කොන්ක්‍රීට් කිරීම', money(2500000), '341', '1'],
    ['02', 'කෘෂි අස්වනු එකතු කිරීමේ හා අලෙවි මධ්‍යස්ථානයක් ඉදිකිරීම', money(1800000), '150', '2'],
    ['03', 'පොදු බස් සේවා වැඩි කර ගමට සෘජු මාර්ගයක් ලබා ගැනීම', '—', '341', '3'],
], nth=2)
fill_proposals(('යෝජනාව',), [
    ['01', 'බහුකාර්ය ප්‍රජා ශාලාවක් ඉදිකිරීම', money(3000000), '341', '1'],
    ['02', 'ප්‍රජා ජල ව්‍යාපෘතිය වැඩිදියුණු කර පවුල් 90කට පිරිසිදු ජලය', money(1200000), '90', '2'],
    ['03', 'ක්‍රීඩා පිටිය සංවර්ධනය හා උපකරණ', money(750000), '200', '3'],
    ['04', 'ඝන අපද්‍රව්‍ය කළමනාකරණ පද්ධතියක් (එකතු කිරීම හා කොම්පෝස්ට්)', money(500000), '341', '4'],
], nth=3)
fill_proposals(('යෝජනාව',), [
    ['01', 'පරිගණක පුහුණු මධ්‍යස්ථානයක් (පරිගණක 10ක් සහිත)', money(1500000), '120', '1'],
    ['02', 'පාසල් පුස්තකාල හා ඉගෙනුම් උපකරණ සැපයුම', money(400000), '350', '2'],
    ['03', 'වෘත්තීය හා තාක්ෂණික පුහුණු වැඩසටහන් (ගොඩනැගිලි, යාන්ත්‍රික, වාහන)', money(300000), '60', '3'],
    ['04', 'උසස් අධ්‍යාපන ශිෂ්‍යත්ව සහාය අරමුදල', money(250000), '25', '4'],
], nth=4)
fill_proposals(('යෝජනාව',), [
    ['01', 'වැඩිහිටි දිවා සුරැකුම් මධ්‍යස්ථානයක් ස්ථාපිත කිරීම', money(900000), '141', '1'],
    ['02', 'ආබාධිත පුද්ගලයන්ට සහායක උපකරණ හා ආබාධිත ප්‍රවේශ පහසුකම්', money(250000), '16', '2'],
    ['03', 'ළමා රැකවරණ හා මානසික සෞඛ්‍ය උපදේශන වැඩසටහන', money(200000), '200', '3'],
    ['04', 'මිනිස්–වන සත්ව ගැටුම් අවම කිරීමට ආරක්ෂක වැටක් හා දැනුවත් කිරීම්', money(600000), '60', '4'],
], nth=5)

# ------------------------------------------------ 15 / 16 (6 columns)
t15_16 = table_by_first('සංවර්ධන ප්‍රවේශය', 'අපේක්ෂිත ප්‍රතිඵලය')
rows1516 = [
    ['01', 'සමාජ පරිසරය', 'ඩෙංගු මර්දන ශ්‍රමදාන වැඩසටහන මාසිකව ක්‍රියාත්මක කිරීම', 'ඩෙංගු රෝගීන් අවම වීම', 'ප්‍රජා සංවර්ධන සභාව', '2026 අප්‍රේල්–දෙසැම්බර්'],
    ['02', 'සැපයුම් ජාලය', 'ගම් මාර්ග දෙපස හා පොදු ස්ථාන පිරිසිදු කිරීම', 'ආරක්ෂිත හා පිරිසිදු පරිසරය', 'තරුණ සමාජය', 'කාර්තුමය'],
    ['03', 'ආහාර සුරක්ෂිතතාව', 'ගෙවතු වගා තරඟයක් හා ප්‍රදර්ශනයක්', 'පවුල් 100ක ගෙවතු වගාව', 'කාන්තා සංවර්ධන සමිතිය', '2026 මැයි–ඔක්තෝබර්'],
    ['04', 'රැකවරණය', 'වැඩිහිටියන්ට සතිපතා ආහාර සහාය හා සෞඛ්‍ය පරීක්ෂාව', 'වැඩිහිටි සුබසාධනය', 'සමෘද්ධි සමිතිය', 'අඛණ්ඩ'],
    ['01', 'මානව සම්පත් සංවර්ධනය', 'ගෘහස්ථ ඵලදායීතාව පිළිබඳ දැනුවත් කිරීම', 'ඵලදායීතාවයෙන් ඉහළ ගෘහ ඒකක', 'ඵලදායිතා ප්‍රවර්ධන නිලධාරි', '2026'],
    ['02', 'සමාජ පරිසරය', 'පවුල් සෞඛ්‍ය නිලධාරි සායන හා පෝෂණ වැඩසටහන්', 'ළදරු/මව් සෞඛ්‍යය ඉහළ නැංවීම', 'සෞඛ්‍ය වෛද්‍ය නිලධාරි (MOH)', 'කාර්තුමය'],
    ['03', 'ආහාර සුරක්ෂිතතාව', 'කෘෂි ව්‍යාප්ති උපදේශන හා බීජ/පැළ සැපයුම', 'අස්වැන්න වැඩිවීම', 'කෘෂි ව්‍යාප්ති නිලධාරි', 'වාරික'],
    ['04', 'නිෂ්පාදන ආර්ථිකය', 'සමෘද්ධි හා කාන්තා කාර්යාංශයේ සුළු ණය හා පුහුණු වැඩසටහන්', 'කුඩා ව්‍යාපාර ආරම්භය', 'සමෘද්ධි කළමනාකරු', 'අඛණ්ඩ'],
]
if t15_16 is not None:
    for row, vals in zip(t15_16.rows[1:9], rows1516):
        for j, v in enumerate(vals[:6]):
            cell_set(row.cells[j], v, bold=False, highlight=(j >= 2))

# ------------------------------------------------ 17 (7 columns)
t17 = None
for i17, el17 in body_tables():
    if i17 > 250 and len(Table(el17, doc).columns) == 7:
        t17 = Table(el17, doc); break
rows17 = [
    ['01', 'සැපයුම් ජාලය', 'ගම් මාර්ග කි.මී. 1.2 ප්‍රතිසංස්කරණය', money(2500000), '341', 'පළාත් සභා / ප්‍රාදේශීය සභා මාර්ග අරමුදල', 'ප්‍රතිලාභී සංඛ්‍යාව ඉහළ; ප්‍රවාහන හා වෙළඳ ප්‍රවේශයට කෙලින්ම බලපායි'],
    ['02', 'සමාජ පරිසරය', 'බහුකාර්ය ප්‍රජා ශාලාව', money(3000000), '341', 'පළාත් සභා / ප්‍රජා යටිතල ව්‍යාපෘති', 'සැසි, පුහුණු හා ආපදා ආරක්ෂණ කටයුතු සඳහා අත්‍යවශ්‍යයි'],
    ['03', 'ආහාර සුරක්ෂිතතාව', 'කුඩා වැව් හා පොකුණු ප්‍රතිසංස්කරණය', money(1500000), '120', 'වාරිමාර්ග දෙපාර්තමේන්තුව', 'වී අස්වැන්න හා ගොවි ආදායම වැඩි වේ'],
    ['04', 'මානව සම්පත් සංවර්ධනය', 'පරිගණක පුහුණු මධ්‍යස්ථානය', money(1500000), '120', 'පළාත් අධ්‍යාපන කාර්යාලය / ICTA', 'තරුණ සේවා වියුක්තිය හා ඩිජිටල් පරතරය අවම කරයි'],
    ['05', 'රැකවරණය', 'වැඩිහිටි දිවා සුරැකුම් මධ්‍යස්ථානය', money(900000), '141', 'සමාජ සේවා දෙපාර්තමේන්තුව', 'ජනගහනයෙන් 22%ක් වැඩිහිටියන් වීම'],
]
if t17 is not None:
    for row, vals in zip(t17.rows[1:6], rows17):
        for j, v in enumerate(vals[:7]):
            cell_set(row.cells[j], v, bold=False, highlight=(j >= 2))

# ------------------------------------------------ 18 names
for el in list(doc.element.body):
    if el.tag.endswith('}p'):
        txt = el_text(el)
        if txt.strip().startswith('................ප්‍රාදේශිය ලේකම් කොට්ඨාසය'):
            para_set(Paragraph(el, doc), 'කුරුණෑගල ප්‍රාදේශීය ලේකම් කොට්ඨාසය                    කුරුණෑගල ප්‍රාදේශීය ලේකම් කොට්ඨාසය')

doc.save(OUT)
print('part 2 done')
