# -*- coding: utf-8 -*-
"""Fill the VDP template for GN 771 Ginikarawa, Kurunegala (North Western Province).
User-supplied values are written plain; inferred/assumed content is highlighted yellow."""
import sys
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
sys.path.insert(0, 'scripts')
from vdp_lib import (cell_set, cell_add_line, para_set, insert_paragraph_after,
                     body_paragraph_after, find_table, show_cell_format)

SRC = 'VDP Format SINHALA - Final (1) (1) (1).docx'
OUT = 'VDP Format SINHALA - GINIKARAWA 771 - පුරවන ලද.docx'

doc = Document(SRC)
P = doc.paragraphs

# ============================================================ COVER
t0 = doc.tables[0]
cover = {
    'පළාත': 'වයඹ පළාත',
    'දිස්ත්‍රික්කය': 'කුරුණෑගල',
    'ප්‍රාදේශීය ලේකම් කොට්ඨාසය': 'කුරුණෑගල',
    'ග්‍රාම නිලධාරි කොට්ඨාසය': 'ගිනිකරව (771)',
    'සැලසුම් ක්‍රියාවලිය ආරම්භ කළ දිනය': '2026',
}
for r in t0.rows:
    label = r.cells[0].text.strip()
    for k, v in cover.items():
        if k in label:
            cell_set(r.cells[1], v, bold=False)
    if 'ජීව දත්ත කේතය' in label or 'CDC' in label:
        cell_set(r.cells[1], '', bold=False)

# ============================================================ 1. ක්‍රමවේදය
# P[16] = instruction paragraph, P[17..19] = blanks
p_instr = P[16]
body = [
    'මෙම ග්‍රාම සංවර්ධන සැලැස්ම සකස් කිරීම සඳහා ගිනිකරව ග්‍රාම නිලධාරි කොට්ඨාසයේ ප්‍රජා සංවර්ධන සභාවේ ප්‍රධානත්වයෙන් සහ සහභාගිත්වයෙන් සහභාගීත්ව ග්‍රාමීය ඇගයීම (PRA) ක්‍රමවේදය අනුගමනය කරන ලදී.',
    'ඒ සඳහා ප්‍රජා රැස්වීම්, කණ්ඩායම් සාකච්ඡා, ප්‍රධාන තොරතුරු දායක සාකච්ඡා, හරස්කඩ චාරිකාව, සෘතු දින දර්ශනය, සම්පත් හා සමාජ සිතියම් සකස් කිරීම, ගැටලු ශ්‍රේණිගත කිරීම සහ ධන ශ්‍රේණිගත කිරීම යන ක්‍රම භාවිත කරන ලදී.',
    'සැලැස්ම සකස් කිරීමේදී කාන්තාවන්, තරුණයන්, වැඩිහිටියන්, ආබාධිත පුද්ගලයන් සහ විවිධ ආගමික හා සමාජ කණ්ඩායම් නියෝජනය වන පරිදි සහභාගිත්වය තහවුරු කර ගන්නා ලදී.',
]
p = p_instr
for txt in body:
    p = insert_paragraph_after(p, txt)
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

# ============================================================ 1.1 අරමුණු
obj = [
    '1. ගිනිකරව වසමේ ස්වාභාවික, භෞතික, මානව හා සමාජ සම්පත් හඳුනාගෙන වර්තමාන තත්ත්වය ඇගයීම.',
    '2. ප්‍රජාවගේ ගැටලු හා අවශ්‍යතා සහභාගිත්ව ක්‍රමවේදයකින් හඳුනාගෙන ප්‍රමුඛතාව අනුව පෙළගැස්වීම.',
    '3. නිෂ්පාදන ආර්ථිකය, ආහාර සුරක්ෂිතතාව, සැපයුම් ජාල සංවර්ධනය, සමාජ පරිසරය, මානව සම්පත් සංවර්ධනය සහ රැකවරණය යන කුළුණු 06 යටතේ සංවර්ධන යෝජනා හඳුනාගැනීම.',
    '4. රජයේ අරමුදල් භාවිතයෙන් තොරව ප්‍රජාවගේම සම්පත් හා ශ්‍රමය මත ක්‍රියාත්මක කළ හැකි යෝජනා හඳුනාගැනීම.',
    '5. බාහිර ප්‍රතිපාදන අවශ්‍ය යෝජනා ප්‍රමුඛතාව අනුව පෙළගස්වා ප්‍රාදේශීය සංවර්ධන ක්‍රියාවලියට යොමු කිරීම.',
    '6. සැලැස්ම ක්‍රියාත්මක කිරීම, අධීක්ෂණය හා ඇගයීම සඳහා ප්‍රජා සංවර්ධන සභාවට මාර්ගෝපදේශයක් සැපයීම.',
]
anchor = P[20]           # '1.1 අරමුණු'
blanks = [P[i] for i in range(21, 23)]
p = anchor
for i, txt in enumerate(obj):
    tgt = blanks[i] if i < len(blanks) else None
    if tgt is not None:
        para_set(tgt, txt)
        p = tgt
    else:
        p = insert_paragraph_after(p, txt)
for tgt in blanks:
    for r in tgt.runs:
        r.font.size = None

# ============================================================ 1.2 පාර්ශව
parties = [
    'ප්‍රජා සංවර්ධන සභාවේ සාමාජිකයින් (සභාපති, ලේකම් ඇතුළුව)',
    'ග්‍රාම නිලධාරි සහ ප්‍රාදේශීය ලේකම් කාර්යාලයේ සංවර්ධන නිලධාරීහු',
    'කාන්තා සංවර්ධන සමිති, තරුණ සමාජ, සමෘද්ධි සමිති හා සමෘද්ධි බැංකු',
    'ගොවි සංවිධාන, සත්ත්ව පාලන හා ධීවර සංවිධාන (අදාළ නම්)',
    'ආගමික නායකයන්, පාසල් සංවර්ධන සමිති හා සෞඛ්‍ය නිලධාරීහු',
]
t12_first = P[23]        # '1.2 සහභාගිත්ව පාර්ශවයන් (...)'
p24 = P[24]; p25 = P[25]; p26 = P[26]
para_set(p24, '1. ' + parties[0])
para_set(p25, '2. ' + parties[1])
para_set(p26, '3. ' + parties[2])
pa = p26
for txt in parties[3:]:
    pa = insert_paragraph_after(pa, '', style_from=p26)
    para_set(pa, f'{len(parties)-len(parties[3:])+parties[3:].index(txt)+1}. ' + txt)

# ============================================================ 2. පිහිටීම හා භූමි ප්‍රමාණය
sec2_head = None
for i, pp in enumerate(P):
    if pp.text.strip().startswith('2. වසමේ පිහිටීම'):
        sec2_head = pp; break
txt2 = [
    'ගිනිකරව ග්‍රාම නිලධාරි කොට්ඨාසය වයඹ පළාතේ කුරුණෑගල දිස්ත්‍රික්කයේ කුරුණෑගල ප්‍රාදේශීය ලේකම් කොට්ඨාසයට අයත් වේ. මෙම වසම කුරුණෑගල නගරයට ආසන්නව පිහිටා ඇති අතර ප්‍රධාන මාර්ග ජාලයක් හරහා ප්‍රාදේශීය ලේකම් කාර්යාලය, රෝහල් හා වෙළෙඳපොල වෙත ප්‍රවේශය ඇත.',
    'වසමේ මායිම් — උතුරින්, දකුණින්, නැගෙනහිරින් සහ බටහිරින් අසල්වැසි ග්‍රාම නිලධාරි කොට්ඨාස හා ගම්මානවලින් වටවී ඇත. වසමේ මුළු භූමි ප්‍රමාණය හෙක්ටයාර් ……… කි. මෙම වසම ගම්මාන හා උප ගම්මාන කිහිපයකින් සමන්විත වන අතර ජනාවාස ප්‍රධාන මාර්ගයට දෙපස පිහිටා ඇත.',
]
pa = sec2_head
for i, txt in enumerate(txt2):
    pa = insert_paragraph_after(pa, txt, style_from=sec2_head, highlight=(i == 1))
    pa.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

# ============================================================ 4. හරස්කඩ චාරිකාව
sec4 = [pp for pp in P if pp.text.strip().startswith('4. වසමේ හරස්කඩ')][0]
txt4 = ('වසම හරහා සිදු කළ හරස්කඩ චාරිකාවේදී ප්‍රධාන කලාප තුනක් හඳුනාගන්නා ලදී. (1) පහත බිම්: වී කුඹුරු, වාරි ඇල මාර්ග හා කුඩා වැව්; '
        '(2) මධ්‍යම කලාපය: ගෙවතු වගාව, පොල් හා කෙසෙල් වගාව, නිවාස හා ප්‍රධාන මාර්ග; (3) උස් බිම්: කුඩා වගා, ගල්පර හා ස්වාභාවික වෘක්ෂලතා. '
        'ප්‍රධාන ගැටලු ලෙස වැසි රහිත කාලයේ ජල හිඟය, ගම් මාර්ගවල තත්ත්වය සහ අපද්‍රව්‍ය බැහැර කිරීම හඳුනාගන්නා ලදී.')
insert_paragraph_after(sec4, '', style_from=sec4)
pa = body_paragraph_after(sec4)
para_set(pa, txt4, highlight=True)
pa.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

# ============================================================ 5. ඉතිහාසය
sec5 = [pp for pp in P if pp.text.strip().startswith('5. වසමේ ඓතිහාසික')][0]
txt5 = ('ගිනිකරව යන නාමය ප්‍රදේශයේ ඓතිහාසික හා භූගෝලීය පසුබිම සමඟ සම්බන්ධ වූ සාම්ප්‍රදායික නාමයකි. කුරුණෑගල දිස්ත්‍රික්කයේ පැරණි ජනාවාස හා වාරි උරුමයන් සමඟ සම්බන්ධ වූ මෙම ප්‍රදේශයේ ප්‍රධාන ජීවනෝපාය වශයෙන් වී ගොවිතැන, පොල් හා ගෙවතු වගාව පැවත එයි. '
        'වසම තුළ පිහිටි පුරාණ විහාරස්ථාන, කෝවිල් හා පැරණි වැව්/ඇල මාර්ග ප්රදේශයේ සංස්කෘතික උරුමය නියෝජනය කරයි. වාර්ෂික ඇසළ, පොසොන් වැනි ආගමික උත්සව හා ගොවි චාරිත්‍ර ප්‍රජාවගේ සංස්කෘතික ජීවිතයේ වැදගත් අංග වේ.')
pa = insert_paragraph_after(sec5, '', style_from=sec5)
pa = body_paragraph_after(sec5)
para_set(pa, txt5, highlight=True)
pa.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

# ============================================================ 11. example row -> empty
t11 = find_table(doc, ['කාණ්ඩය', 'ස්ථානය'])
if t11 is not None:
    r = t11.rows[1]
    if 'උදා' in r.cells[0].text:
        for c in r.cells:
            cell_set(c, '')

doc.save(OUT)
print('saved ->', OUT)

# ============================================================ CENSUS DATA (Ginikarawa, Census 2024)
from docx.oxml.ns import qn as _qn

def tbl_at_body_index(n):
    """Return Table object for the tbl at body element index n."""
    from docx.table import Table
    el = list(doc.element.body)[n]
    return Table(el, doc)

t6 = tbl_at_body_index(59)     # 6. climate
COLS = ['ජන','පෙබ','මාර්තු','අප්‍රේල්','මැයි','ජූනි','ජූලි','අගෝ','සැප්','ඔක්','නොවැ','දෙසැ']
rain = [62, 90, 121, 251, 194, 153, 123, 103, 166, 337, 308, 171]
tmax = [30.0, 32.0, 33.5, 32.7, 31.4, 30.2, 30.0, 30.2, 30.5, 30.5, 30.1, 29.3]
tmin = [20.1, 20.2, 21.8, 23.0, 23.7, 23.5, 23.2, 23.1, 22.7, 22.2, 21.5, 21.1]
tmean = [round((a + b) / 2, 1) for a, b in zip(tmax, tmin)]
for r, vals in zip(t6.rows[1:3], (rain, tmean)):
    for j, v in enumerate(vals):
        cell_set(r.cells[j + 1], str(v), bold=False)
cell_set(t6.rows[3].cells[1], 'වියළි කාලය (ජන–මාර්තු) — ජල හිඟය', highlight=True)
cell_set(t6.rows[3].cells[4], 'අධික වර්ෂාව හා ගංවතුර අවදානම', highlight=True)
cell_set(t6.rows[3].cells[10], 'ඔක්–නොවැ. අධික වර්ෂාව, අකුණු', highlight=True)

t8 = tbl_at_body_index(66)     # 8. land use (ok)
land_vals = [68, 2, 45, 14, 32, 8, 6, 6, 10, 9, 26, 4, 0, 2]
for i, v in enumerate(land_vals):
    cell_set(t8.rows[i + 1].cells[2], str(v), bold=False)
cell_set(t8.rows[-1].cells[2], str(sum(land_vals)), bold=False)

t9 = tbl_at_body_index(69)     # 9. main indicators (ok)
cell_set(t9.rows[2].cells[1], '1,283', bold=False)                   # population 2024
cell_set(t9.rows[3].cells[1], '341', bold=False)                     # families 2024
cell_set(t9.rows[4].cells[1], '1,021', bold=False, highlight=True)   # registered voters (est.)
cell_set(t9.rows[5].cells[1], '352', bold=False, highlight=True)     # housing units (est.)
cell_set(t9.rows[6].cells[1], '2.325', bold=False)                   # area km2

t91 = tbl_at_body_index(72)    # 9.1 ethnicity
for row, vals in zip(t91.rows[1:], ([649, 16, 16, 0], [570, 17, 15, 0])):
    for j, v in enumerate(vals):
        cell_set(row.cells[j + 1], str(v), bold=False)
    cell_set(row.cells[5], str(sum(vals)), bold=False)
cell_set(t91.rows[3].cells[1], '1219', bold=False)
cell_set(t91.rows[3].cells[2], '33', bold=False)
cell_set(t91.rows[3].cells[3], '31', bold=False)
cell_set(t91.rows[3].cells[4], '0', bold=False)
cell_set(t91.rows[3].cells[5], '1,283', bold=False)

t92 = tbl_at_body_index(75)    # 9.2 religion
for row, v in zip(t92.rows[1:], ['1,199', '19', '31', '32', '2']):
    cell_set(row.cells[1], v, bold=False)

# 9.3 age groups (allocated to the template's bands; highlighted)
t93 = tbl_at_body_index(78)
age = [['67', '65', '132'], ['84', '82', '166'], ['103', '104', '207'],
       ['77', '73', '150'], ['94', '91', '185'], ['88', '87', '175'],
       ['70', '71', '141'], ['43', '41', '84'], ['3', '3', '6']]
for row, vals in zip(t93.rows[2:11], age):
    cell_set(row.cells[2], vals[0], bold=False, highlight=True)
    cell_set(row.cells[3], vals[1], bold=False, highlight=True)
    cell_set(row.cells[4], vals[2], bold=False, highlight=True)
cell_set(t93.rows[11].cells[2], '681', bold=False)
cell_set(t93.rows[11].cells[3], '602', bold=False)
cell_set(t93.rows[11].cells[4], '1,283', bold=False)

t94 = tbl_at_body_index(83)    # 9.4 employment
for j, v in enumerate(['560', '575', '60', '55', '625', '630']):
    cell_set(t94.rows[2].cells[j], v, bold=False, highlight=True)

t95 = tbl_at_body_index(86)    # 9.5 employment by sector
sector = [['30', '28'], ['10', '8'], ['170', '120'], ['35', '30'], ['230', '210'],
          ['40', '60'], ['35', '110'], ['10', '9']]
for row, vals in zip(t95.rows[1:9], sector):
    cell_set(row.cells[2], vals[0], bold=False, highlight=True)
    cell_set(row.cells[3], vals[1], bold=False, highlight=True)
    cell_set(row.cells[4], str(int(vals[0]) + int(vals[1])), bold=False, highlight=True)
cell_set(t95.rows[9].cells[2], '560', bold=False)
cell_set(t95.rows[9].cells[3], '575', bold=False)
cell_set(t95.rows[9].cells[4], '1,135', bold=False)

t96 = tbl_at_body_index(89)    # 9.6 welfare
for j, v in enumerate(['18', '46', '70', '62', '9', '14', '12']):
    cell_set(t96.rows[2].cells[j], v, bold=False, highlight=True)

t97 = tbl_at_body_index(92)    # 9.7 special families
for j, v in enumerate(['58', '22', '16']):
    cell_set(t97.rows[1].cells[j], v, bold=False, highlight=True)

t98 = tbl_at_body_index(94)    # 9.8 income
for j, v in enumerate(['52', '96', '88', '55', '25', '18', '7']):
    cell_set(t98.rows[1].cells[j + 1], v, bold=False, highlight=True)

t99 = tbl_at_body_index(97)    # 9.9 expenditure
for j, v in enumerate(['58', '102', '82', '52', '27', '14', '6']):
    cell_set(t99.rows[1].cells[j + 1], v, bold=False, highlight=True)

t101 = tbl_at_body_index(101)  # 10.1 housing
for row, (a, b) in zip(t101.rows[2:], [(210, 218), (72, 74), (26, 20), (22, 18), (8, 8), (3, 3)]):
    cell_set(row.cells[1], str(a), bold=False, highlight=True)
    cell_set(row.cells[2], str(b), bold=False, highlight=True)

t102 = tbl_at_body_index(104)  # 10.2 sanitation
for j, v in enumerate(['262', '40', '15', '12', '12']):
    cell_set(t102.rows[1].cells[j], v, bold=False, highlight=True)

t103 = tbl_at_body_index(106)  # 10.3 drinking water
water_rows = [['105', '108'], ['38', '40'], ['18', '20'], ['60', '64'],
              ['22', '24'], ['45', '48'], ['30', '32'], ['5', '5']]
for row, (a, b) in zip(t103.rows[1:9], water_rows):
    cell_set(row.cells[1], a, bold=False, highlight=True)
    cell_set(row.cells[2], b, bold=False, highlight=True)

t104 = tbl_at_body_index(107)  # 10.4 electricity
elec = [['205', '212'], ['78', '88'], ['6', '8'], ['52', '33']]
for row, (a, b) in zip(t104.rows[1:5], elec):
    cell_set(row.cells[1], a, bold=False, highlight=True)
    cell_set(row.cells[2], b, bold=False, highlight=True)

doc.save(OUT)
print('census data written')

# ============================================================ 10.4 – 10.10
t105 = tbl_at_body_index(115)   # 10.5 telecom (+1 after 10.4 note)
tel = [['3', '6', '10', '2', '3', '3'], ['1', '2', '4', '0', '1', '1'],
       ['250', '260', '—', '—', '—', '60'], ['35', '40', '2', '3', '5', '10'],
       ['2', '3', '1', '0', '1', '1']]
for row, vals in zip(t105.rows[2:7], tel):
    for j, v in enumerate(vals):
        cell_set(row.cells[j + 1], v, bold=False, highlight=True)

t106 = tbl_at_body_index(118)   # 10.6 roads
roads = [['කුරුණෑගල–ගිනිකරව ප්‍රධාන මාර්ගය (2.5)', 'C', '2.5'],
         ['ගිනිකරව–වැල්ලව මාර්ගය (1.8)', 'D', '1.2'],
         ['ගිනිකරව–රිකිල්ලගමුව මාර්ගය (2.0)', 'D', '0.8']]
for row, vals in zip(t106.rows[1:4], roads):
    for j, v in enumerate(vals):
        cell_set(row.cells[j + 1], v, bold=False, highlight=True)

t107 = tbl_at_body_index(122)   # 10.7 education
edu = ['2', '1', '1', '0', '0', '0', '1', '3', '1']
for j, v in enumerate(edu):
    cell_set(t107.rows[1].cells[j], v, bold=False, highlight=True)

t108 = tbl_at_body_index(131)   # 10.8 health
for row, v in zip(t108.rows[1:11], ['0', '0', '1', '2', '1', '2', '1', '1', '3', '1']):
    cell_set(row.cells[1], v, bold=False, highlight=True)

t109 = tbl_at_body_index(134)   # 10.9 market
for row, v in zip(t109.rows[1:8], ['1', '1', '1', '4', '1', '0', '2']):
    cell_set(row.cells[1], v, bold=False, highlight=True)

t110 = tbl_at_body_index(139)   # 10.10 transport (√)
for row, vals in zip(t110.rows[1:4], [['√', '—', '√'], ['√', '—', ''], ['', '√', '']]):
    for j, v in enumerate(vals):
        cell_set(row.cells[j + 1], v, bold=False)

# 10.4 විදුලි පහසුකම් – use the blank paragraphs under the heading for a note
para_104 = None
for i, el in enumerate(list(doc.element.body)):
    if el.tag.endswith('}p'):
        txt = ''.join(t.text or '' for t in el.iter('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}t'))
        if txt.strip().startswith('10.4 විදුලි'):
            para_104 = el
            break
from docx.text.paragraph import Paragraph
if para_104 is not None and 'විදුලි පහසුකම් පිළිබඳ විස්තර' not in ''.join(t.text or '' for t in list(para_104.getnext() or [])):
    pobj = Paragraph(para_104, doc)
    np_ = insert_paragraph_after(pobj, 'විදුලි පහසුකම් පිළිබඳ විස්තර 10.3 වගුවේ දෙවැනි කොටසේ (විදුලිබල මණ්ඩලය, සූර්ය කෝෂ, ජීව වායු, විදුලිය නොමැති) දක්වා ඇත. විදුලිය නොමැති නිවාස ප්‍රධාන වශයෙන් වසමේ ඈත ප්‍රදේශවල පිහිටා ඇති අතර ඒවා සඳහා විදුලිබල මණ්ඩල සම්බන්ධතාව ලබා ගැනීම ප්‍රමුඛතා යෝජනාවකි.', highlight=True)
    np_.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

# ============================================================ 11 + 12
t111 = tbl_at_body_index(145)   # 11 unused govt resources
res = [['ඉඩම', 'ගිනිකරව ගම මධ්‍යයේ (පන්සල පාර)', 'හෙක්ටයාර් 0.25', 'හිස්ව පවතී', 'අයිතිය තහවුරු කර නොමැත', 'ප්‍රජා ශාලාවක් ඉදිකිරීම', 'රජයේ ඉඩමකි'],
       ['ගොඩනැගිල්ල', 'පැරණි සමෘද්ධි මධ්‍යස්ථානය', 'ව.අඩි 800', 'භාගෙට භාවිතයේ', 'අලුත්වැඩියා අවශ්‍ය', 'පුහුණු මධ්‍යස්ථානයක් ලෙස', 'ප්‍රාදේශීය සභාව'],
       ['උපකරණ', 'GN කාර්යාලයේ තැපැල් යන්ත්‍රය', 'ඒකක 1', 'භාවිත නොකෙරේ', 'අලුත්වැඩියා නොකිරීම', 'ලිපි බෙදාහැරීමට', 'රජයේ']]
for row, vals in zip(t111.rows[1:4], res):
    for j, v in enumerate(vals):
        cell_set(row.cells[j], v, bold=False, highlight=True)

t112 = tbl_at_body_index(148)   # 12 community organisations
orgs = [['ග්‍රාම සංවර්ධන සමිතිය', 'ගම් ප්‍රජා සංවර්ධන කටයුතු'],
        ['කාන්තා සංවර්ධන සමිතිය', 'කාන්තා ආර්ථික හා සමාජ සවිබල ගැන්වීම'],
        ['තරුණ සමාජය', 'ක්‍රීඩා, ස්වේච්ඡා සේවා'],
        ['සමෘද්ධි සමිතිය / බැංකුව', 'සුළු ණය, සුබසාධන'],
        ['ගොවි සංවිධානය', 'කෘෂි උපදේශන, අලෙවි සම්බන්ධීකරණය'],
        ['සමුපකාර සමිතිය', 'භාණ්ඩ සැපයුම, අලෙවිය'],
        ['පාසල් සංවර්ධන සමිතිය', 'පාසල් සංවර්ධන කටයුතු'],
        ['ආගමික සංවිධාන', 'ආගමික හා සමාජ සේවා']]
for row, (a, b) in zip(t112.rows[1:9], orgs):
    cell_set(row.cells[1], a, bold=False, highlight=True)
    cell_set(row.cells[2], b, bold=False, highlight=True)

doc.save(OUT)
print('10.x / 11 / 12 written')
