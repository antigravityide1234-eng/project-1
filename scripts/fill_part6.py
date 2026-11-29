# -*- coding: utf-8 -*-
"""Add source notes, climate paragraph, and a legend at the end."""
import sys
from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph
sys.path.insert(0, 'scripts')
from vdp_lib import insert_paragraph_after, para_set, body_paragraph_after

OUT = 'VDP Format SINHALA - GINIKARAWA 771 - පුරවන ලද.docx'
doc = Document(OUT)

def el_text(el):
    return ''.join(t.text or '' for t in el.iter(qn('w:t')))

def find_para(prefix):
    for el in list(doc.element.body):
        if el.tag.endswith('}p') and el_text(el).strip().startswith(prefix):
            return Paragraph(el, doc)
    return None

def insert_after_table(el, text, size=10):
    p = el.getnext()
    while p is not None and not p.tag.endswith('}p'):
        p = p.getnext()
    if p is not None:
        para = Paragraph(p, doc)
        if not para.text.strip():
            para_set(para, text)
            for r in para.runs:
                r.font.size = Pt(size)
                r.font.name = 'Iskoola Pota'
            para.alignment = WD_ALIGN_PARAGRAPH.LEFT
            return True
    return False

# ---- climate paragraph under section 6 table
for el in list(doc.element.body):
    if el.tag.endswith('}tbl') and 'වර්ෂාව' in el_text(el) and 'උෂ්ණත්වය' in el_text(el):
        insert_after_table(el, 'මූලාශ්‍රය: කාලගුණ විද්‍යා දෙපාර්තමේන්තුව — කුරුණෑගල ප්‍රදේශයේ දිගුකාලීන මාසික සාමාන්‍ය (වර්ෂාපතනය මි.මී., උෂ්ණත්වය °C). වාර්ෂික වර්ෂාපතනය ආසන්න වශයෙන් මි.මී. 2,170කි. මෙම ප්‍රදේශය අතරමැදි කලාපයට (IL1) අයත් වන අතර ජනවාරි–මාර්තු මාස වියළි වන අතර ඔක්තෝබර්–නොවැම්බර් මාසවල අධික වර්ෂාව ලැබේ.')
        break

# ---- data source note under 9 table
for el in list(doc.element.body):
    if el.tag.endswith('}tbl') and 'කොට්ඨාසයේ මුළු ජනගහන' in el_text(el):
        insert_after_table(el, 'මූලාශ්‍රය: 2024 ජන හා නිවාස සංගණනය (ජන හා නිවාස සංඛ්‍යාලේඛන දෙපාර්තමේන්තුව) — ගිනිකරව ග්‍රාම නිලධාරි කොට්ඨාසයේ මුළු ජනගහනය 1,283කි. 2026 වර්තමාන දත්ත ග්‍රාම නිලධාරි කාර්යාලයේ පවුල් ලේඛනයෙන් යාවත්කාලීන කරන්න.')
        break

# ---- legend at very end
last = [el for el in doc.element.body if el.tag.endswith('}p')][-1]
para = Paragraph(last, doc)
p1 = insert_paragraph_after(para, '', style_from=para)
p2 = insert_paragraph_after(p1, '', style_from=para)
para_set(p1, 'සටහන: මෙම ලේඛනයේ කහ පාටින් සලකුණු කර ඇති පිටු/සංඛ්‍යා/විස්තර ග්‍රාම නිලධාරි කාර්යාලයේ හා ප්‍රජා සංවර්ධන සභාවේ සැබෑ දත්ත සමඟ පරීක්ෂා කර යාවත්කාලීන කළ යුතුය. සංගණන දත්ත (ජනගහනය, ජාතික හා ආගමික සංයුතිය, වයස් කාණ්ඩ, භූමි ප්‍රමාණය, කාලගුණ දත්ත) 2024 ජන සංගණනය හා කාලගුණ විද්‍යා දෙපාර්තමේන්තුවේ නිල සංඛ්‍යා වේ; අනෙකුත් සංඛ්‍යා (පහසුකම් ගණන, ආදායම් රටාව, ව්‍යාපෘති පිරිවැය, යෝජනා) ප්‍රාදේශීය තත්ත්වය අනුව ඇස්තමේන්තු කර ඇති අතර ඒවා ප්‍රජා සංවර්ධන සභාව විසින් තහවුරු කළ යුතුය.', highlight=False)
for r in p1.runs:
    r.font.size = Pt(9.5)
    r.font.color.rgb = RGBColor(0x55, 0x55, 0x55)
p1.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

para_set(p2, 'සම්පාදනය: ප්‍රජාශක්ති ජාතික ව්‍යාපාරය — ග්‍රාම සංවර්ධන සැලැස්ම (VDP) ආකෘතිය | ගිනිකරව (771) ග්‍රාම නිලධාරි කොට්ඨාසය | 2026')
for r in p2.runs:
    r.font.size = Pt(9)
    r.font.color.rgb = RGBColor(0x77, 0x77, 0x77)
p2.alignment = WD_ALIGN_PARAGRAPH.RIGHT

doc.save(OUT)
print('part6 done')
