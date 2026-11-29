# -*- coding: utf-8 -*-
"""Final touches: hectares in section 2, footer town label check."""
from docx import Document
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

OUT = 'VDP Format SINHALA - GINIKARAWA 771 - පුරවන ලද.docx'
doc = Document(OUT)

def el_text(el):
    return ''.join(t.text or '' for t in el.iter(qn('w:t')))

for el in list(doc.element.body):
    if el.tag.endswith('}p'):
        t = el_text(el)
        if 'වසමේ මුළු භූමි ප්‍රමාණය හෙක්ටයාර්' in t:
            new = t.replace('හෙක්ටයාර් ……… කි', 'හෙක්ටයාර් 232.5ක් (වර්ග කි.මී. 2.325) වේ')
            p = Paragraph(el, doc)
            runs = p.runs
            if runs:
                runs[0].text = new
                for r in runs[1:]:
                    r._r.getparent().remove(r._r)
            break

doc.save(OUT)
print('ok')
