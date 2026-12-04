# -*- coding: utf-8 -*-
import docx
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

doc = docx.Document()
sec = doc.sections[0]
sectPr = sec._sectPr

# Add section bidi
sectBidi = parse_xml(f'<w:bidi {nsdecls("w")}/>')
sectPr.append(sectBidi)

p = doc.add_paragraph()
pPr = p._p.get_or_add_pPr()
pBidi = parse_xml(f'<w:bidi {nsdecls("w")}/>')
pPr.append(pBidi)
pJc = parse_xml(f'<w:jc {nsdecls("w")} w:val="both"/>')
pPr.append(pJc)
pSpacing = parse_xml(f'<w:spacing {nsdecls("w")} w:line="480" w:lineRule="auto" w:after="140"/>')
pPr.append(pSpacing)

print("pPr XML:\n", p._p.pPr.xml)
print("sectPr has bidi:", "w:bidi" in sec._sectPr.xml)
