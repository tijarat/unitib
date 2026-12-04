# -*- coding: utf-8 -*-
import docx

doc = docx.Document(r'C:\Users\muhiuddin\OneDrive - Punjab Group of Colleges\Projects\UNITIB\Mufradat\Cinnamomum verum\261103\Cinnamomum_verum_Urdu_Monograph.docx')
sec = doc.sections[0]
print('Section Bidi Present:', 'w:bidi' in sec._sectPr.xml)

sample_paras = [p for p in doc.paragraphs if len(p.text) > 80][:5]
for i, p in enumerate(sample_paras):
    pPr_xml = p._p.pPr.xml if p._p.pPr is not None else 'None'
    has_bidi = 'w:bidi' in pPr_xml
    has_jc_both = 'w:val="both"' in pPr_xml
    has_spacing_480 = 'w:line="480"' in pPr_xml or 'w:line="460"' in pPr_xml
    print(f'P{i}: bidi={has_bidi}, justified={has_jc_both}, generous_spacing={has_spacing_480}')
