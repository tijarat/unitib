# -*- coding: utf-8 -*-
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import parse_xml, OxmlElement
from docx.oxml.ns import nsdecls, qn

doc = docx.Document()
sec = doc.sections[0]
sec.page_width = Inches(8.27)
sec.page_height = Inches(11.69)
sec.top_margin = Inches(0.8)
sec.bottom_margin = Inches(0.8)
sec.left_margin = Inches(0.8)
sec.right_margin = Inches(0.8)
sec.header_distance = Inches(0.4)
sec.footer_distance = Inches(0.4)
sec.different_first_page_header_footer = True

# First page header/footer empty
sec.first_page_header.paragraphs[0].text = ""
sec.first_page_footer.paragraphs[0].text = ""

# Normal header (table approach)
header = sec.header
hp = header.paragraphs[0]
# We can use the existing paragraph or replace with table
tbl_h = header.add_table(rows=1, cols=2, width=Inches(6.67))
tbl_h.alignment = WD_TABLE_ALIGNMENT.CENTER
tblPr = tbl_h._tbl.tblPr
tblBorders = parse_xml(f'''
    <w:tblBorders {nsdecls("w")}>
        <w:top w:val="none"/>
        <w:left w:val="none"/>
        <w:bottom w:val="single" w:sz="6" w:space="4" w:color="2E7D32"/>
        <w:right w:val="none"/>
        <w:insideH w:val="none"/>
        <w:insideV w:val="none"/>
    </w:tblBorders>
''')
tblPr.append(tblBorders)

# Left cell: UniTib.Com
c_left = tbl_h.cell(0, 0)
c_left.width = Inches(3.33)
p_l = c_left.paragraphs[0]
p_l.alignment = WD_ALIGN_PARAGRAPH.LEFT
r_l = p_l.add_run("UniTib.Com")
r_l.font.name = "Jameel Noori Nastaleeq"
r_l.font.size = Pt(11)
r_l.font.color.rgb = RGBColor(46, 125, 50)

# Right cell: دارچینی (Cinnamomum verum)
c_right = tbl_h.cell(0, 1)
c_right.width = Inches(3.34)
p_r = c_right.paragraphs[0]
p_r.alignment = WD_ALIGN_PARAGRAPH.RIGHT
p_r.paragraph_format.bidi = True
r_r = p_r.add_run("دارچینی (Cinnamomum verum)")
r_r.font.name = "Jameel Noori Nastaleeq"
r_r.font.size = Pt(12)
r_r.font.bold = True
r_r.font.color.rgb = RGBColor(27, 94, 32)

# Normal Footer
footer = sec.footer
tbl_f = footer.add_table(rows=1, cols=2, width=Inches(6.67))
tbl_f.alignment = WD_TABLE_ALIGNMENT.CENTER
tbl_f_pr = tbl_f._tbl.tblPr
tbl_f_bdr = parse_xml(f'''
    <w:tblBorders {nsdecls("w")}>
        <w:top w:val="single" w:sz="4" w:space="4" w:color="CCCCCC"/>
        <w:left w:val="none"/>
        <w:bottom w:val="none"/>
        <w:right w:val="none"/>
        <w:insideH w:val="none"/>
        <w:insideV w:val="none"/>
    </w:tblBorders>
''')
tbl_f_pr.append(tbl_f_bdr)

fc_left = tbl_f.cell(0, 0)
fc_left.width = Inches(3.33)
fp_l = fc_left.paragraphs[0]
fp_l.alignment = WD_ALIGN_PARAGRAPH.LEFT
fr_l = fp_l.add_run("UniTib Foundation")
fr_l.font.name = "Jameel Noori Nastaleeq"
fr_l.font.size = Pt(10)
fr_l.font.color.rgb = RGBColor(120, 120, 120)

fc_right = tbl_f.cell(0, 1)
fc_right.width = Inches(3.34)
fp_r = fc_right.paragraphs[0]
fp_r.alignment = WD_ALIGN_PARAGRAPH.RIGHT
fr_r = fp_r.add_run("صفحہ ")
fr_r.font.name = "Jameel Noori Nastaleeq"
fr_r.font.size = Pt(10)
fr_r.font.color.rgb = RGBColor(120, 120, 120)

# Add page number field
fldSimple = parse_xml(f'<w:fldSimple {nsdecls("w")} w:instr="PAGE"/>')
fp_r._p.append(fldSimple)

# Page 1: Title Page
p1 = doc.add_paragraph()
p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
p1.paragraph_format.bidi = True
r = p1.add_run("Title Page Sample")

doc.add_page_break()

# Page 2: Content
p2 = doc.add_paragraph()
p2.alignment = WD_ALIGN_PARAGRAPH.RIGHT
p2.paragraph_format.bidi = True
p2.paragraph_format.line_spacing = 1.35
r2 = p2.add_run("یہ دوسرا صفحہ ہے جہاں ہیڈر اور فوٹر ظاہر ہوں گے۔")
r2.font.name = "Jameel Noori Nastaleeq"
r2.font.size = Pt(15)

doc.save("test_hf.docx")
print("test_hf.docx created successfully!")
