from docx import Document
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph

p = r"C:\Users\ASUS\Downloads\TAREAS_AUTONOMAS.docx"
d = Document(p)
normal = d.styles["Normal"]
print("Normal", normal.font.name, normal.font.size)
section = d.sections[0]
print("PAGE", section.page_width, section.page_height, section.left_margin, section.right_margin, section.top_margin, section.bottom_margin)
print("HEADER", len(section.header.paragraphs), len(section.header.part._package.image_parts), [(p.text, len(p._p.xpath('.//w:drawing'))) for p in section.header.paragraphs])
print("FOOTER", [(p.text, p.alignment) for p in section.footer.paragraphs])
i = 0
for child in d.element.body.iterchildren():
    if child.tag == qn("w:p"):
        obj = Paragraph(child, d)
    elif child.tag == qn("w:tbl"):
        obj = Table(child, d)
    else:
        continue
    i += 1
    if isinstance(obj, Paragraph):
        details = [(r.text, r.font.name, str(r.font.size), r.bold, r.italic) for r in obj.runs]
        print(i, "P", repr(obj.text), obj.style.name, obj.alignment, details)
    else:
        print(i, "T", len(obj.rows), len(obj.columns), [[c.text for c in row.cells] for row in obj.rows])
        print("  widths", [c._tc.tcPr.tcW.w for c in obj.rows[1].cells])
        for ridx, row in enumerate(obj.rows):
            vals = []
            for cell in row.cells:
                shd = cell._tc.tcPr.find(qn("w:shd"))
                vals.append(shd.get(qn("w:fill")) if shd is not None else None)
            print("  row", ridx, "fills", vals)
