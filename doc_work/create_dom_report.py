from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_ALIGN_VERTICAL, WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Pt, RGBColor


ROOT = Path(r"C:\Users\ASUS\Documents\instittuto\materia 4\web II\actividad_autonoma\actividad_autonoma")
OUTPUT = ROOT / "TAREA_AUTONOMA_DOM_BASADA_EN_LIBRO_EDITABLE.docx"
LOGO = ROOT / "doc_work" / "header.jpg"

NAVY = "1E2D3D"
GOLD = "B68A3A"
PALE_GOLD = "F4EFE4"
LIGHT = "F4F6F8"
MID = "5D6874"
WHITE = "FFFFFF"
BLACK = "20262D"


def set_cell_shading(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def set_cell_margins(cell, top=120, start=140, bottom=120, end=140):
    tc = cell._tc
    tc_pr = tc.get_or_add_tcPr()
    tc_mar = tc_pr.first_child_found_in("w:tcMar")
    if tc_mar is None:
        tc_mar = OxmlElement("w:tcMar")
        tc_pr.append(tc_mar)
    for edge, value in (("top", top), ("start", start), ("bottom", bottom), ("end", end)):
        tag = tc_mar.find(qn(f"w:{edge}"))
        if tag is None:
            tag = OxmlElement(f"w:{edge}")
            tc_mar.append(tag)
        tag.set(qn("w:w"), str(value))
        tag.set(qn("w:type"), "dxa")


def set_table_borders(table, color="D7DCE1", size=6, inside=True):
    tbl_pr = table._tbl.tblPr
    borders = tbl_pr.find(qn("w:tblBorders"))
    if borders is None:
        borders = OxmlElement("w:tblBorders")
        tbl_pr.append(borders)
    edges = ["top", "left", "bottom", "right"]
    if inside:
        edges += ["insideH", "insideV"]
    for edge in edges:
        el = borders.find(qn(f"w:{edge}"))
        if el is None:
            el = OxmlElement(f"w:{edge}")
            borders.append(el)
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), str(size))
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), color)


def set_table_widths(table, widths_cm):
    table.autofit = False
    tbl_pr = table._tbl.tblPr
    layout = tbl_pr.find(qn("w:tblLayout"))
    if layout is None:
        layout = OxmlElement("w:tblLayout")
        tbl_pr.append(layout)
    layout.set(qn("w:type"), "fixed")
    total_twips = int(sum(widths_cm) / 2.54 * 1440)
    tbl_w = tbl_pr.find(qn("w:tblW"))
    if tbl_w is None:
        tbl_w = OxmlElement("w:tblW")
        tbl_pr.append(tbl_w)
    tbl_w.set(qn("w:w"), str(total_twips))
    tbl_w.set(qn("w:type"), "dxa")

    grid = table._tbl.tblGrid
    for child in list(grid):
        grid.remove(child)
    for width_cm in widths_cm:
        col = OxmlElement("w:gridCol")
        col.set(qn("w:w"), str(int(width_cm / 2.54 * 1440)))
        grid.append(col)

    for row in table.rows:
        for idx, width_cm in enumerate(widths_cm):
            cell = row.cells[idx]
            tc_pr = cell._tc.get_or_add_tcPr()
            tc_w = tc_pr.find(qn("w:tcW"))
            if tc_w is None:
                tc_w = OxmlElement("w:tcW")
                tc_pr.append(tc_w)
            tc_w.set(qn("w:w"), str(int(width_cm / 2.54 * 1440)))
            tc_w.set(qn("w:type"), "dxa")


def prevent_row_split(row):
    tr_pr = row._tr.get_or_add_trPr()
    cant_split = OxmlElement("w:cantSplit")
    tr_pr.append(cant_split)


def set_paragraph_border(paragraph, color=GOLD, size=14, space=6):
    p_pr = paragraph._p.get_or_add_pPr()
    p_bdr = p_pr.find(qn("w:pBdr"))
    if p_bdr is None:
        p_bdr = OxmlElement("w:pBdr")
        p_pr.append(p_bdr)
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), str(size))
    bottom.set(qn("w:space"), str(space))
    bottom.set(qn("w:color"), color)
    p_bdr.append(bottom)


def add_page_field(paragraph):
    run = paragraph.add_run()
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = "PAGE"
    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    text = OxmlElement("w:t")
    text.text = "1"
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    run._r.extend([begin, instr, separate, text, end])


def add_hyperlink(paragraph, text, url):
    part = paragraph.part
    rel_id = part.relate_to(
        url,
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
        is_external=True,
    )
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), rel_id)
    run = OxmlElement("w:r")
    r_pr = OxmlElement("w:rPr")
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "2F66A3")
    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    r_pr.extend([color, underline])
    text_el = OxmlElement("w:t")
    text_el.text = text
    run.extend([r_pr, text_el])
    hyperlink.append(run)
    paragraph._p.append(hyperlink)


def add_run(paragraph, text, bold=False, italic=False, color=None, size=None, font="Aptos"):
    run = paragraph.add_run(text)
    run.bold = bold
    run.italic = italic
    run.font.name = font
    run._element.rPr.rFonts.set(qn("w:eastAsia"), font)
    if color:
        run.font.color.rgb = RGBColor.from_string(color)
    if size:
        run.font.size = Pt(size)
    return run


def add_body_paragraph(doc, text, bold_start=None):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.space_after = Pt(7)
    p.paragraph_format.line_spacing = 1.15
    if bold_start and text.startswith(bold_start):
        add_run(p, bold_start, bold=True, color=NAVY)
        add_run(p, text[len(bold_start):])
    else:
        add_run(p, text)
    return p


def add_heading(doc, text, level=1):
    p = doc.add_paragraph(style=f"Heading {level}")
    p.paragraph_format.keep_with_next = True
    p.paragraph_format.page_break_before = False
    add_run(p, text, bold=True, color=NAVY, size=16 if level == 1 else 12.5)
    if level == 1:
        set_paragraph_border(p)
    return p


def add_bullet(doc, title, detail):
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.left_indent = Cm(0.7)
    p.paragraph_format.first_line_indent = Cm(-0.35)
    add_run(p, f"{title}: ", bold=True, color=NAVY)
    add_run(p, detail)
    return p


def add_code_block(doc, code):
    table = doc.add_table(rows=1, cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_widths(table, [15.0])
    set_table_borders(table, color="CCD3DA", size=6, inside=False)
    cell = table.cell(0, 0)
    set_cell_shading(cell, "202A35")
    set_cell_margins(cell, 165, 220, 165, 220)
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(0)
    add_run(p, code, color="EAF0F5", size=8.7, font="Consolas")
    return table


doc = Document()
section = doc.sections[0]
section.page_width = Cm(21)
section.page_height = Cm(29.7)
section.top_margin = Cm(2.1)
section.bottom_margin = Cm(2)
section.left_margin = Cm(2.4)
section.right_margin = Cm(2.4)
section.header_distance = Cm(0.8)
section.footer_distance = Cm(0.9)

styles = doc.styles
normal = styles["Normal"]
normal.font.name = "Aptos"
normal._element.rPr.rFonts.set(qn("w:eastAsia"), "Aptos")
normal.font.size = Pt(10.5)
normal.font.color.rgb = RGBColor.from_string(BLACK)
normal.paragraph_format.space_after = Pt(6)
normal.paragraph_format.line_spacing = 1.15

for style_name in ("Heading 1", "Heading 2"):
    style = styles[style_name]
    style.font.name = "Aptos Display"
    style._element.rPr.rFonts.set(qn("w:eastAsia"), "Aptos Display")
    style.font.color.rgb = RGBColor.from_string(NAVY)
    style.paragraph_format.keep_with_next = True
    style.paragraph_format.space_before = Pt(10)
    style.paragraph_format.space_after = Pt(7)

# Encabezado y pie para las páginas interiores.
header = section.header
hp = header.paragraphs[0]
hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
add_run(hp, "APLICACIONES WEB 1  •  DOCUMENT OBJECT MODEL", bold=True, color=MID, size=8)
set_paragraph_border(hp, color="D9DDE2", size=6, space=4)

footer = section.footer
fp = footer.paragraphs[0]
fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
add_run(fp, "Tarea autónoma  |  Página ", color=MID, size=8.5)
add_page_field(fp)

# PORTADA
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
if LOGO.exists():
    p.add_run().add_picture(str(LOGO), width=Inches(4.15))

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_before = Pt(8)
p.paragraph_format.space_after = Pt(4)
add_run(p, "TAREA AUTÓNOMA", bold=True, color=GOLD, size=14)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_before = Pt(4)
p.paragraph_format.space_after = Pt(10)
add_run(p, "Diseño y desarrollo de una página web\ninformativa sobre el DOM", bold=True, color=NAVY, size=23, font="Aptos Display")

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_after = Pt(18)
add_run(p, "Document Object Model", italic=True, color=MID, size=12)

cover_table = doc.add_table(rows=6, cols=2)
cover_table.alignment = WD_TABLE_ALIGNMENT.CENTER
set_table_widths(cover_table, [5.0, 10.0])
set_table_borders(cover_table, color="D9DDE2", size=5)
cover_data = [
    ("ESTUDIANTE", "[NOMBRE COMPLETO DEL ESTUDIANTE]"),
    ("CARRERA", "Desarrollo de Software"),
    ("NIVEL", "2"),
    ("ASIGNATURA", "Aplicaciones Web 1"),
    ("DOCENTE", "Ing. Santiago Chasiluisa"),
    ("PERIODO / FECHA", "[PERIODO ACADÉMICO]  •  [FECHA DE ENTREGA]"),
]
for row, (label, value) in zip(cover_table.rows, cover_data):
    prevent_row_split(row)
    for cell in row.cells:
        set_cell_margins(cell, 110, 160, 110, 160)
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    set_cell_shading(row.cells[0], PALE_GOLD)
    p0 = row.cells[0].paragraphs[0]
    p0.paragraph_format.space_after = Pt(0)
    add_run(p0, label, bold=True, color=GOLD, size=8.5)
    p1 = row.cells[1].paragraphs[0]
    p1.paragraph_format.space_after = Pt(0)
    add_run(p1, value, bold=value.startswith("["), color=NAVY if value.startswith("[") else BLACK, size=10)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_before = Pt(18)
add_run(p, "Informe académico editable", color=MID, size=9)

doc.add_page_break()

# 1. DESCRIPCIÓN
add_heading(doc, "1. Descripción de la actividad")
add_body_paragraph(
    doc,
    "La actividad consistió en desarrollar una página web informativa sobre el Document Object Model (DOM) a partir de las páginas 40 a 44 del libro Programación de Páginas Web con JavaScript y PHP, de Mercedes Escarcena. El contenido se organizó para explicar el objeto document, la estructura del árbol DOM, el acceso y cambio de elementos HTML, el manejo de eventos y el objeto form.",
)

callout = doc.add_table(rows=1, cols=1)
callout.alignment = WD_TABLE_ALIGNMENT.CENTER
set_table_widths(callout, [15.0])
set_table_borders(callout, color=GOLD, size=8, inside=False)
cell = callout.cell(0, 0)
set_cell_shading(cell, PALE_GOLD)
set_cell_margins(cell, 150, 180, 150, 180)
p = cell.paragraphs[0]
add_run(p, "FUENTE PRINCIPAL", bold=True, color=GOLD, size=8.5)
p = cell.add_paragraph()
p.paragraph_format.space_after = Pt(0)
add_run(p, "Mercedes Escarcena, Programación de Páginas Web con JavaScript y PHP, pp. 40-44.", bold=True, color=NAVY, size=10.5)

add_heading(doc, "2. El DOM y el objeto document")
add_body_paragraph(
    doc,
    "El DOM representa los componentes de una página web como objetos relacionados. Dentro del entorno del navegador, document es el objeto básico del lado del cliente porque proporciona propiedades y métodos para acceder a la página y a los elementos que contiene.",
)
add_body_paragraph(
    doc,
    "Su importancia se encuentra en la cantidad de referencias que ofrece. Desde document se puede llegar al cuerpo, el título, las imágenes, los formularios y otros elementos del documento. Esta organización permite consultar información, recorrer la estructura y producir cambios dinámicos con JavaScript.",
)

add_heading(doc, "3. Propiedades y métodos de document")
members = doc.add_table(rows=1, cols=2)
members.alignment = WD_TABLE_ALIGNMENT.CENTER
set_table_widths(members, [5.0, 10.0])
set_table_borders(members, color="D3D9DF", size=6)
for idx, text in enumerate(["PROPIEDAD O MÉTODO", "FUNCIÓN SEGÚN EL TEXTO"]):
    cell = members.rows[0].cells[idx]
    set_cell_shading(cell, NAVY)
    set_cell_margins(cell, 125, 150, 125, 150)
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(0)
    add_run(p, text, bold=True, color=WHITE, size=8.5)
member_rows = [
    ("document.body", "Devuelve el elemento body del documento."),
    ("document.title", "Permite obtener el título de la página."),
    ("document.images", "Reúne las imágenes de la página en una colección indexada."),
    ("document.bgColor", "Permite consultar o definir el color de fondo; actualmente suele preferirse CSS."),
    ("open() / close()", "Abren o cierran el flujo del documento."),
    ("write() / writeln()", "Escriben expresiones HTML en el documento."),
]
for row_idx, values in enumerate(member_rows, start=1):
    cells = members.add_row().cells
    prevent_row_split(members.rows[row_idx])
    for idx, value in enumerate(values):
        set_cell_margins(cells[idx], 115, 145, 115, 145)
        cells[idx].vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        if row_idx % 2 == 0:
            set_cell_shading(cells[idx], LIGHT)
        p = cells[idx].paragraphs[0]
        p.paragraph_format.space_after = Pt(0)
        add_run(p, value, bold=(idx == 0), color=NAVY if idx == 0 else BLACK, size=9.2)

doc.add_page_break()

add_heading(doc, "4. Elementos, texto y árbol DOM")
add_body_paragraph(
    doc,
    "El objeto document está compuesto por un conjunto de objetos o nodos. Los nodos de tipo Element corresponden a las etiquetas HTML, por ejemplo body, div o h1. El contenido textual que aparece dentro de un elemento se representa como un nodo hijo de tipo Text.",
)

p = doc.add_paragraph()
p.paragraph_format.space_after = Pt(4)
add_run(p, "Ejemplo de jerarquía presentado en el libro", bold=True, color=NAVY, size=10.5)
tree = doc.add_table(rows=1, cols=1)
tree.alignment = WD_TABLE_ALIGNMENT.CENTER
set_table_widths(tree, [15.0])
set_table_borders(tree, color="CDD4DB", size=6, inside=False)
cell = tree.cell(0, 0)
set_cell_shading(cell, LIGHT)
set_cell_margins(cell, 140, 220, 140, 220)
p = cell.paragraphs[0]
p.paragraph_format.space_after = Pt(0)
add_run(
    p,
    "body\n├── header ── h1\n├── nav ── ul ── li ── a\n├── section ── article ── h2 / p / div ── img\n├── aside ── p\n└── footer",
    color=BLACK,
    size=9.5,
    font="Consolas",
)
add_body_paragraph(
    doc,
    "En un árbol DOM, el nodo superior se considera padre y el inferior se considera hijo. Los nodos que comparten el mismo padre son hermanos. En el ejemplo, body contiene cinco hijos: header, nav, section, aside y footer.",
)

add_heading(doc, "5. Recorrido entre nodos")
add_bullet(doc, "parentNode", "proporciona el nodo padre del elemento seleccionado.")
add_bullet(doc, "childNodes", "devuelve el conjunto de nodos hijos.")
add_bullet(doc, "firstChild", "accede al primer nodo hijo.")
add_bullet(doc, "lastChild", "accede al último nodo hijo.")
add_bullet(doc, "previousSibling", "devuelve el nodo hermano anterior.")
add_bullet(doc, "nextSibling", "devuelve el nodo hermano siguiente.")

p = doc.add_paragraph()
add_run(p, "Ejemplo adaptado del libro", bold=True, color=NAVY, size=10.5)
add_code_block(
    doc,
    '<ul>\n  <li id="miLI">Coffee</li>\n  <li>Tea</li>\n</ul>\n\nvar x = document.getElementById("miLI").parentNode.nodeName;\n// x contiene "UL", el padre del nodo li.',
)

doc.add_page_break()

add_heading(doc, "6. Acceso a los elementos HTML")
add_body_paragraph(
    doc,
    "El objeto document permite localizar elementos concretos de la página. El libro presenta tres métodos principales para realizar esta operación:",
)
add_bullet(doc, "getElementById()", "accede a un elemento mediante su atributo id. Cada identificador debe ser único dentro del documento HTML.")
add_bullet(doc, "getElementsByTagName()", "recupera los elementos que coinciden con una etiqueta y conserva el orden en el que aparecen en el código.")
add_bullet(doc, "getElementsByName()", "recupera los elementos cuyo atributo name coincide con el valor especificado.")

add_heading(doc, "7. Cambio de elementos y eventos")
add_body_paragraph(
    doc,
    "Después de acceder a un elemento, JavaScript puede modificar su contenido, sus atributos o su estilo. La propiedad innerHTML permite cambiar el contenido HTML; setAttribute(atributo, valor) modifica un atributo; y también es posible asignar valores directamente mediante elemento.atributo o elemento.style.propiedad.",
)
add_code_block(
    doc,
    '<button onclick="mostrarMensaje()">Púlsame</button>\n<p id="demo"></p>\n\n<script>\nfunction mostrarMensaje() {\n  document.getElementById("demo").innerHTML = "Hola Mundo";\n}\n</script>',
)
add_body_paragraph(
    doc,
    "Los manejadores de eventos relacionan una acción con una función. Por ejemplo, un clic puede ejecutar una instrucción que cambie el contenido visible de la página. Así, el DOM sirve como base para crear respuestas dinámicas dentro de la interfaz.",
)

doc.add_page_break()

add_heading(doc, "8. El objeto form")
add_body_paragraph(
    doc,
    "El objeto form se utiliza para trabajar con formularios, uno de los medios más habituales para recoger información en un sitio web. Los formularios se construyen entre las etiquetas <form> y </form> y pueden contener botones, campos de texto, contraseñas, casillas de verificación, opciones y áreas de texto.",
)
add_bullet(doc, "Botón de envío", "envía la información del formulario al servidor mediante input de tipo submit.")
add_bullet(doc, "Botón de borrado", "restablece o limpia el formulario mediante input de tipo reset.")
add_bullet(doc, "Botón general", "ejecuta una acción programada mediante input de tipo button.")
add_bullet(doc, "Campo de texto", "recoge información escrita por el usuario; label relaciona la descripción con el campo.")
add_bullet(doc, "Contraseña", "oculta visualmente los caracteres introducidos mediante input de tipo password.")
add_bullet(doc, "Checkbox", "permite seleccionar o deseleccionar una opción y obtener un valor booleano.")
add_code_block(
    doc,
    '<form>\n  <label for="nombre">Nombre:</label>\n  <input type="text" id="nombre" name="nombre">\n\n  <label for="clave">Contraseña:</label>\n  <input type="password" id="clave" name="clave">\n\n  <input type="checkbox" id="acepto">\n  <input type="submit" value="Enviar">\n  <input type="reset" value="Restablecer">\n</form>',
)

add_heading(doc, "9. Objetivos y utilidad en el desarrollo web")
add_bullet(doc, "Comprender la página", "permite reconocer que el documento HTML se transforma en una jerarquía de objetos y nodos.")
add_bullet(doc, "Localizar información", "facilita el acceso a elementos por id, etiqueta o nombre.")
add_bullet(doc, "Modificar la interfaz", "hace posible cambiar contenido, atributos y estilos durante la ejecución.")
add_bullet(doc, "Crear interacción", "conecta botones, formularios y otros controles con funciones de JavaScript.")
add_bullet(doc, "Procesar formularios", "ayuda a recoger y administrar los datos introducidos por el usuario.")

doc.add_page_break()

add_heading(doc, "10. Desarrollo realizado")
steps = [
    ("Investigación", "Se revisaron las páginas 40 a 44 del libro y se identificaron los conceptos principales del objeto document y form."),
    ("Estructuración", "Se organizó la información en definición, propiedades, métodos, árbol DOM, acceso, cambios, eventos y formularios."),
    ("Maquetación", "Se construyó una página HTML5 con secciones semánticas y navegación clara."),
    ("Diseño", "Se aplicaron estilos CSS para mejorar la jerarquía visual, la lectura y la adaptación a diferentes pantallas."),
    ("Interactividad", "Se añadieron ejemplos con JavaScript para acceder a nodos y modificar contenido mediante eventos."),
]
for index, (title, detail) in enumerate(steps, start=1):
    t = doc.add_table(rows=1, cols=2)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_widths(t, [1.4, 13.6])
    set_table_borders(t, color=WHITE, size=0)
    set_cell_shading(t.cell(0, 0), GOLD)
    set_cell_margins(t.cell(0, 0), 100, 90, 100, 90)
    set_cell_margins(t.cell(0, 1), 80, 170, 100, 100)
    p = t.cell(0, 0).paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(0)
    add_run(p, f"{index:02}", bold=True, color=WHITE, size=10)
    p = t.cell(0, 1).paragraphs[0]
    p.paragraph_format.space_after = Pt(0)
    add_run(p, title, bold=True, color=NAVY, size=10.3)
    add_run(p, f" - {detail}", size=9.7)
    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_after = Pt(1)

add_heading(doc, "11. Enlaces de publicación")
add_body_paragraph(doc, "Sustituye los campos siguientes por las direcciones públicas de tu proyecto antes de exportar la versión final en PDF.")
links = doc.add_table(rows=2, cols=2)
links.alignment = WD_TABLE_ALIGNMENT.CENTER
set_table_widths(links, [4.2, 10.8])
set_table_borders(links, color=GOLD, size=7)
for row, (label, placeholder) in zip(links.rows, [("GitHub", "[URL DEL REPOSITORIO EN GITHUB]"), ("GitHub Pages", "[URL DE GITHUB PAGES]")]):
    prevent_row_split(row)
    set_cell_shading(row.cells[0], PALE_GOLD)
    for cell in row.cells:
        set_cell_margins(cell, 140, 170, 140, 170)
    p = row.cells[0].paragraphs[0]
    p.paragraph_format.space_after = Pt(0)
    add_run(p, label, bold=True, color=GOLD, size=9.5)
    p = row.cells[1].paragraphs[0]
    p.paragraph_format.space_after = Pt(0)
    add_run(p, placeholder, bold=True, color=NAVY, size=9.5)

add_heading(doc, "12. Conclusiones")
add_bullet(doc, "Objeto document", "es la puerta de acceso a la página y a los objetos que integran la ventana del navegador.")
add_bullet(doc, "Árbol DOM", "organiza elementos y textos mediante relaciones de padre, hijo y hermano.")
add_bullet(doc, "Interacción", "los métodos de acceso, las propiedades de cambio y los eventos permiten construir contenido dinámico.")
add_bullet(doc, "Formularios", "el objeto form y sus controles permiten recoger información del usuario de forma estructurada.")

add_heading(doc, "13. Referencia bibliográfica")
p = doc.add_paragraph()
p.paragraph_format.left_indent = Cm(0.7)
p.paragraph_format.first_line_indent = Cm(-0.7)
p.paragraph_format.space_after = Pt(6)
add_run(p, "1. ", bold=True, color=GOLD)
add_run(p, "Escarcena, M. (s. f.). Programación de Páginas Web con JavaScript y PHP (pp. 40-44). Material bibliográfico indicado en la guía de la asignatura.")

# Propiedades del archivo.
doc.core_properties.title = "Tarea autónoma: Document Object Model (DOM)"
doc.core_properties.subject = "Aplicaciones Web 1"
doc.core_properties.author = "[NOMBRE COMPLETO DEL ESTUDIANTE]"
doc.core_properties.keywords = "DOM, HTML5, CSS, JavaScript, desarrollo web"

doc.save(OUTPUT)
print(OUTPUT)
