from copy import deepcopy
from pathlib import Path
from shutil import copy2

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt


SOURCE = Path(r"C:\Users\ASUS\Downloads\TAREAS_AUTONOMAS.docx")
ROOT = Path(r"C:\Users\ASUS\Documents\instittuto\materia 4\web II\actividad_autonoma\actividad_autonoma")
OUTPUT = ROOT / "TAREA_AUTONOMA_DOM_MISMO_FORMATO_EDITABLE.docx"
BULLET_NUMPRS = {}


def set_run_font(run, name="Times New Roman", size=11, bold=None, italic=None):
    run.font.name = name
    run._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), name)
    run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic


def clear_paragraph(paragraph):
    for child in list(paragraph._p):
        if child.tag != qn("w:pPr"):
            paragraph._p.remove(child)


def replace_cell_text(cell, label, value):
    p = cell.paragraphs[0]
    clear_paragraph(p)
    p.paragraph_format.space_after = Pt(0)
    r = p.add_run(label)
    set_run_font(r, bold=True)
    r = p.add_run(value)
    set_run_font(r, bold=True if value.startswith("[") else False)


def add_text(doc, text="", align=None, space_before=0, space_after=6, keep_next=False):
    p = doc.add_paragraph(style="Normal")
    p.alignment = align
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.0
    p.paragraph_format.keep_with_next = keep_next
    r = p.add_run(text)
    set_run_font(r)
    return p


def add_title(doc, text):
    p = add_text(doc, "", WD_ALIGN_PARAGRAPH.CENTER, space_before=8, space_after=8, keep_next=True)
    r = p.add_run(text)
    set_run_font(r, bold=True)
    return p


def add_label(doc, label, text, space_before=3, space_after=7):
    p = add_text(doc, "", WD_ALIGN_PARAGRAPH.JUSTIFY, space_before, space_after)
    r = p.add_run(label)
    set_run_font(r, bold=True)
    r = p.add_run(text)
    set_run_font(r)
    return p


def add_heading(doc, text):
    p = add_text(doc, "", None, space_before=7, space_after=3, keep_next=True)
    r = p.add_run(text)
    set_run_font(r, bold=True)
    return p


def add_body(doc, text):
    return add_text(doc, text, WD_ALIGN_PARAGRAPH.JUSTIFY, space_before=0, space_after=6)


def add_bullet(doc, label, text, level=0):
    p = doc.add_paragraph(style="Normal")
    num_pr = BULLET_NUMPRS.get(level) or BULLET_NUMPRS.get(0)
    if num_pr is not None:
        p._p.get_or_add_pPr().append(deepcopy(num_pr))
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.line_spacing = 1.0
    p.paragraph_format.keep_together = True
    r = p.add_run(label)
    set_run_font(r, bold=True)
    r = p.add_run(text)
    set_run_font(r)
    return p


def add_code(doc, code):
    p = doc.add_paragraph(style="Normal")
    p.paragraph_format.left_indent = Cm(1.0)
    p.paragraph_format.right_indent = Cm(0.5)
    p.paragraph_format.space_before = Pt(3)
    p.paragraph_format.space_after = Pt(7)
    p.paragraph_format.keep_together = True
    p.paragraph_format.line_spacing = 1.0
    r = p.add_run(code)
    set_run_font(r, name="Courier New", size=9.5)
    return p


copy2(SOURCE, OUTPUT)
doc = Document(OUTPUT)

# Reutilizar las definiciones de viñetas reales del documento original.
for source_paragraph in doc.paragraphs:
    p_pr = source_paragraph._p.pPr
    if p_pr is None or p_pr.numPr is None:
        continue
    ilvl = p_pr.numPr.ilvl
    level = int(ilvl.val) if ilvl is not None else 0
    if level not in BULLET_NUMPRS:
        BULLET_NUMPRS[level] = deepcopy(p_pr.numPr)

# Conservar la tabla original y completar únicamente los campos editables.
table = doc.tables[0]
replace_cell_text(table.rows[1].cells[0], "Nombre(s) del Estudiante(s): ", "[NOMBRE COMPLETO]")
replace_cell_text(table.rows[3].cells[1], "Periodo académico: ", "[PERIODO ACADÉMICO]")

# Conservar encabezado, logotipo, tabla, pie, numeración, sección, estilos y tema.
# Eliminar solamente el contenido del cuerpo posterior a la tabla.
body = doc.element.body
table_element = table._tbl
seen_table = False
for child in list(body):
    if child is table_element:
        seen_table = True
        continue
    if seen_table and child.tag != qn("w:sectPr"):
        body.remove(child)

add_title(doc, "TAREA AUTONOMA")
add_label(doc, "Tema: ", "Diseño y Desarrollo de una Página Web Informativa sobre el Document Object Model (DOM).")
add_label(
    doc,
    "Descripción: ",
    "Se desarrolló una página web informativa sobre el DOM utilizando HTML5, CSS y JavaScript. La información se organizó a partir de las páginas 40 a 44 del libro Programación de Páginas Web con JavaScript y PHP, de Mercedes Escarcena.",
)
add_label(doc, "Fecha de entrega: ", "[FECHA DE ENTREGA]")

add_heading(doc, "Definición del DOM")
add_body(
    doc,
    "El Document Object Model representa los componentes de una página web como objetos relacionados. En el navegador, el objeto document proporciona propiedades y métodos para acceder a la página y a los elementos que forman parte de ella.",
)
add_body(
    doc,
    "La estructura se organiza como un árbol de nodos. Las etiquetas HTML son nodos de tipo Element y el texto que aparece dentro de ellas se considera un nodo hijo de tipo Text. Esta organización permite localizar, recorrer y modificar el contenido mediante JavaScript.",
)

add_heading(doc, "Características principales")
add_bullet(doc, "Objeto principal: ", "document funciona como punto de acceso al contenido de la página.")
add_bullet(doc, "Estructura jerárquica: ", "los elementos se relacionan como padres, hijos y hermanos.")
add_bullet(doc, "Acceso a elementos: ", "permite localizar nodos mediante su id, etiqueta o atributo name.")
add_bullet(doc, "Modificación dinámica: ", "hace posible cambiar contenido, atributos y estilos.")
add_bullet(doc, "Interacción: ", "los eventos conectan las acciones del usuario con funciones de JavaScript.")
add_bullet(doc, "Formularios: ", "el objeto form permite recoger y administrar información ingresada por el usuario.")

add_heading(doc, "Propiedades y métodos del objeto document")
add_body(doc, "El libro presenta distintas referencias que permiten acceder a elementos concretos de la página:")
add_bullet(doc, "document.body: ", "devuelve el elemento body del documento.")
add_bullet(doc, "document.title: ", "permite obtener el título de la página.")
add_bullet(doc, "document.images: ", "reúne las imágenes del documento en una colección indexada.")
add_bullet(doc, "document.bgColor: ", "permite consultar o definir el color de fondo; actualmente suele preferirse CSS.")
add_bullet(doc, "open() y close(): ", "abren o cierran el flujo del documento.")
add_bullet(doc, "write() y writeln(): ", "escriben expresiones HTML en el documento.")

add_heading(doc, "Árbol DOM y recorrido entre nodos")
add_body(
    doc,
    "En un árbol DOM, un nodo superior se considera padre y un nodo inferior se considera hijo. Los elementos que comparten el mismo padre son hermanos. En el ejemplo del texto, body tiene como hijos a header, nav, section, aside y footer.",
)
add_code(
    doc,
    "body\n"
    "├── header ── h1\n"
    "├── nav ── ul ── li ── a\n"
    "├── section ── article ── h2 / p / div ── img\n"
    "├── aside ── p\n"
    "└── footer",
)
add_bullet(doc, "parentNode: ", "proporciona el nodo padre.")
add_bullet(doc, "childNodes: ", "devuelve el conjunto de nodos hijos.")
add_bullet(doc, "firstChild y lastChild: ", "acceden al primer y al último nodo hijo.")
add_bullet(doc, "previousSibling y nextSibling: ", "permiten acceder al hermano anterior o siguiente.")

add_heading(doc, "Ejemplo de recorrido")
add_code(
    doc,
    '<ul>\n'
    '  <li id="miLI">Coffee</li>\n'
    '  <li>Tea</li>\n'
    '</ul>\n\n'
    'var x = document.getElementById("miLI").parentNode.nodeName;\n'
    '// El valor de x es "UL", padre del nodo li.',
)

add_heading(doc, "Acceso a los elementos HTML")
add_bullet(doc, "getElementById(): ", "accede a un elemento mediante su atributo id, el cual debe ser único.")
add_bullet(doc, "getElementsByTagName(): ", "recupera los elementos que coinciden con una etiqueta y conserva su orden en el código.")
add_bullet(doc, "getElementsByName(): ", "recupera los elementos cuyo atributo name coincide con el valor indicado.")

add_heading(doc, "Cambio de los elementos y eventos")
add_body(
    doc,
    "La propiedad innerHTML permite cambiar el contenido HTML. El método setAttribute(atributo, valor) modifica un atributo y también pueden asignarse valores mediante elemento.atributo o elemento.style.propiedad. Los manejadores de eventos relacionan acciones, como un clic, con una función.",
)
add_code(
    doc,
    '<button onclick="mostrarMensaje()">Púlsame</button>\n'
    '<p id="demo"></p>\n\n'
    '<script>\n'
    'function mostrarMensaje() {\n'
    '  document.getElementById("demo").innerHTML = "Hola Mundo";\n'
    '}\n'
    '</script>',
)

add_heading(doc, "El objeto form")
add_body(
    doc,
    "El objeto form se emplea con los formularios, que son una forma habitual de recoger información en un sitio web. Se construyen entre las etiquetas <form> y </form> y pueden contener botones, campos de texto, contraseñas, casillas de verificación, opciones y áreas de texto.",
)
add_bullet(doc, "Botón de envío: ", "envía la información al servidor mediante input de tipo submit.")
add_bullet(doc, "Botón de borrado: ", "restablece el formulario mediante input de tipo reset.")
add_bullet(doc, "Botón general: ", "ejecuta una acción programada mediante input de tipo button.")
add_bullet(doc, "Campo de texto: ", "recoge información escrita por el usuario.")
add_bullet(doc, "Contraseña: ", "oculta visualmente los caracteres introducidos.")
add_bullet(doc, "Checkbox: ", "permite seleccionar o deseleccionar una opción.")
add_code(
    doc,
    '<form>\n'
    '  <label for="nombre">Nombre:</label>\n'
    '  <input type="text" id="nombre" name="nombre">\n'
    '  <label for="clave">Contraseña:</label>\n'
    '  <input type="password" id="clave" name="clave">\n'
    '  <input type="checkbox" id="acepto">\n'
    '  <input type="submit" value="Enviar">\n'
    '  <input type="reset" value="Restablecer">\n'
    '</form>',
)

add_heading(doc, "Objetivos y utilidad dentro del desarrollo web")
add_bullet(doc, "Comprender la página: ", "permite reconocer la jerarquía de objetos y nodos que crea el navegador.")
add_bullet(doc, "Localizar información: ", "facilita el acceso a elementos por id, etiqueta o nombre.")
add_bullet(doc, "Modificar la interfaz: ", "permite cambiar contenidos, atributos y estilos durante la ejecución.")
add_bullet(doc, "Crear interacción: ", "conecta botones, formularios y otros controles con funciones de JavaScript.")
add_bullet(doc, "Procesar formularios: ", "ayuda a recoger la información introducida por el usuario.")

add_heading(doc, "Desarrollo realizado")
add_body(
    doc,
    "Para realizar la actividad se revisó el contenido del libro, se seleccionaron los conceptos principales y se organizó la página con etiquetas semánticas de HTML5. Posteriormente se aplicaron estilos CSS para mejorar la presentación y se añadieron ejemplos de JavaScript para acceder a nodos, modificar contenido y responder a eventos.",
)

add_heading(doc, "Enlaces de publicación")
add_label(doc, "GitHub: ", "[URL DEL REPOSITORIO EN GITHUB]", space_before=0, space_after=3)
add_label(doc, "GitHub Pages: ", "[URL DE GITHUB PAGES]", space_before=0, space_after=6)

add_heading(doc, "Conclusiones")
add_bullet(doc, "", "El objeto document permite acceder a la página y a los elementos que la componen.")
add_bullet(doc, "", "El árbol DOM organiza los nodos mediante relaciones de padre, hijo y hermano.")
add_bullet(doc, "", "Los métodos de acceso, las propiedades de cambio y los eventos permiten crear páginas dinámicas.")
add_bullet(doc, "", "Los formularios facilitan la recolección estructurada de información del usuario.")

add_heading(doc, "Referencia bibliográfica")
add_body(
    doc,
    "Escarcena, M. (s. f.). Programación de Páginas Web con JavaScript y PHP (pp. 40-44). Material bibliográfico indicado en la guía de la asignatura.",
)

doc.core_properties.title = "Tarea autónoma: Document Object Model (DOM)"
doc.core_properties.subject = "Aplicaciones Web 1"
doc.core_properties.author = "[NOMBRE COMPLETO]"
doc.save(OUTPUT)
print(OUTPUT)
