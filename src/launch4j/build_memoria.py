from pathlib import Path

from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


BASE = Path(__file__).resolve().parent
OUT = BASE / "entrega" / "Memoria_Launch4j.docx"
OUT.parent.mkdir(parents=True, exist_ok=True)

NAVY = "17324D"
BLUE = "27658A"
PALE_BLUE = "EAF2F8"
PALE_GRAY = "F2F5F7"
TEXT = "283746"
WHITE = "FFFFFF"


def shade(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def set_cell_margins(cell, top=55, start=110, bottom=55, end=110):
    tc = cell._tc
    tc_pr = tc.get_or_add_tcPr()
    tc_mar = tc_pr.first_child_found_in("w:tcMar")
    if tc_mar is None:
        tc_mar = OxmlElement("w:tcMar")
        tc_pr.append(tc_mar)
    for edge, value in (("top", top), ("start", start), ("bottom", bottom), ("end", end)):
        node = tc_mar.find(qn(f"w:{edge}"))
        if node is None:
            node = OxmlElement(f"w:{edge}")
            tc_mar.append(node)
        node.set(qn("w:w"), str(value))
        node.set(qn("w:type"), "dxa")


def prevent_row_split(row):
    tr_pr = row._tr.get_or_add_trPr()
    tr_pr.append(OxmlElement("w:cantSplit"))


def set_repeat_table_header(row):
    tr_pr = row._tr.get_or_add_trPr()
    repeat = OxmlElement("w:tblHeader")
    repeat.set(qn("w:val"), "true")
    tr_pr.append(repeat)


def format_run(run, *, name="Aptos", size=10.5, color=TEXT, bold=False, italic=False):
    run.font.name = name
    run._element.get_or_add_rPr().rFonts.set(qn("w:ascii"), name)
    run._element.get_or_add_rPr().rFonts.set(qn("w:hAnsi"), name)
    run.font.size = Pt(size)
    run.font.color.rgb = RGBColor.from_string(color)
    run.bold = bold
    run.italic = italic


def add_text(paragraph, text, *, bold=False, italic=False, color=TEXT, size=10.5, font="Aptos"):
    run = paragraph.add_run(text)
    format_run(run, name=font, size=size, color=color, bold=bold, italic=italic)
    return run


def add_hyperlink(paragraph, label, url):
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
    color.set(qn("w:val"), BLUE)
    r_pr.append(color)
    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    r_pr.append(underline)
    run.append(r_pr)
    text = OxmlElement("w:t")
    text.text = label
    run.append(text)
    hyperlink.append(run)
    paragraph._p.append(hyperlink)


def add_table(doc, headers, rows, widths):
    table = doc.add_table(rows=1, cols=len(headers))
    table.autofit = False
    table.style = "Table Grid"
    header = table.rows[0]
    set_repeat_table_header(header)
    prevent_row_split(header)
    for i, label in enumerate(headers):
        cell = header.cells[i]
        cell.width = Inches(widths[i])
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        shade(cell, NAVY)
        set_cell_margins(cell, top=100, bottom=100)
        p = cell.paragraphs[0]
        p.paragraph_format.space_after = Pt(0)
        add_text(p, label, bold=True, color=WHITE, size=9.5)
    for row_index, values in enumerate(rows):
        row = table.add_row()
        prevent_row_split(row)
        for i, value in enumerate(values):
            cell = row.cells[i]
            cell.width = Inches(widths[i])
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            if row_index % 2 == 1:
                shade(cell, PALE_GRAY)
            set_cell_margins(cell)
            p = cell.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.0
            add_text(p, value, size=9.3)
    doc.add_paragraph().paragraph_format.space_after = Pt(1)
    return table


doc = Document()
section = doc.sections[0]
section.top_margin = Inches(0.7)
section.bottom_margin = Inches(0.68)
section.left_margin = Inches(0.72)
section.right_margin = Inches(0.72)

normal = doc.styles["Normal"]
normal.font.name = "Aptos"
normal._element.rPr.rFonts.set(qn("w:ascii"), "Aptos")
normal._element.rPr.rFonts.set(qn("w:hAnsi"), "Aptos")
normal.font.size = Pt(10.5)
normal.font.color.rgb = RGBColor.from_string(TEXT)
normal.paragraph_format.space_after = Pt(5)
normal.paragraph_format.line_spacing = 1.08

for style_name, size in (("Heading 1", 16), ("Heading 2", 12)):
    style = doc.styles[style_name]
    style.font.name = "Aptos Display"
    style._element.rPr.rFonts.set(qn("w:ascii"), "Aptos Display")
    style._element.rPr.rFonts.set(qn("w:hAnsi"), "Aptos Display")
    style.font.size = Pt(size)
    style.font.bold = True
    style.font.color.rgb = RGBColor.from_string(NAVY if style_name == "Heading 1" else BLUE)
    style.paragraph_format.space_before = Pt(8 if style_name == "Heading 1" else 6)
    style.paragraph_format.space_after = Pt(3)
    style.paragraph_format.keep_with_next = True

title = doc.add_paragraph()
title_style = doc.styles["Title"]
title_ppr = title_style._element.get_or_add_pPr()
title_border = title_ppr.find(qn("w:pBdr"))
if title_border is not None:
    title_ppr.remove(title_border)
title.style = title_style
title.paragraph_format.space_after = Pt(2)
title.paragraph_format.keep_with_next = True
add_text(title, "Creación de ejecutables con Launch4j", bold=True, color=NAVY, size=25, font="Aptos Display")

subtitle = doc.add_paragraph()
subtitle.paragraph_format.space_after = Pt(12)
subtitle.paragraph_format.keep_with_next = True
add_text(subtitle, "Buscaminas y NewMain", color=BLUE, size=15, font="Aptos Display")
add_text(subtitle, "   |   Memoria técnica   |   29 de noviembre de 2026", color="667786", size=9.5)

callout = doc.add_table(rows=1, cols=1)
callout.autofit = False
callout.columns[0].width = Inches(6.9)
cell = callout.cell(0, 0)
shade(cell, PALE_BLUE)
set_cell_margins(cell, top=145, start=170, bottom=145, end=170)
p = cell.paragraphs[0]
p.paragraph_format.space_after = Pt(0)
add_text(p, "Resultado: ", bold=True, color=NAVY)
add_text(p, "dos ejecutables de Windows: Buscaminas.exe abre la interfaz Swing y NewMain.exe muestra el programa de consola. Cada ejecutable incorpora su JAR; el equipo que lo use debe tener Java 8 o superior.")
doc.add_paragraph().paragraph_format.space_after = Pt(1)

doc.add_heading("1. Programas empaquetados", level=1)
p = doc.add_paragraph()
add_text(p, "Se tomaron las dos clases con método ")
add_text(p, "main", bold=True, font="Consolas", size=9.5)
add_text(p, " del código disponible. La clase principal de cada aplicación se escribe en el manifiesto de su JAR y Launch4j usa ese JAR como entrada.")
add_table(
    doc,
    ["Ejecutable", "Clase principal", "Tipo y función"],
    [
        ["Buscaminas.exe", "group.buscaminas.Buscaminas", "GUI. Abre el tablero Swing con selector de dificultad, tamaños 8x8, 10x10 y 15x15, reinicio y banderas."],
        ["NewMain.exe", "group.buscaminas.NewMain", "Consola. Ejecuta los bucles del ejemplo y escribe la secuencia numérica en la terminal."],
    ],
    [1.25, 2.15, 3.45],
)

doc.add_heading("2. Flujo de compilación", level=1)
for lead, detail in [
    ("Compilación Java", "Maven compila las clases de main/java con release 8, de modo que el bytecode sea ejecutable en Java 8 o superior."),
    ("JAR con dependencias", "El maven-assembly-plugin 3.7.1 crea un JAR por programa y escribe la clase principal correcta en el manifiesto. El descriptor jar-with-dependencies reúne las clases y las dependencias de ejecución."),
    ("Conversión a EXE", "El launch4j-maven-plugin 2.7.0 usa Launch4j 3.50 para generar los dos lanzadores nativos de Windows. Se conserva el JAR dentro de cada EXE; no se incluye una máquina virtual Java."),
]:
    p = doc.add_paragraph(style="List Number")
    p.paragraph_format.space_after = Pt(3)
    add_text(p, lead + ". ", bold=True, color=NAVY)
    add_text(p, detail)

doc.add_heading("3. Opciones principales de Launch4j", level=1)
p = doc.add_paragraph()
add_text(p, "Cada ejecutable se configura por separado. Launch4j puede configurarse desde su interfaz gráfica o desde XML; el plugin Maven permite mantener esos valores junto al proceso de compilación.")

add_table(
    doc,
    ["Grupo", "Opciones", "Qué permiten ajustar"],
    [
        ["Tipo y salida", "headerType, outfile", "El tipo de cabecera decide si se muestra consola (console) o se oculta para una interfaz gráfica (gui). outfile indica dónde se crea el .exe. Los modos jniGui32 y jniConsole32 crean la JVM dentro del lanzador, pero siguen marcados como beta."],
        ["JAR y clases", "jar, dontWrapJar, classPath", "jar señala el JAR. Con dontWrapJar=false se integra en el EXE; con true el EXE lanza un JAR externo. classPath permite indicar la clase principal y bibliotecas cuando no se depende del manifiesto."],
        ["Java", "jre.path, minVersion, maxVersion", "Define dónde buscar Java y qué rango de versiones aceptar. Se puede exigir JDK o 64 bits. Un JRE incluido se selecciona mediante una ruta relativa como jre; requiere distribuir esa carpeta junto al EXE."],
        ["Memoria y JVM", "initialHeapSize, maxHeapSize, opt", "Fija memoria inicial y máxima, o añade opciones estándar de la JVM como propiedades del sistema y parámetros -X. Si se indican tamaño y porcentaje, Launch4j utiliza el valor que permita más memoria."],
        ["Inicio y proceso", "chdir, priority, stayAlive, restartOnCrash", "Cambia el directorio de trabajo, prioridad del proceso, espera de cierre y reinicio al detectar un código de salida distinto de cero. singleInstance puede limitar la aplicación a una instancia."],
        ["Aspecto e información", "icon, splash, versionInfo", "Añade icono ICO, pantalla de carga BMP y datos de versión que aparecen en las propiedades del archivo en Windows."],
        ["Errores y argumentos", "errTitle, messages, cmdLine, downloadUrl", "Personaliza el título y los textos de error, envía argumentos constantes a Java y ofrece un enlace de descarga si falta una versión compatible."],
        ["Variables", "var, %EXEDIR%, %EXEFILE%", "Define variables de entorno previas al arranque y usa rutas dinámicas relativas a la carpeta o al propio ejecutable."],
    ],
    [1.12, 1.8, 3.93],
)

doc.add_heading("4. Configuración aplicada a este código", level=1)
add_table(
    doc,
    ["Ajuste", "Buscaminas.exe", "NewMain.exe"],
    [
        ["headerType", "gui: sin ventana de consola", "console: conserva la terminal y la salida estándar"],
        ["JAR y manifiesto", "Buscaminas-jar-with-dependencies.jar; mainClass=group.buscaminas.Buscaminas", "NewMain-jar-with-dependencies.jar; mainClass=group.buscaminas.NewMain"],
        ["JRE", "%JAVA_HOME%;%PATH%; versión mínima 1.8.0", "%JAVA_HOME%;%PATH%; versión mínima 1.8.0"],
        ["Empaquetado y memoria", "JAR incluido en EXE; máximo 512 MB", "JAR incluido en EXE; máximo 256 MB"],
        ["Metadatos", "Nombre, descripción y versión 1.0.0.0", "Nombre, descripción y versión 1.0.0.0"],
    ],
    [1.35, 2.75, 2.75],
)

p = doc.add_paragraph()
add_text(p, "El XML original del enunciado usaba ")
add_text(p, "com.mycompany.paraexe.ParaEXE", font="Consolas", size=9.4)
add_text(p, ". En este proyecto se sustituyó por las clases reales del paquete ")
add_text(p, "group.buscaminas", font="Consolas", size=9.4)
add_text(p, ". Los ajustes equivalentes en el POM son: ")
add_text(p, "<headerType>gui|console</headerType>", font="Consolas", size=9.2, color=BLUE)
add_text(p, ", una ruta ")
add_text(p, "<outfile>", font="Consolas", size=9.2, color=BLUE)
add_text(p, " para cada EXE, ")
add_text(p, "<jar>", font="Consolas", size=9.2, color=BLUE)
add_text(p, " para cada JAR y ")
add_text(p, "<jre><path>...<minVersion>1.8.0</minVersion></jre>", font="Consolas", size=9.2, color=BLUE)
add_text(p, " para la búsqueda del entorno Java.")

doc.add_heading("5. Construcción y archivos resultantes", level=1)
p = doc.add_paragraph()
add_text(p, "Desde la carpeta src del proyecto, se ejecuta:")
code = doc.add_table(rows=1, cols=1)
code.autofit = False
code.columns[0].width = Inches(6.9)
cell = code.cell(0, 0)
shade(cell, PALE_GRAY)
set_cell_margins(cell, top=105, start=140, bottom=105, end=140)
p = cell.paragraphs[0]
p.paragraph_format.space_after = Pt(0)
add_text(p, "mvn -f launch4j\\pom.xml '-Dmaven.test.skip=true' package", font="Consolas", size=9.4, color=NAVY)
doc.add_paragraph().paragraph_format.space_after = Pt(1)
p = doc.add_paragraph()
add_text(p, "Maven genera los JAR y ejecutables en target-launch4j. La carpeta launch4j/entrega contiene los dos EXE preparados para entregar. El parámetro maven.test.skip=true omite la fase de pruebas durante este empaquetado.")
p = doc.add_paragraph()
add_text(p, "El ejecutable de Launch4j facilita el arranque desde Windows, pero no convierte el programa Java en una aplicación nativa ni incorpora la JVM. Para ejecutarlo se necesita instalar Java 8 o superior. Para distribuirlo sin Java instalado habría que incluir una carpeta JRE compatible y cambiar la configuración de búsqueda.")

doc.add_heading("Fuentes consultadas", level=2)
p = doc.add_paragraph()
p.paragraph_format.space_after = Pt(0)
add_hyperlink(p, "Documentación de Launch4j", "https://launch4j.sourceforge.net/docs.html")
add_text(p, "  |  ")
add_hyperlink(p, "Características de Launch4j", "https://launch4j.sourceforge.net/")
add_text(p, "  |  ")
add_hyperlink(p, "Plugin Maven Launch4j", "https://github.com/orphan-oss/launch4j-maven-plugin")
add_text(p, "  |  ")
add_hyperlink(p, "Maven Assembly Plugin", "https://maven.apache.org/plugins/maven-assembly-plugin/usage.html")

doc.core_properties.title = "Creación de ejecutables con Launch4j"
doc.core_properties.subject = "Empaquetado de Buscaminas y NewMain"
doc.core_properties.keywords = "Java, Maven, Launch4j, Buscaminas"
doc.save(OUT)
print(OUT)
