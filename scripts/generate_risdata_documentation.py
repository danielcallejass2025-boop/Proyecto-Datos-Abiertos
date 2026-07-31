"""Generate the institutional technical and functional RISDATA dossier.

The document is intentionally generated from the project assets so it can be
recreated after the catalog, screenshots, or operational evidence changes.
"""

from __future__ import annotations

from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


ROOT = Path(__file__).resolve().parents[1]
LOGO_PATH = ROOT / "app" / "static" / "img" / "escudo.jpg"
CAPTURES_DIR = ROOT / "evidencias" / "capturas" / "documentacion"
OUTPUT_DIR = ROOT / "evidencias" / "documentacion"
OUTPUT_FILE = OUTPUT_DIR / "Documentacion_Tecnico_Funcional_RISDATA.docx"


# Palette declared by the RISDATA interface in app/static/styles.css.
NAVY = "0B2D5C"
BLUE = "1E4E8C"
DEEP_NAVY = "082247"
TEAL = "14B8A6"
TEAL_DARK = "0F8B7E"
ORANGE = "F59E0B"
RED = "DC2626"
INK = "14213D"
MUTED = "64748B"
PALE = "F5F7FA"
PALE_BLUE = "EAF2FA"
PALE_TEAL = "E5F7F4"
WHITE = "FFFFFF"
LINE = "D8E2EE"


def rgb(color: str) -> RGBColor:
    return RGBColor.from_string(color)


def set_cell_shading(cell, fill: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def set_cell_border(cell, color: str = LINE, size: str = "6") -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_borders = tc_pr.first_child_found_in("w:tcBorders")
    if tc_borders is None:
        tc_borders = OxmlElement("w:tcBorders")
        tc_pr.append(tc_borders)
    for edge_name in ("top", "left", "bottom", "right"):
        edge = tc_borders.find(qn(f"w:{edge_name}"))
        if edge is None:
            edge = OxmlElement(f"w:{edge_name}")
            tc_borders.append(edge)
        edge.set(qn("w:val"), "single")
        edge.set(qn("w:sz"), size)
        edge.set(qn("w:color"), color)


def set_cell_margins(cell, top: int = 110, start: int = 130, bottom: int = 110, end: int = 130) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_mar = tc_pr.first_child_found_in("w:tcMar")
    if tc_mar is None:
        tc_mar = OxmlElement("w:tcMar")
        tc_pr.append(tc_mar)
    for side, value in (("top", top), ("start", start), ("bottom", bottom), ("end", end)):
        node = tc_mar.find(qn(f"w:{side}"))
        if node is None:
            node = OxmlElement(f"w:{side}")
            tc_mar.append(node)
        node.set(qn("w:w"), str(value))
        node.set(qn("w:type"), "dxa")


def set_column_width(cell, width: Inches) -> None:
    cell.width = width
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_w = tc_pr.find(qn("w:tcW"))
    if tc_w is None:
        tc_w = OxmlElement("w:tcW")
        tc_pr.append(tc_w)
    tc_w.set(qn("w:w"), str(int(width.inches * 1440)))
    tc_w.set(qn("w:type"), "dxa")


def set_repeat_table_header(row) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    header = OxmlElement("w:tblHeader")
    header.set(qn("w:val"), "true")
    tr_pr.append(header)


def set_font(run, *, name: str = "Aptos", size: float | None = None, color: str | None = None,
             bold: bool | None = None, italic: bool | None = None, all_caps: bool | None = None) -> None:
    run.font.name = name
    run._element.rPr.rFonts.set(qn("w:eastAsia"), name)
    if size is not None:
        run.font.size = Pt(size)
    if color is not None:
        run.font.color.rgb = rgb(color)
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic
    if all_caps is not None:
        run.font.all_caps = all_caps


def add_page_number(paragraph) -> None:
    paragraph.add_run("Pág. ")
    run = paragraph.add_run()
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instruction = OxmlElement("w:instrText")
    instruction.set(qn("xml:space"), "preserve")
    instruction.text = "PAGE"
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    run._r.append(begin)
    run._r.append(instruction)
    run._r.append(end)


def add_hyperlink(paragraph, text: str, url: str) -> None:
    part = paragraph.part
    relation_id = part.relate_to(url, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink", True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), relation_id)
    new_run = OxmlElement("w:r")
    r_pr = OxmlElement("w:rPr")
    color = OxmlElement("w:color")
    color.set(qn("w:val"), BLUE)
    r_pr.append(color)
    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    r_pr.append(underline)
    new_run.append(r_pr)
    text_node = OxmlElement("w:t")
    text_node.text = text
    new_run.append(text_node)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def configure_document(document: Document) -> None:
    section = document.sections[0]
    section.top_margin = Inches(0.66)
    section.bottom_margin = Inches(0.62)
    section.left_margin = Inches(0.72)
    section.right_margin = Inches(0.72)
    section.header_distance = Inches(0.28)
    section.footer_distance = Inches(0.28)
    section.different_first_page_header_footer = True

    normal = document.styles["Normal"]
    normal.font.name = "Aptos"
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "Aptos")
    normal.font.size = Pt(9.6)
    normal.font.color.rgb = rgb(INK)
    normal.paragraph_format.space_after = Pt(6)
    normal.paragraph_format.line_spacing = 1.15

    for style_name, font_name in (("Title", "Aptos Display"), ("Heading 1", "Aptos Display"), ("Heading 2", "Aptos Display")):
        style = document.styles[style_name]
        style.font.name = font_name
        style._element.rPr.rFonts.set(qn("w:eastAsia"), font_name)

    header = section.header
    header_table = header.add_table(rows=1, cols=2, width=Inches(6.95))
    header_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    header_table.autofit = False
    left, right = header_table.rows[0].cells
    set_column_width(left, Inches(4.85))
    set_column_width(right, Inches(2.1))
    for cell in (left, right):
        set_cell_shading(cell, NAVY)
        set_cell_margins(cell, top=70, bottom=70, start=110, end=110)
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    left_paragraph = left.paragraphs[0]
    left_paragraph.paragraph_format.space_after = Pt(0)
    left_run = left_paragraph.add_run("RISDATA  |  DATOS ABIERTOS · RISARALDA")
    set_font(left_run, name="Aptos Display", size=7.8, color=WHITE, bold=True)
    right_paragraph = right.paragraphs[0]
    right_paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    right_paragraph.paragraph_format.space_after = Pt(0)
    right_run = right_paragraph.add_run("SECRETARÍA TIC")
    set_font(right_run, size=7.3, color="BFEDE8", bold=True)

    footer = section.footer
    footer_paragraph = footer.paragraphs[0]
    footer_paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    footer_paragraph.paragraph_format.space_before = Pt(3)
    footer_paragraph.paragraph_format.space_after = Pt(0)
    footer_run = footer_paragraph.add_run("Documento técnico y funcional  |  17 de julio de 2026  |  ")
    set_font(footer_run, size=7.3, color=MUTED)
    add_page_number(footer_paragraph)
    for run in footer_paragraph.runs:
        set_font(run, size=7.3, color=MUTED)


def add_band(document: Document, label: str, title: str, subtitle: str | None = None) -> None:
    table = document.add_table(rows=1, cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = table.cell(0, 0)
    set_cell_shading(cell, NAVY)
    set_cell_margins(cell, top=150, bottom=150, start=200, end=200)
    paragraph = cell.paragraphs[0]
    paragraph.paragraph_format.space_after = Pt(2)
    run = paragraph.add_run(label.upper())
    set_font(run, size=7.4, color="9DE6DE", bold=True, all_caps=True)
    title_paragraph = cell.add_paragraph()
    title_paragraph.paragraph_format.space_after = Pt(1)
    title_run = title_paragraph.add_run(title)
    set_font(title_run, name="Aptos Display", size=18, color=WHITE, bold=True)
    if subtitle:
        subtitle_paragraph = cell.add_paragraph()
        subtitle_paragraph.paragraph_format.space_after = Pt(0)
        subtitle_run = subtitle_paragraph.add_run(subtitle)
        set_font(subtitle_run, size=8.8, color="D4E7F7")
    document.add_paragraph().paragraph_format.space_after = Pt(1)


def add_kicker(document: Document, text: str) -> None:
    paragraph = document.add_paragraph()
    paragraph.paragraph_format.space_before = Pt(11)
    paragraph.paragraph_format.space_after = Pt(2)
    run = paragraph.add_run(text.upper())
    set_font(run, size=7.6, color=TEAL_DARK, bold=True, all_caps=True)


def add_heading(document: Document, text: str, level: int = 1) -> None:
    paragraph = document.add_paragraph()
    paragraph.paragraph_format.space_before = Pt(6 if level == 1 else 4)
    paragraph.paragraph_format.space_after = Pt(5)
    size = 17 if level == 1 else 12.5
    color = NAVY if level == 1 else BLUE
    run = paragraph.add_run(text)
    set_font(run, name="Aptos Display", size=size, color=color, bold=True)


def add_body(document: Document, text: str, *, after: float = 6, italic: bool = False) -> None:
    paragraph = document.add_paragraph()
    paragraph.paragraph_format.space_after = Pt(after)
    paragraph.paragraph_format.line_spacing = 1.15
    run = paragraph.add_run(text)
    set_font(run, size=9.6, color=INK, italic=italic)


def add_bullets(document: Document, items: list[str]) -> None:
    for item in items:
        paragraph = document.add_paragraph(style="List Bullet")
        paragraph.paragraph_format.space_after = Pt(2)
        paragraph.paragraph_format.left_indent = Inches(0.22)
        run = paragraph.add_run(item)
        set_font(run, size=9.25, color=INK)


def add_numbered_steps(document: Document, steps: list[tuple[str, str]]) -> None:
    for number, (title, explanation) in enumerate(steps, start=1):
        table = document.add_table(rows=1, cols=2)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.autofit = False
        number_cell, text_cell = table.rows[0].cells
        set_column_width(number_cell, Inches(0.43))
        set_column_width(text_cell, Inches(6.52))
        set_cell_shading(number_cell, NAVY)
        set_cell_shading(text_cell, PALE)
        for cell in (number_cell, text_cell):
            set_cell_border(cell)
            set_cell_margins(cell, top=85, bottom=85, start=115, end=115)
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        number_paragraph = number_cell.paragraphs[0]
        number_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        number_paragraph.paragraph_format.space_after = Pt(0)
        number_run = number_paragraph.add_run(f"{number:02d}")
        set_font(number_run, size=10, color=WHITE, bold=True)
        text_paragraph = text_cell.paragraphs[0]
        text_paragraph.paragraph_format.space_after = Pt(0)
        title_run = text_paragraph.add_run(f"{title}. ")
        set_font(title_run, size=9.25, color=NAVY, bold=True)
        explanation_run = text_paragraph.add_run(explanation)
        set_font(explanation_run, size=9.25, color=INK)
        document.add_paragraph().paragraph_format.space_after = Pt(0)


def add_callout(document: Document, title: str, text: str, *, accent: str = TEAL, background: str = PALE_TEAL) -> None:
    table = document.add_table(rows=1, cols=2)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    stripe, content = table.rows[0].cells
    set_column_width(stripe, Inches(0.12))
    set_column_width(content, Inches(6.83))
    set_cell_shading(stripe, accent)
    set_cell_shading(content, background)
    set_cell_border(content, color=accent, size="5")
    set_cell_margins(content, top=120, bottom=120, start=150, end=150)
    title_paragraph = content.paragraphs[0]
    title_paragraph.paragraph_format.space_after = Pt(2)
    title_run = title_paragraph.add_run(title.upper())
    set_font(title_run, size=7.5, color=TEAL_DARK if accent == TEAL else NAVY, bold=True, all_caps=True)
    text_paragraph = content.add_paragraph()
    text_paragraph.paragraph_format.space_after = Pt(0)
    text_run = text_paragraph.add_run(text)
    set_font(text_run, size=9.1, color=INK)
    document.add_paragraph().paragraph_format.space_after = Pt(1)


def add_metric_strip(document: Document, metrics: list[tuple[str, str, str]]) -> None:
    table = document.add_table(rows=1, cols=len(metrics))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    width = Inches(6.95 / len(metrics))
    for cell, (label, value, note) in zip(table.rows[0].cells, metrics):
        set_column_width(cell, width)
        set_cell_shading(cell, PALE_BLUE)
        set_cell_border(cell)
        set_cell_margins(cell, top=115, bottom=115, start=105, end=105)
        label_paragraph = cell.paragraphs[0]
        label_paragraph.paragraph_format.space_after = Pt(2)
        label_run = label_paragraph.add_run(label.upper())
        set_font(label_run, size=6.8, color=TEAL_DARK, bold=True, all_caps=True)
        value_paragraph = cell.add_paragraph()
        value_paragraph.paragraph_format.space_after = Pt(1)
        value_run = value_paragraph.add_run(value)
        set_font(value_run, name="Aptos Display", size=17, color=NAVY, bold=True)
        note_paragraph = cell.add_paragraph()
        note_paragraph.paragraph_format.space_after = Pt(0)
        note_run = note_paragraph.add_run(note)
        set_font(note_run, size=7.1, color=MUTED)
    document.add_paragraph().paragraph_format.space_after = Pt(1)


def add_data_table(document: Document, headers: list[str], rows: list[list[str]], widths: list[float] | None = None) -> None:
    table = document.add_table(rows=1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    table.style = "Table Grid"
    header_cells = table.rows[0].cells
    for index, (cell, header) in enumerate(zip(header_cells, headers)):
        if widths:
            set_column_width(cell, Inches(widths[index]))
        set_cell_shading(cell, NAVY)
        set_cell_margins(cell, top=80, bottom=80, start=95, end=95)
        paragraph = cell.paragraphs[0]
        paragraph.paragraph_format.space_after = Pt(0)
        run = paragraph.add_run(header)
        set_font(run, size=7.3, color=WHITE, bold=True)
    set_repeat_table_header(table.rows[0])

    for row_index, row in enumerate(rows):
        cells = table.add_row().cells
        for index, (cell, value) in enumerate(zip(cells, row)):
            if widths:
                set_column_width(cell, Inches(widths[index]))
            set_cell_shading(cell, WHITE if row_index % 2 == 0 else PALE)
            set_cell_margins(cell, top=85, bottom=85, start=95, end=95)
            paragraph = cell.paragraphs[0]
            paragraph.paragraph_format.space_after = Pt(0)
            run = paragraph.add_run(value)
            set_font(run, size=8.35, color=INK)
    document.add_paragraph().paragraph_format.space_after = Pt(1)


def add_code_block(document: Document, code: str) -> None:
    table = document.add_table(rows=1, cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = table.cell(0, 0)
    set_cell_shading(cell, DEEP_NAVY)
    set_cell_margins(cell, top=120, bottom=120, start=150, end=150)
    paragraph = cell.paragraphs[0]
    paragraph.paragraph_format.space_after = Pt(0)
    for index, line in enumerate(code.splitlines()):
        if index:
            paragraph.add_run().add_break(WD_BREAK.LINE)
        run = paragraph.add_run(line)
        set_font(run, name="Consolas", size=8.15, color="D9F7F3")
    document.add_paragraph().paragraph_format.space_after = Pt(1)


def add_figure(document: Document, filename: str, title: str, explanation: str, focus: str) -> None:
    image_path = CAPTURES_DIR / filename
    if not image_path.exists():
        raise FileNotFoundError(f"No se encontró la evidencia visual: {image_path}")
    add_heading(document, title, level=2)
    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.space_after = Pt(4)
    paragraph.add_run().add_picture(str(image_path), width=Inches(6.75))
    caption = document.add_paragraph()
    caption.alignment = WD_ALIGN_PARAGRAPH.CENTER
    caption.paragraph_format.space_after = Pt(4)
    caption_run = caption.add_run(f"Figura {filename[:2]} · Evidencia de ejecución local de RISDATA")
    set_font(caption_run, size=7.5, color=MUTED, italic=True)
    add_callout(document, "Qué se está viendo", explanation, accent=TEAL, background=PALE_TEAL)
    focus_paragraph = document.add_paragraph()
    focus_paragraph.paragraph_format.space_after = Pt(9)
    focus_title = focus_paragraph.add_run("Lectura institucional: ")
    set_font(focus_title, size=8.7, color=NAVY, bold=True)
    focus_text = focus_paragraph.add_run(focus)
    set_font(focus_text, size=8.7, color=INK)


def add_cover(document: Document) -> None:
    for _ in range(4):
        document.add_paragraph().paragraph_format.space_after = Pt(0)
    logo_paragraph = document.add_paragraph()
    logo_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    logo_paragraph.paragraph_format.space_after = Pt(12)
    logo_paragraph.add_run().add_picture(str(LOGO_PATH), width=Inches(1.15))

    eyebrow = document.add_paragraph()
    eyebrow.alignment = WD_ALIGN_PARAGRAPH.CENTER
    eyebrow.paragraph_format.space_after = Pt(4)
    run = eyebrow.add_run("GOBERNACIÓN DE RISARALDA · SECRETARÍA TIC")
    set_font(run, size=8.3, color=TEAL_DARK, bold=True, all_caps=True)

    title = document.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.paragraph_format.space_after = Pt(2)
    title_run = title.add_run("DATOS ABIERTOS")
    set_font(title_run, name="Aptos Display", size=31, color=NAVY, bold=True)

    name = document.add_paragraph()
    name.alignment = WD_ALIGN_PARAGRAPH.CENTER
    name.paragraph_format.space_after = Pt(16)
    name_run = name.add_run("RISDATA · Dossier técnico, funcional y operativo")
    set_font(name_run, name="Aptos Display", size=15.5, color=BLUE, bold=True)

    cover_band = document.add_table(rows=1, cols=1)
    cover_band.alignment = WD_TABLE_ALIGNMENT.CENTER
    cover_cell = cover_band.cell(0, 0)
    set_cell_shading(cover_cell, NAVY)
    set_cell_margins(cover_cell, top=230, bottom=230, start=240, end=240)
    cover_cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    band_paragraph = cover_cell.paragraphs[0]
    band_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    band_paragraph.paragraph_format.space_after = Pt(3)
    band_run = band_paragraph.add_run("Una lectura completa del sistema que transforma datos públicos en consulta, análisis, monitoreo y evidencia territorial.")
    set_font(band_run, name="Aptos Display", size=13.5, color=WHITE, bold=True)
    sub_paragraph = cover_cell.add_paragraph()
    sub_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sub_paragraph.paragraph_format.space_after = Pt(0)
    sub_run = sub_paragraph.add_run("Documento basado en código revisado y en una sesión local verificada el 17 de julio de 2026.")
    set_font(sub_run, size=8.8, color="BFEDE8")

    document.add_paragraph().paragraph_format.space_after = Pt(8)
    identity = document.add_table(rows=1, cols=2)
    identity.alignment = WD_TABLE_ALIGNMENT.CENTER
    identity.autofit = False
    author_cell, version_cell = identity.rows[0].cells
    set_column_width(author_cell, Inches(4.45))
    set_column_width(version_cell, Inches(2.5))
    for cell in (author_cell, version_cell):
        set_cell_shading(cell, PALE_BLUE)
        set_cell_border(cell)
        set_cell_margins(cell, top=125, bottom=125, start=150, end=150)
    author_label = author_cell.paragraphs[0]
    author_label.paragraph_format.space_after = Pt(2)
    author_label_run = author_label.add_run("ELABORADO POR")
    set_font(author_label_run, size=7.2, color=TEAL_DARK, bold=True, all_caps=True)
    author_text = author_cell.add_paragraph()
    author_text.paragraph_format.space_after = Pt(0)
    author_run = author_text.add_run("Daniel Callejas Sepulveda · Aprendiz SENA")
    set_font(author_run, size=10.1, color=NAVY, bold=True)
    version_label = version_cell.paragraphs[0]
    version_label.paragraph_format.space_after = Pt(2)
    version_label_run = version_label.add_run("CONTROL DEL DOCUMENTO")
    set_font(version_label_run, size=7.2, color=TEAL_DARK, bold=True, all_caps=True)
    version_text = version_cell.add_paragraph()
    version_text.paragraph_format.space_after = Pt(0)
    version_run = version_text.add_run("Versión 1.0\n17 de julio de 2026")
    set_font(version_run, size=9.2, color=INK, bold=True)

    document.add_paragraph().paragraph_format.space_after = Pt(8)
    note = document.add_paragraph()
    note.alignment = WD_ALIGN_PARAGRAPH.CENTER
    note_run = note.add_run("Identidad gráfica aplicada: paleta institucional ya definida por RISDATA (azul, turquesa, blanco y acentos controlados).")
    set_font(note_run, size=8.1, color=MUTED, italic=True)
    document.add_page_break()


def add_document_control(document: Document) -> None:
    add_band(document, "Control documental", "Cómo leer este dossier", "Alcance, evidencia y criterio de trazabilidad")
    add_body(
        document,
        "Este documento describe DatosAbiertos/RISDATA desde el comportamiento que se pudo verificar en el código fuente, la configuración del proyecto y una ejecución local real. Su propósito es dejar una base clara para operación, transferencia de conocimiento, presentación institucional y evolución técnica.",
    )
    add_data_table(
        document,
        ["Elemento", "Definición"],
        [
            ["Sistema documentado", "RISDATA · Datos Abiertos de Risaralda (backend y tablero web)."],
            ["Responsable del documento", "Daniel Callejas Sepulveda · Aprendiz SENA · Secretaría TIC."],
            ["Corte de evidencia", "17 de julio de 2026; aplicación iniciada localmente y consultada en navegador."],
            ["Fuentes revisadas", "Código Python, frontend HTML/CSS/JavaScript, configuración, README, datos de caché y pruebas."],
            ["Evidencia visual", "Siete capturas propias de Inicio, Catálogo, Monitoreo, Ficha, Dashboard, Mapa y Descargas."],
            ["Límite de trazabilidad", "La carpeta recibida no contiene `.git`; no se infieren autores, fechas de creación ni decisiones que no estén visibles en el código."],
        ],
        [1.55, 5.4],
    )
    add_callout(
        document,
        "Criterio de veracidad",
        "Las métricas visibles en las figuras son una fotografía de la sesión y pueden cambiar porque RISDATA consulta fuentes públicas vivas. Los números no se presentan como indicadores permanentes del sistema.",
        accent=ORANGE,
        background="FFF7E7",
    )

    add_heading(document, "Contenido", level=1)
    add_data_table(
        document,
        ["Bloque", "Preguntas que resuelve"],
        [
            ["01 · Propósito", "Qué problema atiende, para quién fue creado y cuál es su valor público."],
            ["02 · Construcción", "Con qué tecnologías se implementó y cómo se organizan sus componentes."],
            ["03 · Datos y flujo", "De dónde obtiene la información, cómo la transforma y cómo conserva la trazabilidad."],
            ["04 · Capacidades", "Qué puede hacer una persona usuaria y cómo se comporta cada módulo."],
            ["05 · Evidencia", "Qué se observa en cada captura tomada durante la ejecución local."],
            ["06 · Operación", "Cómo instalar, iniciar, verificar, actualizar y mantener el sistema."],
            ["07 · Gobierno técnico", "Qué límites, riesgos y recomendaciones deben considerarse en una publicación institucional."],
        ],
        [1.35, 5.6],
    )
    document.add_page_break()


def add_purpose(document: Document) -> None:
    add_band(document, "01 · Propósito", "De la publicación dispersa a una lectura útil", "RISDATA como capa institucional de acceso y análisis")
    add_heading(document, "Qué es DatosAbiertos/RISDATA", level=1)
    add_body(
        document,
        "RISDATA es una plataforma web institucional que consolida la consulta de conjuntos de datos abiertos relacionados con Risaralda. No sustituye las fuentes que publican los datos: las conecta, organiza y presenta en una experiencia orientada a análisis, seguimiento, transparencia y reutilización.",
    )
    add_metric_strip(
        document,
        [
            ("Catálogo observado", "76", "bases visibles en la sesión"),
            ("Vistas documentadas", "7", "evidencias funcionales"),
            ("Fuente principal", "Socrata", "datos.gov.co"),
            ("Salida", "Excel", "datos y actividad"),
        ],
    )
    add_heading(document, "Por qué fue creado", level=1)
    add_data_table(
        document,
        ["Necesidad pública", "Respuesta de RISDATA", "Resultado esperado"],
        [
            ["Información sectorial distribuida en múltiples conjuntos públicos.", "Catálogo único por dependencia, búsqueda y ficha por dataset.", "Menos fricción para encontrar la fuente adecuada."],
            ["Datos con estructura técnica difícil de leer para usuarios no especializados.", "KPIs, barras, dona, tendencias, mapa de calor, tabla y croquis territorial.", "Lectura ejecutiva sin perder el vínculo con la base original."],
            ["Necesidad de seguimiento de uso y apertura institucional.", "Monitoreo de visualizaciones y descargas, ranking y exportación de actividad.", "Visibilidad sobre el interés y reutilización de las publicaciones."],
            ["Requerimiento de reutilizar resultados en reportes o análisis externos.", "Exportaciones Excel de base completa, estructura de campos y actividad.", "Continuidad entre consulta web, control y análisis técnico."],
        ],
        [2.1, 2.4, 2.45],
    )
    add_heading(document, "Usuarios a quienes sirve", level=1)
    add_bullets(
        document,
        [
            "Equipos de la Gobernación de Risaralda que necesitan consultar, comparar o reportar información sectorial.",
            "Secretaría TIC, planeación, observatorios, control interno y dependencias publicadoras que requieren trazabilidad de sus datos abiertos.",
            "Directivos que necesitan una lectura rápida de indicadores, actividad y cobertura territorial.",
            "Ciudadanía, academia, medios y organizaciones que reutilizan información pública bajo las licencias declaradas en cada ficha Socrata.",
        ],
    )
    add_callout(
        document,
        "Principio de alcance",
        "La plataforma mejora acceso, contexto y visualización; la entidad que publica cada dataset en datos.gov.co continúa siendo la fuente responsable de la vigencia, exactitud, licencia y significado de sus registros.",
    )
    document.add_page_break()


def add_construction(document: Document) -> None:
    add_band(document, "02 · Construcción", "Con qué se creó y cómo está organizado", "Arquitectura liviana, modular y basada en servicios públicos")
    add_heading(document, "Tecnologías verificadas", level=1)
    add_data_table(
        document,
        ["Capa", "Tecnología", "Uso dentro de RISDATA"],
        [
            ["Runtime", "Python (entorno virtual del proyecto)", "Orquesta servicios, reglas de negocio, archivos y ejecución local."],
            ["API web", "FastAPI 0.115.12 + Uvicorn 0.34.2", "Expone rutas JSON, HTML estático, archivos Excel y controles de salud."],
            ["Integración HTTP", "HTTPX 0.28.1", "Consume metadata, filas y contadores desde Socrata; aplica límites y timeouts."],
            ["Configuración", "Pydantic Settings 2.9.1", "Lee `.env` y variables como dominio, dataset, token y límites."],
            ["Interfaz", "HTML, CSS, JavaScript nativo", "Construye catálogo, indicadores, filtros, tablas, gráficos y navegación por rutas."],
            ["Cartografía", "OpenLayers local (`ol.js` / `ol.css`) + GeoJSON", "Renderiza municipios de Risaralda y conecta datos con el territorio."],
            ["Geocodificación", "Nominatim / OpenStreetMap", "Resuelve direcciones cuando un dataset trae coordenadas ausentes o ambiguas."],
            ["Exportación", "OpenPyXL 3.1.5", "Genera libros Excel con resumen, datos, campos, actividad, links y rankings."],
            ["Pruebas", "Pytest 8.3.5", "Cubre servicios de Socrata, catálogo, exportación, mapas, geocoding y rutas frontend."],
        ],
        [1.05, 2.15, 3.75],
    )
    add_heading(document, "Módulos de mayor responsabilidad", level=1)
    add_data_table(
        document,
        ["Archivo / componente", "Responsabilidad observable"],
        [
            ["`main.py` (raíz)", "Arranque de Uvicorn, resolución de host/puerto, detección de puerto ocupado y anuncio de URLs."],
            ["`app/main.py`", "Rutas FastAPI, lifecycle, catálogo live, datasets, mapas, geocoding y exportaciones."],
            ["`app/socrata.py`", "Cliente de datos.gov.co: filas, conteos, metadata, query v3, campos y pistas de visualización."],
            ["`app/catalog_discovery.py`", "Descubrimiento de metadata y muestra, inferencia de dimensiones, medidas, tiempo y campo geográfico."],
            ["`app/dataset_registry.py`", "Registro de datasets curados y auto-descubiertos con categoría y estado de configuración."],
            ["`app/static/app.js`", "Estado del tablero, filtros, visualizaciones, carga de filas, ranking, navegación y mapa."],
            ["`app/map_data.py` + `app/geocoding.py`", "Mapa municipal, normalización de llaves, geocodificación con caché y control de batch."],
            ["`app/exporters.py` + `app/activity_history.py`", "Libros Excel e historial de cambios de visualizaciones/descargas por dataset."],
        ],
        [2.1, 4.85],
    )
    add_heading(document, "Paleta aplicada en este documento", level=1)
    add_body(
        document,
        "Para conservar coherencia con la plataforma, este dossier usa la paleta declarada por RISDATA: azul institucional `#0B2D5C`, azul medio `#1E4E8C`, turquesa `#14B8A6`, naranja de alerta `#F59E0B`, rojo sanitario `#DC2626`, fondo `#F5F7FA` y blanco. No se introducen colores ajenos a la identidad visual configurada por el sistema.",
    )
    document.add_page_break()


def add_architecture(document: Document) -> None:
    add_band(document, "03 · Arquitectura", "Cómo viaja la información", "Una cadena trazable desde la fuente pública hasta la experiencia de consulta")
    add_heading(document, "Mapa de flujo funcional", level=1)
    add_numbered_steps(
        document,
        [
            ("Registro", "`dataset_registry.py` mantiene la lista conocida de fuentes y distingue configuraciones curadas de fuentes auto-configurables."),
            ("Descubrimiento", "El proceso de catálogo consulta metadata Socrata, una muestra de hasta 200 filas y un conteo; normaliza el resultado en `data/catalog/<id>.json`."),
            ("Consulta", "La interfaz solicita catálogo, ficha, filas y contadores a FastAPI; el backend crea clientes por dataset y conserva el dominio configurable."),
            ("Interpretación", "El frontend combina configuración curada o heurísticas para elegir dimensiones, medidas, periodos, tablas, gráficos y capacidades de mapa."),
            ("Territorio", "Para bases con llave municipal, el mapa cruza valores con GeoJSON de Risaralda; en puntos ambiguos usa geocoding controlado y caché local."),
            ("Monitoreo", "Los contadores de Socrata se consultan de forma concurrente, se conservan 30 segundos en backend y se refrescan cada 45 segundos en frontend."),
            ("Entrega", "La misma API expone archivos Excel completos, reportes de actividad y ranking consolidado para reutilización fuera del tablero."),
        ],
    )
    add_heading(document, "Arquitectura por capas", level=1)
    add_data_table(
        document,
        ["Origen", "Capa RISDATA", "Resultado para la persona usuaria"],
        [
            ["datos.gov.co / Socrata", "Cliente HTTP y modelos de overview", "Filas públicas, metadata, licencia, vistas, descargas y enlaces de fuente."],
            ["`data/catalog/*.json`", "Caché de descubrimiento", "Tarjetas dinámicas y dashboards genéricos sin consultas masivas al iniciar."],
            ["GeoJSON municipal", "Servicio de mapa + OpenLayers", "Croquis municipal y comparación territorial por indicador."],
            ["Nominatim / OSM", "Geocoding en batch + caché SHA-1", "Ubicación de puntos cuando las coordenadas publicadas no son utilizables."],
            ["Actividad Socrata", "Historial local + exportadores", "Seguimiento de visualizaciones, descargas, cambios y ranking Excel."],
        ],
        [1.6, 2.5, 2.85],
    )
    add_callout(
        document,
        "Decisión de diseño importante",
        "El backend no copia ni modifica los datasets de origen como una nueva base maestra. Conserva metadata, historial de actividad, resultados de geocodificación y caché de catálogo; la lectura de filas se hace contra el endpoint público Socrata cuando se consulta o exporta.",
    )
    add_heading(document, "Comportamiento de resiliencia", level=1)
    add_bullets(
        document,
        [
            "El cliente limita la consulta estándar con `SOCRATA_DEFAULT_LIMIT=100` y `SOCRATA_MAX_LIMIT=5000`; la descarga completa pagina resultados hasta terminar la fuente.",
            "Si el conteo público falla de forma intermitente, la ficha sigue disponible con metadata y muestra, evitando que un fallo de conteo derribe la experiencia completa.",
            "El monitoreo live usa concurrencia máxima de 12 solicitudes, timeout de 12 segundos y caché de 30 segundos para evitar una carga excesiva sobre la fuente externa.",
            "La geocodificación limita los lotes a 120 elementos, respeta una pausa entre solicitudes y conserva fallos de búsqueda durante siete días para no repetir consultas inútiles.",
        ],
    )
    document.add_page_break()


def add_data_sources(document: Document) -> None:
    add_band(document, "04 · Datos", "De dónde sustrae la información", "Fuentes, rutas y trazabilidad por dataset")
    add_heading(document, "Fuente primaria: datos.gov.co / Socrata", level=1)
    add_body(
        document,
        "La fuente primaria es el portal colombiano de datos abiertos `https://www.datos.gov.co`, que utiliza Socrata. Cada conjunto se identifica mediante un ID corto, por ejemplo `gz5n-asgw` para incidencia de enfermedades en Risaralda. RISDATA consulta las interfaces públicas de Socrata, por lo que la información conserva su identificación de origen y enlaces de referencia.",
    )
    add_data_table(
        document,
        ["Información extraída", "Ruta Socrata usada", "Uso en RISDATA"],
        [
            ["Filas públicas", "`/resource/{dataset_id}.json`", "Tabla, gráficos, mapa y descarga de base completa."],
            ["Conteo de registros", "Misma ruta con `$select=count(*)`", "KPI de filas, decisión muestra/base completa y catálogo."],
            ["Metadata de vista", "`/api/views/{dataset_id}`", "Nombre, descripción, columnas, licencia, entidad, fechas, vistas y descargas."],
            ["Consulta estructurada", "`/api/v3/views/{dataset_id}/query.json`", "Proxy disponible cuando existe `SOCRATA_APP_TOKEN`; la fuente exige ese token."],
            ["CSV público", "`/api/v3/views/{dataset_id}/export.csv`", "Enlace de salida declarado dentro de la ficha del dataset."],
        ],
        [1.6, 2.25, 3.1],
    )
    add_heading(document, "Fuentes auxiliares y archivos locales", level=1)
    add_data_table(
        document,
        ["Recurso", "Ubicación / proveedor", "Finalidad y control"],
        [
            ["Caché de catálogo", "`data/catalog/*.json`", "Reduce consultas repetidas y guarda columnas, conteos, etiquetas y recomendaciones de visualización."],
            ["Mapa municipal", "`data/maps/risaralda_municipios.geojson` o `RISARALDA_MAP_FILE`", "Relaciona municipios por llave normalizada, sin tildes y en minúscula."],
            ["Geocodificación", "Nominatim de OpenStreetMap", "Solo para direcciones o coordenadas ambiguas; restringida a Colombia y al cuadro de Risaralda."],
            ["Caché de geocoding", "`data/maps/address_geocoding_cache.json`", "Guarda coordenadas y resultados negativos por llave hash, evitando nuevas llamadas innecesarias."],
            ["Actividad", "`data/activity_history/*.json`", "Conserva cambios observados en vistas y descargas para los reportes Excel."],
        ],
        [1.55, 2.45, 2.95],
    )
    add_heading(document, "Ejemplo de trazabilidad verificada", level=1)
    add_body(
        document,
        "En la sesión que originó las evidencias, se abrió el dataset `gz5n-asgw`: “Datos de incidencia de enfermedades (tuberculosis, dengue, VIH) en Risaralda”. La ficha visible reportó 510 registros, seis campos, cobertura departamental, entidad responsable “Gobernación de Risaralda, Risaralda” y licencia Creative Commons Attribution | Share Alike 4.0 International. Estos valores describen esa fuente y ese momento de consulta; no se extrapolan al resto del catálogo.",
    )
    add_callout(
        document,
        "Regla de responsabilidad",
        "Antes de reutilizar, compartir o tomar decisiones con un valor, se debe abrir la ficha del dataset y revisar su entidad responsable, fecha de actualización, cobertura, definición de campos y licencia. RISDATA facilita esa verificación, pero no reemplaza el contexto de publicación de la entidad fuente.",
        accent=ORANGE,
        background="FFF7E7",
    )
    document.add_page_break()


def add_capabilities(document: Document) -> None:
    add_band(document, "05 · Capacidades", "Qué hace el sistema", "Un recorrido de consulta, análisis, territorio, monitoreo y exportación")
    add_heading(document, "Capacidades funcionales", level=1)
    add_data_table(
        document,
        ["Módulo", "Qué permite hacer", "Cómo lo logra"],
        [
            ["Inicio", "Entender el alcance institucional, el valor público y las capacidades de la plataforma.", "Presenta narrativa de integración, gestión y operación; conserva identidad RISDATA."],
            ["Catálogo", "Explorar por dependencia, buscar por nombre/ID/descripción y abrir una fuente.", "Fusiona registro fijo con caché de descubrimiento; agrupa por dependencia inferida o metadata."],
            ["Ficha", "Ver descripción, custodia, licencia, cobertura, fechas, tags y recomendaciones de exploración.", "Construye un overview desde metadata Socrata y lo adapta a lectura ejecutiva."],
            ["Dashboard", "Cambiar dimensión/medida, revisar barras, proporciones, tendencia, intensidad y filas.", "Configura campos curados o inferidos y agrega la respuesta pública en el navegador."],
            ["Mapa", "Comparar un indicador por municipio y consultar puntos georreferenciados cuando existen.", "Cruza llaves municipales con GeoJSON, parsea coordenadas y usa geocoding de respaldo."],
            ["Monitoreo", "Conocer volumen, actividad, rankings, tendencias y participación por dependencia.", "Consulta contadores visibles de Socrata, conserva snapshots y actualiza el panel automáticamente."],
            ["Descargas", "Obtener Excel de datos completos y Excel de actividad de un dataset; descargar ranking global.", "Construye libros con OpenPyXL y entrega los archivos por streaming desde FastAPI."],
        ],
        [1.25, 2.5, 2.95],
    )
    add_heading(document, "Rutas principales de la API", level=1)
    add_data_table(
        document,
        ["Método / ruta", "Propósito", "Notas operativas"],
        [
            ["GET `/`", "Entrega el tablero RISDATA.", "Las rutas de datasets también reutilizan el frontend estático."],
            ["GET `/health`", "Comprueba estado del backend.", "Respuesta esperada: `status: ok` y dataset por defecto."],
            ["GET `/api/catalog/datasets`", "Entrega registro + caché; con `live=1` añade contadores actuales.", "El modo vivo usa caché temporal en backend."],
            ["GET `/api/dataset/overview`", "Retorna metadata, campos, conteos, links y pistas de visualización.", "Acepta `dataset_id`; registra actividad si hay cambio."],
            ["GET `/api/dataset/rows`", "Lee filas públicas con límite, offset, where, select y order.", "La fuente es `resource`; el límite se normaliza con la configuración."],
            ["POST `/api/dataset/query`", "Envía SQL Socrata v3 a través de un proxy controlado.", "Sin `SOCRATA_APP_TOKEN` responde 401 de forma explícita."],
            ["GET `/api/maps/risaralda/municipalities`", "Entrega GeoJSON municipal.", "Incluye una `join_key` normalizada para empatar campos."],
            ["POST `/api/maps/geocode/batch`", "Resuelve hasta 120 direcciones por lote.", "Usa Nominatim, cache local y restricciones geográficas."],
            ["GET `/api/dataset/export/*.xlsx`", "Genera base completa o actividad por dataset.", "Los archivos incluyen resumen, datos, campos, historial o links."],
        ],
        [2.15, 2.55, 2.0],
    )
    document.add_page_break()


def add_evidence(document: Document) -> None:
    add_band(document, "06 · Evidencia", "La plataforma en funcionamiento", "Siete capturas tomadas durante la ejecución local del 17 de julio de 2026")
    add_body(
        document,
        "Las figuras siguientes no son prototipos ni maquetas: fueron capturadas desde la aplicación iniciada en este equipo. Para ejemplificar la navegación de una fuente individual se usó el dataset de incidencia de tuberculosis, dengue y VIH en Risaralda (`gz5n-asgw`).",
    )
    add_figure(
        document,
        "01_inicio_risdata.png",
        "01. Inicio institucional",
        "La portada operativa expone el escudo de Risaralda, la marca RISDATA, las rutas Inicio/Bases de datos/Monitoreo y el propósito de consolidar datos oficiales para análisis, seguimiento y toma de decisiones. También presenta las tres dimensiones de valor: integración, gestión y operación.",
        "La pantalla funciona como entrada pública de contexto. Antes de abrir una base, cualquier persona entiende qué promete el sistema y qué clase de información encontrará.",
    )
    add_figure(
        document,
        "02_catalogo_dependencias.png",
        "02. Catálogo por dependencias",
        "Se observa el buscador y las tarjetas de dependencia. En esta sesión aparecieron 76 bases visibles en seis agrupaciones; cada tarjeta resume número de bases, filas, visualizaciones y descargas, y permite abrir la interfaz específica de esa dependencia.",
        "El conteo es dinámico: depende del registro y la caché cargada. La agrupación hace que un catálogo amplio sea navegable para personal técnico y no técnico.",
    )
    add_figure(
        document,
        "03_monitoreo_catalogo.png",
        "03. Monitoreo de actividad pública",
        "El módulo muestra rankings de datasets y de dependencias según visualizaciones y descargas. Las barras comparan magnitudes y permiten detectar rápidamente qué publicaciones concentran interés o reutilización.",
        "La información de actividad no representa rendimiento del servidor: refleja los contadores publicados por Socrata. El frontend actualiza la consulta cada 45 segundos y muestra la hora de corte.",
    )
    add_figure(
        document,
        "04_ficha_dataset_salud.png",
        "04. Ficha informativa de una fuente",
        "La ficha del dataset de incidencia epidemiológica presenta ID, fechas de publicación/actualización, entidad responsable, sector, cobertura, licencia, tags y explicación de cómo explorar la base. Es la capa que enlaza los indicadores con su contexto de procedencia.",
        "La ficha debe ser el punto de control antes de interpretar una visualización, porque allí se muestran responsable, cobertura y licencia propios de cada fuente.",
    )
    add_figure(
        document,
        "05_dashboard_analitico.png",
        "05. Dashboard analítico",
        "Se muestra el cruce de la dimensión municipal con la medida Cantidad. Las barras ordenan entidades, y la dona presenta su participación relativa sobre el total visible. Este módulo se alimenta de la fila pública seleccionada y permite variar la dimensión y medida cuando el dataset lo admite.",
        "No todos los datasets ofrecen la misma forma de análisis: el frontend identifica campos disponibles y aplica configuración curada o sugerencias automáticas para adaptar el tablero a la estructura de cada fuente.",
    )
    add_figure(
        document,
        "06_mapa_territorial.png",
        "06. Croquis territorial de Risaralda",
        "El mapa coroplético colorea municipios según el indicador activo y se acompaña de una tabla con municipio, cantidad y filas base. Los controles de zoom y el emparejamiento con el GeoJSON permiten una lectura territorial que complementa los gráficos agregados.",
        "Cuando hay coordenadas confiables se ubican puntos; cuando son ambiguas, el sistema puede consultar Nominatim con restricciones a Colombia y Risaralda, dejando registro en caché para reducir consultas posteriores.",
    )
    add_figure(
        document,
        "07_descargas_excel.png",
        "07. Descargas y actividad del dataset",
        "La vista de descargas reúne el estado vivo del dataset, su posición relativa en vistas y descargas, el total de filas y dos acciones: descargar base completa en Excel o descargar visualizaciones y descargas en Excel.",
        "La salida no es una simple copia tabular: los libros generados incluyen resumen, datos, definición de campos, links y, en el reporte de actividad, una hoja de historial que facilita auditoría y seguimiento.",
    )
    document.add_page_break()


def add_operation(document: Document) -> None:
    add_band(document, "07 · Operación", "Cómo iniciar y verificar el sistema", "Guía práctica para Windows y operación local")
    add_heading(document, "Requisitos previos", level=1)
    add_bullets(
        document,
        [
            "Windows con Python y un entorno virtual disponible. El proyecto contiene `.venv` y `venv`; se recomienda usar `.venv` de forma explícita.",
            "Conectividad a Internet para obtener filas, metadata, métricas Socrata y geocodificación cuando se requiera.",
            "Dependencias declaradas en `requirements.txt`: FastAPI, Uvicorn, HTTPX, Pydantic Settings, Pytest y OpenPyXL.",
            "Acceso opcional a un token Socrata para habilitar el endpoint de query v3 y reducir restricciones de la fuente cuando corresponda.",
        ],
    )
    add_heading(document, "Primera instalación", level=1)
    add_code_block(
        document,
        "Set-Location 'C:\\Users\\daniel.callejas\\Downloads\\mis proyectos\\datos_abiertos\\DatosAbiertos'\n"
        ".\\.venv\\Scripts\\Activate.ps1\n"
        "pip install -r requirements.txt\n"
        "Copy-Item .env.example .env",
    )
    add_body(
        document,
        "Después de copiar el archivo, editar `.env` solo si se requiere cambiar dominio, dataset predeterminado, límites o token. El proyecto tiene valores por defecto para `https://www.datos.gov.co`, el dataset `qpck-vajt`, límite 100 y máximo 5000.",
    )
    add_data_table(
        document,
        ["Variable", "Valor de ejemplo", "Efecto"],
        [
            ["`SOCRATA_DOMAIN`", "`https://www.datos.gov.co`", "Dominio de la fuente Socrata."],
            ["`SOCRATA_DATASET_ID`", "`qpck-vajt`", "Fuente por defecto para rutas legacy."],
            ["`SOCRATA_APP_TOKEN`", "Vacío / secreto administrado", "Necesario para `/api/dataset/query`; nunca debe quedar en código o repositorio."],
            ["`SOCRATA_DEFAULT_LIMIT`", "`100`", "Tamaño por defecto de lectura de filas."],
            ["`SOCRATA_MAX_LIMIT`", "`5000`", "Límite máximo permitido por petición y lote de paginación."],
            ["`APP_HOST`, `APP_PORT`, `APP_RELOAD`", "`0.0.0.0`, `8000`, `false`", "Host, puerto y recarga del servidor de desarrollo."],
        ],
        [1.75, 2.0, 3.2],
    )
    add_heading(document, "Inicio recomendado", level=1)
    add_code_block(
        document,
        "Set-Location 'C:\\Users\\daniel.callejas\\Downloads\\mis proyectos\\datos_abiertos\\DatosAbiertos'\n"
        "$env:APP_RELOAD = 'false'\n"
        "& '.\\.venv\\Scripts\\python.exe' main.py",
    )
    add_body(
        document,
        "El lanzador busca el puerto solicitado y, si está ocupado, intenta alternativas consecutivas. Al iniciar correctamente imprime las URL locales y, cuando está disponible, una dirección de red local. Para desarrollo con recarga se puede usar `APP_RELOAD=true` o `uvicorn app.main:app --reload`.",
    )
    add_heading(document, "Validación mínima", level=1)
    add_code_block(
        document,
        "Invoke-WebRequest -UseBasicParsing 'http://127.0.0.1:8000/health' | Select-Object -ExpandProperty Content\n"
        ".\\.venv\\Scripts\\python.exe -m pytest",
    )
    add_callout(
        document,
        "Resultado comprobado durante esta documentación",
        "El endpoint `/health` respondió `{" + '"status":"ok","dataset_id":"qpck-vajt"' + "}` y la interfaz quedó disponible en `http://10.1.5.46:8000/` desde la red local del equipo. La dirección LAN puede cambiar según la red; siempre debe usarse la URL que imprima el arranque.",
    )
    document.add_page_break()


def add_maintenance(document: Document) -> None:
    add_band(document, "08 · Gobierno técnico", "Mantenimiento, seguridad y límites", "Criterios para sostener una publicación institucional confiable")
    add_heading(document, "Actualizar el catálogo", level=1)
    add_body(
        document,
        "Los datasets auto-descubiertos dependen de archivos de caché. El script `scripts/refresh_catalog.py` permite completar entradas faltantes, reconstruir el catálogo o limitar la actualización a IDs específicos. La ejecución incorpora espaciamiento entre solicitudes para respetar la fuente externa.",
    )
    add_code_block(
        document,
        ".\\.venv\\Scripts\\python.exe scripts\\refresh_catalog.py\n"
        ".\\.venv\\Scripts\\python.exe scripts\\refresh_catalog.py --force\n"
        ".\\.venv\\Scripts\\python.exe scripts\\refresh_catalog.py --ids gz5n-asgw qpck-vajt",
    )
    add_heading(document, "Rutina operativa sugerida", level=1)
    add_numbered_steps(
        document,
        [
            ("Antes de publicar", "Revisar que `.env` no contenga secretos en repositorios, que el GeoJSON sea el autorizado y que la conectividad con Socrata esté disponible."),
            ("Durante la actualización", "Ejecutar refresh del catálogo cuando se agreguen fuentes o cambie la metadata; revisar los errores por dataset sin asumir que una falla parcial invalida todo el catálogo."),
            ("Después de actualizar", "Abrir Inicio, Catálogo, una ficha, Dashboard, Mapa y Descargas; comprobar `/health` y ejecutar Pytest cuando se modifique código."),
            ("Antes de difundir un análisis", "Confirmar en la ficha la fecha de corte, entidad publicadora, cobertura, campos usados y licencia del dataset concreto."),
            ("Ante datos sensibles", "No ampliar visualizaciones ni exportaciones con información personal sin una revisión de protección de datos, finalidad y reglas institucionales aplicables."),
        ],
    )
    add_heading(document, "Seguridad y protección de datos", level=1)
    add_data_table(
        document,
        ["Hallazgo verificable", "Implicación", "Recomendación institucional"],
        [
            ["El token de Socrata se lee desde variables de entorno y no está escrito en el código.", "Evita exponer la credencial en el frontend o en commits.", "Gestionarlo como secreto del entorno y rotarlo de acuerdo con la política TIC."],
            ["Las rutas revisadas no implementan autenticación de usuarios dentro de FastAPI.", "Es coherente con una consulta pública, pero no basta para datasets restringidos.", "Si se publican recursos no públicos, proteger el acceso con la capa institucional correspondiente antes de exponerlos."],
            ["La plataforma consulta fuentes externas vivas.", "Disponibilidad, latencia y contenido pueden variar fuera del control de RISDATA.", "Monitorear conectividad, timeout, errores de proveedor y fecha de actualización del origen."],
            ["Las licencias se leen desde metadata por dataset.", "No se debe asumir una misma licencia para todas las bases.", "Mostrar y respetar siempre la licencia y atribución de la fuente concreta."],
        ],
        [2.0, 2.2, 2.75],
    )
    add_heading(document, "Límites que deben comunicarse", level=1)
    add_bullets(
        document,
        [
            "El catálogo, las filas, las métricas y las fechas pueden cambiar sin que el código de RISDATA se modifique, porque provienen de servicios externos y cachés actualizables.",
            "La calidad semántica de cada dato depende de su fuente publicadora; RISDATA ofrece visualización y trazabilidad, no una certificación nueva sobre la exactitud del registro original.",
            "El endpoint query v3 exige un token Socrata. Sin él, las consultas públicas de filas y metadata siguen funcionando, pero esa ruta responde de forma controlada con 401.",
            "La geocodificación es una ayuda de visualización; una dirección ambigua o ausente puede no resolverse y no debe interpretarse como ubicación oficial validada.",
        ],
    )
    add_callout(
        document,
        "Cierre operativo",
        "RISDATA está bien posicionado como capa de transparencia y consulta territorial. Su sostenibilidad depende de mantener actualizado el catálogo, gestionar las credenciales fuera del código, validar las fuentes antes de difundir resultados y conservar una capa de despliegue acorde con el carácter público o restringido de cada recurso.",
        accent=BLUE,
        background=PALE_BLUE,
    )
    document.add_page_break()


def add_final_page(document: Document) -> None:
    add_band(document, "Cierre", "Ficha de entrega", "Resumen de activos generados y referencias de consulta")
    add_heading(document, "Entregables incluidos", level=1)
    add_data_table(
        document,
        ["Activo", "Ubicación", "Contenido"],
        [
            ["Dossier Word", "`evidencias/documentacion/Documentacion_Tecnico_Funcional_RISDATA.docx`", "Documento editable con arquitectura, operación, fuentes, controles y figuras."],
            ["Capturas funcionales", "`evidencias/capturas/documentacion/`", "Siete evidencias PNG tomadas desde la ejecución local."],
            ["Generador reproducible", "`scripts/generate_risdata_documentation.py`", "Fuente que permite actualizar el Word cuando cambie la evidencia."],
        ],
        [1.45, 3.25, 2.25],
    )
    add_heading(document, "Referencias técnicas de consulta", level=1)
    references = [
        ("Portal colombiano de datos abiertos", "https://www.datos.gov.co"),
        ("Especificación Socrata SODA", "https://dev.socrata.com"),
        ("Nominatim / OpenStreetMap", "https://nominatim.openstreetmap.org"),
    ]
    for label, url in references:
        paragraph = document.add_paragraph(style="List Bullet")
        paragraph.paragraph_format.space_after = Pt(3)
        label_run = paragraph.add_run(f"{label}: ")
        set_font(label_run, size=9.1, color=INK, bold=True)
        add_hyperlink(paragraph, url, url)

    add_heading(document, "Nota para actualización futura", level=1)
    add_body(
        document,
        "Cuando se actualicen las capturas, la versión del sistema o los datos de operación, ejecutar el generador nuevamente. La estructura del dossier separa los hechos verificables del código de las métricas de sesión, por lo que la actualización puede hacerse sin reescribir el relato técnico completo.",
    )
    closing = document.add_paragraph()
    closing.alignment = WD_ALIGN_PARAGRAPH.CENTER
    closing.paragraph_format.space_before = Pt(24)
    closing_run = closing.add_run("RISDATA · Datos abiertos que se pueden consultar, entender y reutilizar.")
    set_font(closing_run, name="Aptos Display", size=13, color=NAVY, bold=True)


def build_document() -> Path:
    if not LOGO_PATH.exists():
        raise FileNotFoundError(f"No se encontró el escudo institucional: {LOGO_PATH}")
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    document = Document()
    configure_document(document)
    add_cover(document)
    add_document_control(document)
    add_purpose(document)
    add_construction(document)
    add_architecture(document)
    add_data_sources(document)
    add_capabilities(document)
    add_evidence(document)
    add_operation(document)
    add_maintenance(document)
    add_final_page(document)
    document.save(OUTPUT_FILE)
    return OUTPUT_FILE


if __name__ == "__main__":
    output = build_document()
    print(f"Documento generado: {output}")