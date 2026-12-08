#!/usr/bin/env python3
"""Genera un informe editorial de curación de contenido SEO en formato Word (.docx).

Uso:
    python scripts/generar_informe_docx.py --input datos.json --output informe.docx
    cat datos.json | python scripts/generar_informe_docx.py --output informe.docx

Dependencia:
    pip install python-docx
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path
from typing import Any

try:
    from docx import Document
    from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.oxml.shared import OxmlElement as SharedOxmlElement
    from docx.shared import Cm, Pt, RGBColor
except ImportError:
    sys.stderr.write(
        "Error: falta la librería 'python-docx'. Instálala con: pip install python-docx\n"
    )
    sys.exit(1)

DARK_BLUE_HEX = "1B365D"
DARK_BLUE_RGB = RGBColor(0x1B, 0x36, 0x5D)
TEXT_RGB = RGBColor(0x1F, 0x29, 0x37)
MUTED_RGB = RGBColor(0x4B, 0x55, 0x63)
LINK_RGB = RGBColor(0x1D, 0x4E, 0xD8)
ALT_ROW_HEX = "F4F7FA"
BORDER_HEX = "CBD5E1"
FONT_NAME = "Calibri"

# A4 (21.0 x 29.7 cm) con márgenes de 2.0 cm -> ancho útil = 17.0 cm
PAGE_WIDTH_CM = 21.0
PAGE_HEIGHT_CM = 29.7
MARGIN_CM = 2.0
USABLE_WIDTH_CM = PAGE_WIDTH_CM - 2 * MARGIN_CM
COL1_WIDTH_CM = round(USABLE_WIDTH_CM * 0.40, 2)  # 6.80 cm
COL2_WIDTH_CM = round(USABLE_WIDTH_CM - COL1_WIDTH_CM, 2)  # 10.20 cm

# Patrón para parsear enlaces Markdown [texto](url) y negritas **texto**
INLINE_TOKEN_RE = re.compile(
    r"(\[([^\]]+)\]\((https?://[^\s)]+)\)|\*\*([^*]+)\*\*)"
)


def cm_to_dxa(cm: float) -> int:
    """Convierte centímetros a twips (dxa), unidad usada por OOXML."""
    return int(round(cm * 566.929133858))


def set_cell_shading(cell: Any, color_hex: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), color_hex)
    tc_pr.append(shd)


def set_cell_margins(
    cell: Any, top: int = 110, bottom: int = 110, left: int = 140, right: int = 140
) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_mar = OxmlElement("w:tcMar")
    for side, value in (
        ("top", top),
        ("bottom", bottom),
        ("left", left),
        ("right", right),
    ):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(value))
        node.set(qn("w:type"), "dxa")
        tc_mar.append(node)
    tc_pr.append(tc_mar)


def set_cell_width(cell: Any, width_cm: float) -> None:
    cell.width = Cm(width_cm)
    tc_pr = cell._tc.get_or_add_tcPr()
    for existing in tc_pr.findall(qn("w:tcW")):
        tc_pr.remove(existing)
    tc_w = OxmlElement("w:tcW")
    tc_w.set(qn("w:w"), str(cm_to_dxa(width_cm)))
    tc_w.set(qn("w:type"), "dxa")
    tc_pr.append(tc_w)


def set_table_borders(table: Any, color_hex: str = BORDER_HEX) -> None:
    tbl_pr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        element = OxmlElement(f"w:{edge}")
        element.set(qn("w:val"), "single")
        element.set(qn("w:sz"), "4")
        element.set(qn("w:space"), "0")
        element.set(qn("w:color"), color_hex)
        borders.append(element)
    tbl_pr.append(borders)


def configure_table_layout(table: Any) -> None:
    """Centra la tabla y fija su ancho total al espacio útil de la página."""
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False

    tbl_pr = table._tbl.tblPr

    for tag in ("w:tblW", "w:tblLayout"):
        for existing in tbl_pr.findall(qn(tag)):
            tbl_pr.remove(existing)

    tbl_w = OxmlElement("w:tblW")
    tbl_w.set(qn("w:w"), str(cm_to_dxa(USABLE_WIDTH_CM)))
    tbl_w.set(qn("w:type"), "dxa")
    tbl_pr.append(tbl_w)

    tbl_layout = OxmlElement("w:tblLayout")
    tbl_layout.set(qn("w:type"), "fixed")
    tbl_pr.append(tbl_layout)

    set_table_borders(table)


def set_row_repeat_header(row: Any) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    tr_pr.append(OxmlElement("w:tblHeader"))


def set_row_cant_split(row: Any) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    tr_pr.append(OxmlElement("w:cantSplit"))


def add_hyperlink(
    paragraph: Any,
    text: str,
    url: str,
    *,
    bold: bool = False,
    font_size_pt: float = 10.0,
) -> None:
    """Inserta un hipervínculo clicable nativo en un párrafo de Word."""
    part = paragraph.part
    r_id = part.relate_to(
        url,
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
        is_external=True,
    )

    hyperlink = SharedOxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)

    new_run = SharedOxmlElement("w:r")
    r_pr = SharedOxmlElement("w:rPr")

    r_fonts = SharedOxmlElement("w:rFonts")
    r_fonts.set(qn("w:ascii"), FONT_NAME)
    r_fonts.set(qn("w:hAnsi"), FONT_NAME)
    r_fonts.set(qn("w:cs"), FONT_NAME)
    r_pr.append(r_fonts)

    sz = SharedOxmlElement("w:sz")
    sz.set(qn("w:val"), str(int(font_size_pt * 2)))
    r_pr.append(sz)

    color = SharedOxmlElement("w:color")
    color.set(qn("w:val"), "1D4ED8")
    r_pr.append(color)

    underline = SharedOxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    r_pr.append(underline)

    if bold:
        r_pr.append(SharedOxmlElement("w:b"))

    new_run.append(r_pr)

    t = SharedOxmlElement("w:t")
    t.set(qn("xml:space"), "preserve")
    t.text = text
    new_run.append(t)

    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_formatted_runs(
    paragraph: Any,
    text: str,
    *,
    bold_default: bool = False,
    color: RGBColor = TEXT_RGB,
    font_size_pt: float = 10.0,
) -> None:
    """Renderiza texto plano, **negritas** y [enlaces](url) en un párrafo."""
    pos = 0
    for match in INLINE_TOKEN_RE.finditer(text):
        start, end = match.span()
        if start > pos:
            run = paragraph.add_run(text[pos:start])
            run.font.name = FONT_NAME
            run.font.size = Pt(font_size_pt)
            run.font.bold = bold_default
            run.font.color.rgb = color

        link_label = match.group(2)
        link_url = match.group(3)
        bold_text = match.group(4)

        if link_label and link_url:
            add_hyperlink(
                paragraph,
                link_label,
                link_url,
                bold=bold_default,
                font_size_pt=font_size_pt,
            )
        elif bold_text is not None:
            run = paragraph.add_run(bold_text)
            run.font.name = FONT_NAME
            run.font.size = Pt(font_size_pt)
            run.font.bold = True
            run.font.color.rgb = color

        pos = end

    if pos < len(text):
        run = paragraph.add_run(text[pos:])
        run.font.name = FONT_NAME
        run.font.size = Pt(font_size_pt)
        run.font.bold = bold_default
        run.font.color.rgb = color


def write_cell_content(
    cell: Any,
    content: str,
    *,
    bold_default: bool = False,
    color: RGBColor = TEXT_RGB,
    font_size_pt: float = 10.0,
) -> None:
    """Escribe contenido multilínea en una celda respetando párrafos y viñetas."""
    lines = [line.rstrip() for line in str(content).splitlines()]
    if not lines:
        lines = [""]

    first = True
    for raw_line in lines:
        line = raw_line.strip()
        if not line and not first:
            continue
        p = cell.paragraphs[0] if first else cell.add_paragraph()
        first = False
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.line_spacing = 1.15

        if line.startswith("- ") or line.startswith("* "):
            p.paragraph_format.left_indent = Cm(0.35)
            p.paragraph_format.first_line_indent = Cm(-0.2)
            bullet_run = p.add_run("• ")
            bullet_run.font.name = FONT_NAME
            bullet_run.font.size = Pt(font_size_pt)
            bullet_run.font.bold = True
            bullet_run.font.color.rgb = DARK_BLUE_RGB
            add_formatted_runs(
                p,
                line[2:].strip(),
                bold_default=bold_default,
                color=color,
                font_size_pt=font_size_pt,
            )
        else:
            add_formatted_runs(
                p,
                line,
                bold_default=bold_default,
                color=color,
                font_size_pt=font_size_pt,
            )


def add_section_heading(doc: Document, title: str) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(14)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.keep_with_next = True
    run = p.add_run(title)
    run.font.name = FONT_NAME
    run.font.size = Pt(12.5)
    run.font.bold = True
    run.font.color.rgb = DARK_BLUE_RGB


def add_two_column_table(
    doc: Document,
    headers: tuple[str, str],
    rows: list[tuple[str, str]],
) -> None:
    table = doc.add_table(rows=1, cols=2)
    configure_table_layout(table)

    # Cabecera
    hdr_row = table.rows[0]
    set_row_repeat_header(hdr_row)
    set_row_cant_split(hdr_row)
    for idx, (label, width_cm) in enumerate(
        zip(headers, (COL1_WIDTH_CM, COL2_WIDTH_CM))
    ):
        cell = hdr_row.cells[idx]
        set_cell_width(cell, width_cm)
        set_cell_shading(cell, DARK_BLUE_HEX)
        set_cell_margins(cell, top=120, bottom=120, left=140, right=140)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        run = p.add_run(label)
        run.font.name = FONT_NAME
        run.font.size = Pt(10.5)
        run.font.bold = True
        run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    # Filas de contenido
    for row_idx, (col1_text, col2_text) in enumerate(rows):
        row = table.add_row()
        set_row_cant_split(row)
        is_alt = row_idx % 2 == 1
        for col_idx, (text, width_cm) in enumerate(
            zip((col1_text, col2_text), (COL1_WIDTH_CM, COL2_WIDTH_CM))
        ):
            cell = row.cells[col_idx]
            set_cell_width(cell, width_cm)
            if is_alt:
                set_cell_shading(cell, ALT_ROW_HEX)
            set_cell_margins(cell)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.TOP
            write_cell_content(
                cell,
                text,
                bold_default=(col_idx == 0),
                color=DARK_BLUE_RGB if col_idx == 0 else TEXT_RGB,
                font_size_pt=10.0,
            )


def build_report(data: dict[str, Any], output_path: Path) -> None:
    doc = Document()

    # Configurar página A4 y márgenes
    section = doc.sections[0]
    section.page_width = Cm(PAGE_WIDTH_CM)
    section.page_height = Cm(PAGE_HEIGHT_CM)
    section.top_margin = Cm(MARGIN_CM)
    section.bottom_margin = Cm(MARGIN_CM)
    section.left_margin = Cm(MARGIN_CM)
    section.right_margin = Cm(MARGIN_CM)

    # Estilo normal base
    normal_style = doc.styles["Normal"]
    normal_style.font.name = FONT_NAME
    normal_style.font.size = Pt(10.0)
    normal_style.font.color.rgb = TEXT_RGB

    # Etiquetas traducibles con valores por defecto en español
    labels = data.get("labels", {})
    title_prefix = labels.get("title_prefix", "Cambios para el artículo")
    market_label = labels.get("market_label", "Mercado")
    review_label = labels.get("review_label", "Revisión")
    published_label = labels.get("published_label", "Artículo publicado")
    no_url_label = labels.get("no_url_label", "Texto facilitado (sin URL)")

    block1_title = labels.get("block1_title", "Bloque 1. Cambios por sección")
    block1_col1 = labels.get("block1_col1", "Sección del artículo")
    block1_col2 = labels.get("block1_col2", "Cambio solicitado")

    block2_title = labels.get(
        "block2_title", "Bloque 2. Propuesta de ampliación del contenido"
    )
    block2_col1 = labels.get("block2_col1", "Nueva sección propuesta")
    block2_col2 = labels.get("block2_col2", "Contenido que se debe desarrollar")

    # Título principal
    article_title = str(data.get("article_title", "")).strip()
    report_title = (
        str(data.get("report_title")).strip()
        if data.get("report_title")
        else f"{title_prefix} {article_title}".strip()
    )
    title_p = doc.add_paragraph()
    title_p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    title_p.paragraph_format.space_before = Pt(0)
    title_p.paragraph_format.space_after = Pt(4)
    title_run = title_p.add_run(report_title)
    title_run.font.name = FONT_NAME
    title_run.font.size = Pt(16.0)
    title_run.font.bold = True
    title_run.font.color.rgb = DARK_BLUE_RGB

    # Línea de contexto
    market = str(data.get("market", "No definido")).strip() or "No definido"
    review_date = str(data.get("review_date", "")).strip()
    url = str(data.get("url", "") or "").strip()

    meta_p = doc.add_paragraph()
    meta_p.paragraph_format.space_before = Pt(0)
    meta_p.paragraph_format.space_after = Pt(10)

    parts = [f"{market_label}: {market}"]
    if review_date:
        parts.append(f"{review_label}: {review_date}")
    meta_prefix = " · ".join(parts) + " · "

    meta_run = meta_p.add_run(meta_prefix)
    meta_run.font.name = FONT_NAME
    meta_run.font.size = Pt(9.5)
    meta_run.font.color.rgb = MUTED_RGB

    if url:
        add_hyperlink(meta_p, published_label, url, font_size_pt=9.5)
    else:
        no_url_run = meta_p.add_run(no_url_label)
        no_url_run.font.name = FONT_NAME
        no_url_run.font.size = Pt(9.5)
        no_url_run.font.color.rgb = MUTED_RGB

    # Bloque 1: Cambios por sección
    add_section_heading(doc, block1_title)
    raw_block1 = data.get("block1_changes", [])
    block1_rows = [
        (str(item.get("section", "")).strip(), str(item.get("change", "")).strip())
        for item in raw_block1
    ]
    if not block1_rows:
        block1_rows = [
            (
                labels.get("no_changes_section", "Sin cambios"),
                labels.get(
                    "no_changes_detail",
                    "No se requieren modificaciones editoriales en las secciones existentes.",
                ),
            )
        ]
    add_two_column_table(doc, (block1_col1, block1_col2), block1_rows)

    # Bloque 2: Propuesta de ampliación del contenido (máximo 3 filas)
    add_section_heading(doc, block2_title)
    raw_block2 = data.get("block2_expansions", [])
    if len(raw_block2) > 3:
        sys.stderr.write(
            "Aviso: el Bloque 2 supera el máximo de 3 propuestas; se conservarán solo las 3 primeras.\n"
        )
        raw_block2 = raw_block2[:3]

    block2_rows = [
        (str(item.get("section", "")).strip(), str(item.get("content", "")).strip())
        for item in raw_block2
    ]
    if not block2_rows:
        block2_rows = [
            (
                labels.get("no_expansions_section", "Sin ampliaciones necesarias"),
                labels.get(
                    "no_expansions_detail",
                    "El artículo cubre de forma adecuada la intención de búsqueda actual y no requiere nuevas secciones.",
                ),
            )
        ]
    add_two_column_table(doc, (block2_col1, block2_col2), block2_rows)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_path))


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Genera un informe Word (.docx) de curación de contenido SEO."
    )
    parser.add_argument(
        "--input",
        "-i",
        type=Path,
        help="Ruta al archivo JSON con los datos del informe (si se omite, lee de stdin).",
    )
    parser.add_argument(
        "--output",
        "-o",
        type=Path,
        required=True,
        help="Ruta del archivo .docx de salida.",
    )
    args = parser.parse_args()

    if args.input:
        raw_text = args.input.read_text(encoding="utf-8-sig")
    else:
        raw_text = sys.stdin.read().lstrip("\ufeff")

    data = json.loads(raw_text)
    build_report(data, args.output)
    print(f"Informe generado correctamente: {args.output}")


if __name__ == "__main__":
    main()
