"""
Gera DOCX formal do index.html (TransformaLab) usando python-docx + BeautifulSoup.
Margens A4, capa SEBRAE, cabeçalho/rodapé, quebras de página por seção.
"""
from pathlib import Path
from bs4 import BeautifulSoup, Tag
from docx import Document
from docx.shared import Pt, Cm, Inches, RGBColor, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.section import WD_ORIENT
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml
import re

HTML_PATH = Path(__file__).parent / "index.html"
OUTPUT_DIR = Path(r"C:\Users\julio.albuquerque\Desktop\UPP\2026\Entregas Individuais - 2026\Entrega 03")
OUTPUT_PATH = OUTPUT_DIR / "Entrega 03. TransformaLab — Plano Nacional de Implementação 2027.docx"

AZUL_SEBRAE = RGBColor(0x2A, 0x4F, 0xDA)
ATLANTICO = RGBColor(0x0B, 0x25, 0x74)
BRANCO = RGBColor(0xFF, 0xFF, 0xFF)
CINZA_ESCURO = RGBColor(0x33, 0x33, 0x33)
CINZA_MEDIO = RGBColor(0x4A, 0x56, 0x68)
CINZA_CLARO = RGBColor(0x6B, 0x72, 0x80)
HEADER_BG = "2A4FDA"
ROW_ALT_BG = "F0F4FF"
TOTAL_ROW_BG = "E8ECF4"


def set_cell_shading(cell, color_hex):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{color_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_border(cell, **kwargs):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcBorders = tcPr.find(qn("w:tcBorders"))
    if tcBorders is None:
        tcBorders = parse_xml(f"<w:tcBorders {nsdecls('w')}/>")
        tcPr.append(tcBorders)
    for edge, val in kwargs.items():
        element = parse_xml(
            f'<w:{edge} {nsdecls("w")} w:val="{val.get("val", "single")}" '
            f'w:sz="{val.get("sz", "4")}" w:space="0" w:color="{val.get("color", "auto")}"/>'
        )
        existing = tcBorders.find(qn(f"w:{edge}"))
        if existing is not None:
            tcBorders.remove(existing)
        tcBorders.append(element)


def clean_text(el):
    if el is None:
        return ""
    text = el.get_text(separator=" ", strip=True)
    text = re.sub(r"\s+", " ", text)
    return text.strip()


def add_formatted_run(paragraph, text, bold=False, italic=False, size=None, color=None, font_name=None):
    run = paragraph.add_run(text)
    run.bold = bold
    run.italic = italic
    if size:
        run.font.size = Pt(size)
    if color:
        run.font.color.rgb = color
    if font_name:
        run.font.name = font_name
    return run


def add_heading_styled(doc, text, level=1):
    h = doc.add_heading(text, level=level)
    for run in h.runs:
        run.font.color.rgb = AZUL_SEBRAE if level <= 2 else ATLANTICO
    return h


def add_table_from_html(doc, table_el, is_total_row_class="total-row"):
    rows_el = table_el.find_all("tr")
    if not rows_el:
        return

    max_cols = 0
    parsed_rows = []
    for tr in rows_el:
        cells = tr.find_all(["th", "td"])
        row_data = []
        for cell in cells:
            colspan = int(cell.get("colspan", 1))
            text = clean_text(cell)
            is_header = cell.name == "th"
            is_bold = cell.find("strong") is not None or is_header
            row_data.append({
                "text": text,
                "colspan": colspan,
                "is_header": is_header,
                "is_bold": is_bold,
            })
        total_cols = sum(c["colspan"] for c in row_data)
        if total_cols > max_cols:
            max_cols = total_cols
        is_total = "total-row" in tr.get("class", []) or is_total_row_class in tr.get("class", [])
        parsed_rows.append({"cells": row_data, "is_total": is_total, "is_header_row": all(c["is_header"] for c in row_data)})

    if max_cols == 0:
        return

    tbl = doc.add_table(rows=0, cols=max_cols)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.style = "Table Grid"

    for row_idx, row_info in enumerate(parsed_rows):
        row = tbl.add_row()
        col_idx = 0
        for cell_data in row_info["cells"]:
            if col_idx >= max_cols:
                break
            cell = row.cells[col_idx]

            if cell_data["colspan"] > 1:
                end_col = min(col_idx + cell_data["colspan"] - 1, max_cols - 1)
                if end_col > col_idx:
                    cell.merge(row.cells[end_col])

            cell.text = ""
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            run = p.add_run(cell_data["text"])
            run.font.size = Pt(9)
            run.font.name = "Calibri"

            if row_info["is_header_row"]:
                run.bold = True
                run.font.color.rgb = BRANCO
                run.font.size = Pt(9)
                set_cell_shading(cell, HEADER_BG)
            elif row_info["is_total"]:
                run.bold = True
                run.font.color.rgb = ATLANTICO
                set_cell_shading(cell, TOTAL_ROW_BG)
            else:
                if cell_data["is_bold"]:
                    run.bold = True
                if row_idx % 2 == 0:
                    set_cell_shading(cell, ROW_ALT_BG)

            col_idx += cell_data["colspan"]

    for row in tbl.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                paragraph.paragraph_format.space_before = Pt(2)
                paragraph.paragraph_format.space_after = Pt(2)

    return tbl


def extract_list_items(el):
    items = []
    for li in el.find_all("li", recursive=False):
        text = clean_text(li)
        if text:
            items.append(text)
    return items


def add_highlight_box(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Cm(0.5)
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(6)
    pPr = p._p.get_or_add_pPr()
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="EBF0FF"/>')
    pPr.append(shading)
    borders = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'<w:left w:val="single" w:sz="12" w:space="4" w:color="{HEADER_BG}"/>'
        f"</w:pBdr>"
    )
    pPr.append(borders)
    run = p.add_run(text)
    run.font.size = Pt(10)
    run.font.color.rgb = CINZA_ESCURO


def add_card_content(doc, card_el, indent=False):
    title_el = card_el.find(class_="card-title")
    if title_el:
        title_text = clean_text(title_el)
        p = doc.add_paragraph()
        if indent:
            p.paragraph_format.left_indent = Cm(0.5)
        run = p.add_run(title_text)
        run.bold = True
        run.font.size = Pt(10)
        run.font.color.rgb = AZUL_SEBRAE

    for child in card_el.children:
        if not isinstance(child, Tag):
            continue
        if "card-title" in child.get("class", []):
            continue

        if "card-text" in child.get("class", []):
            ul = child.find("ul")
            ol = child.find("ol")
            if ul:
                items = extract_list_items(ul)
                for item in items:
                    p = doc.add_paragraph(item, style="List Bullet")
                    p.paragraph_format.space_before = Pt(1)
                    p.paragraph_format.space_after = Pt(1)
                    for run in p.runs:
                        run.font.size = Pt(9)
            elif ol:
                items = extract_list_items(ol)
                for item in items:
                    p = doc.add_paragraph(item, style="List Number")
                    p.paragraph_format.space_before = Pt(1)
                    p.paragraph_format.space_after = Pt(1)
                    for run in p.runs:
                        run.font.size = Pt(9)
            else:
                direct_text = clean_text(child)
                if direct_text:
                    p = doc.add_paragraph(direct_text)
                    p.paragraph_format.space_before = Pt(2)
                    p.paragraph_format.space_after = Pt(4)
                    for run in p.runs:
                        run.font.size = Pt(9)
                        run.font.color.rgb = CINZA_ESCURO

        elif "table-wrap" in child.get("class", []):
            table_el = child.find("table")
            if table_el:
                add_table_from_html(doc, table_el)
                doc.add_paragraph()

        elif child.find("table") and child.name == "div":
            table_el = child.find("table")
            if table_el:
                add_table_from_html(doc, table_el)
                doc.add_paragraph()


def process_section(doc, section_el, soup):
    header = section_el.find(class_="section-header")
    if header:
        num_el = header.find(class_="section-num")
        title_el = header.find(class_="section-title")
        sub_el = header.find(class_="section-subtitle")

        num_text = clean_text(num_el) if num_el else ""
        title_text = clean_text(title_el) if title_el else ""
        sub_text = clean_text(sub_el) if sub_el else ""

        full_title = f"{num_text}. {title_text}" if num_text and num_text.isdigit() else title_text
        h = add_heading_styled(doc, full_title, level=2)

        if sub_text:
            p = doc.add_paragraph()
            run = p.add_run(sub_text)
            run.font.size = Pt(10)
            run.font.color.rgb = CINZA_MEDIO
            run.italic = True

    child_classes = lambda el: el.get("class", [])

    for child in section_el.children:
        if not isinstance(child, Tag):
            continue

        cls = child_classes(child)

        if "section-header" in cls:
            continue

        if child.name == "h3":
            text = clean_text(child)
            if text:
                h3 = doc.add_heading(text, level=3)
                for run in h3.runs:
                    run.font.color.rgb = ATLANTICO

        elif "timeline" in cls:
            timeline_items = child.find_all(class_="timeline-item")
            for ti in timeline_items:
                card = ti.find(class_="card")
                if card:
                    title_el = card.find(class_="card-title")
                    tag_el = card.find(class_="tag")
                    title_text = clean_text(title_el) if title_el else ""
                    tag_text = clean_text(tag_el) if tag_el else ""

                    h3 = doc.add_heading(f"{title_text} — {tag_text}" if tag_text else title_text, level=3)
                    for run in h3.runs:
                        run.font.color.rgb = ATLANTICO

                    for sub in card.children:
                        if not isinstance(sub, Tag):
                            continue
                        if "card-title" in sub.get("class", []) or "tag" in sub.get("class", []):
                            continue
                        if sub.get("style", "").startswith("display: flex"):
                            continue

                        if "card-text" in sub.get("class", []):
                            ul = sub.find("ul")
                            if ul:
                                items = extract_list_items(ul)
                                for item in items:
                                    p = doc.add_paragraph(item, style="List Bullet")
                                    p.paragraph_format.space_before = Pt(1)
                                    p.paragraph_format.space_after = Pt(1)
                                    for run in p.runs:
                                        run.font.size = Pt(9)
                            else:
                                text = clean_text(sub)
                                if text:
                                    p = doc.add_paragraph(text)
                                    for r in p.runs:
                                        r.font.size = Pt(9)
                                        r.font.color.rgb = CINZA_ESCURO

                        elif "table-wrap" in sub.get("class", []):
                            tbl = sub.find("table")
                            if tbl:
                                add_table_from_html(doc, tbl)
                                doc.add_paragraph()

                        elif "highlight-box" in sub.get("class", []):
                            text = clean_text(sub)
                            if text:
                                add_highlight_box(doc, text)

        elif "milestones" in child.get("class", []):
            milestones = child.find_all(class_="milestone")
            for ms in milestones:
                date_el = ms.find(class_="milestone-date")
                label_el = ms.find(class_="milestone-label")
                tag_el = ms.find(class_="milestone-tag")
                date_text = clean_text(date_el)
                label_text = clean_text(label_el)
                tag_text = clean_text(tag_el)
                p = doc.add_paragraph()
                run = p.add_run(f"{date_text} — ")
                run.bold = True
                run.font.size = Pt(9)
                run2 = p.add_run(f"{label_text}")
                run2.font.size = Pt(9)
                if tag_text:
                    run3 = p.add_run(f" [{tag_text}]")
                    run3.font.size = Pt(9)
                    run3.font.color.rgb = CINZA_CLARO

        elif "okr-block" in child.get("class", []):
            obj = child.find(class_="okr-objective")
            if obj:
                p = doc.add_paragraph()
                run = p.add_run(clean_text(obj))
                run.bold = True
                run.font.size = Pt(10)
                run.font.color.rgb = AZUL_SEBRAE

            krs = child.find_all(class_="okr-kr")
            for kr in krs:
                tag = kr.find(class_="okr-kr-tag")
                tag_text = clean_text(tag) if tag else ""
                full = clean_text(kr)
                if tag_text and full.startswith(tag_text):
                    full = full[len(tag_text):].strip()
                p = doc.add_paragraph(style="List Bullet")
                if tag_text:
                    run = p.add_run(f"{tag_text}: ")
                    run.bold = True
                    run.font.size = Pt(9)
                run2 = p.add_run(full)
                run2.font.size = Pt(9)

        elif "highlight-box" in cls:
            text = clean_text(child)
            if text:
                add_highlight_box(doc, text)

        elif "flow" in cls:
            flow_boxes = child.find_all(class_="flow-box")
            if flow_boxes:
                texts = []
                for fb in flow_boxes:
                    t = clean_text(fb.find(class_="flow-box-title"))
                    s = clean_text(fb.find(class_="flow-box-sub"))
                    texts.append(f"{t} ({s})" if s else t)
                p = doc.add_paragraph()
                run = p.add_run(" \u2192 ".join(texts))
                run.bold = True
                run.font.size = Pt(10)
                run.font.color.rgb = AZUL_SEBRAE

        elif "ceremony-grid" in cls:
            cards = child.find_all(class_="ceremony-card")
            for card in cards:
                name = clean_text(card.find(class_="ceremony-name"))
                detail = clean_text(card.find(class_="ceremony-detail"))
                if name:
                    p = doc.add_paragraph()
                    run = p.add_run(f"{name}: ")
                    run.bold = True
                    run.font.size = Pt(9)
                    run2 = p.add_run(detail)
                    run2.font.size = Pt(9)
                    run2.font.color.rgb = CINZA_ESCURO

        elif "table-wrap" in cls:
            table_el = child.find("table")
            if table_el:
                add_table_from_html(doc, table_el)
                doc.add_paragraph()

        elif child.name == "details":
            summary = child.find("summary")
            content = child.find(class_="details-content")
            if summary:
                summary_text = clean_text(summary)
                p = doc.add_paragraph()
                run = p.add_run(summary_text)
                run.bold = True
                run.font.size = Pt(10)
                run.font.color.rgb = CINZA_ESCURO
            if content:
                for sub in content.children:
                    if not isinstance(sub, Tag):
                        continue
                    if sub.name == "p":
                        text = clean_text(sub)
                        if text:
                            p = doc.add_paragraph(text)
                            for r in p.runs:
                                r.font.size = Pt(9)
                                r.font.color.rgb = CINZA_ESCURO
                    elif sub.name == "ul":
                        items = extract_list_items(sub)
                        for item in items:
                            p = doc.add_paragraph(item, style="List Bullet")
                            p.paragraph_format.space_before = Pt(1)
                            p.paragraph_format.space_after = Pt(1)
                            for run in p.runs:
                                run.font.size = Pt(9)

        elif "card-grid" in " ".join(cls):
            cards = child.find_all(class_=lambda x: x and ("card" in x or "accent-card" in x), recursive=False)
            for card in cards:
                add_card_content(doc, card)

        elif "card" in cls:
            add_card_content(doc, child)

        elif child.name == "p":
            text = clean_text(child)
            if text:
                p = doc.add_paragraph(text)
                for run in p.runs:
                    run.font.size = Pt(9)
                    run.font.color.rgb = CINZA_ESCURO

        else:
            inner_cards = child.find_all(class_=lambda x: x and "card" in x, recursive=False)
            if inner_cards:
                for card in inner_cards:
                    add_card_content(doc, card)
            elif child.find("table"):
                table_el = child.find("table")
                add_table_from_html(doc, table_el)
                doc.add_paragraph()
            else:
                text = clean_text(child)
                if text and len(text) > 5:
                    ul = child.find("ul")
                    ol = child.find("ol")
                    if ul:
                        items = extract_list_items(ul)
                        for item in items:
                            p = doc.add_paragraph(item, style="List Bullet")
                            p.paragraph_format.space_before = Pt(1)
                            p.paragraph_format.space_after = Pt(1)
                            for r in p.runs:
                                r.font.size = Pt(9)
                    elif ol:
                        items = extract_list_items(ol)
                        for i, item in enumerate(items, 1):
                            p = doc.add_paragraph(item, style="List Number")
                            p.paragraph_format.space_before = Pt(1)
                            p.paragraph_format.space_after = Pt(1)
                            for r in p.runs:
                                r.font.size = Pt(9)


def build_cover(doc):
    section = doc.sections[0]
    section.page_height = Cm(29.7)
    section.page_width = Cm(21.0)
    section.top_margin = Cm(0)
    section.bottom_margin = Cm(0)
    section.left_margin = Cm(0)
    section.right_margin = Cm(0)

    for _ in range(6):
        doc.add_paragraph()

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("SEBRAE")
    run.font.size = Pt(28)
    run.font.color.rgb = AZUL_SEBRAE
    run.bold = True
    run.font.name = "Calibri"

    doc.add_paragraph()

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("Serviço de Apoio às Micro e\nPequenas Empresas")
    run.font.size = Pt(16)
    run.font.color.rgb = CINZA_MEDIO
    run.font.name = "Calibri"

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'<w:bottom w:val="single" w:sz="8" w:space="4" w:color="{HEADER_BG}"/>'
        f"</w:pBdr>"
    )
    pPr.append(pBdr)

    for _ in range(2):
        doc.add_paragraph()

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("Plano Nacional de\nImplementação\nTransformaLab 2027")
    run.font.size = Pt(28)
    run.font.color.rgb = ATLANTICO
    run.bold = True
    run.font.name = "Calibri"

    doc.add_paragraph()

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("Laboratórios de Políticas Públicas Sebrae")
    run.font.size = Pt(13)
    run.font.color.rgb = AZUL_SEBRAE
    run.font.name = "Calibri"

    for _ in range(4):
        doc.add_paragraph()

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("Unidade de Políticas Públicas · Dezembro 2026")
    run.font.size = Pt(11)
    run.font.color.rgb = CINZA_CLARO
    run.font.name = "Calibri"

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("USO INTERNO — SEBRAE NACIONAL")
    run.font.size = Pt(9)
    run.font.color.rgb = CINZA_CLARO
    run.bold = True

    doc.add_page_break()


def setup_header_footer(section):
    header = section.header
    header.is_linked_to_previous = False
    p = header.paragraphs[0] if header.paragraphs else header.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    run = p.add_run("TransformaLab — Laboratórios de Políticas Públicas Sebrae")
    run.font.size = Pt(8)
    run.font.color.rgb = AZUL_SEBRAE
    run.bold = True
    run.font.name = "Calibri"
    run2 = p.add_run("   |   Plano Nacional de Implementação 2027")
    run2.font.size = Pt(8)
    run2.font.color.rgb = CINZA_CLARO
    run2.font.name = "Calibri"

    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'<w:bottom w:val="single" w:sz="4" w:space="4" w:color="{HEADER_BG}"/>'
        f"</w:pBdr>"
    )
    pPr.append(pBdr)

    footer = section.footer
    footer.is_linked_to_previous = False
    p = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("USO INTERNO — SEBRAE NACIONAL")
    run.font.size = Pt(7)
    run.font.color.rgb = CINZA_CLARO
    run.bold = True
    run.font.name = "Calibri"
    run2 = p.add_run("   |   UPP · Sebrae Nacional · Dezembro 2026")
    run2.font.size = Pt(7)
    run2.font.color.rgb = CINZA_CLARO
    run2.font.name = "Calibri"


def build_toc_page(doc, soup):
    h = add_heading_styled(doc, "Sumário do Plano", level=1)

    parts = [
        ("Parte 1 — O que é o TransformaLab", [
            "01. Visão e Propósito",
            "02. Modelos de Laboratório",
            "03. Framework de Implantação",
        ]),
        ("Parte 2 — O que queremos", [
            "04. Objetivos Estratégicos (OKRs)",
            "11. Critérios de Sucesso",
            "12. Radar de Maturidade",
        ]),
        ("Parte 3 — Como vamos fazer", [
            "05. Hub TransformaLab",
            "06. Programa de Capacitação",
            "07. Arquitetura de Dados",
        ]),
        ("Parte 4 — Governança e Recursos", [
            "08. Governança da Rede",
            "09. Roadmap de Implementação",
            "10. Gestão de Riscos",
        ]),
        ("Parte 5 — Referências", [
            "13. Case — TransformaLab Maranhão",
            "14. Referências Internacionais",
        ]),
    ]

    for part_title, sections in parts:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(8)
        p.paragraph_format.space_after = Pt(2)
        run = p.add_run(part_title.upper())
        run.bold = True
        run.font.size = Pt(10)
        run.font.color.rgb = AZUL_SEBRAE

        for sec in sections:
            p = doc.add_paragraph(sec, style="List Bullet")
            p.paragraph_format.left_indent = Cm(1.5)
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(1)
            for r in p.runs:
                r.font.size = Pt(9)

    doc.add_page_break()


def build_fundacional(doc, soup):
    card = soup.find(string=re.compile("4 Perguntas Fundacionais"))
    if not card:
        return

    card_div = card.find_parent(class_="card")
    if not card_div:
        return

    h = add_heading_styled(doc, "4 Perguntas Fundacionais", level=2)

    desc = card_div.find(class_="card-text")
    if desc:
        p = doc.add_paragraph(clean_text(desc))
        for r in p.runs:
            r.font.size = Pt(10)
            r.font.color.rgb = CINZA_ESCURO

    accent_cards = card_div.find_all(class_="accent-card")
    for ac in accent_cards:
        title = clean_text(ac.find(class_="card-title"))
        text = clean_text(ac.find(class_="card-text"))
        p = doc.add_paragraph()
        run = p.add_run(f"{title}: ")
        run.bold = True
        run.font.size = Pt(10)
        run.font.color.rgb = AZUL_SEBRAE
        run2 = p.add_run(text)
        run2.font.size = Pt(9)
        run2.font.color.rgb = CINZA_ESCURO


def build_glossary(doc, soup):
    modal = soup.find(id="glossaryModal")
    if not modal:
        return

    doc.add_page_break()
    h = add_heading_styled(doc, "Glossário Completo", level=1)

    body = modal.find(class_="modal-body")
    if not body:
        return

    for child in body.children:
        if not isinstance(child, Tag):
            continue

        if "glossary-section-title" in child.get("class", []):
            section_title = clean_text(child)
            if section_title:
                h3 = doc.add_heading(section_title, level=3)
                for run in h3.runs:
                    run.font.color.rgb = ATLANTICO

        elif "glossary-item" in child.get("class", []):
            term_el = child.find(class_="glossary-term")
            def_el = child.find(class_="glossary-def")
            term_text = clean_text(term_el) if term_el else ""
            def_text = clean_text(def_el) if def_el else ""

            if term_text.endswith(":"):
                term_text = term_text[:-1].strip()

            if term_text:
                p = doc.add_paragraph()
                p.paragraph_format.space_before = Pt(2)
                p.paragraph_format.space_after = Pt(2)
                run = p.add_run(f"{term_text} — ")
                run.bold = True
                run.font.size = Pt(9)
                run.font.color.rgb = AZUL_SEBRAE
                run2 = p.add_run(def_text)
                run2.font.size = Pt(9)
                run2.font.color.rgb = CINZA_ESCURO


def build_stats_summary(doc, soup):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12)
    stats = [
        ("Modelos de Laboratório", "3 Tipologias · 6 Etapas Framework"),
        ("Capacitação", "4 Trilhas · 348h de Carga Horária"),
        ("Rede Nacional", "27 UFs Elegíveis · 1 Piloto Validado"),
        ("Hub TransformaLab", "4 Funções · 24 Módulos"),
    ]
    for label, value in stats:
        p = doc.add_paragraph()
        run = p.add_run(f"{label}: ")
        run.bold = True
        run.font.size = Pt(10)
        run.font.color.rgb = AZUL_SEBRAE
        run2 = p.add_run(value)
        run2.font.size = Pt(10)
        run2.font.color.rgb = CINZA_ESCURO


def main():
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    with open(HTML_PATH, "r", encoding="utf-8") as f:
        html = f.read()

    soup = BeautifulSoup(html, "lxml")

    doc = Document()

    style = doc.styles["Normal"]
    style.font.name = "Calibri"
    style.font.size = Pt(10)
    style.font.color.rgb = CINZA_ESCURO
    style.paragraph_format.space_after = Pt(4)
    style.paragraph_format.line_spacing = 1.15

    for level in range(1, 5):
        try:
            hs = doc.styles[f"Heading {level}"]
            hs.font.name = "Calibri"
            hs.font.color.rgb = AZUL_SEBRAE
        except KeyError:
            pass

    build_cover(doc)

    content_section = doc.add_section()
    content_section.page_height = Cm(29.7)
    content_section.page_width = Cm(21.0)
    content_section.top_margin = Cm(1.6)
    content_section.bottom_margin = Cm(2.0)
    content_section.left_margin = Cm(1.8)
    content_section.right_margin = Cm(1.8)

    setup_header_footer(content_section)

    build_stats_summary(doc, soup)
    build_toc_page(doc, soup)

    build_fundacional(doc, soup)

    sections_order = [
        ("marcos", False),
        ("visao", True),
        ("modelos", False),
        ("framework", True),
        ("okrs", False),
        ("hub", True),
        ("capacitacao", False),
        ("dados", True),
        ("governanca", False),
        ("roadmap", True),
        ("riscos", False),
        ("sucesso", True),
        ("maturidade", False),
        ("case-ma", True),
        ("referencias", False),
    ]

    part_markers = {
        "visao": "PARTE 1 — O QUE É O TRANSFORMALAB",
        "okrs": "PARTE 2 — O QUE QUEREMOS",
        "hub": "PARTE 3 — COMO VAMOS FAZER",
        "governanca": "PARTE 4 — GOVERNANÇA E RECURSOS",
        "case-ma": "PARTE 5 — REFERÊNCIAS",
    }

    for sec_id, page_break_before in sections_order:
        if page_break_before:
            doc.add_page_break()

        if sec_id in part_markers:
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(16)
            p.paragraph_format.space_after = Pt(12)
            run = p.add_run(part_markers[sec_id])
            run.bold = True
            run.font.size = Pt(14)
            run.font.color.rgb = AZUL_SEBRAE

        section_el = soup.find("section", id=sec_id)
        if section_el:
            process_section(doc, section_el, soup)

    build_glossary(doc, soup)

    doc.save(str(OUTPUT_PATH))

    total_paragraphs = len(doc.paragraphs)
    total_tables = len(doc.tables)
    print(f"DOCX gerado: {OUTPUT_PATH}")
    print(f"  Parágrafos: {total_paragraphs}")
    print(f"  Tabelas: {total_tables}")


if __name__ == "__main__":
    main()
