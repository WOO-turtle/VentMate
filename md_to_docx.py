"""Convert VentMate_Seed_IR_Memo.md to a styled .docx file."""

import re
from pathlib import Path
from docx import Document
from docx.shared import Pt, Cm, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

SRC = Path(__file__).parent / "VentMate_Seed_IR_Memo.md"
DST = Path(__file__).parent / "VentMate_Seed_IR_Memo.docx"

FONT = "맑은 고딕"
FONT_LATIN = "Arial"


def set_run_font(run, name=FONT, latin=FONT_LATIN, size_pt=None, bold=None, italic=None, color=None):
    run.font.name = latin
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    rfonts.set(qn("w:eastAsia"), name)
    rfonts.set(qn("w:ascii"), latin)
    rfonts.set(qn("w:hAnsi"), latin)
    rfonts.set(qn("w:cs"), latin)
    if size_pt is not None:
        run.font.size = Pt(size_pt)
    if bold is not None:
        run.font.bold = bold
    if italic is not None:
        run.font.italic = italic
    if color is not None:
        run.font.color.rgb = RGBColor(*color)


def set_cell_shading(cell, hex_color):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_color)
    tc_pr.append(shd)


def set_cell_borders(cell, color="BFBFBF", size="4"):
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_borders = OxmlElement("w:tcBorders")
    for edge in ("top", "left", "bottom", "right"):
        b = OxmlElement(f"w:{edge}")
        b.set(qn("w:val"), "single")
        b.set(qn("w:sz"), size)
        b.set(qn("w:space"), "0")
        b.set(qn("w:color"), color)
        tc_borders.append(b)
    tc_pr.append(tc_borders)


def add_hr(doc):
    p = doc.add_paragraph()
    p_pr = p._p.get_or_add_pPr()
    p_bdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "6")
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), "999999")
    p_bdr.append(bottom)
    p_pr.append(p_bdr)


# Inline formatting parser: handles **bold**, *italic*, `code`, with emoji passthrough.
INLINE_RE = re.compile(r"(\*\*[^*]+\*\*|\*[^*]+\*|`[^`]+`)")


def add_inline_runs(paragraph, text, *, base_size=11, base_bold=False, base_italic=False, color=None):
    parts = INLINE_RE.split(text)
    for part in parts:
        if not part:
            continue
        if part.startswith("**") and part.endswith("**"):
            run = paragraph.add_run(part[2:-2])
            set_run_font(run, size_pt=base_size, bold=True, italic=base_italic, color=color)
        elif part.startswith("*") and part.endswith("*") and len(part) >= 2:
            run = paragraph.add_run(part[1:-1])
            set_run_font(run, size_pt=base_size, bold=base_bold, italic=True, color=color)
        elif part.startswith("`") and part.endswith("`"):
            run = paragraph.add_run(part[1:-1])
            set_run_font(run, name="Consolas", latin="Consolas", size_pt=base_size - 1, bold=base_bold, italic=base_italic, color=(80, 80, 80))
        else:
            run = paragraph.add_run(part)
            set_run_font(run, size_pt=base_size, bold=base_bold, italic=base_italic, color=color)


def add_heading(doc, text, level):
    sizes = {1: 22, 2: 16, 3: 13, 4: 12}
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(14 if level == 1 else 12)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.keep_with_next = True
    add_inline_runs(p, text, base_size=sizes.get(level, 12), base_bold=True, color=(0x1F, 0x36, 0x5D) if level <= 2 else (0x2E, 0x4D, 0x7C))


def add_paragraph(doc, text, *, italic=False):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.line_spacing = 1.5
    add_inline_runs(p, text, base_size=11, base_italic=italic)
    return p


def add_blockquote(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Cm(0.6)
    p.paragraph_format.space_after = Pt(8)
    p.paragraph_format.line_spacing = 1.4
    p_pr = p._p.get_or_add_pPr()
    p_bdr = OxmlElement("w:pBdr")
    left = OxmlElement("w:left")
    left.set(qn("w:val"), "single")
    left.set(qn("w:sz"), "18")
    left.set(qn("w:space"), "8")
    left.set(qn("w:color"), "1F365D")
    p_bdr.append(left)
    p_pr.append(p_bdr)
    add_inline_runs(p, text, base_size=11, base_italic=True, color=(0x40, 0x40, 0x40))


def add_bullet(doc, text, level=0):
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.left_indent = Cm(0.75 + level * 0.6)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.line_spacing = 1.4
    add_inline_runs(p, text, base_size=11)


def add_code_block(doc, lines):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.left_indent = Cm(0.4)
    # Light gray background via shading on the paragraph
    p_pr = p._p.get_or_add_pPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), "F4F4F4")
    p_pr.append(shd)
    for i, line in enumerate(lines):
        if i > 0:
            p.add_run().add_break()
        run = p.add_run(line if line else " ")
        set_run_font(run, name="Consolas", latin="Consolas", size_pt=9, color=(50, 50, 50))


def add_table(doc, header_cells, rows):
    n_cols = len(header_cells)
    table = doc.add_table(rows=1 + len(rows), cols=n_cols)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = True

    # Header
    hdr_cells = table.rows[0].cells
    for i, h in enumerate(header_cells):
        cell = hdr_cells[i]
        cell.text = ""
        p = cell.paragraphs[0]
        p.paragraph_format.space_after = Pt(0)
        add_inline_runs(p, h.strip(), base_size=10.5, base_bold=True, color=(0xFF, 0xFF, 0xFF))
        set_cell_shading(cell, "1F365D")
        set_cell_borders(cell, color="1F365D", size="4")
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    # Body
    for r, row in enumerate(rows):
        cells = table.rows[1 + r].cells
        for i in range(n_cols):
            text = row[i].strip() if i < len(row) else ""
            cell = cells[i]
            cell.text = ""
            p = cell.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            add_inline_runs(p, text, base_size=10.5)
            set_cell_borders(cell, color="BFBFBF", size="4")
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            if r % 2 == 1:
                set_cell_shading(cell, "F7F9FC")


def parse_table_block(lines):
    """Given a list of markdown table lines, return (headers, rows)."""
    header_line = lines[0]
    headers = [c.strip() for c in header_line.strip().strip("|").split("|")]
    rows = []
    for line in lines[2:]:  # skip separator
        if not line.strip():
            continue
        cells = [c.strip() for c in line.strip().strip("|").split("|")]
        # pad/truncate to header length
        if len(cells) < len(headers):
            cells += [""] * (len(headers) - len(cells))
        elif len(cells) > len(headers):
            cells = cells[: len(headers)]
        rows.append(cells)
    return headers, rows


def is_table_separator(line):
    s = line.strip()
    if not s.startswith("|"):
        return False
    inside = s.strip("|")
    return all(re.match(r"^\s*:?-+:?\s*$", c) for c in inside.split("|"))


def main():
    md = SRC.read_text(encoding="utf-8")
    lines = md.splitlines()

    doc = Document()

    # Page setup: A4, 1 inch margins
    section = doc.sections[0]
    section.page_height = Cm(29.7)
    section.page_width = Cm(21.0)
    section.left_margin = Inches(1)
    section.right_margin = Inches(1)
    section.top_margin = Inches(1)
    section.bottom_margin = Inches(1)

    # Default style font
    style = doc.styles["Normal"]
    style.font.name = FONT_LATIN
    style.font.size = Pt(11)
    rpr = style.element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    rfonts.set(qn("w:eastAsia"), FONT)
    rfonts.set(qn("w:ascii"), FONT_LATIN)
    rfonts.set(qn("w:hAnsi"), FONT_LATIN)

    i = 0
    while i < len(lines):
        line = lines[i]
        stripped = line.rstrip()

        # Empty line
        if not stripped.strip():
            i += 1
            continue

        # Horizontal rule
        if stripped.strip() == "---":
            add_hr(doc)
            i += 1
            continue

        # Headings
        m = re.match(r"^(#{1,6})\s+(.*)$", stripped)
        if m:
            level = len(m.group(1))
            text = m.group(2).strip()
            add_heading(doc, text, level)
            i += 1
            continue

        # Blockquote
        if stripped.lstrip().startswith(">"):
            text = stripped.lstrip()[1:].strip()
            add_blockquote(doc, text)
            i += 1
            continue

        # Code block (fenced)
        if stripped.lstrip().startswith("```"):
            i += 1
            block = []
            while i < len(lines) and not lines[i].lstrip().startswith("```"):
                block.append(lines[i])
                i += 1
            i += 1  # skip closing fence
            add_code_block(doc, block)
            continue

        # Table
        if stripped.lstrip().startswith("|") and i + 1 < len(lines) and is_table_separator(lines[i + 1]):
            tbl_lines = [stripped]
            j = i + 1
            tbl_lines.append(lines[j])  # separator
            j += 1
            while j < len(lines) and lines[j].lstrip().startswith("|"):
                tbl_lines.append(lines[j])
                j += 1
            headers, rows = parse_table_block(tbl_lines)
            add_table(doc, headers, rows)
            doc.add_paragraph().paragraph_format.space_after = Pt(2)
            i = j
            continue

        # Bullet
        m = re.match(r"^(\s*)-\s+(.*)$", stripped)
        if m:
            indent = len(m.group(1))
            level = indent // 2
            text = m.group(2).strip()
            add_bullet(doc, text, level=level)
            i += 1
            continue

        # Paragraph (collect until blank line)
        para_lines = [stripped]
        j = i + 1
        while j < len(lines) and lines[j].strip() and not re.match(r"^(#{1,6}\s|>|\||-\s|```|---$)", lines[j].lstrip()):
            para_lines.append(lines[j].rstrip())
            j += 1
        text = " ".join(para_lines)
        add_paragraph(doc, text)
        i = j

    doc.save(DST)
    print(f"Wrote {DST}")


if __name__ == "__main__":
    main()
