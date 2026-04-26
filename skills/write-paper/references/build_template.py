#!/usr/bin/env python3
"""
Manuscript DOCX build script — python-docx fallback for /write-paper Step 7.6.

Usage:
    python build_template.py [--manuscript PATH] [--figures-dir PATH] \
                             [--tables-dir PATH] [--output PATH]

Defaults (relative to CWD):
    --manuscript  manuscript/manuscript.md
    --figures-dir analysis/figures
    --tables-dir  analysis/tables
    --output      manuscript/manuscript_final.docx

Reads _figure_manifest.md from <figures-dir>/_figure_manifest.md to resolve
figure paths. Inserts CSV tables from <tables-dir>/*.csv at their first
markdown reference in the manuscript.

Requires: python-docx, Pillow
    pip install python-docx Pillow
"""

import argparse
import csv
import re
import sys
from pathlib import Path

try:
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    from docx.shared import Inches, Pt, RGBColor
    from docx.enum.section import WD_SECTION
except ImportError:
    sys.exit("python-docx not found. Run: pip install python-docx Pillow")


FONT_NAME = "Times New Roman"
FONT_SIZE_BODY = 12
FONT_SIZE_HEADING1 = 14
FONT_SIZE_HEADING2 = 12
LINE_SPACING = 2.0  # double spacing multiplier
MARGIN_INCHES = 1.0


def _set_font(run, name=FONT_NAME, size=FONT_SIZE_BODY, bold=False, italic=False):
    run.font.name = name
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic


def _apply_paragraph_format(para, space_before=0, space_after=6,
                              line_spacing=LINE_SPACING, alignment=None):
    fmt = para.paragraph_format
    fmt.space_before = Pt(space_before)
    fmt.space_after = Pt(space_after)
    fmt.line_spacing = line_spacing
    if alignment is not None:
        fmt.alignment = alignment


def _add_page_numbers(doc):
    """Insert 'Page X' footer on all sections."""
    for section in doc.sections:
        footer = section.footer
        para = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
        para.clear()
        _apply_paragraph_format(para, space_before=0, space_after=0)
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = para.add_run("Page ")
        _set_font(run, size=10)
        fldChar1 = OxmlElement("w:fldChar")
        fldChar1.set(qn("w:fldCharType"), "begin")
        instrText = OxmlElement("w:instrText")
        instrText.text = "PAGE"
        fldChar2 = OxmlElement("w:fldChar")
        fldChar2.set(qn("w:fldCharType"), "end")
        run._r.append(fldChar1)
        run._r.append(instrText)
        run._r.append(fldChar2)


def _configure_document(doc):
    style = doc.styles["Normal"]
    font = style.font
    font.name = FONT_NAME
    font.size = Pt(FONT_SIZE_BODY)

    for section in doc.sections:
        section.top_margin = Inches(MARGIN_INCHES)
        section.bottom_margin = Inches(MARGIN_INCHES)
        section.left_margin = Inches(MARGIN_INCHES)
        section.right_margin = Inches(MARGIN_INCHES)

    _add_page_numbers(doc)


def _parse_manifest(figures_dir: Path) -> dict[str, Path]:
    """Return {figure_filename: resolved_path} from _figure_manifest.md."""
    manifest_path = figures_dir / "_figure_manifest.md"
    mapping: dict[str, Path] = {}
    if not manifest_path.exists():
        return mapping
    for line in manifest_path.read_text(encoding="utf-8").splitlines():
        # Format: | path/to/file.png | ... |
        cols = [c.strip() for c in line.split("|") if c.strip()]
        if not cols:
            continue
        candidate = Path(cols[0])
        if candidate.suffix.lower() in {".png", ".jpg", ".jpeg", ".pdf", ".svg"}:
            resolved = figures_dir / candidate if not candidate.is_absolute() else candidate
            if not resolved.exists():
                resolved = candidate
            mapping[candidate.name] = resolved
    return mapping


def _load_csv_tables(tables_dir: Path) -> dict[str, list[list[str]]]:
    """Return {filename_stem: rows} for all CSVs in tables_dir."""
    tables: dict[str, list[list[str]]] = {}
    if not tables_dir.exists():
        return tables
    for csv_path in sorted(tables_dir.glob("*.csv")):
        with csv_path.open(encoding="utf-8", newline="") as fh:
            rows = list(csv.reader(fh))
        if rows:
            tables[csv_path.stem] = rows
    return tables


def _add_table(doc, rows: list[list[str]]):
    if not rows:
        return
    ncols = max(len(r) for r in rows)
    table = doc.add_table(rows=len(rows), cols=ncols)
    table.style = "Table Grid"
    for r_idx, row_data in enumerate(rows):
        for c_idx, cell_text in enumerate(row_data):
            cell = table.cell(r_idx, c_idx)
            cell.text = cell_text
            for para in cell.paragraphs:
                for run in para.runs:
                    _set_font(run, size=10, bold=(r_idx == 0))
    doc.add_paragraph()


def _insert_figure(doc, img_path: Path, caption: str):
    para = doc.add_paragraph()
    _apply_paragraph_format(para, space_before=6, space_after=6,
                             alignment=WD_ALIGN_PARAGRAPH.CENTER)
    try:
        run = para.add_run()
        max_width = 6.0  # inches — fits within 1-inch margins on letter paper
        run.add_picture(str(img_path), width=Inches(max_width))
    except Exception as exc:
        para.add_run(f"[Figure not embedded: {img_path.name} — {exc}]")

    if caption:
        cap_para = doc.add_paragraph(caption)
        _apply_paragraph_format(cap_para, space_before=0, space_after=12,
                                 alignment=WD_ALIGN_PARAGRAPH.CENTER)
        for run in cap_para.runs:
            _set_font(run, size=10, italic=True)


def _render_inline(para, text: str, default_size: int = FONT_SIZE_BODY):
    """Add inline bold/italic runs to an existing paragraph."""
    pattern = re.compile(r"(\*\*\*(.+?)\*\*\*|\*\*(.+?)\*\*|_(.+?)_|\*(.+?)\*)")
    last = 0
    for m in pattern.finditer(text):
        if m.start() > last:
            run = para.add_run(text[last:m.start()])
            _set_font(run, size=default_size)
        if m.group(1).startswith("***"):
            run = para.add_run(m.group(2))
            _set_font(run, size=default_size, bold=True, italic=True)
        elif m.group(1).startswith("**"):
            run = para.add_run(m.group(3))
            _set_font(run, size=default_size, bold=True)
        else:
            run = para.add_run(m.group(4) or m.group(5))
            _set_font(run, size=default_size, italic=True)
        last = m.end()
    if last < len(text):
        run = para.add_run(text[last:])
        _set_font(run, size=default_size)


def build_docx(manuscript_path: Path, figures_dir: Path,
               tables_dir: Path, output_path: Path):
    manifest = _parse_manifest(figures_dir)
    csv_tables = _load_csv_tables(tables_dir)

    doc = Document()
    _configure_document(doc)

    # Remove default empty paragraph
    for para in list(doc.paragraphs):
        p = para._element
        p.getparent().remove(p)

    lines = manuscript_path.read_text(encoding="utf-8").splitlines()

    i = 0
    while i < len(lines):
        line = lines[i]

        # Heading 1 (#)
        if re.match(r"^# (.+)", line):
            title = re.match(r"^# (.+)", line).group(1)
            para = doc.add_heading(level=1)
            para.clear()
            run = para.add_run(title)
            _set_font(run, size=FONT_SIZE_HEADING1, bold=True)
            _apply_paragraph_format(para, space_before=12, space_after=6)
            i += 1
            continue

        # Heading 2 (##)
        if re.match(r"^## (.+)", line):
            text = re.match(r"^## (.+)", line).group(1)
            para = doc.add_heading(level=2)
            para.clear()
            run = para.add_run(text)
            _set_font(run, size=FONT_SIZE_HEADING2, bold=True)
            _apply_paragraph_format(para, space_before=10, space_after=4)
            i += 1
            continue

        # Heading 3 (###)
        if re.match(r"^### (.+)", line):
            text = re.match(r"^### (.+)", line).group(1)
            para = doc.add_heading(level=3)
            para.clear()
            run = para.add_run(text)
            _set_font(run, size=FONT_SIZE_BODY, bold=True)
            _apply_paragraph_format(para, space_before=8, space_after=4)
            i += 1
            continue

        # Figure reference: ![Figure N. caption](path)
        fig_match = re.match(r"!\[([^\]]*)\]\(([^)]+)\)", line.strip())
        if fig_match:
            caption, img_ref = fig_match.group(1), fig_match.group(2)
            img_name = Path(img_ref).name
            img_path = manifest.get(img_name)
            if img_path is None:
                candidate = figures_dir / img_ref
                img_path = candidate if candidate.exists() else Path(img_ref)
            if img_path.exists():
                _insert_figure(doc, img_path, caption)
            else:
                para = doc.add_paragraph(f"[Figure placeholder: {img_ref}]")
                _apply_paragraph_format(para)
                for run in para.runs:
                    _set_font(run, size=FONT_SIZE_BODY, italic=True)
            i += 1
            continue

        # Table reference: <!--table: stem--> or | markdown table |
        table_ref = re.match(r"<!--\s*table:\s*(\S+)\s*-->", line.strip())
        if table_ref:
            stem = table_ref.group(1)
            if stem in csv_tables:
                doc.add_paragraph(f"Table: {stem}")
                _add_table(doc, csv_tables[stem])
            i += 1
            continue

        # Markdown pipe table (pass through as text)
        if line.startswith("|"):
            # Collect the full table block
            table_lines = []
            while i < len(lines) and lines[i].startswith("|"):
                table_lines.append(lines[i])
                i += 1
            # Skip separator rows (|---|)
            data_rows = [
                [c.strip() for c in r.strip("|").split("|")]
                for r in table_lines
                if not re.match(r"^\|[-| :]+\|$", r.strip())
            ]
            if data_rows:
                _add_table(doc, data_rows)
            continue

        # Horizontal rule
        if re.match(r"^---+$", line.strip()):
            doc.add_paragraph("─" * 40)
            i += 1
            continue

        # Blank line
        if not line.strip():
            i += 1
            continue

        # Bullet list item (- or *)
        if re.match(r"^[\-\*] (.+)", line):
            text = re.match(r"^[\-\*] (.+)", line).group(1)
            para = doc.add_paragraph(style="List Bullet")
            _apply_paragraph_format(para, space_before=0, space_after=2)
            _render_inline(para, text)
            i += 1
            continue

        # Numbered list item
        if re.match(r"^\d+\. (.+)", line):
            text = re.match(r"^\d+\. (.+)", line).group(1)
            para = doc.add_paragraph(style="List Number")
            _apply_paragraph_format(para, space_before=0, space_after=2)
            _render_inline(para, text)
            i += 1
            continue

        # Regular paragraph
        para = doc.add_paragraph()
        _apply_paragraph_format(para)
        _render_inline(para, line.strip())
        i += 1

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_path))
    size_kb = output_path.stat().st_size // 1024
    print(f"Saved: {output_path}  ({size_kb} KB)")


def main():
    parser = argparse.ArgumentParser(
        description="Build manuscript_final.docx from manuscript.md (python-docx fallback)"
    )
    parser.add_argument("--manuscript", default="manuscript/manuscript.md",
                        help="Path to manuscript.md")
    parser.add_argument("--figures-dir", default="analysis/figures",
                        help="Directory containing figures and _figure_manifest.md")
    parser.add_argument("--tables-dir", default="analysis/tables",
                        help="Directory containing *.csv table files")
    parser.add_argument("--output", default="manuscript/manuscript_final.docx",
                        help="Output .docx path")
    args = parser.parse_args()

    manuscript = Path(args.manuscript)
    if not manuscript.exists():
        sys.exit(f"Manuscript not found: {manuscript}")

    build_docx(
        manuscript_path=manuscript,
        figures_dir=Path(args.figures_dir),
        tables_dir=Path(args.tables_dir),
        output_path=Path(args.output),
    )


if __name__ == "__main__":
    main()
