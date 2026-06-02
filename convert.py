#!/usr/bin/env -S uv run --quiet
# /// script
# requires-python = ">=3.10"
# dependencies = [
#   "python-docx>=1.1.0",
#   "lxml>=5.0",
# ]
# ///
"""Convert EPUB files to annotation-ready DOCX for student reading.

Pipeline:
  1. Preprocess the EPUB: rewrite styled-paragraph chapter markers
     (e.g. <p class="Heading-1">Part One</p>) into real <h1>/<h2> tags so
     pandoc picks up the structure, and unwrap InDesign drop-cap <span>s so
     the first word reads cleanly.
  2. pandoc converts EPUB -> DOCX with --toc.
  3. python-docx post-processes:
       - strip pandoc's leading cover image and empty paragraphs
       - force a system-safe serif font on every style and run
       - first-line indent on body paragraphs (no indent right after a heading)
       - insert a page-break section before every chapter-level heading
         so line numbers and pages restart fresh on each chapter
       - line numbering (every 5 lines) per section, skipping front matter
       - centered running header showing the current chapter (and Part)
       - mirror margins (inside 1", outside 1.75") for annotation room
       - lower-roman page numbers on front matter, arabic restarting at 1
         on the first content section
       - silence Word's "this document contains fields" prompt on open
  4. With --split: produce one DOCX per chapter in a sibling folder.
"""

from __future__ import annotations

import argparse
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

from docx import Document
from docx.enum.text import WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt
from lxml import etree


DEFAULT_FONT = "Georgia"
DEFAULT_SIZE = 12
HEADING_PT = {"Heading 1": 22, "Heading 2": 17, "Heading 3": 13}
LINE_NUMBER_COUNT_BY = 5
BODY_INDENT_IN = 0.3

MARGIN_INSIDE_IN = 1.0    # binding / inside edge when mirror is on
MARGIN_OUTSIDE_IN = 1.75  # annotation / outside edge when mirror is on
MARGIN_LEFT_FLAT_IN = 1.25
MARGIN_RIGHT_FLAT_IN = 1.75

# Adult novel reading pace. Used for the "~12 min" estimate next to chapter
# titles; bumps to 200 if you're targeting denser/academic prose.
WORDS_PER_MINUTE = 250

XHTML_EXTS = (".xhtml", ".html", ".htm")

CLASS_HEADING_PATTERNS: list[tuple[re.Pattern[str], int]] = [
    (re.compile(r"\bbook[-_ ]?title\b|\bpart[-_ ]?title\b|\bpart[-_ ]?heading\b", re.I), 1),
    (re.compile(r"\bchapter[-_ ]?title\b|\bchapter[-_ ]?heading\b|\bchapter[-_ ]?number\b|\bchapter[-_ ]?name\b", re.I), 2),
    (re.compile(r"\bsection[-_ ]?title\b|\bsection[-_ ]?heading\b|\bsubchapter\b", re.I), 3),
    (re.compile(r"\bheading[-_ ]?1\b|\bh1\b", re.I), 1),
    (re.compile(r"\bheading[-_ ]?2\b|\bh2\b", re.I), 2),
    (re.compile(r"\bheading[-_ ]?3\b|\bh3\b", re.I), 3),
    (re.compile(r"\bheading[-_ ]?4\b|\bh4\b", re.I), 4),
]

DROPCAP_RE = re.compile(
    r'<span\b[^>]*\bclass="[^"]*(?:dropcap|_idGenDropcap)[^"]*"[^>]*>([^<]*)</span>',
    re.IGNORECASE,
)

# Characters illegal in filenames on macOS/Windows.
FILENAME_ILLEGAL = '/\\:*?"<>|'


def fail(msg: str) -> None:
    print(f"error: {msg}", file=sys.stderr)
    sys.exit(1)


def check_pandoc() -> None:
    if not shutil.which("pandoc"):
        fail("pandoc not found on PATH. Install with: brew install pandoc")


def collect_epubs(inputs: list[Path]) -> list[Path]:
    epubs: list[Path] = []
    for p in inputs:
        if not p.exists():
            fail(f"input not found: {p}")
        if p.is_dir():
            epubs.extend(sorted(p.rglob("*.epub")))
        elif p.suffix.lower() == ".epub":
            epubs.append(p)
        else:
            fail(f"not an EPUB and not a directory: {p}")
    if not epubs:
        fail("no .epub files found in the given inputs")
    return epubs


def is_up_to_date(epub: Path, full_docx: Path) -> bool:
    if not full_docx.exists():
        return False
    return full_docx.stat().st_mtime >= epub.stat().st_mtime


def count_words(text: str) -> int:
    return len(text.split())


def format_reading_time(words: int) -> str:
    minutes = max(1, round(words / WORDS_PER_MINUTE))
    if minutes < 60:
        return f"{minutes} min"
    hours, rem = divmod(minutes, 60)
    return f"{hours}h" if rem == 0 else f"{hours}h {rem}m"


def sanitize_filename(name: str) -> str:
    name = name.strip()
    for ch in FILENAME_ILLEGAL:
        name = name.replace(ch, "-")
    name = re.sub(r"\s+", " ", name)
    return name.strip(" .")


# --- EPUB preprocessing -------------------------------------------------------

def classify_heading(class_attr: str) -> int | None:
    for pat, level in CLASS_HEADING_PATTERNS:
        if pat.search(class_attr):
            return level
    return None


def transform_xhtml(content: bytes) -> tuple[bytes, dict[str, int]]:
    counts = {"headings": 0, "dropcaps": 0}

    text = content.decode("utf-8", errors="replace")
    text, n = DROPCAP_RE.subn(r"\1", text)
    counts["dropcaps"] = n
    content = text.encode("utf-8")

    try:
        parser = etree.XMLParser(recover=True, resolve_entities=False, huge_tree=True)
        root = etree.fromstring(content, parser)
    except Exception:
        return content, counts
    if root is None:
        return content, counts

    for el in root.iter():
        tag = etree.QName(el).localname if isinstance(el.tag, str) and "}" in el.tag else el.tag
        if tag != "p":
            continue
        cls = el.get("class", "")
        if not cls:
            continue
        level = classify_heading(cls)
        if level is None:
            continue
        ns = etree.QName(el).namespace if isinstance(el.tag, str) and "}" in el.tag else None
        el.tag = f"{{{ns}}}h{level}" if ns else f"h{level}"
        counts["headings"] += 1

    if counts["headings"] == 0:
        return content, counts

    return etree.tostring(root, xml_declaration=True, encoding="UTF-8"), counts


def preprocess_epub(epub_path: Path, work_dir: Path) -> tuple[Path, dict[str, int]]:
    out_path = work_dir / epub_path.name
    totals = {"headings": 0, "dropcaps": 0}
    with zipfile.ZipFile(epub_path) as zin, \
         zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as zout:
        names = zin.namelist()
        if "mimetype" in names:
            mt = zin.read("mimetype")
            zi = zipfile.ZipInfo("mimetype")
            zi.compress_type = zipfile.ZIP_STORED
            zout.writestr(zi, mt)
            names = [n for n in names if n != "mimetype"]
        for item in names:
            data = zin.read(item)
            if item.lower().endswith(XHTML_EXTS):
                data, c = transform_xhtml(data)
                for k, v in c.items():
                    totals[k] += v
            zout.writestr(item, data)
    return out_path, totals


# --- pandoc -------------------------------------------------------------------

def run_pandoc(epub: Path, out_path: Path) -> None:
    cmd = [
        "pandoc",
        str(epub),
        "--from", "epub",
        "--to", "docx",
        "--toc",
        "--toc-depth=3",
        "--standalone",
        "--output", str(out_path),
    ]
    subprocess.run(cmd, check=True)


# --- DOCX helpers -------------------------------------------------------------

def _set_run_font(run_element, font_name: str) -> None:
    rPr = run_element.find(qn("w:rPr"))
    if rPr is None:
        rPr = OxmlElement("w:rPr")
        run_element.insert(0, rPr)
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    for slot in ("ascii", "hAnsi", "cs", "eastAsia"):
        rFonts.set(qn(f"w:{slot}"), font_name)


def _set_style_font(style, font_name: str) -> None:
    if style is None or not hasattr(style, "element"):
        return
    rPr = style.element.find(qn("w:rPr"))
    if rPr is None:
        rPr = OxmlElement("w:rPr")
        style.element.append(rPr)
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    for slot in ("ascii", "hAnsi", "cs", "eastAsia"):
        rFonts.set(qn(f"w:{slot}"), font_name)


def force_font_everywhere(doc, font_name: str) -> None:
    for style in doc.styles:
        _set_style_font(style, font_name)
    for paragraph in doc.paragraphs:
        for run in paragraph.runs:
            _set_run_font(run._element, font_name)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    for run in paragraph.runs:
                        _set_run_font(run._element, font_name)
    for section in doc.sections:
        for container in (section.header, section.footer,
                          section.first_page_header, section.first_page_footer,
                          section.even_page_header, section.even_page_footer):
            try:
                for paragraph in container.paragraphs:
                    for run in paragraph.runs:
                        _set_run_font(run._element, font_name)
            except Exception:
                pass


def strip_cover_and_front_padding(doc) -> int:
    drawing_q = qn("w:drawing")
    removed = 0
    for p in list(doc.paragraphs):
        text = p.text.strip()
        has_image = bool(p._element.findall(f".//{drawing_q}"))
        style_name = p.style.name if p.style else ""
        if not text and has_image:
            p._element.getparent().remove(p._element)
            removed += 1
            continue
        if not text and not has_image and not style_name.startswith("Heading"):
            p._element.getparent().remove(p._element)
            removed += 1
            continue
        break
    return removed


def set_body_and_heading_sizes(doc, body_pt: int) -> None:
    normal = doc.styles["Normal"]
    normal.font.size = Pt(body_pt)
    pf = normal.paragraph_format
    pf.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    pf.space_after = Pt(0)
    pf.first_line_indent = Inches(BODY_INDENT_IN)

    for name, size in HEADING_PT.items():
        if name in doc.styles:
            style = doc.styles[name]
            style.font.size = Pt(size)
            style.font.bold = True
            style.paragraph_format.space_before = Pt(18)
            style.paragraph_format.space_after = Pt(8)
            style.paragraph_format.keep_with_next = True
            style.paragraph_format.first_line_indent = Inches(0)
            style.paragraph_format.page_break_before = False

    for n in range(1, 10):
        sn = f"TOC {n}"
        if sn in doc.styles:
            doc.styles[sn].paragraph_format.first_line_indent = Inches(0)
    for sn in ("Title", "Subtitle", "Author"):
        if sn in doc.styles:
            doc.styles[sn].paragraph_format.first_line_indent = Inches(0)


def remove_indent_after_headings(doc) -> None:
    paragraphs = list(doc.paragraphs)
    for i in range(1, len(paragraphs)):
        prev_style = paragraphs[i - 1].style.name if paragraphs[i - 1].style else ""
        if not prev_style.startswith("Heading"):
            continue
        cur_style = paragraphs[i].style.name if paragraphs[i].style else ""
        if cur_style.startswith("Heading") or cur_style.startswith("TOC"):
            continue
        paragraphs[i].paragraph_format.first_line_indent = Inches(0)


def set_margins(doc, mirror: bool) -> None:
    for section in doc.sections:
        section.top_margin = Inches(1.0)
        section.bottom_margin = Inches(1.0)
        if mirror:
            section.left_margin = Inches(MARGIN_INSIDE_IN)
            section.right_margin = Inches(MARGIN_OUTSIDE_IN)
        else:
            section.left_margin = Inches(MARGIN_LEFT_FLAT_IN)
            section.right_margin = Inches(MARGIN_RIGHT_FLAT_IN)


def enable_mirror_margins(doc) -> None:
    settings = doc.settings.element
    if settings.find(qn("w:mirrorMargins")) is None:
        settings.append(OxmlElement("w:mirrorMargins"))


def detect_restart_levels(doc) -> list[int]:
    counts = {1: 0, 2: 0, 3: 0}
    for p in doc.paragraphs:
        name = p.style.name if p.style else ""
        for n in counts:
            if name == f"Heading {n}":
                counts[n] += 1
    if counts[2] >= 3 and counts[1] >= 1:
        return [1, 2]
    if counts[2] >= 3:
        return [2]
    if counts[1] >= 1:
        return [1]
    return []


def deepest_chapter_level(restart_levels: list[int]) -> int | None:
    return max(restart_levels) if restart_levels else None


def insert_chapter_section_breaks(doc, restart_levels: list[int]) -> int:
    if not restart_levels:
        return 0
    target_styles = {f"Heading {n}" for n in restart_levels}
    paragraphs = list(doc.paragraphs)
    indices = [i for i, p in enumerate(paragraphs)
               if p.style and p.style.name in target_styles]
    inserted = 0
    for idx in indices:
        if idx == 0:
            continue
        prev = paragraphs[idx - 1]
        pPr = prev._element.find(qn("w:pPr"))
        if pPr is None:
            pPr = OxmlElement("w:pPr")
            prev._element.insert(0, pPr)
        if pPr.find(qn("w:sectPr")) is not None:
            continue
        sectPr = OxmlElement("w:sectPr")
        sect_type = OxmlElement("w:type")
        sect_type.set(qn("w:val"), "nextPage")
        sectPr.append(sect_type)
        pPr.append(sectPr)
        inserted += 1
    return inserted


def enable_line_numbers(doc, count_by: int, skip_first_section: bool) -> None:
    body = doc.element.body
    sect_prs = list(body.iter(qn("w:sectPr")))
    if skip_first_section and len(sect_prs) > 1:
        sect_prs = sect_prs[1:]
    for sectPr in sect_prs:
        existing = sectPr.find(qn("w:lnNumType"))
        if existing is not None:
            sectPr.remove(existing)
        lnNumType = OxmlElement("w:lnNumType")
        lnNumType.set(qn("w:countBy"), str(count_by))
        lnNumType.set(qn("w:start"), "1")
        lnNumType.set(qn("w:restart"), "newSection")
        lnNumType.set(qn("w:distance"), "284")
        sectPr.append(lnNumType)


def _set_pg_num_type(sectPr, fmt: str, start: int | None) -> None:
    existing = sectPr.find(qn("w:pgNumType"))
    if existing is not None:
        sectPr.remove(existing)
    el = OxmlElement("w:pgNumType")
    el.set(qn("w:fmt"), fmt)
    if start is not None:
        el.set(qn("w:start"), str(start))
    sectPr.append(el)


def set_page_numbering(doc, has_front_matter: bool) -> None:
    """lowerRoman on the front-matter section; decimal restart=1 on the first
    content section; later sections inherit (continuous arabic)."""
    body = doc.element.body
    sect_prs = list(body.iter(qn("w:sectPr")))
    if not sect_prs:
        return
    if has_front_matter and len(sect_prs) >= 2:
        _set_pg_num_type(sect_prs[0], "lowerRoman", start=1)
        _set_pg_num_type(sect_prs[1], "decimal", start=1)
    else:
        _set_pg_num_type(sect_prs[0], "decimal", start=1)


def _add_field(run_element, instr: str) -> None:
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr_text = OxmlElement("w:instrText")
    instr_text.text = f" {instr} "
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    for el in (fld_begin, instr_text, fld_sep, fld_end):
        run_element.append(el)


def add_page_number_footer(doc) -> None:
    for section in doc.sections:
        footer = section.footer
        footer.is_linked_to_previous = False
        paragraph = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
        paragraph.alignment = 1
        for r in list(paragraph._element.findall(qn("w:r"))):
            paragraph._element.remove(r)
        run = paragraph.add_run()
        _add_field(run._element, "PAGE")


def add_running_header(doc, levels_present: list[int]) -> None:
    if not levels_present:
        return
    sections = doc.sections
    target_idx = 1 if len(sections) >= 2 else 0
    section = sections[target_idx]
    section.header.is_linked_to_previous = False
    paragraph = section.header.paragraphs[0] if section.header.paragraphs else section.header.add_paragraph()
    paragraph.alignment = 1
    for r in list(paragraph._element.findall(qn("w:r"))):
        paragraph._element.remove(r)

    field_instrs: list[str] = []
    if 1 in levels_present:
        field_instrs.append('STYLEREF "Heading 1" \\l')
    if 2 in levels_present:
        field_instrs.append('STYLEREF "Heading 2" \\l')

    for i, instr in enumerate(field_instrs):
        if i > 0:
            paragraph.add_run("  —  ")
        run = paragraph.add_run()
        _add_field(run._element, instr)


def silence_field_update_prompt(doc) -> None:
    settings = doc.settings.element
    existing = settings.find(qn("w:updateFields"))
    if existing is None:
        el = OxmlElement("w:updateFields")
        el.set(qn("w:val"), "true")
        settings.append(el)
    else:
        existing.set(qn("w:val"), "true")


# --- splitting ----------------------------------------------------------------

def _set_static_header(doc, text: str) -> None:
    section = doc.sections[0]
    section.header.is_linked_to_previous = False
    paragraph = section.header.paragraphs[0] if section.header.paragraphs else section.header.add_paragraph()
    paragraph.alignment = 1
    for r in list(paragraph._element.findall(qn("w:r"))):
        paragraph._element.remove(r)
    paragraph.add_run(text)


def split_by_chapter(full_docx: Path, out_dir: Path, base_name: str,
                     chapter_level: int) -> list[dict]:
    """Produce one DOCX per chapter (at the given heading level).

    Returns a list of {path, title, words, time} dicts so the caller can
    summarize / write an index.
    """
    full_doc = Document(full_docx)
    paragraphs = list(full_doc.paragraphs)
    target_style = f"Heading {chapter_level}"
    chapter_starts = [i for i, p in enumerate(paragraphs)
                      if p.style and p.style.name == target_style]
    if not chapter_starts:
        return []

    # Pre-compute (start, end, chapter_title, part_title) per chapter.
    plan: list[tuple[int, int, str, str | None]] = []
    for idx, start in enumerate(chapter_starts):
        end = chapter_starts[idx + 1] if idx + 1 < len(chapter_starts) else len(paragraphs)
        chapter_title = paragraphs[start].text.strip()
        part_title: str | None = None
        for j in range(start - 1, -1, -1):
            if paragraphs[j].style and paragraphs[j].style.name == "Heading 1":
                part_title = paragraphs[j].text.strip()
                break
        plan.append((start, end, chapter_title, part_title))

    entries: list[dict] = []
    width = max(2, len(str(len(plan))))

    for i, (start, end, chapter_title, part_title) in enumerate(plan, 1):
        chapter_words = sum(count_words(paragraphs[j].text) for j in range(start, end))
        chapter_time = format_reading_time(chapter_words)

        chapter_doc = Document(full_docx)  # fresh copy each iteration
        cd_paras = list(chapter_doc.paragraphs)
        # Remove in reverse so element indices stay valid.
        for j in range(len(cd_paras) - 1, -1, -1):
            if j < start or j >= end:
                cd_paras[j]._element.getparent().remove(cd_paras[j]._element)

        # Strip any section breaks left inside surviving paragraphs.
        for p in chapter_doc.paragraphs:
            pPr = p._element.find(qn("w:pPr"))
            if pPr is not None:
                sectPr = pPr.find(qn("w:sectPr"))
                if sectPr is not None:
                    pPr.remove(sectPr)

        body = chapter_doc.element.body

        # Strip pandoc's TOC. It's wrapped in a <w:sdt> content-control block,
        # which isn't a direct paragraph, so the index-based trim above misses it.
        for sdt in list(body.findall(qn("w:sdt"))):
            body.remove(sdt)
        # Defence-in-depth: drop any stray TOC-styled paragraphs.
        for p in list(chapter_doc.paragraphs):
            style_name = p.style.name if p.style else ""
            if style_name.startswith("TOC"):
                p._element.getparent().remove(p._element)

        # The only sectPr left is the body-level one. Reset its line numbering
        # and page numbering so the chapter starts at page 1, line 1.
        body_sectPr = body.find(qn("w:sectPr"))
        if body_sectPr is not None:
            for tag in ("w:lnNumType", "w:pgNumType"):
                existing = body_sectPr.find(qn(tag))
                if existing is not None:
                    body_sectPr.remove(existing)
            ln = OxmlElement("w:lnNumType")
            ln.set(qn("w:countBy"), str(LINE_NUMBER_COUNT_BY))
            ln.set(qn("w:start"), "1")
            ln.set(qn("w:restart"), "newSection")
            ln.set(qn("w:distance"), "284")
            body_sectPr.append(ln)
            pg = OxmlElement("w:pgNumType")
            pg.set(qn("w:fmt"), "decimal")
            pg.set(qn("w:start"), "1")
            body_sectPr.append(pg)

        # Static running header (no STYLEREF; keeps the file prompt-free).
        if part_title:
            header_text = f"{part_title}  —  {chapter_title}"
        else:
            header_text = chapter_title
        _set_static_header(chapter_doc, header_text)

        if part_title:
            base = f"{i:0{width}d} {part_title} - {chapter_title}"
            display_title = f"{part_title} — {chapter_title}"
        else:
            base = f"{i:0{width}d} {chapter_title}"
            display_title = chapter_title
        stats = f" ({chapter_words:,} words, {chapter_time})"
        out_path = out_dir / f"{sanitize_filename(base + stats)}.docx"
        chapter_doc.save(out_path)
        entries.append({
            "path": out_path,
            "title": display_title,
            "words": chapter_words,
            "time": chapter_time,
        })

    return entries


def write_chapter_index(chapter_dir: Path, book_name: str,
                        entries: list[dict]) -> Path:
    total_words = sum(e["words"] for e in entries)
    total_time = format_reading_time(total_words)
    lines = [
        f"# {book_name}",
        "",
        f"**Total:** {total_words:,} words · ~{total_time} reading",
        "",
        "| # | Chapter | Words | Reading time |",
        "|--:|---------|------:|-------------:|",
    ]
    for i, e in enumerate(entries, 1):
        lines.append(f"| {i} | {e['title']} | {e['words']:,} | {e['time']} |")
    index_path = chapter_dir / "index.md"
    index_path.write_text("\n".join(lines) + "\n")
    return index_path


# --- driver -------------------------------------------------------------------

def process(epub: Path, out_dir: Path, font: str, body_pt: int,
            chapter_level_override: list[int] | None,
            mirror: bool) -> tuple[Path, list[int]]:
    docx_path = out_dir / f"{epub.stem}.docx"
    with tempfile.TemporaryDirectory(prefix="epub2docx-") as td:
        prepped, counts = preprocess_epub(epub, Path(td))
        if counts["headings"]:
            print(f"  promoted {counts['headings']} styled paragraph(s) to real headings")
        if counts["dropcaps"]:
            print(f"  unwrapped {counts['dropcaps']} drop-cap span(s)")
        run_pandoc(prepped, docx_path)

    doc = Document(docx_path)

    cover_removed = strip_cover_and_front_padding(doc)
    if cover_removed:
        print(f"  stripped {cover_removed} leading cover/blank paragraph(s)")

    levels = chapter_level_override if chapter_level_override else detect_restart_levels(doc)
    if levels:
        print(f"  section breaks at: {', '.join(f'H{n}' for n in levels)}")
    else:
        print("  no headings detected; line numbers will run continuously")

    if mirror:
        enable_mirror_margins(doc)
    set_margins(doc, mirror=mirror)
    set_body_and_heading_sizes(doc, body_pt)
    inserted = insert_chapter_section_breaks(doc, levels)
    if inserted:
        print(f"  inserted {inserted} page-break section(s)")
    remove_indent_after_headings(doc)
    has_front_matter = bool(levels)
    enable_line_numbers(doc, LINE_NUMBER_COUNT_BY, skip_first_section=has_front_matter)
    set_page_numbering(doc, has_front_matter=has_front_matter)
    force_font_everywhere(doc, font)
    add_running_header(doc, levels)
    add_page_number_footer(doc)
    silence_field_update_prompt(doc)

    doc.save(docx_path)
    return docx_path, levels


def main() -> None:
    ap = argparse.ArgumentParser(
        description="Convert EPUB files to student-annotation-ready DOCX.",
    )
    ap.add_argument(
        "-i", "--input",
        nargs="+", required=True, type=Path,
        help="One or more EPUB files, or a directory containing EPUBs.",
    )
    ap.add_argument(
        "-o", "--output",
        type=Path, default=None,
        help="Output directory. Defaults to writing each DOCX next to its source EPUB.",
    )
    ap.add_argument(
        "--font", default=DEFAULT_FONT,
        help=f"Serif font name (default: {DEFAULT_FONT}).",
    )
    ap.add_argument(
        "--size", type=int, default=DEFAULT_SIZE,
        help=f"Body font size in points (default: {DEFAULT_SIZE}).",
    )
    ap.add_argument(
        "--chapter-level", type=int, nargs="+", choices=[1, 2, 3], default=None,
        help="Force section breaks at the given heading level(s).",
    )
    ap.add_argument(
        "--no-mirror-margins", dest="mirror", action="store_false",
        help="Use flat margins (1.25\" left, 1.75\" right) instead of mirror margins.",
    )
    ap.add_argument(
        "--force", action="store_true",
        help="Reconvert even if the output DOCX is newer than the EPUB.",
    )
    ap.set_defaults(mirror=True)
    args = ap.parse_args()

    check_pandoc()
    if args.output is not None:
        args.output.mkdir(parents=True, exist_ok=True)
    epubs = collect_epubs(args.input)

    for epub in epubs:
        out_dir = args.output if args.output is not None else epub.parent
        full_path = out_dir / f"{epub.stem}.docx"
        if not args.force and is_up_to_date(epub, full_path):
            print(f"skipping {epub.name} (up to date; use --force to redo)")
            continue

        print(f"converting {epub.name} ...", flush=True)
        full_path, levels = process(epub, out_dir, args.font, args.size,
                                    args.chapter_level, args.mirror)
        print(f"  -> {full_path}")

        chapter_level = deepest_chapter_level(levels)
        if chapter_level is None:
            print("  no chapter-level headings detected; skipping per-chapter split")
            continue
        chapter_dir = out_dir / f"{epub.stem} - chapters"
        if chapter_dir.exists():
            # Clean only files matching our generated naming pattern, so any
            # user-added files in the folder are left alone.
            for old in chapter_dir.glob("*.docx"):
                if re.match(r"^\d+\s", old.name):
                    old.unlink()
            (chapter_dir / "index.md").unlink(missing_ok=True)
        chapter_dir.mkdir(exist_ok=True)
        entries = split_by_chapter(full_path, chapter_dir, epub.stem, chapter_level)
        write_chapter_index(chapter_dir, epub.stem, entries)
        total_words = sum(e["words"] for e in entries)
        print(f"  wrote {len(entries)} chapter file(s) + index.md to {chapter_dir}/")
        print(f"  {total_words:,} words · ~{format_reading_time(total_words)} reading")


if __name__ == "__main__":
    main()
