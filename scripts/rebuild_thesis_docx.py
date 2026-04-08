from __future__ import annotations

import csv
import json
import re
import shutil
import tempfile
from dataclasses import dataclass
import argparse
from pathlib import Path
from typing import Iterable
from zipfile import ZIP_DEFLATED, ZipFile

from docx import Document
from docx.enum.section import WD_SECTION_START
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt
from lxml import etree


DEFAULT_OUTPUT_NAME = "文稿_按格式重组.docx"


FIGURE_MAX_WIDTH_CM = 14.8
HEADER_TEXT = "沈阳航空航天大学硕士学位论文"

RESOURCE_RE = re.compile(
    r"<!--\s*RESOURCE:\s*type=(?P<kind>\w+),\s*id=(?P<rid>[^,]+),\s*file=(?P<file>[^ ]+)\s*-->"
)
INLINE_EQ_RE = re.compile(r"<!--\s*INLINE_EQ:\s*(?P<file>[^ ]+)\s*-->")
INLINE_EQ_OBJ_RE = re.compile(r"<!--\s*INLINE_EQ_OBJ:\s*(?P<file>[^ ]+)\s*-->")
FIGURE_CAPTION_RE = re.compile(r"^图\s*\d+(?:[.-]\d+)?\s{1,}.+")
TABLE_CAPTION_RE = re.compile(r"^表\s*\d+(?:[.-]\d+)?\s{1,}.+")
HEADING_RE = re.compile(r"^(#{1,6})\s+(.*)$")
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CONTENT_TYPE_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
WORD_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
VML_NS = "urn:schemas-microsoft-com:vml"
OFFICE_NS = "urn:schemas-microsoft-com:office:office"

NSMAP = {
    "w": WORD_NS,
    "r": REL_NS,
    "v": VML_NS,
    "o": OFFICE_NS,
}


@dataclass
class Resource:
    kind: str
    rid: str
    file: str

    @property
    def path(self) -> Path:
        return CONTENT_PATH.parent / self.file


@dataclass
class PendingEmbeddedObject:
    token: str
    meta_path: Path


def set_east_asia_font(run, east_asia: str) -> None:
    run.font.name = "Times New Roman"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), east_asia)


def set_run_font(run, size_pt: float, bold: bool = False, east_asia: str = "宋体") -> None:
    set_east_asia_font(run, east_asia)
    run.font.size = Pt(size_pt)
    run.bold = bold


def set_paragraph_bidi_fonts(paragraph, east_asia: str = "宋体") -> None:
    for run in paragraph.runs:
        set_east_asia_font(run, east_asia)


def apply_text_paragraph_format(paragraph) -> None:
    fmt = paragraph.paragraph_format
    fmt.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    fmt.first_line_indent = Cm(0.74)
    fmt.left_indent = None
    fmt.right_indent = None
    fmt.space_before = Pt(0)
    fmt.space_after = Pt(0)
    fmt.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    fmt.line_spacing = Pt(20)


def set_style_outline_level(style, outline_level: int | None) -> None:
    p_pr = style._element.get_or_add_pPr()
    existing = p_pr.find(qn("w:outlineLvl"))
    if existing is not None:
        p_pr.remove(existing)
    if outline_level is None:
        return
    node = OxmlElement("w:outlineLvl")
    node.set(qn("w:val"), str(outline_level))
    p_pr.append(node)


def set_paragraph_outline_level(paragraph, outline_level: int | None) -> None:
    p_pr = paragraph._p.get_or_add_pPr()
    existing = p_pr.find(qn("w:outlineLvl"))
    if existing is not None:
        p_pr.remove(existing)
    if outline_level is None:
        return
    node = OxmlElement("w:outlineLvl")
    node.set(qn("w:val"), str(outline_level))
    p_pr.append(node)


def add_header_border(paragraph) -> None:
    p_pr = paragraph._p.get_or_add_pPr()
    p_bdr = p_pr.find(qn("w:pBdr"))
    if p_bdr is None:
        p_bdr = OxmlElement("w:pBdr")
        p_pr.append(p_bdr)
    bottom = p_bdr.find(qn("w:bottom"))
    if bottom is None:
        bottom = OxmlElement("w:bottom")
        p_bdr.append(bottom)
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "6")
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), "auto")


def ensure_even_odd_headers(document: Document) -> None:
    settings = document.settings.element
    tag = qn("w:evenAndOddHeaders")
    if settings.find(tag) is None:
        settings.append(OxmlElement("w:evenAndOddHeaders"))


def clear_paragraph(paragraph) -> None:
    p = paragraph._element
    for child in list(p):
        p.remove(child)


def clear_header_footer(container) -> None:
    for paragraph in list(container.paragraphs):
        clear_paragraph(paragraph)
    for table in list(container.tables):
        tbl = table._element
        tbl.getparent().remove(tbl)


def add_page_number(paragraph) -> None:
    run = paragraph.add_run()
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = "PAGE"
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    run._r.append(begin)
    run._r.append(instr)
    run._r.append(end)
    set_run_font(run, 10.5, east_asia="Times New Roman")


def set_page_number_start(section, start: int | None = None) -> None:
    sect_pr = section._sectPr
    pg_num = sect_pr.find(qn("w:pgNumType"))
    if start is None:
        if pg_num is not None:
            sect_pr.remove(pg_num)
        return
    if pg_num is None:
        pg_num = OxmlElement("w:pgNumType")
        sect_pr.append(pg_num)
    pg_num.set(qn("w:start"), str(start))


def configure_section(section, chapter_title: str, restart_page_number: bool = False) -> None:
    section.page_width = Cm(21)
    section.page_height = Cm(29.7)
    section.left_margin = Cm(3)
    section.right_margin = Cm(2)
    section.top_margin = Cm(3.5)
    section.bottom_margin = Cm(3)
    section.header_distance = Cm(2.5)
    section.footer_distance = Cm(1.8)

    if restart_page_number:
        set_page_number_start(section, 1)
    else:
        # Later chapter sections must continue the running page sequence
        # instead of inheriting a previous "restart at 1" configuration.
        set_page_number_start(section, None)

    clear_header_footer(section.header)
    clear_header_footer(section.even_page_header)
    clear_header_footer(section.footer)
    clear_header_footer(section.even_page_footer)

    odd_header = section.header.paragraphs[0]
    odd_header.alignment = WD_ALIGN_PARAGRAPH.CENTER
    odd_run = odd_header.add_run(HEADER_TEXT)
    set_run_font(odd_run, 10.5, east_asia="宋体")
    add_header_border(odd_header)

    even_header = section.even_page_header.paragraphs[0]
    even_header.alignment = WD_ALIGN_PARAGRAPH.CENTER
    even_run = even_header.add_run(chapter_title)
    set_run_font(even_run, 10.5, east_asia="宋体")
    add_header_border(even_header)

    for footer in (section.footer, section.even_page_footer):
        p = footer.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        add_page_number(p)


def build_styles(document: Document) -> None:
    styles = document.styles
    for style_name in [
        "ThesisChapter",
        "ThesisSection",
        "ThesisSubsection",
        "ThesisFourth",
        "ThesisFifth",
        "ThesisSixth",
        "ThesisBody",
        "ThesisCaption",
        "ThesisTableBody",
    ]:
        if style_name in styles:
            continue
        styles.add_style(style_name, WD_STYLE_TYPE.PARAGRAPH)

    chapter = styles["ThesisChapter"]
    chapter.font.name = "Times New Roman"
    chapter._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    chapter.font.size = Pt(14)
    chapter.font.bold = True
    chapter.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    chapter.paragraph_format.first_line_indent = None
    chapter.paragraph_format.space_before = Pt(12)
    chapter.paragraph_format.space_after = Pt(12)
    chapter.paragraph_format.line_spacing = 1.5
    set_style_outline_level(chapter, 0)

    section = styles["ThesisSection"]
    section.font.name = "Times New Roman"
    section._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    section.font.size = Pt(12)
    section.font.bold = True
    section.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
    section.paragraph_format.first_line_indent = None
    section.paragraph_format.space_before = Pt(6)
    section.paragraph_format.space_after = Pt(6)
    section.paragraph_format.line_spacing = 1
    set_style_outline_level(section, 1)

    subsection = styles["ThesisSubsection"]
    subsection.font.name = "Times New Roman"
    subsection._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    subsection.font.size = Pt(12)
    subsection.font.bold = True
    subsection.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
    subsection.paragraph_format.first_line_indent = None
    subsection.paragraph_format.space_before = Pt(6)
    subsection.paragraph_format.space_after = Pt(6)
    subsection.paragraph_format.line_spacing = 1
    set_style_outline_level(subsection, 2)

    fourth = styles["ThesisFourth"]
    fourth.font.name = "Times New Roman"
    fourth._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    fourth.font.size = Pt(12)
    fourth.font.bold = False
    fourth.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    fourth.paragraph_format.first_line_indent = Cm(0.74)
    fourth.paragraph_format.left_indent = None
    fourth.paragraph_format.space_before = Pt(0)
    fourth.paragraph_format.space_after = Pt(0)
    fourth.paragraph_format.line_spacing = 1.5
    set_style_outline_level(fourth, 3)

    fifth = styles["ThesisFifth"]
    fifth.font.name = "Times New Roman"
    fifth._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    fifth.font.size = Pt(12)
    fifth.font.bold = False
    fifth.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    fifth.paragraph_format.first_line_indent = Cm(0.74)
    fifth.paragraph_format.left_indent = None
    fifth.paragraph_format.space_before = Pt(0)
    fifth.paragraph_format.space_after = Pt(0)
    fifth.paragraph_format.line_spacing = 1.5
    set_style_outline_level(fifth, 4)

    sixth = styles["ThesisSixth"]
    sixth.font.name = "Times New Roman"
    sixth._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    sixth.font.size = Pt(12)
    sixth.font.bold = False
    sixth.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    sixth.paragraph_format.first_line_indent = Cm(0.74)
    sixth.paragraph_format.left_indent = None
    sixth.paragraph_format.space_before = Pt(0)
    sixth.paragraph_format.space_after = Pt(0)
    sixth.paragraph_format.line_spacing = 1.5
    set_style_outline_level(sixth, 5)

    body = styles["ThesisBody"]
    body.font.name = "Times New Roman"
    body._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    body.font.size = Pt(12)
    body.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    body.paragraph_format.first_line_indent = Cm(0.74)
    body.paragraph_format.space_before = Pt(0)
    body.paragraph_format.space_after = Pt(0)
    body.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    body.paragraph_format.line_spacing = Pt(20)
    set_style_outline_level(body, None)

    caption = styles["ThesisCaption"]
    caption.font.name = "Times New Roman"
    caption._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    caption.font.size = Pt(10.5)
    caption.font.bold = True
    caption.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    caption.paragraph_format.first_line_indent = None
    caption.paragraph_format.space_before = Pt(0)
    caption.paragraph_format.space_after = Pt(0)
    caption.paragraph_format.line_spacing = 1.5

    table_body = styles["ThesisTableBody"]
    table_body.font.name = "Times New Roman"
    table_body._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    table_body.font.size = Pt(10.5)
    table_body.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    table_body.paragraph_format.space_before = Pt(0)
    table_body.paragraph_format.space_after = Pt(0)
    table_body.paragraph_format.line_spacing = 1.5


def parse_resource(line: str) -> Resource | None:
    match = RESOURCE_RE.match(line.strip())
    if not match:
        return None
    return Resource(match.group("kind"), match.group("rid"), match.group("file"))


def normalize_resource_label(label: str) -> str:
    return label.replace("-", ".")


def short_caption_candidate(text: str, prefix: str) -> bool:
    if not text.startswith(prefix):
        return False
    if len(text) > 40:
        return False
    return "。" not in text and "：" not in text


def read_omml(path: Path):
    content = path.read_text(encoding="utf-8")
    return etree.fromstring(content.encode("utf-8"))


def read_object_meta(path: Path) -> dict:
    return json.loads(path.read_text(encoding="utf-8"))


def next_inline_match(text: str, start: int):
    matches = []
    for pattern, kind in ((INLINE_EQ_RE, "omml"), (INLINE_EQ_OBJ_RE, "object")):
        match = pattern.search(text, start)
        if match is not None:
            matches.append((match.start(), match, kind))
    if not matches:
        return None, None
    _, match, kind = min(matches, key=lambda item: item[0])
    return match, kind


def make_embedded_object_token(index: int) -> str:
    return f"__CODEX_EMBEDDED_OBJECT_{index}__"


def add_inline_mixed_paragraph(
    document: Document,
    text: str,
    pending_objects: list[PendingEmbeddedObject],
) -> None:
    paragraph = document.add_paragraph(style="ThesisBody")
    apply_text_paragraph_format(paragraph)
    cursor = 0
    while True:
        match, kind = next_inline_match(text, cursor)
        if match is None:
            break
        chunk = text[cursor : match.start()]
        if chunk:
            run = paragraph.add_run(chunk)
            set_run_font(run, 12)
        asset_path = CONTENT_PATH.parent / match.group("file")
        if kind == "omml":
            paragraph._p.append(read_omml(asset_path))
        else:
            token = make_embedded_object_token(len(pending_objects) + 1)
            pending_objects.append(PendingEmbeddedObject(token=token, meta_path=asset_path))
            run = paragraph.add_run(token)
            set_run_font(run, 12)
        cursor = match.end()
    tail = text[cursor:]
    if tail:
        run = paragraph.add_run(tail)
        set_run_font(run, 12)


def add_heading(document: Document, level: int, text: str) -> None:
    if level == 1:
        p = document.add_paragraph(style="ThesisChapter")
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    elif level == 2:
        p = document.add_paragraph(style="ThesisSection")
    elif level == 3:
        p = document.add_paragraph(style="ThesisSubsection")
    elif level == 4:
        p = document.add_paragraph(style="ThesisFourth")
    elif level == 5:
        p = document.add_paragraph(style="ThesisFifth")
    else:
        p = document.add_paragraph(style="ThesisSixth")
    set_paragraph_outline_level(p, min(level - 1, 5))
    run = p.add_run(text)
    set_run_font(run, 14 if level == 1 else 12, bold=level <= 3)


def add_equation_paragraph(document: Document, resource: Resource) -> None:
    p = document.add_paragraph()
    fmt = p.paragraph_format
    fmt.alignment = WD_ALIGN_PARAGRAPH.LEFT
    fmt.first_line_indent = None
    fmt.left_indent = None
    fmt.right_indent = None
    fmt.space_before = Pt(6)
    fmt.space_after = Pt(6)
    fmt.line_spacing = 1.5

    tabs = fmt.tab_stops
    tabs.add_tab_stop(Cm(8), WD_ALIGN_PARAGRAPH.CENTER)
    tabs.add_tab_stop(Cm(16), WD_ALIGN_PARAGRAPH.RIGHT)

    p.add_run("\t")
    p._p.append(read_omml(resource.path))
    p.add_run("\t")
    number_run = p.add_run(f"({normalize_resource_label(resource.rid.removeprefix('公式'))})")
    set_run_font(number_run, 12, east_asia="Times New Roman")


def add_equation_object_paragraph(
    document: Document,
    resource: Resource,
    pending_objects: list[PendingEmbeddedObject],
) -> None:
    p = document.add_paragraph()
    fmt = p.paragraph_format
    fmt.alignment = WD_ALIGN_PARAGRAPH.LEFT
    fmt.first_line_indent = None
    fmt.left_indent = None
    fmt.right_indent = None
    fmt.space_before = Pt(6)
    fmt.space_after = Pt(6)
    fmt.line_spacing = 1.5

    tabs = fmt.tab_stops
    tabs.add_tab_stop(Cm(8), WD_ALIGN_PARAGRAPH.CENTER)
    tabs.add_tab_stop(Cm(16), WD_ALIGN_PARAGRAPH.RIGHT)

    p.add_run("\t")
    token = make_embedded_object_token(len(pending_objects) + 1)
    pending_objects.append(PendingEmbeddedObject(token=token, meta_path=resource.path))
    obj_run = p.add_run(token)
    set_run_font(obj_run, 12)
    p.add_run("\t")
    number_run = p.add_run(f"({normalize_resource_label(resource.rid.removeprefix('公式'))})")
    set_run_font(number_run, 12, east_asia="Times New Roman")


def set_cell_text(cell, text: str, bold: bool = False) -> None:
    cell.text = ""
    p = cell.paragraphs[0]
    p.style = "ThesisTableBody"
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.5
    run = p.add_run(text.replace("\ufeff", ""))
    set_run_font(run, 10.5, bold=bold)
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER


def set_table_borders(table) -> None:
    tbl_pr = table._element.tblPr
    borders = tbl_pr.find(qn("w:tblBorders"))
    if borders is not None:
        tbl_pr.remove(borders)
    borders = OxmlElement("w:tblBorders")
    spec = {
        "top": {"val": "single", "sz": "12"},
        "left": {"val": "nil"},
        "bottom": {"val": "single", "sz": "12"},
        "right": {"val": "nil"},
        "insideH": {"val": "single", "sz": "6"},
        "insideV": {"val": "nil"},
    }
    for edge, attrs in spec.items():
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), attrs["val"])
        if attrs["val"] != "nil":
            el.set(qn("w:sz"), attrs["sz"])
            el.set(qn("w:space"), "0")
            el.set(qn("w:color"), "auto")
        borders.append(el)
    tbl_pr.append(borders)


def set_table_no_borders(table) -> None:
    tbl_pr = table._element.tblPr
    borders = tbl_pr.find(qn("w:tblBorders"))
    if borders is not None:
        tbl_pr.remove(borders)
    borders = OxmlElement("w:tblBorders")
    for edge in ["top", "left", "bottom", "right", "insideH", "insideV"]:
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "nil")
        borders.append(el)
    tbl_pr.append(borders)


def add_table(document: Document, resource: Resource) -> None:
    document.add_paragraph("")
    caption = document.add_paragraph(style="ThesisCaption")
    cap_run = caption.add_run(normalize_resource_label(resource.rid))
    set_run_font(cap_run, 10.5, bold=True)

    with resource.path.open(encoding="utf-8-sig") as fp:
        rows = list(csv.reader(fp))
    if not rows:
        return

    table = document.add_table(rows=len(rows), cols=max(len(r) for r in rows))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = True
    set_table_borders(table)

    for r_idx, row in enumerate(rows):
        for c_idx in range(len(table.columns)):
            value = row[c_idx] if c_idx < len(row) else ""
            set_cell_text(table.cell(r_idx, c_idx), value, bold=r_idx == 0)


def add_figure(document: Document, resource: Resource, caption_text: str) -> None:
    p = document.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run()
    run.add_picture(str(resource.path), width=Cm(FIGURE_MAX_WIDTH_CM))

    cap = document.add_paragraph(style="ThesisCaption")
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap_run = cap.add_run(caption_text)
    set_run_font(cap_run, 10.5, bold=True)
    document.add_paragraph("")


def add_figure_object(
    document: Document,
    resource: Resource,
    caption_text: str,
    pending_objects: list[PendingEmbeddedObject],
) -> None:
    p = document.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    token = make_embedded_object_token(len(pending_objects) + 1)
    pending_objects.append(PendingEmbeddedObject(token=token, meta_path=resource.path))
    run = p.add_run(token)
    set_run_font(run, 12)

    cap = document.add_paragraph(style="ThesisCaption")
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap_run = cap.add_run(caption_text)
    set_run_font(cap_run, 10.5, bold=True)
    document.add_paragraph("")


def iter_meaningful_lines(lines: list[str], start: int) -> Iterable[tuple[int, str]]:
    for idx in range(start, len(lines)):
        text = lines[idx].strip()
        if text:
            yield idx, text


def ensure_content_type_default(content_root, extension: str, content_type: str) -> None:
    if not extension or not content_type:
        return
    if extension.startswith("."):
        extension = extension[1:]
    existing = content_root.xpath(
        "./ct:Default[@Extension=$ext]",
        namespaces={"ct": CONTENT_TYPE_NS},
        ext=extension,
    )
    if existing:
        existing[0].set("ContentType", content_type)
        return
    node = etree.Element(f"{{{CONTENT_TYPE_NS}}}Default")
    node.set("Extension", extension)
    node.set("ContentType", content_type)
    content_root.append(node)


def next_relationship_id(rels_root) -> str:
    max_id = 0
    for rel in rels_root.findall(f"{{{PKG_REL_NS}}}Relationship"):
        rid = rel.get("Id", "")
        if rid.startswith("rId") and rid[3:].isdigit():
            max_id = max(max_id, int(rid[3:]))
    return f"rId{max_id + 1}"


def copy_part_file(source: Path, target_dir: Path, preferred_name: str) -> Path:
    target_dir.mkdir(parents=True, exist_ok=True)
    candidate = target_dir / preferred_name
    stem = Path(preferred_name).stem
    suffix = Path(preferred_name).suffix
    index = 1
    while candidate.exists():
        candidate = target_dir / f"{stem}_{index}{suffix}"
        index += 1
    shutil.copyfile(source, candidate)
    return candidate


def patch_docx_with_embedded_objects(output_path: Path, pending_objects: list[PendingEmbeddedObject]) -> None:
    if not pending_objects:
        return

    with tempfile.TemporaryDirectory(prefix="codex_docx_patch_") as tmpdir:
        tmp_root = Path(tmpdir)
        with ZipFile(output_path, "r") as archive:
            archive.extractall(tmp_root)

        document_xml = tmp_root / "word" / "document.xml"
        rels_xml = tmp_root / "word" / "_rels" / "document.xml.rels"
        content_types_xml = tmp_root / "[Content_Types].xml"

        document_root = etree.parse(str(document_xml)).getroot()
        rels_root = etree.parse(str(rels_xml)).getroot()
        content_root = etree.parse(str(content_types_xml)).getroot()

        for pending in pending_objects:
            meta = read_object_meta(pending.meta_path)
            object_src = CONTENT_PATH.parent / meta["object_file"]
            object_dst = copy_part_file(object_src, tmp_root / "word" / "embeddings", Path(meta["object_file"]).name)
            ensure_content_type_default(content_root, object_dst.suffix, meta.get("object_content_type"))

            object_rid = next_relationship_id(rels_root)
            object_rel = etree.Element(f"{{{PKG_REL_NS}}}Relationship")
            object_rel.set("Id", object_rid)
            object_rel.set("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject")
            object_rel.set("Target", f"embeddings/{object_dst.name}")
            rels_root.append(object_rel)

            preview_rid = None
            preview_rel_old = meta.get("preview_rel_id")
            if meta.get("preview_file"):
                preview_src = CONTENT_PATH.parent / meta["preview_file"]
                preview_dst = copy_part_file(preview_src, tmp_root / "word" / "media", Path(meta["preview_file"]).name)
                ensure_content_type_default(content_root, preview_dst.suffix, meta.get("preview_content_type"))

                preview_rid = next_relationship_id(rels_root)
                preview_rel = etree.Element(f"{{{PKG_REL_NS}}}Relationship")
                preview_rel.set("Id", preview_rid)
                preview_rel.set("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image")
                preview_rel.set("Target", f"media/{preview_dst.name}")
                rels_root.append(preview_rel)

            object_element = etree.fromstring(meta["xml"].encode("utf-8"))
            replacement_element = object_element
            if meta.get("run_xml"):
                replacement_element = etree.fromstring(meta["run_xml"].encode("utf-8"))

            for node in replacement_element.findall(".//o:OLEObject", namespaces=NSMAP):
                old = node.get(f"{{{REL_NS}}}id")
                if old == meta.get("object_rel_id"):
                    node.set(f"{{{REL_NS}}}id", object_rid)
            for node in replacement_element.findall(".//v:imagedata", namespaces=NSMAP):
                old = node.get(f"{{{REL_NS}}}id")
                if old == preview_rel_old and preview_rid:
                    node.set(f"{{{REL_NS}}}id", preview_rid)

            text_nodes = document_root.xpath(f"//w:t[text()='{pending.token}']", namespaces=NSMAP)
            if not text_nodes:
                raise ValueError(f"Missing embedded object token in output docx: {pending.token}")
            text_node = text_nodes[0]
            run = text_node.getparent()
            parent = run.getparent()
            if parent is None:
                raise ValueError(f"Missing parent for embedded object token run: {pending.token}")
            run_text = ''.join(run.xpath('.//w:t/text()', namespaces=NSMAP))
            if run_text.strip() == pending.token and replacement_element.tag == f"{{{WORD_NS}}}r":
                parent.replace(run, replacement_element)
            else:
                run.remove(text_node)
                run.append(object_element)

        etree.ElementTree(document_root).write(str(document_xml), encoding="UTF-8", xml_declaration=True, standalone="yes")
        etree.ElementTree(rels_root).write(str(rels_xml), encoding="UTF-8", xml_declaration=True, standalone="yes")
        etree.ElementTree(content_root).write(str(content_types_xml), encoding="UTF-8", xml_declaration=True, standalone="yes")

        rebuilt = output_path.with_suffix(".tmp.docx")
        with ZipFile(rebuilt, "w", ZIP_DEFLATED) as archive:
            for file_path in tmp_root.rglob("*"):
                if file_path.is_file():
                    archive.write(file_path, file_path.relative_to(tmp_root).as_posix())
        rebuilt.replace(output_path)


def create_document() -> Document:
    document = Document()
    ensure_even_odd_headers(document)
    build_styles(document)
    configure_section(document.sections[0], "第1章  绪论", restart_page_number=True)
    return document


def resolve_inputs(base_dir: Path, format_path: Path | None = None) -> tuple[Path, Path, Path]:
    if (base_dir / "thesis_content.md").exists():
        extracted_dir = base_dir
        workspace_dir = base_dir.parent
    else:
        extracted_dir = base_dir / "文稿_extracted"
        workspace_dir = base_dir

    content_path = extracted_dir / "thesis_content.md"
    if not content_path.exists():
        raise FileNotFoundError(f"Missing content file: {content_path}")

    if format_path is None:
        format_path = workspace_dir / "格式要求说明.md"
    if not format_path.exists():
        raise FileNotFoundError(f"Missing format spec: {format_path}")

    return workspace_dir, extracted_dir, format_path


def rebuild(base_dir: Path, output_path: Path | None = None, format_path: Path | None = None) -> Path:
    workspace_dir, extracted_dir, _ = resolve_inputs(base_dir, format_path)
    global CONTENT_PATH
    CONTENT_PATH = extracted_dir / "thesis_content.md"
    lines = CONTENT_PATH.read_text(encoding="utf-8").splitlines()
    document = create_document()
    pending_objects: list[PendingEmbeddedObject] = []
    if output_path is None:
        output_path = workspace_dir / DEFAULT_OUTPUT_NAME
    current_section = document.sections[0]
    seen_first_chapter = False

    i = 0
    while i < len(lines):
        raw = lines[i]
        line = raw.strip()

        if not line or line == "---" or line.startswith("> 提取时间") or line == "# 论文内容":
            i += 1
            continue

        heading_match = HEADING_RE.match(line)
        if heading_match:
            level = len(heading_match.group(1))
            text = heading_match.group(2).strip()
            if level == 1:
                if seen_first_chapter:
                    current_section = document.add_section(WD_SECTION_START.ODD_PAGE)
                    configure_section(current_section, text)
                else:
                    seen_first_chapter = True
                    configure_section(current_section, text, restart_page_number=True)
                add_heading(document, level, text)
            elif level <= 6:
                add_heading(document, level, text)
            else:
                add_heading(document, 6, text)
            i += 1
            continue

        resource = parse_resource(line)
        if resource:
            if resource.kind == "equation":
                add_equation_paragraph(document, resource)
                i += 1
                continue
            if resource.kind == "equation_object":
                add_equation_object_paragraph(document, resource, pending_objects)
                i += 1
                continue
            if resource.kind == "table":
                add_table(document, resource)
                i += 1
                continue
            if resource.kind == "figure_object":
                caption = normalize_resource_label(resource.rid)
                for next_idx, next_text in iter_meaningful_lines(lines, i + 1):
                    if next_text.startswith("<!--"):
                        break
                    if short_caption_candidate(next_text, "图"):
                        caption = next_text.replace("-", ".")
                        i = next_idx
                        break
                    break
                add_figure_object(document, resource, caption, pending_objects)
                i += 1
                continue
            if resource.kind == "figure":
                caption = normalize_resource_label(resource.rid)
                for next_idx, next_text in iter_meaningful_lines(lines, i + 1):
                    if next_text.startswith("<!--"):
                        break
                    if short_caption_candidate(next_text, "图"):
                        caption = next_text.replace("-", ".")
                        i = next_idx
                        break
                    break
                add_figure(document, resource, caption)
                i += 1
                continue

        add_inline_mixed_paragraph(document, raw, pending_objects)
        i += 1

    document.save(str(output_path))
    patch_docx_with_embedded_objects(output_path, pending_objects)
    return output_path


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Rebuild thesis body DOCX from extracted markdown and assets.")
    parser.add_argument("base_dir", nargs="?", default=".", help="Workspace directory or extracted directory")
    parser.add_argument("--output", help="Optional output .docx path")
    parser.add_argument("--format", help="Optional path to 格式要求说明.md")
    return parser.parse_args()


if __name__ == "__main__":
    args = parse_args()
    out = rebuild(
        Path(args.base_dir).resolve(),
        Path(args.output).resolve() if args.output else None,
        Path(args.format).resolve() if args.format else None,
    )
    print(out)
