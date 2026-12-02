"""Build a DOCX from an evidence-reviewed manifest or audit an existing DOCX."""

import argparse
from collections import Counter
from dataclasses import dataclass
from hashlib import sha256
from io import BytesIO
import json
from pathlib import Path
import posixpath
import re
from urllib.parse import unquote, urlsplit
from zipfile import ZipFile

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt, RGBColor
from lxml import etree
from PIL import Image


TOKEN = re.compile(r"\{\{(cite|fig|tbl):([^{}]+)\}\}")
ANCHOR = "{{REPORT_BODY}}"
BRACKETS = str.maketrans("［］０１２３４５６７８９，－", "[]0123456789,-")
CITATION = re.compile(r"\[(\d+(?:\s*[-–—,，]\s*\d+)*)\]", re.ASCII)
NS = {prefix: qn(f"{prefix}:x").split("}")[0][1:] for prefix in ("w", "m", "wp", "r")}


def xml(name, attrs=None, text=None):
    node = OxmlElement(name)
    for key, value in (attrs or {}).items():
        node.set(qn(key), str(value))
    node.text = text
    return node


def field(paragraph, instruction, cached=""):
    start = xml("w:fldChar", {"w:fldCharType": "begin"})
    code = xml("w:instrText", text=f" {instruction} ")
    code.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    middle = xml("w:fldChar", {"w:fldCharType": "separate"})
    end = xml("w:fldChar", {"w:fldCharType": "end"})
    for part in (start, code, middle):
        paragraph.add_run()._r.append(part)
    if cached:
        paragraph.add_run(cached)
    paragraph.add_run()._r.append(end)


def defaults(document, settings):
    east_asia = settings.get("east_asia", "宋体")
    latin = settings.get("latin", "Times New Roman")
    size = settings.get("body_pt", 11)
    for name in ("Normal", "Title", "Heading 1", "Heading 2", "Heading 3", "Caption"):
        style = document.styles[name]
        style.font.name = latin
        style.font.color.rgb = RGBColor(0, 0, 0)
        style.font.size = Pt({"Title": 19, "Heading 1": 14, "Heading 2": 12, "Caption": 10}.get(name, size))
        style.element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), east_asia)
        for decorative_border in style.element.xpath("./w:pPr/w:pBdr"):
            decorative_border.getparent().remove(decorative_border)
    normal = document.styles["Normal"].paragraph_format
    normal.line_spacing = 1.25
    normal.space_after = Pt(6)
    document.styles["Caption"].font.italic = False
    document.styles["Caption"].font.bold = False
    document.styles["Caption"].paragraph_format.space_before = Pt(4)
    section = document.sections[0]
    section.page_width, section.page_height = Mm(210), Mm(297)
    section.top_margin = section.bottom_margin = Mm(23)
    section.left_margin = section.right_margin = Mm(24)


@dataclass(frozen=True)
class Reference:
    name: str
    label: str
    series: str
    number: int
    bookmark_id: int


def object_index(blocks, labels, bookmark_start):
    counters = Counter()
    result = {}
    for block in blocks:
        kind = block["type"]
        if kind not in ("figure", "table"):
            continue
        key = block["id"]
        if not re.fullmatch(r"[A-Za-z][A-Za-z0-9_]{0,24}", key) or key in result:
            raise ValueError(f"Invalid or repeated caption ID: {key}")
        counters[kind] += 1
        result[key] = Reference(
            f"ELR_{key}", labels[kind], "ELRFigure" if kind == "figure" else "ELRTable",
            counters[kind], bookmark_start + len(result),
        )
    return result


def write_text(paragraph, text, references, sources, seen, superscript):
    start = 0
    for match in TOKEN.finditer(text):
        paragraph.add_run(text[start:match.start()])
        kind, value = match.groups()
        if kind == "cite":
            numbers = value.split(",")
            if len(numbers) != len(set(numbers)) or any(n not in sources for n in numbers):
                raise ValueError(f"Unresolved or repeated bibliography number: {match.group()}")
            for number in map(int, numbers):
                if number not in seen:
                    seen.append(number)
            run = paragraph.add_run(f"[{value}]")
            if superscript:
                run.font.superscript = True
            else:
                run._r.get_or_add_rPr().append(xml("w:vertAlign", {"w:val": "baseline"}))
        else:
            item = references.get(value)
            if not item or item.series != {"fig": "ELRFigure", "tbl": "ELRTable"}[kind]:
                raise ValueError(f"Unresolved cross-reference: {match.group()}")
            paragraph.add_run(f"{item.label} ")
            field(paragraph, f"REF {item.name} \\h", str(item.number))
        start = match.end()
    paragraph.add_run(text[start:])


def caption(document, heading, reference, format_text):
    style = "Caption" if "Caption" in document.styles else "Normal"
    para = document.add_paragraph(style=style)
    para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    para.paragraph_format.keep_together = True
    para.add_run(f"{reference.label} ")
    para._p.append(xml("w:bookmarkStart", {"w:id": reference.bookmark_id, "w:name": reference.name}))
    field(para, f"SEQ {reference.series} \\* ARABIC", str(reference.number))
    para._p.append(xml("w:bookmarkEnd", {"w:id": reference.bookmark_id}))
    para.add_run("  ")
    format_text(para, heading)
    return para


def figure(document, block, reference, folder, available_width, available_height, warnings, format_text):
    file = folder / block["path"]
    with Image.open(file) as bitmap:
        width, height = bitmap.size
    requested = float(block.get("width_mm", 145))
    if requested <= 0:
        raise ValueError("Figure width must be positive")
    width_mm = min(requested, available_width, max(10, available_height - 35) * width / height)
    if width_mm < requested - 0.5:
        warnings.append(f"Figure {block['id']} reduced to {width_mm:.1f} mm to fit the page")
    dpi = width / (width_mm / 25.4)
    if dpi < 299:
        warnings.append(f"Figure {block['id']} effective resolution {dpi:.0f} DPI")
    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.keep_with_next = True
    paragraph.add_run().add_picture(str(file), width=Mm(width_mm))._inline.docPr.set("descr", block.get("alt", block["caption"]))
    caption(document, block["caption"], reference, format_text)


def table(document, block, reference, format_text):
    headers, rows = block["header"], block["rows"]
    if not headers or any(len(row) != len(headers) for row in rows):
        raise ValueError(f"Invalid table dimensions: {block['id']}")
    outer, header = [round(float(width) * 8) for width in block.get("rule_widths_pt", [1.5, 0.75])]
    if not (2 <= header <= outer <= 96):
        raise ValueError(f"Expected table rule widths from 0.25 to 12 pt, with outer >= header: {block['id']}")
    caption(document, block["caption"], reference, format_text).paragraph_format.keep_with_next = True
    grid = document.add_table(rows=1, cols=len(headers))
    grid.rows[0]._tr.get_or_add_trPr().append(xml("w:tblHeader"))
    borders = xml("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        style = {"w:val": "single", "w:sz": outer, "w:color": "000000"} if side in ("top", "bottom") else {"w:val": "nil"}
        borders.append(xml(f"w:{side}", style))
    grid._tbl.tblPr.insert_element_before(borders, "w:shd", "w:tblLayout", "w:tblLook")
    for index, row in enumerate([headers, *rows]):
        word_row = grid.rows[0] if index == 0 else grid.add_row()
        word_row._tr.get_or_add_trPr().append(xml("w:cantSplit"))
        for cell, value in zip(word_row.cells, row):
            para = cell.paragraphs[0]
            para.paragraph_format.space_before = para.paragraph_format.space_after = Pt(3)
            format_text(para, str(value))
            if index == 0:
                for run in para.runs:
                    run.bold = True
                para.paragraph_format.keep_with_next = True
                border = xml("w:tcBorders")
                cell._tc.get_or_add_tcPr().append(border)
                border.append(xml("w:bottom", {"w:val": "single", "w:sz": header, "w:color": "000000"}))


def equation(document, block):
    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    math = xml("m:oMath")

    def term(text):
        run = xml("m:r")
        run.append(xml("m:t", text=text))
        return run

    if "fraction" in block:
        prefix = block.get("prefix")
        if prefix:
            math.append(term(prefix))
        fraction = xml("m:f")
        for name, text in zip(("m:num", "m:den"), block["fraction"], strict=True):
            sub = xml(name)
            sub.append(term(text))
            fraction.append(sub)
        math.append(fraction)
    else:
        math.append(term(block["text"]))
    paragraph._p.append(math)


def fill_cover(document, anchor, fields):
    cover = []
    for node in document._element.body:
        if node is anchor._p or node.xpath("./w:pPr/w:sectPr"):
            break
        if node.tag == qn("w:p"):
            cover.append(node)
        else:
            cover.extend(node.xpath(".//w:p"))
    for field in fields:
        token, value = field["placeholder"], field["value"]
        if not token or not value or any(char in value for char in ("\n", "\r", "\t")):
            raise ValueError("Cover fields need a nonempty placeholder and a single-line value")
        matches = [p for p in cover if token in "".join(n.text or "" for n in p.xpath(".//w:t"))]
        if len(matches) != 1:
            raise ValueError(f"Expected one cover paragraph for {token!r}")
        paragraph = matches[0]
        candidates = [n for n in paragraph.xpath("./w:r/w:t") if token in (n.text or "")]
        if len(candidates) != 1 or candidates[0].text.count(token) != 1:
            raise ValueError(f"Cover placeholder must occur once in one plain text run: {token!r}")
        if field.get("center"):
            if "".join(n.text or "" for n in paragraph.xpath(".//w:t")).strip() != token:
                raise ValueError(f"Centering requires a dedicated value paragraph: {token!r}")
            if paragraph.xpath(".//w:tab | .//w:drawing | .//w:fldChar"):
                raise ValueError(f"Preserve template field layout and use scoped Word editing for {token!r}")
            paragraph.get_or_add_pPr().get_or_add_jc().set(qn("w:val"), "center")
        candidates[0].text = candidates[0].text.replace(token, value)


def build(manifest, output, course_template=None):
    spec = json.loads(manifest.read_text(encoding="utf-8-sig"))
    settings = spec.get("layout", {})
    base = (manifest.parent / spec["template"]).resolve() if spec.get("template") else None
    source = course_template or spec.get("course_template")
    source = (manifest.parent / source).resolve() if source else None
    if source and not base:
        raise ValueError("A course template was declared. Set template to the working DOCX with a body insertion slot.")
    if source and not source.is_file():
        raise ValueError(f"Course template does not exist: {source}")
    if output.exists():
        raise FileExistsError(f"Choose a new output path: {output}")
    if spec.get("cover_fields") and not base:
        raise ValueError("Cover fields require a template")
    document = Document(base) if base else Document()
    paragraph = None
    if base:
        matches = [para for para in document.paragraphs if para.text.strip() == ANCHOR]
        if len(matches) != 1:
            raise ValueError(f"Template needs exactly one body paragraph containing {ANCHOR}")
        paragraph = matches[0]
        if paragraph._p.xpath("./w:pPr/w:sectPr"):
            raise ValueError("The insertion slot must not carry a section break")
        anchor_section = next((p for p in paragraph._p.itersiblings() if p.tag == qn("w:sectPr")
                               or p.xpath("./w:pPr/w:sectPr")), None)
        if anchor_section is None:
            raise ValueError("Template has no section properties after the slot")
        section_node = anchor_section if anchor_section.tag == qn("w:sectPr") else anchor_section.xpath("./w:pPr/w:sectPr")[0]
        section = next(s for s in document.sections if s._sectPr is section_node)
        fill_cover(document, paragraph, spec.get("cover_fields", []))
    else:
        defaults(document, settings)
        section = document.sections[0]
    if "Report Contents" not in document.styles:
        style = document.styles.add_style("Report Contents", WD_STYLE_TYPE.PARAGRAPH)
        style.base_style = document.styles["Normal"]
        style.font.size = Pt(14)
        style.font.bold = True
        style.paragraph_format.keep_with_next = True
    body = document._element.body
    original = set(body)
    labels = {"figure": "Figure", "table": "Table", "contents": "Contents", "bibliography": "References"}
    labels.update(spec.get("labels", {}))
    blocks = spec["blocks"]
    existing_bookmarks = [int(b.get(qn("w:id"))) for b in body.xpath(".//w:bookmarkStart")]
    references = object_index(blocks, labels, max(existing_bookmarks, default=0) + 1)
    old_names = {b.get(qn("w:name"), "").lower() for b in body.xpath(".//w:bookmarkStart")}
    new_names = [r.name.lower() for r in references.values()]
    if old_names.intersection(new_names) or len(set(new_names)) != len(new_names):
        raise ValueError("Caption IDs conflict with existing or case-equivalent bookmarks")
    seen, warnings = [], []
    bibliography = spec.get("references", [])
    sources = {str(i): value.strip() for i, value in enumerate(bibliography, 1)}
    if any(not value for value in sources.values()):
        raise ValueError("Bibliography entries must not be blank")
    if spec.get("title"):
        document.add_paragraph(spec["title"], style="Title")
    if settings.get("toc", False):
        document.add_paragraph(labels["contents"], style="Report Contents")
        field(document.add_paragraph(), 'TOC \\o "1-3" \\h \\z \\u', labels["contents"])
    if settings.get("page_numbers", False):
        footer = section.footer
        if base and (footer.is_linked_to_previous or any(p.text or p._p.xpath(".//w:fldChar") for p in footer.paragraphs)):
            raise ValueError("Keep the template's existing or linked footer and omit page_numbers")
        page = footer.paragraphs[0]
        page.alignment = WD_ALIGN_PARAGRAPH.CENTER
        field(page, "PAGE", "1")
    usable_width = (section.page_width - section.left_margin - section.right_margin) / 36000
    usable_height = (section.page_height - section.top_margin - section.bottom_margin) / 36000

    def format_text(para, text):
        write_text(para, text, references, sources, seen, settings.get("superscript_citations", True))

    for block in blocks:
        kind = block["type"]
        if kind == "heading":
            level = block.get("level", 1)
            if level not in (1, 2, 3):
                raise ValueError("Heading levels must be 1, 2 or 3")
            document.add_heading(block["text"], level)
        elif kind == "text":
            para = document.add_paragraph()
            para.paragraph_format.keep_with_next = block.get("keep_with_next")
            format_text(para, block["text"])
        elif kind == "figure":
            figure(document, block, references[block["id"]], manifest.parent, usable_width, usable_height, warnings, format_text)
        elif kind == "table":
            table(document, block, references[block["id"]], format_text)
        elif kind == "equation":
            equation(document, block)
        elif kind == "page_break":
            document.add_page_break()
        else:
            raise ValueError(f"Unsupported block type: {kind}")
    if seen != list(range(1, len(sources) + 1)) and sources:
        warnings.append(f"Check bibliography coverage and first occurrence order. Cited: {seen}")
    if bibliography:
        document.add_heading(labels["bibliography"], 1)
        for index, entry in sources.items():
            entry_paragraph = document.add_paragraph()
            label = entry_paragraph.add_run(f"[{index}]")
            label._r.get_or_add_rPr().append(xml("w:vertAlign", {"w:val": "baseline"}))
            entry_paragraph.add_run(f" {entry}")
    if paragraph:
        for node in list(body):
            if node not in original:
                paragraph._p.addprevious(node)
        body.remove(paragraph._p)
    package = BytesIO()
    document.save(package)
    output.parent.mkdir(parents=True, exist_ok=True)
    with output.open("xb") as stream:
        stream.write(package.getbuffer())
    return warnings


def citation_audit(root, bibliography, superscript, styles_root=None):
    paragraphs = root.xpath("//w:p", namespaces=NS)
    in_bibliography = False
    sources, cited, issues, manual = set(), [], [], []
    markers = []
    styles = {} if styles_root is None else {
        style.get(qn("w:styleId")): style
        for style in styles_root.xpath("./w:style", namespaces=NS)
    }
    defaults = [] if styles_root is None else styles_root.xpath(
        "./w:docDefaults/w:rPrDefault/w:rPr/w:vertAlign/@w:val", namespaces=NS)
    normal_style = next((key for key, style in styles.items()
                         if style.get(qn("w:type")) == "paragraph"
                         and style.get(qn("w:default")) in ("1", "true", "on")), None)

    def alignment(node, style_ref, default=None):
        visited = set()
        direct = node.xpath("./w:rPr/w:vertAlign/@w:val", namespaces=NS) if style_ref == "w:rPr/w:rStyle" else []
        refs = node.xpath(f"./{style_ref}/@w:val", namespaces=NS)
        key = refs[0] if refs else default
        while not direct and key in styles and key not in visited:
            style = styles[key]
            visited.add(key)
            direct = style.xpath("./w:rPr/w:vertAlign/@w:val", namespaces=NS)
            parent = style.xpath("./w:basedOn/@w:val", namespaces=NS)
            key = parent[0] if parent else None
        return direct

    for index, para in enumerate(paragraphs, 1):
        spans, chunks = [], []
        offset = 0
        paragraph_style = alignment(para, "w:pPr/w:pStyle", normal_style) or defaults
        for run in para.xpath(".//w:r", namespaces=NS):
            content = "".join(run.xpath("./w:t/text()", namespaces=NS))
            direct = alignment(run, "w:rPr/w:rStyle") or paragraph_style
            field = bool(run.xpath("./w:fldChar | ./w:instrText", namespaces=NS))
            if field:
                content += "\x00"
            spans.append((offset, offset + len(content), direct == ["superscript"]))
            offset += len(content)
            chunks.append(content)
        value = "".join(chunks).translate(BRACKETS)
        if value.strip().casefold() in bibliography:
            in_bibliography = True
            continue
        if para.xpath("./w:pPr/w:pStyle[starts-with(@w:val,'Heading')]", namespaces=NS):
            in_bibliography = False
        entry = re.match(r"^\s*\[(\d+)\]\s*\S", value, re.ASCII) if in_bibliography else None
        if entry:
            n = int(entry[1])
            if n in sources:
                issues.append(f"Paragraph {index}: duplicate bibliography label [{n}]")
            sources.add(n)
            if any(a < entry.end(1) + 1 and b > entry.start(1) - 1 and high for a, b, high in spans):
                issues.append(f"Paragraph {index}: bibliography label [{n}] is superscript")
        for match in CITATION.finditer(value):
            if entry and match.start() < entry.end(1):
                continue
            if in_bibliography and re.fullmatch(r"\d{4}-\d{2}-\d{2}", match[1], re.ASCII):
                continue
            start, end = match.span()
            formats = [high for a, b, high in spans if a < end and b > start and a != b]
            if re.search(r"[A-Za-z_]\w*(?:\[\d+\])+$", value[:start], re.ASCII):
                continue
            if re.search(r"[A-Za-z_]\w*$", value[:start], re.ASCII):
                if re.match(r"\[\d+\]", value[end:]) or not any(formats):
                    if not re.match(r"\[\d+\]", value[end:]):
                        manual.append(f"Paragraph {index}: distinguish attached marker {match[0]} from an array index")
                    continue
            numbers = []
            for part in re.split(r"[,，]", match[1]):
                bounds = [int(n) for n in re.split(r"[-–—]", part)]
                if not 1 <= bounds[0] <= bounds[-1] or bounds[-1] - bounds[0] > 1000 or len(bounds) > 2:
                    issues.append(f"Paragraph {index}: invalid citation range {match[0]}")
                    continue
                numbers.extend(range(bounds[0], bounds[-1] + 1))
            cited.extend(numbers)
            markers.append({"paragraph": index, "marker": match[0], "superscript": bool(formats) and all(formats)})
            if superscript and not all(formats):
                issues.append(f"Paragraph {index}: {match[0]} needs full character-level superscript")
            if not superscript and any(formats):
                issues.append(f"Paragraph {index}: {match[0]} needs baseline formatting")
    for n in sorted(set(cited) - sources):
        issues.append(f"Missing bibliography entry [{n}]")
    return {"numeric_citations": markers, "bibliography_numbers": sorted(sources),
            "citation_issues": issues, "citation_manual": manual}


def audit(path, bibliography=None, superscript=True):
    with ZipFile(path) as archive:
        root = etree.fromstring(archive.read("word/document.xml"))
        style_root = (etree.fromstring(archive.read("word/styles.xml"))
                      if bibliography and "word/styles.xml" in archive.namelist() else None)
        footer_codes = []
        for name in archive.namelist():
            if re.fullmatch(r"word/footer\d+\.xml", name):
                footer = etree.fromstring(archive.read(name))
                footer_codes.extend(footer.xpath("//w:instrText/text() | //w:fldSimple/@w:instr", namespaces=NS))
        rels = etree.fromstring(archive.read("word/_rels/document.xml.rels"))
        rel_ids = set()
        names = set(archive.namelist())
        for rel in rels:
            target = rel.get("Target")
            if target is None:
                continue
            part = unquote(urlsplit(target).path)
            internal = part.lstrip("/") if part.startswith("/") else posixpath.normpath(posixpath.join("word", part))
            if rel.get("TargetMode") == "External" or internal in names:
                rel_ids.add(rel.get("Id"))
    def text(node):
        return "".join(node.xpath(".//w:t/text()", namespaces=NS))
    fields = root.xpath("//w:instrText/text() | //w:fldSimple/@w:instr", namespaces=NS)
    bookmarks = root.xpath("//w:bookmarkStart/@w:name", namespaces=NS)
    links = root.xpath("//w:hyperlink/@w:anchor", namespaces=NS)
    refs = [match.group(1) for code in fields if (match := re.match(r"\s*(?:REF|PAGEREF)\s+(\S+)", code))]
    stats = {
        "native_toc_fields": sum(bool(re.match(r"\s*TOC\s", code)) for code in fields),
        "native_caption_fields": sum(bool(re.match(r"\s*SEQ\s", code)) for code in fields),
        "native_page_fields": sum(bool(re.match(r"\s*PAGE(?:\s|$)", code)) for code in [*fields, *footer_codes]),
        "equations": len(root.xpath("//m:oMath", namespaces=NS)),
        "images": len(root.xpath("//wp:inline | //wp:anchor", namespaces=NS)),
        "tables": len(root.xpath("//w:tbl", namespaces=NS)),
        "bookmark_links": len(links),
        "cross_reference_fields": len(refs),
        "unresolved_local_targets": sorted(set(links + refs) - set(bookmarks)),
        "unresolved_relationships": sorted(set(root.xpath("//@r:id | //@r:embed | //@r:link", namespaces=NS)) - rel_ids),
        "superscript_bracket_runs": [],
        "superscript_array_indices": [],
        "unresolved_template_tokens": [],
    }
    for para in root.xpath("//w:p", namespaces=NS):
        value = text(para)
        if ANCHOR in value or TOKEN.search(value):
            stats["unresolved_template_tokens"].append(value)
        arrays = [match.span(1) for match in re.finditer(r"\b[A-Za-z_]\w*((?:\[\d+\]){2,})", value)]
        offset = 0
        array_flag = False
        for run in para.xpath(".//w:r", namespaces=NS):
            content = text(run)
            end = offset + len(content)
            if run.xpath("./w:rPr/w:vertAlign[@w:val='superscript']", namespaces=NS):
                if re.fullmatch(r"\[[\d,\s–-]+\]", content):
                    stats["superscript_bracket_runs"].append(content)
                if any(offset < stop and start < end for start, stop in arrays):
                    array_flag = True
            offset = end
        if array_flag:
            stats["superscript_array_indices"].append(value)
    if bibliography:
        stats.update(citation_audit(root, {title.strip().casefold() for title in bibliography}, superscript, style_root))
    return stats


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    modes = parser.add_subparsers(dest="mode", required=True)
    build_cmd = modes.add_parser("build")
    build_cmd.add_argument("manifest", type=Path)
    build_cmd.add_argument("output", type=Path)
    build_cmd.add_argument("--course-template", type=Path)
    audit_cmd = modes.add_parser("audit")
    audit_cmd.add_argument("docx", type=Path)
    audit_cmd.add_argument("--bibliography-heading", action="append", help="Enable numeric citation audit")
    audit_cmd.add_argument("--baseline-citations", action="store_true")
    args = parser.parse_args()
    try:
        if args.mode == "build":
            spec = json.loads(args.manifest.read_text(encoding="utf-8-sig"))
            sources = {}
            for role, value in (("course_template", args.course_template or spec.get("course_template")),
                                ("template", spec.get("template"))):
                if value:
                    path = (args.manifest.parent / value).resolve()
                    sources[role] = {"path": str(path), "sha256": sha256(path.read_bytes()).hexdigest()}
            warnings = build(args.manifest, args.output, args.course_template)
            print(json.dumps({"output": str(args.output.resolve()), "sources": sources}, ensure_ascii=True))
            for warning in warnings:
                print(f"Review: {warning}")
        else:
            result = audit(args.docx, args.bibliography_heading, not args.baseline_citations)
            print(json.dumps(result, ensure_ascii=True, indent=2))
            if any(result.get(key) for key in ("unresolved_local_targets", "unresolved_relationships",
                                               "unresolved_template_tokens", "citation_issues", "citation_manual")):
                return 2
    except (ValueError, KeyError, TypeError, OSError) as error:
        parser.exit(2, f"{error}\n")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
