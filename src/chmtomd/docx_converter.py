from __future__ import annotations

import json
import html
import io
import posixpath
import re
import shutil
import zipfile
from dataclasses import dataclass, field
from pathlib import Path, PurePosixPath
from urllib.parse import quote
from xml.etree import ElementTree as ET

from .converter import ConversionError, ConversionOptions, ConversionSummary, clean_markdown, make_front_matter


NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "cp": "http://schemas.openxmlformats.org/package/2006/metadata/core-properties",
    "dc": "http://purl.org/dc/elements/1.1/",
    "dcterms": "http://purl.org/dc/terms/",
    "pic": "http://schemas.openxmlformats.org/drawingml/2006/picture",
    "o": "urn:schemas-microsoft-com:office:office",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
    "v": "urn:schemas-microsoft-com:vml",
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
}

DOCX_DOCUMENT = "word/document.xml"
DOCX_RELS = "word/_rels/document.xml.rels"
DOCX_NUMBERING = "word/numbering.xml"
DOCX_STYLES = "word/styles.xml"
DOCX_FOOTNOTES = "word/footnotes.xml"
DOCX_ENDNOTES = "word/endnotes.xml"
DOCX_CORE_PROPS = "docProps/core.xml"
DOCX_APP_PROPS = "docProps/app.xml"

@dataclass
class Relationship:
    rel_id: str
    rel_type: str
    target: str
    target_mode: str | None = None


@dataclass
class StyleInfo:
    style_id: str
    name: str = ""
    style_type: str = ""
    based_on: str | None = None


@dataclass
class NumberingLevel:
    fmt: str = "bullet"
    text: str = ""
    start: int = 1


@dataclass
class DocxPackage:
    path: Path
    archive: zipfile.ZipFile
    relationships: dict[str, Relationship]
    styles: dict[str, StyleInfo]
    numbering: dict[tuple[str, str], NumberingLevel]
    num_to_abstract: dict[str, str]
    footnotes: dict[str, ET.Element]
    endnotes: dict[str, ET.Element]
    metadata: dict[str, str]


@dataclass
class DocxContext:
    package: DocxPackage
    source: Path
    output_dir: Path
    content_dir: Path
    markdown_rel: Path
    media_dir: Path
    options: ConversionOptions
    title: str
    warnings: list[str] = field(default_factory=list)
    media_written: dict[str, str] = field(default_factory=dict)
    image_count: int = 0
    list_counters: dict[tuple[str, int], int] = field(default_factory=dict)
    footnote_order: list[str] = field(default_factory=list)
    endnote_order: list[str] = field(default_factory=list)


@dataclass
class ParsedTableCell:
    element: ET.Element
    start_col: int
    colspan: int = 1
    vmerge: str | None = None


def convert_docx_to_markdown(
    source: Path, output_dir: Path, options: ConversionOptions | None = None
) -> ConversionSummary:
    options = options or ConversionOptions()
    source = source.expanduser().resolve()
    output_dir = output_dir.expanduser().resolve()
    if options.publish_dir is not None:
        options.publish_dir = options.publish_dir.expanduser().resolve()

    if not source.exists():
        raise ConversionError(f"source does not exist: {source}")
    if source.suffix.lower() != ".docx":
        raise ConversionError(f"source is not a .docx file: {source}")

    prepare_docx_output_dir(output_dir, options.overwrite)

    try:
        archive = zipfile.ZipFile(source)
    except zipfile.BadZipFile as exc:
        raise ConversionError(f"invalid .docx file: {source}") from exc

    with archive:
        if DOCX_DOCUMENT not in archive.namelist():
            raise ConversionError(f"invalid .docx file, missing {DOCX_DOCUMENT}: {source}")

        package = load_docx_package(source, archive)
        title = options.title or package.metadata.get("title") or source.stem
        markdown_rel = Path(f"{source.stem}.md")
        context = DocxContext(
            package=package,
            source=source,
            output_dir=output_dir,
            content_dir=output_dir / "content",
            markdown_rel=markdown_rel,
            media_dir=output_dir / "content" / "media",
            options=options,
            title=title,
        )
        context.content_dir.mkdir(parents=True, exist_ok=True)
        markdown = render_docx_document(context)
        write_docx_outputs(context, markdown)

    publish_dir = options.publish_dir
    if publish_dir is not None:
        write_docx_publish_package(output_dir, publish_dir, options.overwrite)

    return ConversionSummary(
        source=source,
        output_dir=output_dir,
        pages_converted=1,
        assets_copied=len(context.media_written),
        warning_count=len(context.warnings),
        broken_link_count=0,
        publish_dir=publish_dir,
    )


def load_docx_package(path: Path, archive: zipfile.ZipFile) -> DocxPackage:
    return DocxPackage(
        path=path,
        archive=archive,
        relationships=load_relationships(archive, DOCX_RELS),
        styles=load_styles(archive),
        numbering=load_numbering_levels(archive),
        num_to_abstract=load_number_to_abstract_map(archive),
        footnotes=load_notes(archive, DOCX_FOOTNOTES),
        endnotes=load_notes(archive, DOCX_ENDNOTES),
        metadata=load_metadata(archive),
    )


def load_relationships(archive: zipfile.ZipFile, name: str) -> dict[str, Relationship]:
    if name not in archive.namelist():
        return {}
    root = ET.fromstring(archive.read(name))
    relationships: dict[str, Relationship] = {}
    for rel in root.findall("rel:Relationship", NS):
        rel_id = rel.get("Id")
        if not rel_id:
            continue
        relationships[rel_id] = Relationship(
            rel_id=rel_id,
            rel_type=rel.get("Type", ""),
            target=rel.get("Target", ""),
            target_mode=rel.get("TargetMode"),
        )
    return relationships


def load_styles(archive: zipfile.ZipFile) -> dict[str, StyleInfo]:
    if DOCX_STYLES not in archive.namelist():
        return {}
    root = ET.fromstring(archive.read(DOCX_STYLES))
    styles: dict[str, StyleInfo] = {}
    for style in root.findall("w:style", NS):
        style_id = attr(style, "w:styleId")
        if not style_id:
            continue
        name_el = style.find("w:name", NS)
        based_on_el = style.find("w:basedOn", NS)
        styles[style_id] = StyleInfo(
            style_id=style_id,
            name=attr(name_el, "w:val") if name_el is not None else "",
            style_type=attr(style, "w:type") or "",
            based_on=attr(based_on_el, "w:val") if based_on_el is not None else None,
        )
    return styles


def load_number_to_abstract_map(archive: zipfile.ZipFile) -> dict[str, str]:
    if DOCX_NUMBERING not in archive.namelist():
        return {}
    root = ET.fromstring(archive.read(DOCX_NUMBERING))
    mapping: dict[str, str] = {}
    for num in root.findall("w:num", NS):
        num_id = attr(num, "w:numId")
        abstract_el = num.find("w:abstractNumId", NS)
        abstract_id = attr(abstract_el, "w:val") if abstract_el is not None else None
        if num_id and abstract_id:
            mapping[num_id] = abstract_id
    return mapping


def load_numbering_levels(archive: zipfile.ZipFile) -> dict[tuple[str, str], NumberingLevel]:
    if DOCX_NUMBERING not in archive.namelist():
        return {}
    root = ET.fromstring(archive.read(DOCX_NUMBERING))
    levels: dict[tuple[str, str], NumberingLevel] = {}
    for abstract in root.findall("w:abstractNum", NS):
        abstract_id = attr(abstract, "w:abstractNumId")
        if not abstract_id:
            continue
        for level in abstract.findall("w:lvl", NS):
            ilvl = attr(level, "w:ilvl") or "0"
            fmt_el = level.find("w:numFmt", NS)
            text_el = level.find("w:lvlText", NS)
            start_el = level.find("w:start", NS)
            levels[(abstract_id, ilvl)] = NumberingLevel(
                fmt=(attr(fmt_el, "w:val") if fmt_el is not None else None) or "bullet",
                text=(attr(text_el, "w:val") if text_el is not None else None) or "",
                start=parse_int(attr(start_el, "w:val"), 1) if start_el is not None else 1,
            )
    return levels


def load_notes(archive: zipfile.ZipFile, name: str) -> dict[str, ET.Element]:
    if name not in archive.namelist():
        return {}
    root = ET.fromstring(archive.read(name))
    notes: dict[str, ET.Element] = {}
    tag_name = "footnote" if name == DOCX_FOOTNOTES else "endnote"
    for note in root.findall(f"w:{tag_name}", NS):
        note_id = attr(note, "w:id")
        note_type = attr(note, "w:type")
        if note_id and note_type not in {"separator", "continuationSeparator"}:
            notes[note_id] = note
    return notes


def load_metadata(archive: zipfile.ZipFile) -> dict[str, str]:
    metadata: dict[str, str] = {}
    if DOCX_CORE_PROPS in archive.namelist():
        root = ET.fromstring(archive.read(DOCX_CORE_PROPS))
        for key, selector in {
            "title": "dc:title",
            "subject": "dc:subject",
            "creator": "dc:creator",
            "description": "dc:description",
            "keywords": "cp:keywords",
            "last_modified_by": "cp:lastModifiedBy",
            "created": "dcterms:created",
            "modified": "dcterms:modified",
        }.items():
            value = text_of(root.find(selector, NS))
            if value:
                metadata[key] = value
    if DOCX_APP_PROPS in archive.namelist():
        root = ET.fromstring(archive.read(DOCX_APP_PROPS))
        for child in root:
            local = local_name(child.tag)
            value = text_of(child)
            if value:
                metadata[f"app_{local}"] = value
    return metadata


def render_docx_document(context: DocxContext) -> str:
    root = ET.fromstring(context.package.archive.read(DOCX_DOCUMENT))
    body = root.find("w:body", NS)
    if body is None:
        return ""

    blocks: list[str] = []
    for child in body:
        tag = local_name(child.tag)
        if tag == "p":
            rendered = render_paragraph(context, child)
        elif tag == "tbl":
            rendered = render_table(context, child)
        else:
            rendered = ""
        if rendered:
            blocks.append(rendered)

    note_blocks = render_notes(context)
    if note_blocks:
        blocks.append(note_blocks)
    return clean_markdown("\n\n".join(blocks))


def render_paragraph(context: DocxContext, paragraph: ET.Element, in_table: bool = False) -> str:
    text = render_paragraph_inlines(context, paragraph, html_inline=in_table).strip()
    if not text:
        return ""

    style_id = paragraph_style_id(paragraph)
    style_name = resolve_style_name(context, style_id)
    heading_level = paragraph_heading_level(paragraph, style_id, style_name)
    if heading_level is not None:
        return f"{'#' * heading_level} {text}"

    num_id, ilvl = paragraph_numbering(paragraph)
    if num_id is not None:
        marker = next_list_marker(context, num_id, ilvl)
        indent = "  " * ilvl
        return f"{indent}{marker} {text}"

    if style_name and "quote" in style_name.casefold():
        return "\n".join(f"> {line}" if line else ">" for line in text.splitlines())

    if style_name and any(token in style_name.casefold() for token in ("code", "source", "程序", "代码")):
        language = ""
        return f"```{language}\n{strip_inline_markup(text)}\n```"

    if in_table:
        return text.replace("\n", "<br>")
    return escape_block_markers(text)


def render_paragraph_inlines(
    context: DocxContext, paragraph: ET.Element, html_inline: bool = False
) -> str:
    parts: list[str] = []
    for child in paragraph:
        tag = local_name(child.tag)
        if tag == "r":
            parts.append(render_run(context, child, html_inline=html_inline))
        elif tag == "hyperlink":
            parts.append(render_hyperlink(context, child, html_inline=html_inline))
        elif tag == "bookmarkStart":
            bookmark = attr(child, "w:name")
            if bookmark and not bookmark.startswith("_"):
                parts.append(f'<a id="{html.escape(bookmark, quote=True)}"></a>')
        elif tag == "fldSimple":
            parts.append(render_nested_inlines(context, child, html_inline=html_inline))
        elif tag in {"smartTag", "sdt"}:
            parts.append(render_nested_inlines(context, child, html_inline=html_inline))
    return "".join(parts)


def render_nested_inlines(context: DocxContext, element: ET.Element, html_inline: bool = False) -> str:
    parts: list[str] = []
    for child in element:
        tag = local_name(child.tag)
        if tag == "r":
            parts.append(render_run(context, child, html_inline=html_inline))
        else:
            parts.append(render_nested_inlines(context, child, html_inline=html_inline))
    return "".join(parts)


def plain_nested_inlines(element: ET.Element) -> str:
    parts: list[str] = []
    for child in element:
        tag = local_name(child.tag)
        if tag == "r":
            parts.append(plain_text_of_run(child))
        else:
            parts.append(plain_nested_inlines(child))
    return "".join(parts)


def render_run(context: DocxContext, run: ET.Element, html_inline: bool = False) -> str:
    parts: list[str] = []
    for child in run:
        tag = local_name(child.tag)
        if tag in {"rPr", "lastRenderedPageBreak"}:
            continue
        if tag == "t":
            text = child.text or ""
            parts.append(html.escape(text) if html_inline else escape_markdown_text(text))
        elif tag == "tab":
            parts.append("    ")
        elif tag in {"br", "cr"}:
            parts.append("<br>" if html_inline else "  \n")
        elif tag == "drawing":
            parts.append(render_drawing(context, child, html_inline=html_inline))
        elif tag == "pict":
            parts.append(render_vml_picture(context, child, html_inline=html_inline))
        elif tag == "object":
            parts.append(render_object(context, child))
        elif tag == "footnoteReference":
            note_id = attr(child, "w:id")
            if note_id:
                context.footnote_order.append(note_id)
                parts.append(f"[^{note_id}]")
        elif tag == "endnoteReference":
            note_id = attr(child, "w:id")
            if note_id:
                context.endnote_order.append(note_id)
                parts.append(f"[^{note_id}]")
    return apply_run_formatting(run, "".join(parts), html_inline=html_inline)


def render_hyperlink(context: DocxContext, hyperlink: ET.Element, html_inline: bool = False) -> str:
    label = render_nested_inlines(context, hyperlink, html_inline=html_inline).strip()
    if not label:
        return ""
    rel_id = attr(hyperlink, "r:id")
    anchor = attr(hyperlink, "w:anchor")
    if rel_id and rel_id in context.package.relationships:
        target = context.package.relationships[rel_id].target
    elif anchor:
        target = f"#{anchor}"
    else:
        return label
    if html_inline:
        return f'<a href="{html.escape(escape_url(target), quote=True)}">{label}</a>'
    return f"[{label}]({escape_url(target)})"


def render_drawing(context: DocxContext, drawing: ET.Element, html_inline: bool = False) -> str:
    blip = drawing.find(".//a:blip", NS)
    if blip is None:
        return ""
    rel_id = attr(blip, "r:embed") or attr(blip, "r:link")
    if not rel_id:
        return ""
    alt = ""
    doc_pr = drawing.find(".//wp:docPr", NS)
    if doc_pr is not None:
        alt = attr(doc_pr, "descr") or attr(doc_pr, "title") or attr(doc_pr, "name") or ""
    return write_media_reference(context, rel_id, alt, html_inline=html_inline)


def render_vml_picture(context: DocxContext, pict: ET.Element, html_inline: bool = False) -> str:
    image = pict.find(".//v:imagedata", NS)
    if image is None:
        return ""
    rel_id = attr(image, "r:id")
    if not rel_id:
        return ""
    alt = attr(image, "o:title") or ""
    return write_media_reference(context, rel_id, alt, html_inline=html_inline)


def render_object(context: DocxContext, object_el: ET.Element) -> str:
    ole = object_el.find(".//o:OLEObject", NS)
    package_rel_id = attr(ole, "r:id") if ole is not None else None
    preview_el = object_el.find(".//v:imagedata", NS)
    preview_rel_id = attr(preview_el, "r:id") if preview_el is not None else None

    preview = ""
    if preview_rel_id:
        preview = write_media_reference(context, preview_rel_id, "嵌入对象预览")

    if not package_rel_id:
        return preview

    rel = context.package.relationships.get(package_rel_id)
    if rel is None:
        context.warnings.append(f"embedded object relationship not found: {package_rel_id}")
        return preview

    zip_name = normalize_docx_target("word", rel.target)
    package_path = write_related_asset(context, package_rel_id)
    package_link = ""
    if package_path:
        package_link = f"[原始嵌入电子表格]({encode_url_path(package_path)})"
        if preview:
            preview = f"[{preview}]({encode_url_path(package_path)})"

    rendered_package = ""
    if zip_name.lower().endswith(".xlsx"):
        rendered_package = render_embedded_xlsx(context, zip_name)

    blocks = [part for part in (preview, rendered_package, package_link) if part]
    return "\n\n".join(blocks)


def write_media_reference(
    context: DocxContext, rel_id: str, alt: str, html_inline: bool = False
) -> str:
    rel = context.package.relationships.get(rel_id)
    if rel is None:
        context.warnings.append(f"image relationship not found: {rel_id}")
        return ""
    if rel.target_mode and rel.target_mode.lower() == "external":
        if html_inline:
            return html_img(alt, escape_url(rel.target))
        return f"![{escape_markdown_text(alt)}]({escape_url(rel.target)})"

    media_rel = write_related_asset(context, rel_id)
    if not media_rel:
        return ""
    if html_inline:
        return html_img(alt, encode_url_path(media_rel))
    return f"![{escape_markdown_text(alt)}]({encode_url_path(media_rel)})"


def write_related_asset(context: DocxContext, rel_id: str) -> str:
    rel = context.package.relationships.get(rel_id)
    if rel is None:
        context.warnings.append(f"relationship not found: {rel_id}")
        return ""
    if rel.target_mode and rel.target_mode.lower() == "external":
        context.warnings.append(f"external relationship cannot be copied: {rel.target}")
        return ""

    zip_name = normalize_docx_target("word", rel.target)
    if zip_name not in context.package.archive.namelist():
        context.warnings.append(f"relationship target not found in docx: {zip_name}")
        return ""

    if zip_name not in context.media_written:
        context.media_dir.mkdir(parents=True, exist_ok=True)
        filename = unique_media_name(context, PurePosixPath(zip_name).name)
        destination = context.media_dir / filename
        destination.write_bytes(context.package.archive.read(zip_name))
        context.media_written[zip_name] = f"media/{filename}"
        context.image_count += 1
    return context.media_written[zip_name]


def render_embedded_xlsx(context: DocxContext, zip_name: str) -> str:
    try:
        workbook = zipfile.ZipFile(io.BytesIO(context.package.archive.read(zip_name)))
    except zipfile.BadZipFile:
        context.warnings.append(f"embedded workbook is not a valid xlsx package: {zip_name}")
        return ""

    with workbook:
        try:
            tables = xlsx_to_markdown_tables(workbook)
        except (KeyError, ET.ParseError, ValueError) as exc:
            context.warnings.append(f"could not parse embedded workbook {zip_name}: {exc}")
            return ""
    return "\n\n".join(table for table in tables if table)


def xlsx_to_markdown_tables(workbook: zipfile.ZipFile) -> list[str]:
    shared_strings = load_xlsx_shared_strings(workbook)
    workbook_root = ET.fromstring(workbook.read("xl/workbook.xml"))
    rels = load_relationships_from_xml(workbook.read("xl/_rels/workbook.xml.rels"))
    sheet_elements = [
        element
        for element in workbook_root.iter()
        if local_name(element.tag) == "sheet"
    ]

    tables: list[str] = []
    multiple_sheets = len(sheet_elements) > 1
    for sheet in sheet_elements:
        rel_id = attr(sheet, "r:id")
        if not rel_id or rel_id not in rels:
            continue
        target = normalize_docx_target("xl", rels[rel_id])
        if target not in workbook.namelist():
            continue
        rows = parse_xlsx_sheet(workbook.read(target), shared_strings)
        table = markdown_table(rows)
        if not table:
            continue
        sheet_name = sheet.get("name") or PurePosixPath(target).stem
        if multiple_sheets:
            table = f"#### {escape_markdown_text(sheet_name)}\n\n{table}"
        tables.append(table)
    return tables


def load_relationships_from_xml(data: bytes) -> dict[str, str]:
    root = ET.fromstring(data)
    relationships: dict[str, str] = {}
    for rel in root:
        if local_name(rel.tag) != "Relationship":
            continue
        rel_id = rel.get("Id")
        target = rel.get("Target")
        if rel_id and target:
            relationships[rel_id] = target
    return relationships


def load_xlsx_shared_strings(workbook: zipfile.ZipFile) -> list[str]:
    if "xl/sharedStrings.xml" not in workbook.namelist():
        return []
    root = ET.fromstring(workbook.read("xl/sharedStrings.xml"))
    strings: list[str] = []
    for item in root.iter():
        if local_name(item.tag) != "si":
            continue
        strings.append("".join(text.text or "" for text in item.iter() if local_name(text.tag) == "t"))
    return strings


def parse_xlsx_sheet(data: bytes, shared_strings: list[str]) -> list[list[str]]:
    root = ET.fromstring(data)
    rows_by_index: dict[int, dict[int, str]] = {}
    max_col = 0
    for row in root.iter():
        if local_name(row.tag) != "row":
            continue
        row_index = parse_int(row.get("r"), len(rows_by_index) + 1)
        cells: dict[int, str] = {}
        for cell in row:
            if local_name(cell.tag) != "c":
                continue
            col_index = column_index_from_cell_ref(cell.get("r") or "")
            if col_index == 0:
                col_index = len(cells) + 1
            max_col = max(max_col, col_index)
            cells[col_index] = xlsx_cell_value(cell, shared_strings)
        if any(value != "" for value in cells.values()):
            rows_by_index[row_index] = cells

    if not rows_by_index or max_col == 0:
        return []

    min_row = min(rows_by_index)
    max_row = max(rows_by_index)
    rows = [
        [rows_by_index.get(row_index, {}).get(col_index, "") for col_index in range(1, max_col + 1)]
        for row_index in range(min_row, max_row + 1)
    ]
    return trim_empty_table_edges(rows)


def xlsx_cell_value(cell: ET.Element, shared_strings: list[str]) -> str:
    cell_type = cell.get("t") or ""
    value_el = next((child for child in cell if local_name(child.tag) == "v"), None)
    if cell_type == "inlineStr":
        return "".join(text.text or "" for text in cell.iter() if local_name(text.tag) == "t").strip()
    if value_el is None or value_el.text is None:
        return ""
    raw = value_el.text
    if cell_type == "s":
        index = parse_int(raw, -1)
        if 0 <= index < len(shared_strings):
            return shared_strings[index].strip()
    if cell_type == "b":
        return "TRUE" if raw == "1" else "FALSE"
    return raw.strip()


def column_index_from_cell_ref(ref: str) -> int:
    value = 0
    for char in ref:
        if not char.isalpha():
            break
        value = value * 26 + (ord(char.upper()) - ord("A") + 1)
    return value


def trim_empty_table_edges(rows: list[list[str]]) -> list[list[str]]:
    while rows and not any(cell.strip() for cell in rows[0]):
        rows.pop(0)
    while rows and not any(cell.strip() for cell in rows[-1]):
        rows.pop()
    if not rows:
        return []

    max_cols = max(len(row) for row in rows)
    for row in rows:
        row.extend([""] * (max_cols - len(row)))
    while max_cols and not any(row[max_cols - 1].strip() for row in rows):
        max_cols -= 1
    return [row[:max_cols] for row in rows]


def markdown_table(rows: list[list[str]]) -> str:
    rows = trim_empty_table_edges([row[:] for row in rows])
    if not rows:
        return ""
    width = max(len(row) for row in rows)
    for row in rows:
        row.extend([""] * (width - len(row)))
    header = rows[0]
    body = rows[1:] or [[""] * width]
    lines = [
        "| " + " | ".join(escape_markdown_table_cell(cell) for cell in header) + " |",
        "| " + " | ".join("---" for _ in header) + " |",
    ]
    lines.extend(
        "| " + " | ".join(escape_markdown_table_cell(cell) for cell in row) + " |"
        for row in body
    )
    return "\n".join(lines)


def escape_markdown_table_cell(value: str) -> str:
    return value.replace("\\", "\\\\").replace("|", "\\|").replace("\n", "<br>").strip()


def unique_media_name(context: DocxContext, name: str) -> str:
    stem = Path(name).stem or "image"
    suffix = Path(name).suffix or ".bin"
    candidate = f"{stem}{suffix}"
    used = {PurePosixPath(value).name.casefold() for value in context.media_written.values()}
    counter = 2
    while candidate.casefold() in used:
        candidate = f"{stem}-{counter}{suffix}"
        counter += 1
    return candidate


def apply_run_formatting(run: ET.Element, text: str, html_inline: bool = False) -> str:
    if not text:
        return ""
    rpr = run.find("w:rPr", NS)
    if rpr is None:
        return text
    if has_on_property(rpr, "w:vertAlign", values={"superscript"}):
        text = wrap_html_inline("sup", text)
    if has_on_property(rpr, "w:vertAlign", values={"subscript"}):
        text = wrap_html_inline("sub", text)
    if has_on_property(rpr, "w:strike") or has_on_property(rpr, "w:dstrike"):
        text = wrap_html_inline("s", text) if html_inline else f"~~{text}~~"
    if has_on_property(rpr, "w:u"):
        text = wrap_html_inline("u", text)
    if is_code_run(rpr):
        text = wrap_html_inline("code", text) if html_inline else wrap_code(text)
    if has_on_property(rpr, "w:i"):
        text = wrap_html_inline("em", text) if html_inline else f"*{text}*"
    if has_on_property(rpr, "w:b"):
        text = wrap_html_inline("strong", text) if html_inline else f"**{text}**"
    return text


def render_table(context: DocxContext, table: ET.Element) -> str:
    code_block = render_code_table(table)
    if code_block:
        return code_block

    rows = parse_table_rows(table)
    rendered: list[str] = ["<table>"]
    for row_index, row in enumerate(rows):
        rendered.append("<tr>")
        for cell in row:
            if cell.vmerge == "continue":
                continue
            rowspan = table_cell_rowspan(rows, row_index, cell.start_col)
            attrs = []
            if cell.colspan > 1:
                attrs.append(f'colspan="{cell.colspan}"')
            if rowspan > 1:
                attrs.append(f'rowspan="{rowspan}"')
            attr_text = (" " + " ".join(attrs)) if attrs else ""
            content = render_table_cell(context, cell.element)
            rendered.append(f"<td{attr_text}>{content}</td>")
        rendered.append("</tr>")
    rendered.append("</table>")
    return "\n".join(rendered)


def render_code_table(table: ET.Element) -> str:
    rows = parse_table_rows(table)
    if len(rows) != 1:
        return ""
    cells = [cell for cell in rows[0] if cell.vmerge != "continue"]
    if len(cells) != 1:
        return ""

    text = plain_text_of_cell(cells[0].element).replace("\u00a0", " ")
    lines = [line.rstrip() for line in text.splitlines()]
    while lines and not lines[0].strip():
        lines.pop(0)
    while lines and not lines[-1].strip():
        lines.pop()
    if not lines:
        return ""

    first = lines[0].strip()
    language = ""
    body_lines = lines
    if first.startswith(("flowchart ", "graph ", "sequenceDiagram", "classDiagram", "stateDiagram")):
        language = "mermaid"
    elif first.casefold() == "plain text":
        language = "text"
        body_lines = lines[1:]
    else:
        return ""

    body = "\n".join(body_lines).strip("\n")
    return fenced_code_block(language, body)


def parse_table_rows(table: ET.Element) -> list[list[ParsedTableCell]]:
    rows: list[list[ParsedTableCell]] = []
    for tr in table.findall("w:tr", NS):
        cells: list[ParsedTableCell] = []
        col = 0
        for tc in tr.findall("w:tc", NS):
            grid_span_el = tc.find("w:tcPr/w:gridSpan", NS)
            colspan = parse_int(attr(grid_span_el, "w:val"), 1) if grid_span_el is not None else 1
            vmerge_el = tc.find("w:tcPr/w:vMerge", NS)
            vmerge = None
            if vmerge_el is not None:
                vmerge = attr(vmerge_el, "w:val") or "continue"
            cells.append(ParsedTableCell(tc, col, max(1, colspan), vmerge))
            col += max(1, colspan)
        rows.append(cells)
    return rows


def plain_text_of_cell(cell: ET.Element) -> str:
    blocks: list[str] = []
    for child in cell:
        tag = local_name(child.tag)
        if tag == "p":
            text = plain_text_of_paragraph(child)
        elif tag == "tbl":
            text = "\n".join(plain_text_of_cell(nested.element) for row in parse_table_rows(child) for nested in row)
        else:
            text = ""
        if text:
            blocks.append(text)
    return "\n\n".join(blocks)


def plain_text_of_paragraph(paragraph: ET.Element) -> str:
    parts: list[str] = []
    for child in paragraph:
        tag = local_name(child.tag)
        if tag == "r":
            parts.append(plain_text_of_run(child))
        else:
            parts.append(plain_nested_inlines(child))
    return "".join(parts)


def plain_text_of_run(run: ET.Element) -> str:
    parts: list[str] = []
    for child in run:
        tag = local_name(child.tag)
        if tag == "t":
            parts.append(child.text or "")
        elif tag == "tab":
            parts.append("    ")
        elif tag in {"br", "cr"}:
            parts.append("\n")
    return "".join(parts)


def table_cell_rowspan(rows: list[list[ParsedTableCell]], row_index: int, start_col: int) -> int:
    rowspan = 1
    for next_row in rows[row_index + 1 :]:
        continued = next(
            (cell for cell in next_row if cell.start_col == start_col and cell.vmerge == "continue"),
            None,
        )
        if continued is None:
            break
        rowspan += 1
    return rowspan


def render_table_cell(context: DocxContext, cell: ET.Element) -> str:
    blocks: list[str] = []
    for child in cell:
        tag = local_name(child.tag)
        if tag == "p":
            rendered = render_paragraph(context, child, in_table=True)
        elif tag == "tbl":
            rendered = render_table(context, child)
        else:
            rendered = ""
        if rendered:
            blocks.append(rendered)
    return "<br>".join(blocks)


def render_notes(context: DocxContext) -> str:
    lines: list[str] = []
    for note_id in dedupe_preserve_order(context.footnote_order):
        note = context.package.footnotes.get(note_id)
        if note is not None:
            lines.append(f"[^{note_id}]: {render_note_text(context, note)}")
    for note_id in dedupe_preserve_order(context.endnote_order):
        note = context.package.endnotes.get(note_id)
        if note is not None:
            lines.append(f"[^{note_id}]: {render_note_text(context, note)}")
    return "\n".join(lines)


def render_note_text(context: DocxContext, note: ET.Element) -> str:
    parts = [
        render_paragraph(context, paragraph)
        for paragraph in note.findall("w:p", NS)
    ]
    return " ".join(part.strip() for part in parts if part.strip())


def paragraph_style_id(paragraph: ET.Element) -> str | None:
    p_style = paragraph.find("w:pPr/w:pStyle", NS)
    return attr(p_style, "w:val") if p_style is not None else None


def resolve_style_name(context: DocxContext, style_id: str | None) -> str:
    if not style_id:
        return ""
    style = context.package.styles.get(style_id)
    return style.name if style is not None else style_id


def paragraph_heading_level(
    paragraph: ET.Element, style_id: str | None, style_name: str
) -> int | None:
    outline = paragraph.find("w:pPr/w:outlineLvl", NS)
    outline_level = parse_int(attr(outline, "w:val"), -1) if outline is not None else -1
    if 0 <= outline_level <= 8:
        return outline_level + 1

    candidates = [style_id or "", style_name or ""]
    for candidate in candidates:
        normalized = candidate.replace(" ", "").replace("_", "").casefold()
        match = re.search(r"(?:heading|标题)([1-6])", normalized)
        if match:
            return int(match.group(1))
    return None


def paragraph_numbering(paragraph: ET.Element) -> tuple[str | None, int]:
    num_pr = paragraph.find("w:pPr/w:numPr", NS)
    if num_pr is None:
        return None, 0
    num_id_el = num_pr.find("w:numId", NS)
    ilvl_el = num_pr.find("w:ilvl", NS)
    num_id = attr(num_id_el, "w:val") if num_id_el is not None else None
    ilvl = parse_int(attr(ilvl_el, "w:val"), 0) if ilvl_el is not None else 0
    return num_id, max(0, ilvl)


def next_list_marker(context: DocxContext, num_id: str, ilvl: int) -> str:
    abstract_id = context.package.num_to_abstract.get(num_id, "")
    level = context.package.numbering.get((abstract_id, str(ilvl)), NumberingLevel())
    if level.fmt in {"decimal", "decimalZero", "upperRoman", "lowerRoman", "upperLetter", "lowerLetter"}:
        key = (num_id, ilvl)
        if key not in context.list_counters:
            context.list_counters[key] = level.start
        else:
            context.list_counters[key] += 1
        for counter_key in list(context.list_counters):
            if counter_key[0] == num_id and counter_key[1] > ilvl:
                del context.list_counters[counter_key]
        return f"{format_ordered_marker(context.list_counters[key], level.fmt)}."
    return "-"


def format_ordered_marker(value: int, fmt: str) -> str:
    if fmt == "decimalZero":
        return f"{value:02d}"
    if fmt in {"upperLetter", "lowerLetter"}:
        marker = number_to_letters(value)
        return marker.upper() if fmt == "upperLetter" else marker.lower()
    if fmt in {"upperRoman", "lowerRoman"}:
        marker = number_to_roman(value)
        return marker.upper() if fmt == "upperRoman" else marker.lower()
    return str(value)


def number_to_letters(value: int) -> str:
    result = ""
    while value > 0:
        value -= 1
        result = chr(ord("a") + (value % 26)) + result
        value //= 26
    return result or "a"


def number_to_roman(value: int) -> str:
    numerals = [
        (1000, "m"),
        (900, "cm"),
        (500, "d"),
        (400, "cd"),
        (100, "c"),
        (90, "xc"),
        (50, "l"),
        (40, "xl"),
        (10, "x"),
        (9, "ix"),
        (5, "v"),
        (4, "iv"),
        (1, "i"),
    ]
    result = ""
    for number, roman in numerals:
        while value >= number:
            result += roman
            value -= number
    return result or "i"


def write_docx_outputs(context: DocxContext, markdown: str) -> None:
    front_matter = make_front_matter(
        {
            "title": context.title,
            "source_path": context.source.name,
            "source_format": "docx",
        }
    )
    markdown_path = context.content_dir / context.markdown_rel
    markdown_path.write_text(front_matter + markdown + "\n", encoding="utf-8")

    if context.options.copy_raw:
        raw_dir = context.output_dir / "_raw"
        raw_dir.mkdir(parents=True, exist_ok=True)
        shutil.copy2(context.source, raw_dir / context.source.name)

    write_docx_summary(context)
    write_docx_index(context)
    write_docx_metadata(context)
    write_docx_readme(context)
    write_docx_report(context)


def write_docx_summary(context: DocxContext) -> None:
    link = encode_url_path(posixpath.join("content", context.markdown_rel.as_posix()))
    lines = [f"# {context.title} Table of Contents", "", f"- [{context.title}]({link})"]
    (context.output_dir / "SUMMARY.md").write_text("\n".join(lines) + "\n", encoding="utf-8")


def write_docx_index(context: DocxContext) -> None:
    lines = ["# Index", "", "No document index was found in the `.docx` file."]
    (context.output_dir / "INDEX.md").write_text("\n".join(lines) + "\n", encoding="utf-8")


def write_docx_metadata(context: DocxContext) -> None:
    lines = [f"# {context.title} Metadata", "", f"Source: `{context.source.name}`", ""]
    if context.package.metadata:
        for key, value in sorted(context.package.metadata.items()):
            lines.append(f"- **{escape_markdown_text(key)}:** {escape_markdown_text(value)}")
    else:
        lines.append("_No document metadata was found._")
    (context.output_dir / "METADATA.md").write_text("\n".join(lines).rstrip() + "\n", encoding="utf-8")


def write_docx_readme(context: DocxContext) -> None:
    lines = [
        f"# {context.title}",
        "",
        f"Converted from `{context.source}`.",
        "",
        "## Files",
        "",
        f"- [Markdown content](content/{encode_url_path(context.markdown_rel.as_posix())})",
        "- [Table of contents](SUMMARY.md)",
        "- [Index](INDEX.md)",
        "- [Project metadata](METADATA.md)",
        "- [Conversion report](CONVERSION_REPORT.md)",
    ]
    if context.options.copy_raw:
        lines.append("- [Original DOCX](_raw/)")
    lines.extend(
        [
            "",
            "## Counts",
            "",
            "- Markdown pages: 1",
            f"- Extracted media assets: {len(context.media_written)}",
            f"- Warnings: {len(context.warnings)}",
        ]
    )
    (context.output_dir / "README.md").write_text("\n".join(lines) + "\n", encoding="utf-8")


def write_docx_report(context: DocxContext) -> None:
    report = {
        "source": str(context.source),
        "output_dir": str(context.output_dir),
        "pages_converted": 1,
        "assets_copied": len(context.media_written),
        "warnings": [{"path": context.source.name, "message": warning} for warning in context.warnings],
        "media": [
            {"source": source, "output": output}
            for source, output in sorted(context.media_written.items())
        ],
    }
    (context.output_dir / "conversion-report.json").write_text(
        json.dumps(report, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )

    lines = [
        "# Conversion Report",
        "",
        "- Pages converted: 1",
        f"- Assets copied: {len(context.media_written)}",
        f"- Warnings: {len(context.warnings)}",
        "",
        "## Media",
        "",
    ]
    if context.media_written:
        for source, output in sorted(context.media_written.items()):
            lines.append(f"- `{source}` -> `{output}`")
    else:
        lines.append("_No media assets extracted._")
    lines.extend(["", "## Warnings", ""])
    if context.warnings:
        lines.extend(f"- {escape_markdown_text(warning)}" for warning in context.warnings)
    else:
        lines.append("_No warnings._")
    (context.output_dir / "CONVERSION_REPORT.md").write_text(
        "\n".join(lines).rstrip() + "\n",
        encoding="utf-8",
    )


def write_docx_publish_package(output_dir: Path, publish_dir: Path, overwrite: bool) -> None:
    if publish_dir == output_dir or path_is_relative_to(publish_dir, output_dir):
        raise ConversionError("publish directory must not be inside the full output directory")
    if path_is_relative_to(output_dir, publish_dir):
        raise ConversionError("full output directory must not be inside the publish directory")
    if publish_dir.exists():
        if not publish_dir.is_dir():
            raise ConversionError(f"publish path exists and is not a directory: {publish_dir}")
        if any(publish_dir.iterdir()):
            if not overwrite:
                raise ConversionError(
                    f"publish directory is not empty: {publish_dir}. Use --overwrite to replace it."
                )
            shutil.rmtree(publish_dir)
    publish_dir.mkdir(parents=True, exist_ok=True)
    for filename in ("README.md", "SUMMARY.md", "INDEX.md", "METADATA.md"):
        source = output_dir / filename
        if source.exists():
            shutil.copy2(source, publish_dir / filename)
    shutil.copytree(output_dir / "content", publish_dir / "content")


def prepare_docx_output_dir(output_dir: Path, overwrite: bool) -> None:
    if output_dir.exists():
        if not output_dir.is_dir():
            raise ConversionError(f"output exists and is not a directory: {output_dir}")
        if any(output_dir.iterdir()):
            if not overwrite:
                raise ConversionError(
                    f"output directory is not empty: {output_dir}. Use --overwrite to replace it."
                )
            shutil.rmtree(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)


def normalize_docx_target(base_dir: str, target: str) -> str:
    target = target.replace("\\", "/")
    if target.startswith("/"):
        return posixpath.normpath(target.lstrip("/"))
    return posixpath.normpath(posixpath.join(base_dir, target))


def encode_url_path(path: str) -> str:
    return quote(path, safe="/:@%+?&=#-_.~")


def escape_url(value: str) -> str:
    return quote(value, safe="/:@%+?&=#-_.~")


def escape_markdown_text(text: str) -> str:
    return (
        text.replace("\\", "\\\\")
        .replace("[", "\\[")
        .replace("]", "\\]")
        .replace("*", "\\*")
        .replace("_", "\\_")
    )


def escape_block_markers(text: str) -> str:
    text = re.sub(r"(?m)^([ \t]{0,3})(#{1,6})(?=\s)", r"\1\\\2", text)
    text = re.sub(r"(?m)^([ \t]{0,3})([>+-])(?=\s)", r"\1\\\2", text)
    text = re.sub(r"(?m)^([ \t]{0,3})(\d+)([.)])(?=\s)", r"\1\2\\\3", text)
    return text


def strip_inline_markup(text: str) -> str:
    return re.sub(r"</?[^>]+>", "", text)


def wrap_code(text: str) -> str:
    if "`" not in text:
        return f"`{text}`"
    fence = "``"
    while fence in text:
        fence += "`"
    return f"{fence}{text}{fence}"


def fenced_code_block(language: str, text: str) -> str:
    fence = "```"
    while fence in text:
        fence += "`"
    return f"{fence}{language}\n{text}\n{fence}"


def wrap_html_inline(tag: str, text: str) -> str:
    return f"<{tag}>{text}</{tag}>"


def html_img(alt: str, src: str) -> str:
    return f'<img alt="{html.escape(alt, quote=True)}" src="{html.escape(src, quote=True)}">'


def is_code_run(rpr: ET.Element) -> bool:
    style_el = rpr.find("w:rStyle", NS)
    style = (attr(style_el, "w:val") if style_el is not None else "") or ""
    if "code" in style.casefold():
        return True
    fonts = rpr.find("w:rFonts", NS)
    font_names = [
        attr(fonts, "w:ascii") if fonts is not None else "",
        attr(fonts, "w:hAnsi") if fonts is not None else "",
        attr(fonts, "w:eastAsia") if fonts is not None else "",
    ]
    return any(font and font.casefold() in {"consolas", "courier new", "menlo", "monaco"} for font in font_names)


def has_on_property(element: ET.Element, selector: str, values: set[str] | None = None) -> bool:
    child = element.find(selector, NS)
    if child is None:
        return False
    value = attr(child, "w:val")
    if values is not None:
        return value in values
    return value not in {"0", "false", "off", "none"}


def attr(element: ET.Element | None, name: str) -> str | None:
    if element is None:
        return None
    if ":" not in name:
        return element.get(name)
    prefix, local = name.split(":", 1)
    namespace = NS[prefix]
    return element.get(f"{{{namespace}}}{local}")


def text_of(element: ET.Element | None) -> str:
    if element is None:
        return ""
    return " ".join(part.strip() for part in element.itertext() if part and part.strip())


def local_name(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def parse_int(value: str | None, default: int) -> int:
    if value is None:
        return default
    try:
        return int(value)
    except ValueError:
        return default


def path_is_relative_to(child: Path, parent: Path) -> bool:
    try:
        child.relative_to(parent)
    except ValueError:
        return False
    return True


def dedupe_preserve_order(values: list[str]) -> list[str]:
    seen: set[str] = set()
    result: list[str] = []
    for value in values:
        if value not in seen:
            seen.add(value)
            result.append(value)
    return result
