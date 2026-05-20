from __future__ import annotations

import codecs
import html as html_lib
import json
import os
import posixpath
import re
import shutil
import subprocess
import tempfile
import unicodedata
from collections import Counter
from dataclasses import dataclass, field
from pathlib import Path, PurePosixPath
from typing import Any, Iterable
from urllib.parse import quote, unquote, urldefrag, urlsplit

try:
    from bs4 import BeautifulSoup
    from markdownify import markdownify
except ImportError as exc:  # pragma: no cover - exercised only in broken installs
    raise RuntimeError(
        "Missing Python dependencies. Install with: python3 -m pip install -e ."
    ) from exc

try:
    from charset_normalizer import from_bytes
except ImportError:  # pragma: no cover - charset-normalizer is a project dependency
    from_bytes = None


HTML_SUFFIXES = {".htm", ".html", ".xhtml", ".shtml"}
SITEMAP_SUFFIXES = {".hhc", ".hhk"}
PROJECT_SUFFIX = ".hhp"
MARKER_IMAGE_LABELS = {
    "progress_done.png": "标记: 任务完成",
    "symbol_right.png": "标记: 对号",
}
DEFAULT_FALLBACK_ENCODINGS = [
    "utf-8",
    "gb18030",
    "gbk",
    "big5",
    "cp950",
    "shift_jis",
    "euc-jp",
    "cp1252",
    "latin-1",
]
CHM_URL_PREFIX_RE = re.compile(r"^(?:mk:@MSITStore:|ms-its:|its:)", re.IGNORECASE)
META_CHARSET_RE = re.compile(
    rb"""(?ix)
    <meta\s+[^>]*charset\s*=\s*["']?\s*([a-z0-9._:\-]+)
    |
    charset\s*=\s*["']?\s*([a-z0-9._:\-]+)
    """
)
TAG_TOKEN_RE = re.compile(r"<\s*(/?)\s*(ul|li|param)\b([^>]*)>", re.IGNORECASE)
ATTR_RE = re.compile(
    r"""([^\s=]+)\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s"'=<>`]+))""",
    re.IGNORECASE,
)


class ConversionError(Exception):
    """A user-facing conversion failure."""


@dataclass
class ConversionOptions:
    extractor: str = "extract_chmLib"
    extract_dir: Path | None = None
    forced_encoding: str | None = None
    fallback_encodings: list[str] = field(default_factory=list)
    title: str | None = None
    overwrite: bool = False
    copy_raw: bool = True
    publish_dir: Path | None = None
    keep_temp: bool = False


@dataclass
class ConversionSummary:
    source: Path
    output_dir: Path
    pages_converted: int
    assets_copied: int
    warning_count: int
    broken_link_count: int
    publish_dir: Path | None = None


@dataclass
class DecodedText:
    text: str
    encoding: str
    replacement_count: int = 0
    warnings: list[str] = field(default_factory=list)


@dataclass
class LinkIssue:
    source: str
    target: str
    reason: str

    def as_dict(self) -> dict[str, str]:
        return {"source": self.source, "target": self.target, "reason": self.reason}


@dataclass
class FileWarning:
    path: str
    message: str

    def as_dict(self) -> dict[str, str]:
        return {"path": self.path, "message": self.message}


@dataclass
class FileEncoding:
    path: str
    encoding: str
    replacement_count: int = 0

    def as_dict(self) -> dict[str, Any]:
        return {
            "path": self.path,
            "encoding": self.encoding,
            "replacement_count": self.replacement_count,
        }


@dataclass
class SitemapNode:
    name: str
    local: str | None = None
    params: dict[str, str] = field(default_factory=dict)
    children: list["SitemapNode"] = field(default_factory=list)


@dataclass
class ConversionContext:
    source: Path
    extracted_dir: Path
    output_dir: Path
    content_dir: Path
    options: ConversionOptions
    all_files: list[Path] = field(default_factory=list)
    html_files: list[Path] = field(default_factory=list)
    asset_files: list[Path] = field(default_factory=list)
    rel_key_to_path: dict[str, Path] = field(default_factory=dict)
    rel_to_content_rel: dict[Path, Path] = field(default_factory=dict)
    warnings: list[FileWarning] = field(default_factory=list)
    link_issues: list[LinkIssue] = field(default_factory=list)
    encodings: Counter[str] = field(default_factory=Counter)
    file_encodings: list[FileEncoding] = field(default_factory=list)


def convert_chm_or_directory(
    source: Path, output_dir: Path, options: ConversionOptions | None = None
) -> ConversionSummary:
    options = options or ConversionOptions()
    source = source.expanduser().resolve()
    output_dir = output_dir.expanduser().resolve()
    if options.publish_dir is not None:
        options.publish_dir = options.publish_dir.expanduser().resolve()

    if not source.exists():
        raise ConversionError(f"source does not exist: {source}")
    if source.is_dir() and path_is_relative_to(output_dir, source):
        raise ConversionError(
            "output directory must not be inside the extracted source directory; "
            "that would mix generated files into the input tree."
        )

    prepare_output_dir(output_dir, options.overwrite)

    temp_dir: tempfile.TemporaryDirectory[str] | None = None
    extracted_dir: Path
    try:
        if source.is_dir():
            extracted_dir = source
        else:
            extracted_dir, temp_dir = extract_chm(source, options)

        context = ConversionContext(
            source=source,
            extracted_dir=extracted_dir,
            output_dir=output_dir,
            content_dir=output_dir / "content",
            options=options,
        )
        convert_extracted_directory(context)
        return ConversionSummary(
            source=source,
            output_dir=output_dir,
            pages_converted=len(context.html_files),
            assets_copied=len(context.asset_files),
            warning_count=len(context.warnings),
            broken_link_count=len(context.link_issues),
            publish_dir=options.publish_dir,
        )
    finally:
        if temp_dir is not None and not options.keep_temp:
            temp_dir.cleanup()


def convert_source_to_markdown(
    source: Path, output_dir: Path, options: ConversionOptions | None = None
) -> ConversionSummary:
    source = source.expanduser()
    if source.suffix.lower() == ".docx":
        from .docx_converter import convert_docx_to_markdown

        return convert_docx_to_markdown(source, output_dir, options)
    return convert_chm_or_directory(source, output_dir, options)


def prepare_output_dir(output_dir: Path, overwrite: bool) -> None:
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


def extract_chm(
    source: Path, options: ConversionOptions
) -> tuple[Path, tempfile.TemporaryDirectory[str] | None]:
    if source.suffix.lower() != ".chm":
        raise ConversionError(f"source is not a directory or .chm file: {source}")

    extractor = shutil.which(options.extractor) or (
        str(Path(options.extractor).expanduser())
        if Path(options.extractor).expanduser().exists()
        else None
    )
    if extractor is None:
        raise ConversionError(
            "cannot find extract_chmLib. Install chmlib/libchm-bin or pass --extractor /path/to/extract_chmLib."
        )

    temp_dir: tempfile.TemporaryDirectory[str] | None = None
    if options.extract_dir is not None:
        extracted_dir = options.extract_dir.expanduser().resolve()
        if extracted_dir.exists() and any(extracted_dir.iterdir()):
            if not options.overwrite:
                raise ConversionError(
                    f"extract directory is not empty: {extracted_dir}. Use --overwrite to replace it."
                )
            shutil.rmtree(extracted_dir)
        extracted_dir.mkdir(parents=True, exist_ok=True)
    else:
        temp_dir = tempfile.TemporaryDirectory(prefix="chmtomd-")
        extracted_dir = Path(temp_dir.name)

    result = subprocess.run(
        [extractor, str(source), str(extracted_dir)],
        text=True,
        capture_output=True,
        check=False,
    )
    if result.returncode != 0:
        stderr = result.stderr.strip()
        stdout = result.stdout.strip()
        detail = stderr or stdout or f"exit code {result.returncode}"
        raise ConversionError(f"extract_chmLib failed: {detail}")
    return extracted_dir, temp_dir


def convert_extracted_directory(context: ConversionContext) -> None:
    context.content_dir.mkdir(parents=True, exist_ok=True)
    scan_files(context)

    if context.options.copy_raw:
        copy_tree_contents(context.extracted_dir, context.output_dir / "_raw")

    for asset in context.asset_files:
        copy_asset(context, asset)

    for html in context.html_files:
        convert_html_file(context, html)

    title = context.options.title or detect_book_title(context)
    write_summary(context, title)
    write_index(context)
    write_metadata(context, title)
    write_readme(context, title)
    write_report(context)
    if context.options.publish_dir is not None:
        write_publish_package(context)


def scan_files(context: ConversionContext) -> None:
    files = sorted(
        (path for path in context.extracted_dir.rglob("*") if path.is_file()),
        key=lambda path: rel_posix(context.extracted_dir, path).casefold(),
    )
    context.all_files = files

    for path in files:
        rel = path.relative_to(context.extracted_dir)
        key = normalize_key(path_to_posix(rel))
        context.rel_key_to_path[key] = rel
        if is_html_document(path):
            context.html_files.append(path)
            context.rel_to_content_rel[rel] = rel.with_suffix(".md")
        else:
            context.asset_files.append(path)
            context.rel_to_content_rel[rel] = rel


def is_html_document(path: Path) -> bool:
    return path.suffix.lower() in HTML_SUFFIXES


def is_sitemap(path: Path, suffix: str | None = None) -> bool:
    path_suffix = path.suffix.lower()
    if suffix is not None:
        return path_suffix == suffix
    return path_suffix in SITEMAP_SUFFIXES


def copy_asset(context: ConversionContext, asset: Path) -> None:
    rel = asset.relative_to(context.extracted_dir)
    dest = context.content_dir / rel
    dest.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(asset, dest)


def convert_html_file(context: ConversionContext, path: Path) -> None:
    rel = path.relative_to(context.extracted_dir)
    output_rel = context.rel_to_content_rel[rel]
    output_path = context.content_dir / output_rel
    output_path.parent.mkdir(parents=True, exist_ok=True)

    decoded = read_text_detected(
        path,
        forced_encoding=context.options.forced_encoding,
        fallback_encodings=context.options.fallback_encodings,
    )
    context.encodings[decoded.encoding] += 1
    context.file_encodings.append(
        FileEncoding(path_to_posix(rel), decoded.encoding, decoded.replacement_count)
    )
    for warning in decoded.warnings:
        context.warnings.append(FileWarning(path_to_posix(rel), warning))

    soup = BeautifulSoup(decoded.text, "html.parser")
    normalize_exported_html(soup)
    preserve_explicit_anchors(soup)
    rewrite_document_links(context, soup, rel, output_rel)
    title = extract_title(soup) or rel.stem
    body = soup.body if soup.body is not None else soup

    markdown = markdownify(
        str(body),
        heading_style="ATX",
        bullets="-",
        strip=["script", "style"],
    )
    markdown = clean_markdown(markdown)
    front_matter = make_front_matter(
        {
            "title": title,
            "source_path": path_to_posix(rel),
            "source_encoding": decoded.encoding,
        }
    )
    output_path.write_text(front_matter + markdown + "\n", encoding="utf-8")


def normalize_exported_html(soup: BeautifulSoup) -> None:
    replace_marker_images_with_text(soup)
    replace_multiline_headings_with_blocks(soup)
    drop_empty_headings(soup)


def replace_marker_images_with_text(soup: BeautifulSoup) -> None:
    for paragraph in soup.find_all("p", class_="labelsAndMarkers"):
        images = paragraph.find_all("img")
        if not images:
            continue

        labels: list[str] = []
        for image in images:
            src = image.get("src")
            if not isinstance(src, str):
                labels = []
                break
            label = marker_label_from_src(src)
            if label is None:
                labels = []
                break
            labels.append(label)

        if not labels:
            continue

        paragraph.clear()
        paragraph.append(" / ".join(dedupe(labels)))


def marker_label_from_src(src: str) -> str | None:
    basename = PurePosixPath(unquote(src).replace("\\", "/")).name.casefold()
    return MARKER_IMAGE_LABELS.get(basename)


def replace_multiline_headings_with_blocks(soup: BeautifulSoup) -> None:
    for heading in list(soup.find_all(re.compile("^h[1-6]$"))):
        text = normalize_heading_text(heading)
        if "\n" not in text:
            continue

        label, block = split_code_like_heading_block(text)
        if block is None:
            continue

        for anchor_name in reversed(collect_anchor_names(heading)):
            marker = soup.new_tag("a")
            marker["id"] = anchor_name
            heading.insert_before(marker)

        if label is not None:
            paragraph = soup.new_tag("p")
            paragraph.string = label
            heading.insert_before(paragraph)

        pre = soup.new_tag("pre")
        pre.string = block
        heading.insert_before(pre)
        heading.decompose()


def drop_empty_headings(soup: BeautifulSoup) -> None:
    for heading in list(soup.find_all(re.compile("^h[1-6]$"))):
        text = collapse_whitespace(normalize_heading_text(heading).replace("\n", " "))
        if text:
            continue

        for anchor_name in reversed(collect_anchor_names(heading)):
            marker = soup.new_tag("a")
            marker["id"] = anchor_name
            heading.insert_before(marker)
        heading.decompose()


def normalize_heading_text(tag: Any) -> str:
    text = tag.get_text("\n", strip=False).replace("\r\n", "\n").replace("\r", "\n")
    lines = [line.rstrip() for line in text.splitlines()]
    while lines and not lines[0].strip().replace("\xa0", ""):
        lines.pop(0)
    while lines and not lines[-1].strip().replace("\xa0", ""):
        lines.pop()
    if not lines:
        return ""
    lines[0] = lines[0].lstrip("\xa0 ").rstrip()
    return "\n".join(lines)


def split_code_like_heading_block(text: str) -> tuple[str | None, str | None]:
    lines = text.splitlines()
    if len(lines) < 2:
        return None, None

    first = lines[0].strip()
    rest = "\n".join(lines[1:]).strip()
    if first.endswith(("：", ":")) and is_code_like_block(rest):
        return first, rest
    if is_code_like_block(text):
        return None, text
    return None, None


def is_code_like_block(text: str) -> bool:
    stripped = text.lstrip()
    return stripped.startswith(
        ("curl ", "curl '", 'curl "', "{", "[", "http://", "https://", "file://")
    )


def collect_anchor_names(tag: Any) -> list[str]:
    anchors: list[str] = []
    for anchor in tag.find_all("a"):
        anchor_id = anchor.get("id")
        if isinstance(anchor_id, str) and anchor_id.strip():
            anchors.append(anchor_id.strip())
        anchor_name = anchor.get("name")
        if isinstance(anchor_name, str) and anchor_name.strip():
            anchors.append(anchor_name.strip())
    return dedupe(anchors)


def preserve_explicit_anchors(soup: BeautifulSoup) -> None:
    for tag in list(soup.find_all(True)):
        if tag.name in {"html", "head", "body"}:
            continue
        anchors: list[str] = []
        tag_id = tag.get("id")
        if isinstance(tag_id, str) and tag_id.strip():
            anchors.append(tag_id.strip())
        tag_name = tag.get("name")
        if tag.name == "a" and isinstance(tag_name, str) and tag_name.strip():
            anchors.append(tag_name.strip())

        for anchor in reversed(dedupe(anchors)):
            if tag.name == "a" and not tag.get("href") and not tag.get_text(strip=True):
                tag["id"] = anchor
                tag.attrs.pop("name", None)
                continue
            marker = soup.new_tag("a")
            marker["id"] = anchor
            tag.insert_before(marker)


def rewrite_document_links(
    context: ConversionContext, soup: BeautifulSoup, source_rel: Path, output_rel: Path
) -> None:
    for tag in soup.find_all(True):
        if is_dropped_html_reference(tag):
            continue
        for attr in ("href", "src"):
            value = tag.get(attr)
            if not isinstance(value, str) or not value.strip():
                continue
            rewritten = rewrite_link(context, value, source_rel, output_rel)
            if rewritten is not None:
                tag[attr] = rewritten

        srcset = tag.get("srcset")
        if isinstance(srcset, str) and srcset.strip():
            tag["srcset"] = rewrite_srcset(context, srcset, source_rel, output_rel)


def is_dropped_html_reference(tag: Any) -> bool:
    if tag.name in {"script", "style"}:
        return True
    if tag.name == "link":
        rel = tag.get("rel")
        if isinstance(rel, str):
            rel_values = {rel.casefold()}
        elif isinstance(rel, list):
            rel_values = {str(item).casefold() for item in rel}
        else:
            rel_values = set()
        return not rel_values or bool(rel_values & {"stylesheet", "icon", "shortcut icon"})
    return False


def rewrite_srcset(
    context: ConversionContext, value: str, source_rel: Path, output_rel: Path
) -> str:
    rewritten_parts: list[str] = []
    for part in value.split(","):
        item = part.strip()
        if not item:
            continue
        pieces = item.split()
        url = pieces[0]
        rewritten = rewrite_link(context, url, source_rel, output_rel) or url
        rewritten_parts.append(" ".join([rewritten, *pieces[1:]]))
    return ", ".join(rewritten_parts)


def rewrite_link(
    context: ConversionContext, href: str, source_rel: Path, output_rel: Path
) -> str | None:
    original = href.strip()
    if not original:
        return None

    split = urlsplit(original)
    if split.scheme and split.scheme.lower() not in {"file"}:
        if "::" not in original:
            return None

    local = strip_chm_url(original)
    local, fragment = urldefrag(local)
    query = ""
    if "?" in local:
        local, query = local.split("?", 1)
        query = "?" + query

    if not local:
        return ("#" + fragment) if fragment else original

    normalized_target = resolve_local_path_key(local, source_rel.parent)
    target_rel = context.rel_key_to_path.get(normalized_target)
    if target_rel is None:
        context.link_issues.append(
            LinkIssue(
                source=path_to_posix(source_rel),
                target=href,
                reason="local target not found in extracted files",
            )
        )
        guessed = guess_markdown_link(local, fragment, query)
        return guessed if guessed is not None else original

    target_content_rel = context.rel_to_content_rel[target_rel]
    relative = posixpath.relpath(
        path_to_posix(target_content_rel),
        start=path_to_posix(output_rel.parent) if str(output_rel.parent) != "." else ".",
    )
    if relative == ".":
        relative = target_content_rel.name
    return encode_url_path(relative) + query + (("#" + quote(fragment, safe="-_.~")) if fragment else "")


def strip_chm_url(value: str) -> str:
    stripped = CHM_URL_PREFIX_RE.sub("", value.strip())
    if "::" in stripped:
        stripped = stripped.split("::", 1)[1]
    if stripped.lower().startswith("file://"):
        stripped = stripped[7:]
    return stripped.replace("\\", "/")


def resolve_local_path_key(local: str, base_dir: Path) -> str:
    local = unquote(local).replace("\\", "/").strip()
    while local.startswith("./"):
        local = local[2:]
    if local.startswith("/"):
        resolved = local.lstrip("/")
    else:
        resolved = posixpath.normpath(posixpath.join(path_to_posix(base_dir), local))
    return normalize_key(resolved)


def guess_markdown_link(local: str, fragment: str, query: str) -> str | None:
    path = unquote(local).replace("\\", "/").strip()
    if not path:
        return None
    suffix = PurePosixPath(path).suffix.lower()
    if suffix in HTML_SUFFIXES:
        path = str(PurePosixPath(path).with_suffix(".md"))
    return encode_url_path(path) + query + (("#" + quote(fragment, safe="-_.~")) if fragment else "")


def encode_url_path(path: str) -> str:
    return quote(path, safe="/:@%+?&=#-_.~")


def read_text_detected(
    path: Path, forced_encoding: str | None = None, fallback_encodings: list[str] | None = None
) -> DecodedText:
    data = path.read_bytes()
    warnings: list[str] = []
    fallback_encodings = fallback_encodings or []

    candidates = build_encoding_candidates(data, forced_encoding, fallback_encodings)
    if forced_encoding:
        encoding = normalize_encoding_name(forced_encoding)
        text = data.decode(encoding, errors="replace")
        replacement_count = text.count("\ufffd")
        if replacement_count:
            warnings.append(
                f"forced encoding {encoding} used {replacement_count} replacement characters"
            )
        return DecodedText(text=text, encoding=encoding, replacement_count=replacement_count, warnings=warnings)

    strict_successes: list[tuple[int, str, str]] = []
    for candidate in candidates:
        try:
            encoding = normalize_encoding_name(candidate)
        except LookupError:
            continue
        try:
            text = data.decode(encoding, errors="strict")
        except UnicodeDecodeError:
            continue
        score = score_decoded_text(text, encoding)
        strict_successes.append((score, encoding, text))

    if strict_successes:
        strict_successes.sort(key=lambda item: item[0])
        score, encoding, text = strict_successes[0]
        if score >= 100:
            warnings.append(f"decoded with {encoding}, but text may contain mojibake/control characters")
        return DecodedText(text=text, encoding=encoding, warnings=warnings)

    encoding = normalize_encoding_name(candidates[0] if candidates else "utf-8")
    text = data.decode(encoding, errors="replace")
    replacement_count = text.count("\ufffd")
    warnings.append(f"decoded with {encoding} using replacement for {replacement_count} characters")
    return DecodedText(text=text, encoding=encoding, replacement_count=replacement_count, warnings=warnings)


def build_encoding_candidates(
    data: bytes, forced_encoding: str | None, fallback_encodings: list[str]
) -> list[str]:
    candidates: list[str] = []
    if forced_encoding:
        candidates.append(forced_encoding)

    bom_encoding = detect_bom(data)
    if bom_encoding:
        candidates.append(bom_encoding)

    meta_encoding = detect_meta_charset(data)
    if meta_encoding:
        candidates.append(meta_encoding)

    if from_bytes is not None and data:
        try:
            best = from_bytes(data).best()
        except Exception:
            best = None
        if best is not None and best.encoding:
            candidates.append(best.encoding)

    candidates.extend(fallback_encodings)
    candidates.extend(DEFAULT_FALLBACK_ENCODINGS)
    return dedupe(candidates)


def detect_bom(data: bytes) -> str | None:
    boms = [
        (codecs.BOM_UTF8, "utf-8-sig"),
        (codecs.BOM_UTF32_LE, "utf-32-le"),
        (codecs.BOM_UTF32_BE, "utf-32-be"),
        (codecs.BOM_UTF16_LE, "utf-16-le"),
        (codecs.BOM_UTF16_BE, "utf-16-be"),
    ]
    for bom, encoding in boms:
        if data.startswith(bom):
            return encoding
    return None


def detect_meta_charset(data: bytes) -> str | None:
    head = data[:8192]
    match = META_CHARSET_RE.search(head)
    if not match:
        return None
    raw = match.group(1) or match.group(2)
    if not raw:
        return None
    try:
        return raw.decode("ascii", errors="ignore").strip(" '\";")
    except UnicodeDecodeError:
        return None


def normalize_encoding_name(name: str) -> str:
    return codecs.lookup(name.strip()).name


def score_decoded_text(text: str, encoding: str) -> int:
    control_count = sum(
        1
        for char in text
        if unicodedata.category(char) in {"Cc", "Cf"}
        and char not in {"\n", "\r", "\t", "\ufeff"}
    )
    mojibake_count = text.count("锟斤拷") + text.count("Ã") + text.count("Â")
    latin1_penalty = 5 if encoding in {"latin-1", "iso8859-1", "cp1252"} else 0
    return control_count * 20 + mojibake_count * 50 + latin1_penalty


def extract_title(soup: BeautifulSoup) -> str | None:
    if soup.title and soup.title.string:
        title = soup.title.string.strip()
        if title:
            return collapse_whitespace(title)
    heading = soup.find(re.compile("^h[1-6]$"))
    if heading:
        text = heading.get_text(" ", strip=True)
        if text:
            return collapse_whitespace(text)
    return None


def clean_markdown(markdown: str) -> str:
    markdown = markdown.replace("\r\n", "\n").replace("\r", "\n")
    markdown = re.sub(r"\n{4,}", "\n\n\n", markdown)
    markdown = "\n".join(line.rstrip() for line in markdown.splitlines())
    return markdown.strip() + "\n"


def make_front_matter(values: dict[str, Any]) -> str:
    lines = ["---"]
    for key, value in values.items():
        lines.append(f"{key}: {json.dumps(value, ensure_ascii=False)}")
    lines.append("---")
    lines.append("")
    return "\n".join(lines)


def detect_book_title(context: ConversionContext) -> str:
    hhp = first_file_with_suffix(context, PROJECT_SUFFIX)
    if hhp is not None:
        decoded = read_text_detected(
            hhp,
            forced_encoding=context.options.forced_encoding,
            fallback_encodings=context.options.fallback_encodings,
        )
        options, _sections = parse_hhp(decoded.text)
        for key in ("Title", "Compiled file", "Default topic"):
            value = options.get(key)
            if value:
                return Path(value).stem if key == "Compiled file" else value

    if context.source.suffix.lower() == ".chm":
        return context.source.stem
    return context.extracted_dir.name


def write_summary(context: ConversionContext, title: str) -> None:
    hhc = first_file_with_suffix(context, ".hhc")
    lines = [f"# {title} Table of Contents", ""]
    if hhc is None:
        lines.append("No `.hhc` table of contents file was found.")
        lines.append("")
        lines.append("## Pages")
        lines.append("")
        for html in context.html_files:
            rel = html.relative_to(context.extracted_dir)
            output_rel = context.rel_to_content_rel[rel]
            link = encode_url_path(posixpath.join("content", path_to_posix(output_rel)))
            lines.append(f"- [{rel.stem}]({link})")
    else:
        decoded = read_text_detected(
            hhc,
            forced_encoding=context.options.forced_encoding,
            fallback_encodings=context.options.fallback_encodings,
        )
        context.encodings[decoded.encoding] += 1
        rel = hhc.relative_to(context.extracted_dir)
        context.file_encodings.append(
            FileEncoding(path_to_posix(rel), decoded.encoding, decoded.replacement_count)
        )
        for warning in decoded.warnings:
            context.warnings.append(FileWarning(path_to_posix(rel), warning))
        nodes = parse_sitemap(decoded.text)
        if not nodes:
            lines.append("The `.hhc` file was found but no entries could be parsed.")
        else:
            lines.extend(render_sitemap_nodes(context, nodes, hhc.relative_to(context.extracted_dir), Path(".")))
    (context.output_dir / "SUMMARY.md").write_text("\n".join(lines).rstrip() + "\n", encoding="utf-8")


def write_index(context: ConversionContext) -> None:
    hhk = first_file_with_suffix(context, ".hhk")
    lines = ["# Index", ""]
    if hhk is None:
        lines.append("No `.hhk` index file was found.")
    else:
        decoded = read_text_detected(
            hhk,
            forced_encoding=context.options.forced_encoding,
            fallback_encodings=context.options.fallback_encodings,
        )
        context.encodings[decoded.encoding] += 1
        rel = hhk.relative_to(context.extracted_dir)
        context.file_encodings.append(
            FileEncoding(path_to_posix(rel), decoded.encoding, decoded.replacement_count)
        )
        for warning in decoded.warnings:
            context.warnings.append(FileWarning(path_to_posix(rel), warning))
        nodes = parse_sitemap(decoded.text)
        if not nodes:
            lines.append("The `.hhk` file was found but no entries could be parsed.")
        else:
            lines.extend(render_sitemap_nodes(context, nodes, hhk.relative_to(context.extracted_dir), Path(".")))
    (context.output_dir / "INDEX.md").write_text("\n".join(lines).rstrip() + "\n", encoding="utf-8")


def write_metadata(context: ConversionContext, title: str) -> None:
    hhp = first_file_with_suffix(context, PROJECT_SUFFIX)
    lines = [f"# {title} Metadata", ""]
    if hhp is None:
        lines.append("No `.hhp` project file was found.")
        (context.output_dir / "METADATA.md").write_text("\n".join(lines).rstrip() + "\n", encoding="utf-8")
        return

    decoded = read_text_detected(
        hhp,
        forced_encoding=context.options.forced_encoding,
        fallback_encodings=context.options.fallback_encodings,
    )
    context.encodings[decoded.encoding] += 1
    rel = hhp.relative_to(context.extracted_dir)
    context.file_encodings.append(
        FileEncoding(path_to_posix(rel), decoded.encoding, decoded.replacement_count)
    )
    for warning in decoded.warnings:
        context.warnings.append(FileWarning(path_to_posix(rel), warning))

    options, sections = parse_hhp(decoded.text)
    lines.append(f"Source: `{path_to_posix(rel)}`")
    lines.append("")
    if options:
        lines.append("## Options")
        lines.append("")
        for key, value in sorted(options.items(), key=lambda item: item[0].casefold()):
            lines.append(f"- **{escape_markdown(key)}:** {escape_markdown(value)}")
        lines.append("")

    for section, values in sections.items():
        if section.upper() == "OPTIONS":
            continue
        lines.append(f"## {section}")
        lines.append("")
        if not values:
            lines.append("_Empty section._")
        for item in values:
            if isinstance(item, tuple):
                key, value = item
                lines.append(f"- **{escape_markdown(key)}:** {escape_markdown(value)}")
            else:
                lines.append(f"- {escape_markdown(item)}")
        lines.append("")

    (context.output_dir / "METADATA.md").write_text("\n".join(lines).rstrip() + "\n", encoding="utf-8")


def parse_hhp(text: str) -> tuple[dict[str, str], dict[str, list[str | tuple[str, str]]]]:
    current_section = "GLOBAL"
    sections: dict[str, list[str | tuple[str, str]]] = {}
    options: dict[str, str] = {}

    for raw_line in text.splitlines():
        line = raw_line.strip()
        if not line or line.startswith(";"):
            continue
        if line.startswith("[") and line.endswith("]"):
            current_section = line[1:-1].strip() or "GLOBAL"
            sections.setdefault(current_section, [])
            continue
        if "=" in line:
            key, value = line.split("=", 1)
            key = key.strip()
            value = value.strip()
            if current_section.upper() in {"OPTIONS", "GLOBAL"}:
                options[key] = value
            sections.setdefault(current_section, []).append((key, value))
        else:
            sections.setdefault(current_section, []).append(line)

    return options, sections


def parse_sitemap(text: str) -> list[SitemapNode]:
    root: list[SitemapNode] = []
    list_stack: list[list[SitemapNode]] = []
    current_node: SitemapNode | None = None
    saw_root_ul = False

    for match in TAG_TOKEN_RE.finditer(text):
        closing, raw_name, raw_attrs = match.groups()
        tag_name = raw_name.casefold()
        is_closing = bool(closing)

        if tag_name == "ul":
            if is_closing:
                if list_stack:
                    list_stack.pop()
                current_node = list_stack[-1][-1] if list_stack and list_stack[-1] else None
                continue

            if not saw_root_ul:
                saw_root_ul = True
                list_stack.append(root)
            elif current_node is not None:
                list_stack.append(current_node.children)
                current_node = None
            elif list_stack:
                list_stack.append(list_stack[-1])
            continue

        if tag_name == "li" and not is_closing:
            if not list_stack:
                continue
            current_node = SitemapNode(name="")
            list_stack[-1].append(current_node)
            continue

        if tag_name == "param" and not is_closing and current_node is not None:
            attrs = parse_tag_attrs(raw_attrs)
            name = attrs.get("name")
            value = attrs.get("value")
            if name is None or value is None:
                continue
            current_node.params[name] = value
            if name in {"Name", "Keyword"}:
                current_node.name = collapse_whitespace(value)
            elif name in {"Local", "URL"} and current_node.local is None:
                current_node.local = value

    return root


def parse_tag_attrs(raw_attrs: str) -> dict[str, str]:
    attrs: dict[str, str] = {}
    for match in ATTR_RE.finditer(raw_attrs):
        key = html_lib.unescape(match.group(1)).strip()
        value = next((group for group in match.groups()[1:] if group is not None), "")
        attrs[key] = html_lib.unescape(value).strip()
    return attrs


def render_sitemap_nodes(
    context: ConversionContext, nodes: list[SitemapNode], sitemap_rel: Path, output_rel: Path, depth: int = 0
) -> list[str]:
    lines: list[str] = []
    indent = "  " * depth
    for node in nodes:
        label = escape_markdown(node.name or "Untitled")
        if node.local:
            href = rewrite_link(context, node.local, sitemap_rel, output_rel)
            if href:
                href = posixpath.join("content", href) if not href.startswith(("#", "http://", "https://")) else href
                lines.append(f"{indent}- [{label}]({href})")
            else:
                lines.append(f"{indent}- {label}")
        else:
            lines.append(f"{indent}- {label}")
        if node.params:
            extra = {
                key: value
                for key, value in node.params.items()
                if key not in {"Name", "Keyword", "Local", "URL"} and value
            }
            for key, value in sorted(extra.items()):
                lines.append(f"{indent}  - `{escape_markdown(key)}`: {escape_markdown(value)}")
        if node.children:
            lines.extend(render_sitemap_nodes(context, node.children, sitemap_rel, output_rel, depth + 1))
    return lines


def write_readme(context: ConversionContext, title: str) -> None:
    source_display = str(context.source)
    lines = [
        f"# {title}",
        "",
        f"Converted from `{source_display}`.",
        "",
        "## Files",
        "",
        "- [Markdown content](content/)",
        "- [Table of contents](SUMMARY.md)",
        "- [Index](INDEX.md)",
        "- [Project metadata](METADATA.md)",
        "- [Conversion report](CONVERSION_REPORT.md)",
    ]
    if context.options.copy_raw:
        lines.append("- [Original extracted files](_raw/)")
    lines.extend(
        [
            "",
            "## Counts",
            "",
            f"- Markdown pages: {len(context.html_files)}",
            f"- Copied assets: {len(context.asset_files)}",
            f"- Warnings: {len(context.warnings)}",
            f"- Broken local links: {len(context.link_issues)}",
        ]
    )
    (context.output_dir / "README.md").write_text("\n".join(lines) + "\n", encoding="utf-8")


def write_report(context: ConversionContext) -> None:
    report = {
        "source": str(context.source),
        "extracted_dir": str(context.extracted_dir),
        "output_dir": str(context.output_dir),
        "pages_converted": len(context.html_files),
        "assets_copied": len(context.asset_files),
        "encodings": dict(context.encodings),
        "file_encodings": [encoding.as_dict() for encoding in context.file_encodings],
        "warnings": [warning.as_dict() for warning in context.warnings],
        "broken_links": [issue.as_dict() for issue in context.link_issues],
    }
    (context.output_dir / "conversion-report.json").write_text(
        json.dumps(report, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )

    lines = ["# Conversion Report", ""]
    lines.extend(
        [
            f"- Pages converted: {len(context.html_files)}",
            f"- Assets copied: {len(context.asset_files)}",
            f"- Warnings: {len(context.warnings)}",
            f"- Broken local links: {len(context.link_issues)}",
            "",
        ]
    )

    lines.append("## Encodings")
    lines.append("")
    if context.encodings:
        for encoding, count in sorted(context.encodings.items()):
            lines.append(f"- `{encoding}`: {count}")
    else:
        lines.append("_No text files decoded._")
    lines.append("")

    lines.append("## File Encodings")
    lines.append("")
    if context.file_encodings:
        for item in sorted(context.file_encodings, key=lambda encoding: encoding.path.casefold()):
            replacement = (
                f", replacements: {item.replacement_count}" if item.replacement_count else ""
            )
            lines.append(f"- `{item.path}`: `{item.encoding}`{replacement}")
    else:
        lines.append("_No text files decoded._")
    lines.append("")

    lines.append("## Warnings")
    lines.append("")
    if context.warnings:
        for warning in context.warnings:
            lines.append(f"- `{warning.path}`: {escape_markdown(warning.message)}")
    else:
        lines.append("_No warnings._")
    lines.append("")

    lines.append("## Broken Local Links")
    lines.append("")
    if context.link_issues:
        for issue in context.link_issues:
            lines.append(
                f"- `{issue.source}` -> `{issue.target}`: {escape_markdown(issue.reason)}"
            )
    else:
        lines.append("_No broken local links detected._")
    lines.append("")

    (context.output_dir / "CONVERSION_REPORT.md").write_text(
        "\n".join(lines).rstrip() + "\n",
        encoding="utf-8",
    )


def write_publish_package(context: ConversionContext) -> None:
    publish_dir = context.options.publish_dir
    if publish_dir is None:
        return
    if publish_dir == context.output_dir or path_is_relative_to(publish_dir, context.output_dir):
        raise ConversionError("publish directory must not be inside the full output directory")
    if path_is_relative_to(context.output_dir, publish_dir):
        raise ConversionError("full output directory must not be inside the publish directory")
    if publish_dir.exists():
        if not publish_dir.is_dir():
            raise ConversionError(f"publish path exists and is not a directory: {publish_dir}")
        if any(publish_dir.iterdir()):
            if not context.options.overwrite:
                raise ConversionError(
                    f"publish directory is not empty: {publish_dir}. Use --overwrite to replace it."
                )
            shutil.rmtree(publish_dir)
    publish_dir.mkdir(parents=True, exist_ok=True)

    for filename in ("README.md", "SUMMARY.md", "INDEX.md", "METADATA.md"):
        source = context.output_dir / filename
        if source.exists():
            shutil.copy2(source, publish_dir / filename)
    shutil.copytree(context.content_dir, publish_dir / "content")


def first_file_with_suffix(context: ConversionContext, suffix: str) -> Path | None:
    suffix = suffix.lower()
    for path in context.all_files:
        if path.suffix.lower() == suffix:
            return path
    return None


def copy_tree_contents(source: Path, destination: Path) -> None:
    if destination.exists():
        shutil.rmtree(destination)
    destination.mkdir(parents=True, exist_ok=True)
    for item in source.rglob("*"):
        rel = item.relative_to(source)
        dest = destination / rel
        if item.is_dir():
            dest.mkdir(parents=True, exist_ok=True)
        elif item.is_file():
            dest.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(item, dest)


def path_to_posix(path: Path | PurePosixPath | str) -> str:
    if isinstance(path, str):
        return path.replace(os.sep, "/")
    return path.as_posix()


def path_is_relative_to(child: Path, parent: Path) -> bool:
    try:
        child.relative_to(parent)
    except ValueError:
        return False
    return True


def rel_posix(root: Path, path: Path) -> str:
    return path.relative_to(root).as_posix()


def normalize_key(path: str) -> str:
    normalized = posixpath.normpath(unquote(path).replace("\\", "/")).lstrip("/")
    if normalized == ".":
        normalized = ""
    return unicodedata.normalize("NFC", normalized).casefold()


def collapse_whitespace(text: str) -> str:
    return re.sub(r"\s+", " ", text).strip()


def escape_markdown(text: str) -> str:
    return text.replace("\\", "\\\\").replace("[", "\\[").replace("]", "\\]")


def dedupe(values: Iterable[str]) -> list[str]:
    seen: set[str] = set()
    result: list[str] = []
    for value in values:
        if not value:
            continue
        key = value.casefold()
        if key not in seen:
            result.append(value)
            seen.add(key)
    return result
