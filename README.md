# chmtomd

`chmtomd` is a Python command line tool for converting Microsoft HTML Help
`.chm` books and Word `.docx` documents into Markdown. It uses `extract_chmLib`
for CHM extraction on Linux/macOS, then converts the extracted HTML files while
preserving the directory layout, images, links, CHM table of contents, CHM
index, project metadata, and a copy of the original extracted files. DOCX files
are parsed directly from Office Open XML and converted with headings, lists,
links, images, tables, footnotes/endnotes, metadata, and common inline styling
preserved.

## Install

Install the Python package:

```bash
python3 -m pip install -e .
```

Install the CHM extractor separately:

```bash
# Debian / Ubuntu
sudo apt install libchm-bin

# macOS with Homebrew
brew install chmlib
```

The executable `extract_chmLib` must be available in `PATH`, or passed with
`--extractor`.

## Usage

Convert a CHM file:

```bash
chmtomd book.chm ./book-md
```

Convert a Word DOCX file:

```bash
chmtomd book.docx ./book-md
```

Convert an already extracted CHM directory:

```bash
chmtomd ./book-extracted ./book-md
```

Force a source encoding when the CHM has broken or missing charset metadata:

```bash
chmtomd book.chm ./book-md --encoding gb18030
```

Overwrite an existing output directory:

```bash
chmtomd book.chm ./book-md --overwrite
```

Create a clean publishable docs directory at the same time:

```bash
chmtomd book.chm ./book-md --publish-dir ./dist/book-docs --overwrite
```

## Output Layout

```text
book-md/
  README.md                  conversion overview
  SUMMARY.md                 CHM table of contents as Markdown
  INDEX.md                   CHM keyword index as Markdown
  METADATA.md                .hhp project metadata when available
  CONVERSION_REPORT.md       warnings, broken links, encoding summary
  conversion-report.json     machine-readable report
  content/                   converted Markdown and copied assets
  _raw/                      original extracted CHM files
```

Every HTML/HTM/XHTML page is converted into a Markdown file under `content/`
using the same relative path and a `.md` extension. Non-HTML assets are copied
under `content/` with their original paths. Local links and image references are
rewritten to the converted Markdown files or copied assets where possible.

For DOCX input, a single Markdown file is written under `content/`, embedded
media is extracted under `content/media/`, and merged or nested tables are
emitted as HTML tables so colspan/rowspan information survives Markdown
rendering.

When `--publish-dir` is used, the publish directory contains only:

```text
README.md
SUMMARY.md
INDEX.md
METADATA.md
content/
```

This is the recommended package to send to readers, import into docs sites, or
feed into a Markdown/RAG knowledge base. The full output directory still keeps
the conversion report and `_raw/` backup for auditing and troubleshooting.

## Encoding Notes

The converter tries encodings in this order:

1. `--encoding`, when provided.
2. BOM and HTML `<meta charset>` / `content="... charset=...">` declarations.
3. `charset-normalizer` detection.
4. Common fallbacks, including `utf-8`, `gb18030`, `gbk`, `big5`, `cp950`,
   `shift_jis`, `euc-jp`, `cp1252`, and `latin-1`.

Files that required replacement characters or could not be decoded cleanly are
listed in `CONVERSION_REPORT.md` and `conversion-report.json`. If a document is
still garbled, rerun with the known encoding, for example `--encoding gb18030`.
The report also includes a per-file encoding section, so old GBK/GB2312 CHM
pages can be checked before troubleshooting the converted Markdown.
