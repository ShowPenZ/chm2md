from __future__ import annotations

import json
import zipfile
from pathlib import Path

from chmtomd.converter import (
    ConversionOptions,
    convert_chm_or_directory,
    convert_source_to_markdown,
    parse_sitemap,
    read_text_detected,
)


def test_converts_html_and_rewrites_links(tmp_path: Path) -> None:
    extracted = tmp_path / "extracted"
    extracted.mkdir()
    (extracted / "images").mkdir()
    (extracted / "index.htm").write_text(
        """<html><head><title>Home</title></head><body>
        <h1 id="top">Home</h1>
        <p><a href="chapter.htm#intro">Chapter</a></p>
        <p><img src="images/logo.png"></p>
        </body></html>""",
        encoding="utf-8",
    )
    (extracted / "chapter.htm").write_text(
        """<html><head><title>Chapter</title></head><body>
        <a name="intro"></a><h2>Intro</h2>
        <p>Text</p>
        </body></html>""",
        encoding="utf-8",
    )
    (extracted / "images" / "logo.png").write_bytes(b"fake")

    output = tmp_path / "out"
    summary = convert_chm_or_directory(extracted, output, ConversionOptions())

    assert summary.pages_converted == 2
    assert summary.assets_copied == 1
    assert (output / "content" / "images" / "logo.png").read_bytes() == b"fake"

    index_md = (output / "content" / "index.md").read_text(encoding="utf-8")
    assert "[Chapter](chapter.md#intro)" in index_md
    assert "![](images/logo.png)" in index_md
    assert 'source_path: "index.htm"' in index_md


def test_parses_hhc_summary(tmp_path: Path) -> None:
    extracted = tmp_path / "extracted"
    extracted.mkdir()
    (extracted / "topic.htm").write_text(
        "<html><head><title>Topic</title></head><body><p>Hello</p></body></html>",
        encoding="utf-8",
    )
    (extracted / "book.hhc").write_text(
        """<html><body><ul><li><object type="text/sitemap">
        <param name="Name" value="Topic">
        <param name="Local" value="topic.htm">
        </object></li></ul></body></html>""",
        encoding="utf-8",
    )

    output = tmp_path / "out"
    convert_chm_or_directory(extracted, output, ConversionOptions(title="Book"))

    summary = (output / "SUMMARY.md").read_text(encoding="utf-8")
    assert "# Book Table of Contents" in summary
    assert "- [Topic](content/topic.md)" in summary


def test_parses_unclosed_chm_sitemap_li_tags() -> None:
    nodes = parse_sitemap(
        """<HTML><BODY><UL>
        <LI><OBJECT type="text/sitemap">
          <param name="Name" value="Intro">
          <param name="Local" value="intro.htm">
        </OBJECT>
        <LI><OBJECT type="text/sitemap">
          <param name="Name" value="API">
          <param name="Local" value="api.htm">
        </OBJECT>
        <UL>
          <LI><OBJECT type="text/sitemap">
            <param name="Name" value="Method">
            <param name="Local" value="method.htm">
          </OBJECT>
        </UL>
        </UL></BODY></HTML>"""
    )

    assert [node.name for node in nodes] == ["Intro", "API"]
    assert nodes[1].children[0].name == "Method"
    assert nodes[1].children[0].local == "method.htm"


def test_detects_gb18030_from_meta(tmp_path: Path) -> None:
    path = tmp_path / "gb.htm"
    text = '<html><head><meta charset="gb2312"><title>中文</title></head><body>中文</body></html>'
    path.write_bytes(text.encode("gb18030"))

    decoded = read_text_detected(path)

    assert "中文" in decoded.text
    assert decoded.replacement_count == 0


def test_reports_broken_local_links(tmp_path: Path) -> None:
    extracted = tmp_path / "extracted"
    extracted.mkdir()
    (extracted / "index.htm").write_text(
        '<html><head><title>Home</title></head><body><a href="missing.htm">Missing</a></body></html>',
        encoding="utf-8",
    )

    output = tmp_path / "out"
    convert_chm_or_directory(extracted, output, ConversionOptions())

    report = json.loads((output / "conversion-report.json").read_text(encoding="utf-8"))
    assert report["broken_links"][0]["target"] == "missing.htm"


def test_replaces_marker_images_and_drops_empty_headings(tmp_path: Path) -> None:
    extracted = tmp_path / "extracted"
    extracted.mkdir()
    (extracted / "topic.htm").write_text(
        """<html><head><title>Topic</title></head><body>
        <h2 class="topic"><a name="intro">Topic</a></h2>
        <p class="labelsAndMarkers"><img class="marker" src="images/progress_done.png"></p>
        <h3 class="topic"><a name="empty">&nbsp;&nbsp;</a></h3>
        <p class="labelsAndMarkers"><img class="marker" src="images/symbol_right.png"></p>
        </body></html>""",
        encoding="utf-8",
    )

    output = tmp_path / "out"
    convert_chm_or_directory(extracted, output, ConversionOptions())

    markdown = (output / "content" / "topic.md").read_text(encoding="utf-8")
    assert "标记: 任务完成" in markdown
    assert "标记: 对号" in markdown
    assert "\n###\n" not in markdown


def test_converts_multiline_heading_payloads_to_code_blocks(tmp_path: Path) -> None:
    extracted = tmp_path / "extracted"
    extracted.mkdir()
    (extracted / "topic.htm").write_text(
        """<html><head><title>Topic</title></head><body>
        <h3 class="topic"><a name="curl">&nbsp;&nbsp;curl 'https://example.test/api' \\
  -H 'accept: application/json'</a></h3>
        <h3 class="topic"><a name="body">&nbsp;&nbsp;body：
{
  "login": 1
}</a></h3>
        </body></html>""",
        encoding="utf-8",
    )

    output = tmp_path / "out"
    convert_chm_or_directory(extracted, output, ConversionOptions())

    markdown = (output / "content" / "topic.md").read_text(encoding="utf-8")
    assert "```" in markdown
    assert "curl 'https://example.test/api'" in markdown
    assert "body：" in markdown
    assert '"login": 1' in markdown


def test_writes_clean_publish_package(tmp_path: Path) -> None:
    extracted = tmp_path / "extracted"
    extracted.mkdir()
    (extracted / "index.htm").write_text(
        "<html><head><title>Home</title></head><body><p>Hello</p></body></html>",
        encoding="utf-8",
    )

    output = tmp_path / "out"
    publish = tmp_path / "publish"
    summary = convert_chm_or_directory(
        extracted,
        output,
        ConversionOptions(publish_dir=publish),
    )

    assert summary.publish_dir == publish.resolve()
    assert (publish / "README.md").exists()
    assert (publish / "SUMMARY.md").exists()
    assert (publish / "INDEX.md").exists()
    assert (publish / "METADATA.md").exists()
    assert (publish / "content" / "index.md").exists()
    assert not (publish / "_raw").exists()
    assert not (publish / "CONVERSION_REPORT.md").exists()
    assert not (publish / "conversion-report.json").exists()


def test_converts_docx_with_rich_content(tmp_path: Path) -> None:
    docx = tmp_path / "sample.docx"
    write_sample_docx(docx)

    output = tmp_path / "out"
    summary = convert_source_to_markdown(docx, output, ConversionOptions(title="Sample"))

    assert summary.pages_converted == 1
    assert summary.assets_copied == 1
    markdown = (output / "content" / "sample.md").read_text(encoding="utf-8")
    assert "# Main Title" in markdown
    assert "**bold**" in markdown
    assert "[OpenAI](https://example.test/docs)" in markdown
    assert "1. First item" in markdown
    assert "![Logo](media/image1.png)" in markdown
    assert '<td colspan="2">Merged header</td>' in markdown
    assert "[^2]" in markdown
    assert "[^2]: Footnote text" in markdown
    assert (output / "content" / "media" / "image1.png").read_bytes() == b"fakepng"
    assert (output / "_raw" / "sample.docx").exists()


def test_docx_html_tables_render_inline_formatting_as_html(tmp_path: Path) -> None:
    docx = tmp_path / "table-inline.docx"
    write_minimal_docx(
        docx,
        """<w:tbl>
          <w:tr>
            <w:tc>
              <w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Bold</w:t></w:r></w:p>
              <w:p><w:r><w:rPr><w:rStyle w:val="Code"/></w:rPr><w:t>admin:crm:*</w:t></w:r></w:p>
              <w:p><w:hyperlink r:id="rIdLink1"><w:r><w:t>Docs</w:t></w:r></w:hyperlink></w:p>
            </w:tc>
          </w:tr>
        </w:tbl>""",
        relationships="""<Relationship Id="rIdLink1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.test/docs" TargetMode="External"/>""",
    )

    output = tmp_path / "out"
    convert_source_to_markdown(docx, output, ConversionOptions(title="Table Inline"))

    markdown = (output / "content" / "table-inline.md").read_text(encoding="utf-8")
    assert "<td><strong>Bold</strong><br><code>admin:crm:*</code><br>" in markdown
    assert '<a href="https://example.test/docs">Docs</a></td>' in markdown
    assert "<td>**Bold**" not in markdown
    assert "`admin:crm:\\*`" not in markdown


def test_docx_nested_inline_containers_render_in_order(tmp_path: Path) -> None:
    docx = tmp_path / "nested.docx"
    write_minimal_docx(
        docx,
        """<w:p>
          <w:hyperlink r:id="rIdLink1">
            <w:r><w:t>A</w:t></w:r>
            <w:smartTag><w:r><w:t>B</w:t></w:r></w:smartTag>
            <w:sdt><w:sdtContent><w:r><w:t>C</w:t></w:r></w:sdtContent></w:sdt>
          </w:hyperlink>
        </w:p>""",
        relationships="""<Relationship Id="rIdLink1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.test" TargetMode="External"/>""",
    )

    output = tmp_path / "out"
    convert_source_to_markdown(docx, output, ConversionOptions(title="Nested"))

    markdown = (output / "content" / "nested.md").read_text(encoding="utf-8")
    assert "[ABC](https://example.test)" in markdown
    assert "ABCABC" not in markdown


def test_docx_escapes_plain_paragraph_block_markers(tmp_path: Path) -> None:
    docx = tmp_path / "markers.docx"
    write_minimal_docx(
        docx,
        """<w:p><w:r><w:t>- not a list</w:t></w:r></w:p>
        <w:p><w:r><w:t># not a heading</w:t></w:r></w:p>
        <w:p><w:r><w:t>1. not ordered</w:t></w:r></w:p>""",
    )

    output = tmp_path / "out"
    convert_source_to_markdown(docx, output, ConversionOptions(title="Markers"))

    markdown = (output / "content" / "markers.md").read_text(encoding="utf-8")
    assert "\\- not a list" in markdown
    assert "\\# not a heading" in markdown
    assert "1\\. not ordered" in markdown


def write_minimal_docx(path: Path, body_xml: str, relationships: str = "") -> None:
    with zipfile.ZipFile(path, "w") as docx:
        docx.writestr(
            "[Content_Types].xml",
            """<?xml version="1.0" encoding="UTF-8"?>
            <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
              <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
              <Default Extension="xml" ContentType="application/xml"/>
            </Types>""",
        )
        docx.writestr(
            "word/_rels/document.xml.rels",
            f"""<?xml version="1.0" encoding="UTF-8"?>
            <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
              {relationships}
            </Relationships>""",
        )
        docx.writestr(
            "word/document.xml",
            f"""<?xml version="1.0" encoding="UTF-8"?>
            <w:document
              xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
              xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
              <w:body>{body_xml}</w:body>
            </w:document>""",
        )


def write_sample_docx(path: Path) -> None:
    with zipfile.ZipFile(path, "w") as docx:
        docx.writestr(
            "[Content_Types].xml",
            """<?xml version="1.0" encoding="UTF-8"?>
            <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
              <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
              <Default Extension="xml" ContentType="application/xml"/>
              <Default Extension="png" ContentType="image/png"/>
            </Types>""",
        )
        docx.writestr(
            "docProps/core.xml",
            """<?xml version="1.0" encoding="UTF-8"?>
            <cp:coreProperties
              xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
              xmlns:dc="http://purl.org/dc/elements/1.1/">
              <dc:title>Sample Title</dc:title>
              <dc:creator>Tester</dc:creator>
            </cp:coreProperties>""",
        )
        docx.writestr(
            "word/_rels/document.xml.rels",
            """<?xml version="1.0" encoding="UTF-8"?>
            <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
              <Relationship Id="rIdLink1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.test/docs" TargetMode="External"/>
              <Relationship Id="rIdImage1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/>
            </Relationships>""",
        )
        docx.writestr(
            "word/styles.xml",
            """<?xml version="1.0" encoding="UTF-8"?>
            <w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
              <w:style w:type="paragraph" w:styleId="Heading1">
                <w:name w:val="heading 1"/>
              </w:style>
            </w:styles>""",
        )
        docx.writestr(
            "word/numbering.xml",
            """<?xml version="1.0" encoding="UTF-8"?>
            <w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
              <w:abstractNum w:abstractNumId="0">
                <w:lvl w:ilvl="0">
                  <w:start w:val="1"/>
                  <w:numFmt w:val="decimal"/>
                  <w:lvlText w:val="%1."/>
                </w:lvl>
              </w:abstractNum>
              <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
            </w:numbering>""",
        )
        docx.writestr(
            "word/footnotes.xml",
            """<?xml version="1.0" encoding="UTF-8"?>
            <w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
              <w:footnote w:id="2">
                <w:p><w:r><w:t>Footnote text</w:t></w:r></w:p>
              </w:footnote>
            </w:footnotes>""",
        )
        docx.writestr("word/media/image1.png", b"fakepng")
        docx.writestr(
            "word/document.xml",
            """<?xml version="1.0" encoding="UTF-8"?>
            <w:document
              xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
              xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
              xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
              xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"
              xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">
              <w:body>
                <w:p>
                  <w:pPr><w:pStyle w:val="Heading1"/></w:pPr>
                  <w:r><w:t>Main Title</w:t></w:r>
                </w:p>
                <w:p>
                  <w:r><w:t>Text with </w:t></w:r>
                  <w:r><w:rPr><w:b/></w:rPr><w:t>bold</w:t></w:r>
                  <w:r><w:t> and </w:t></w:r>
                  <w:hyperlink r:id="rIdLink1"><w:r><w:t>OpenAI</w:t></w:r></w:hyperlink>
                  <w:r><w:t>.</w:t></w:r>
                  <w:r><w:footnoteReference w:id="2"/></w:r>
                </w:p>
                <w:p>
                  <w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>
                  <w:r><w:t>First item</w:t></w:r>
                </w:p>
                <w:p>
                  <w:r>
                    <w:drawing>
                      <wp:inline>
                        <wp:docPr id="1" name="Logo"/>
                        <a:graphic><a:graphicData><pic:pic><pic:blipFill><a:blip r:embed="rIdImage1"/></pic:blipFill></pic:pic></a:graphicData></a:graphic>
                      </wp:inline>
                    </w:drawing>
                  </w:r>
                </w:p>
                <w:tbl>
                  <w:tr>
                    <w:tc>
                      <w:tcPr><w:gridSpan w:val="2"/></w:tcPr>
                      <w:p><w:r><w:t>Merged header</w:t></w:r></w:p>
                    </w:tc>
                  </w:tr>
                  <w:tr>
                    <w:tc><w:p><w:r><w:t>A1</w:t></w:r></w:p></w:tc>
                    <w:tc><w:p><w:r><w:t>B1</w:t></w:r></w:p></w:tc>
                  </w:tr>
                </w:tbl>
              </w:body>
            </w:document>""",
        )
