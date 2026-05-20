from __future__ import annotations

import argparse
import sys
from pathlib import Path

from .converter import ConversionOptions, ConversionError, convert_source_to_markdown


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="chmtomd",
        description=(
            "Convert a CHM file, an already extracted CHM directory, or a DOCX file to Markdown. "
            "CHM files are extracted with extract_chmLib."
        ),
    )
    parser.add_argument("source", type=Path, help="Input .chm/.docx file or extracted CHM directory")
    parser.add_argument("output", type=Path, help="Output directory")
    parser.add_argument(
        "--extractor",
        default="extract_chmLib",
        help="Path/name of the CHM extractor executable (default: extract_chmLib)",
    )
    parser.add_argument(
        "--extract-dir",
        type=Path,
        default=None,
        help="Directory to use for extracted CHM contents instead of a temporary directory",
    )
    parser.add_argument(
        "--encoding",
        default=None,
        help="Force this encoding for every text-like CHM file, for example gb18030",
    )
    parser.add_argument(
        "--fallback-encoding",
        action="append",
        dest="fallback_encodings",
        help="Add a fallback encoding candidate. Can be repeated.",
    )
    parser.add_argument(
        "--title",
        default=None,
        help="Override the generated documentation title",
    )
    parser.add_argument(
        "--overwrite",
        action="store_true",
        help="Delete and recreate the output directory if it already exists",
    )
    parser.add_argument(
        "--no-copy-raw",
        action="store_true",
        help="Do not copy original extracted files to output/_raw",
    )
    parser.add_argument(
        "--publish-dir",
        type=Path,
        default=None,
        help=(
            "Also create a clean publishable docs directory containing only "
            "README.md, SUMMARY.md, INDEX.md, METADATA.md, and content/"
        ),
    )
    parser.add_argument(
        "--keep-temp",
        action="store_true",
        help="Keep the temporary extraction directory for debugging",
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)

    options = ConversionOptions(
        extractor=args.extractor,
        extract_dir=args.extract_dir,
        forced_encoding=args.encoding,
        fallback_encodings=args.fallback_encodings or [],
        title=args.title,
        overwrite=args.overwrite,
        copy_raw=not args.no_copy_raw,
        publish_dir=args.publish_dir,
        keep_temp=args.keep_temp,
    )

    try:
        summary = convert_source_to_markdown(args.source, args.output, options)
    except ConversionError as exc:
        print(f"chmtomd: {exc}", file=sys.stderr)
        return 2
    except KeyboardInterrupt:
        print("chmtomd: interrupted", file=sys.stderr)
        return 130

    print(f"Converted: {summary.source}")
    print(f"Output:    {summary.output_dir}")
    print(f"Pages:     {summary.pages_converted}")
    print(f"Assets:    {summary.assets_copied}")
    print(f"Warnings:  {summary.warning_count}")
    if summary.broken_link_count:
        print(f"Broken local links: {summary.broken_link_count}")
    print(f"Report:    {summary.output_dir / 'CONVERSION_REPORT.md'}")
    if summary.publish_dir is not None:
        print(f"Publish:   {summary.publish_dir}")
    return 0
