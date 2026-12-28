#!/usr/bin/env python3
"""Extract text from a PDF that contains a readable text layer."""

from pathlib import Path
import sys

from pypdf import PdfReader


def main() -> int:
    if len(sys.argv) != 3:
        print("Usage: extract_pdf.py INPUT.pdf OUTPUT.txt", file=sys.stderr)
        return 2

    source = Path(sys.argv[1])
    output = Path(sys.argv[2])
    reader = PdfReader(str(source))
    pages = []
    for page in reader.pages:
        pages.append(page.extract_text() or "")

    text = "\n\n".join(pages).strip()
    if len(text) < 20:
        print(
            "PDF 没有足够的可提取文字。扫描版 PDF 请提供文字版或直接输入关键需求。",
            file=sys.stderr,
        )
        return 3

    output.parent.mkdir(parents=True, exist_ok=True)
    output.write_text(text, encoding="utf-8")
    print(f"PDF pages: {len(reader.pages)}")
    print(f"Extracted characters: {len(text)}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
