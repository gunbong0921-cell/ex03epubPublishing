#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""DOCX to EPUB converter for digital publishing."""

from __future__ import annotations

import html
import re
import uuid
from io import BytesIO
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph
from ebooklib import epub

RES_DIR = Path(__file__).parent / "resData"
OUT_DIR = Path(__file__).parent / "saveResult"

CODE_FONT_NAMES = {
    "roboto mono",
    "consolas",
    "courier new",
    "courier",
    "monaco",
    "menlo",
    "d2coding",
    "source code pro",
}
CODE_STYLE_KEYWORDS = {"code", "source code", "verbatim", "코드", "소스코드"}
CODE_LINE_PATTERN = re.compile(
    r"^\s*(function\b|const\b|let\b|var\b|if\b|else\b|for\b|while\b|return\b|"
    r"console\.|import\b|export\b|class\b|=>|\}|\{|<!DOCTYPE|<html|<script)",
    re.IGNORECASE,
)
HEADING_TAGS = {
    "Heading 1": "h1",
    "Heading 2": "h2",
    "Heading 3": "h3",
    "Heading 4": "h4",
    "Heading 5": "h5",
    "Heading 6": "h6",
    "제목 1": "h1",
    "제목 2": "h2",
    "제목 3": "h3",
    "제목 4": "h4",
    "제목 5": "h5",
    "제목 6": "h6",
}

EPUB_CSS = """\
body {
  font-family: "Malgun Gothic", "Apple SD Gothic Neo", sans-serif;
  line-height: 1.6;
  margin: 1em;
}
h1, h2, h3, h4, h5, h6 {
  line-height: 1.3;
}
pre, code {
  font-family: "Roboto Mono", Consolas, "Courier New", monospace;
  white-space: pre;
  tab-size: 2;
  -moz-tab-size: 2;
}
pre {
  background: #f5f5f5;
  border: 1px solid #ddd;
  border-radius: 4px;
  padding: 0.8em;
  overflow-x: auto;
}
table {
  border-collapse: collapse;
  width: 100%;
  margin: 1em 0;
}
td, th {
  border: 1px solid #ccc;
  padding: 6px 8px;
  vertical-align: top;
}
img {
  max-width: 100%;
  height: auto;
}
"""


class EpubBuilder:
    """Collect HTML fragments and binary assets for one EPUB document."""

    def __init__(self) -> None:
        self.html_parts: list[str] = []
        self.image_counter = 0
        self.images: dict[str, tuple[bytes, str]] = {}
        self._seen_embeds: dict[str, str] = {}

    def add_image(self, embed_id: str, blob: bytes, content_type: str) -> str:
        if embed_id in self._seen_embeds:
            return self._seen_embeds[embed_id]

        ext_map = {
            "image/png": "png",
            "image/jpeg": "jpg",
            "image/gif": "gif",
            "image/bmp": "bmp",
            "image/svg+xml": "svg",
            "image/webp": "webp",
        }
        ext = ext_map.get(content_type, "png")
        self.image_counter += 1
        filename = f"image_{self.image_counter:03d}.{ext}"
        href = f"images/{filename}"
        self.images[filename] = (blob, content_type)
        self._seen_embeds[embed_id] = href
        return href


def iter_block_items(document: Document):
    """Yield paragraphs and tables in document order."""
    parent_elm = document.element.body
    for child in parent_elm.iterchildren():
        if child.tag == qn("w:p"):
            yield Paragraph(child, document)
        elif child.tag == qn("w:tbl"):
            yield Table(child, document)


def get_paragraph_text(paragraph: Paragraph) -> str:
    return "".join(run.text for run in paragraph.runs)


def paragraph_uses_mono_font(paragraph: Paragraph) -> bool:
    for run in paragraph.runs:
        if not run.text:
            continue
        font_name = (run.font.name or "").lower()
        if font_name in CODE_FONT_NAMES:
            return True
    return False


def looks_like_code_line(text: str) -> bool:
    stripped = text.strip()
    if not stripped:
        return False
    if CODE_LINE_PATTERN.match(stripped):
        return True
    code_chars = sum(ch in "{}();[]=<>/" for ch in stripped)
    return code_chars >= 2 and not stripped.endswith(".")


def is_code_paragraph(paragraph: Paragraph) -> bool:
    style_name = (paragraph.style.name or "").lower()
    if any(keyword in style_name for keyword in CODE_STYLE_KEYWORDS):
        return True
    if paragraph_uses_mono_font(paragraph):
        return True

    text = get_paragraph_text(paragraph)
    if not text.strip():
        return False

    leading_spaces = len(text) - len(text.lstrip(" "))
    if leading_spaces >= 4 and looks_like_code_line(text):
        return True
    return False


def normalize_code_line(text: str, four_space_style: bool) -> str:
    """Preserve code indentation using 2-space indent levels."""
    expanded = text.expandtabs(2)
    stripped = expanded.lstrip(" ")
    leading_len = len(expanded) - len(stripped)

    if four_space_style and leading_len >= 4:
        levels = leading_len // 4
        remainder = leading_len % 4
        prefix = ("  " * levels) + (" " * remainder)
    else:
        prefix = " " * leading_len

    return f"{prefix}{stripped.rstrip()}"


def extract_run_images(run, document: Document, builder: EpubBuilder) -> list[str]:
    tags: list[str] = []
    blips = run._element.findall(".//" + qn("a:blip"))
    for blip in blips:
        embed = blip.get(qn("r:embed"))
        if not embed or embed not in document.part.related_parts:
            continue
        part = document.part.related_parts[embed]
        href = builder.add_image(embed, part.blob, part.content_type)
        tags.append(f'<img src="{html.escape(href, quote=True)}" alt=""/>')
    return tags


def runs_to_html(paragraph: Paragraph, document: Document, builder: EpubBuilder) -> str:
    parts: list[str] = []
    for run in paragraph.runs:
        image_tags = extract_run_images(run, document, builder)
        parts.extend(image_tags)

        text = html.escape(run.text)
        if not text:
            continue
        if run.bold and run.italic:
            text = f"<strong><em>{text}</em></strong>"
        elif run.bold:
            text = f"<strong>{text}</strong>"
        elif run.italic:
            text = f"<em>{text}</em>"
        parts.append(text)
    return "".join(parts)


def paragraph_content_html(
    paragraph: Paragraph,
    document: Document,
    builder: EpubBuilder,
) -> str:
    if is_code_paragraph(paragraph):
        text = get_paragraph_text(paragraph)
        four_space = len(text) - len(text.lstrip(" ")) >= 4 and not paragraph_uses_mono_font(
            paragraph
        )
        return normalize_code_line(text, four_space_style=four_space)

    inner = runs_to_html(paragraph, document, builder).strip()
    if not inner:
        return ""

    style_name = paragraph.style.name or "normal"
    tag = HEADING_TAGS.get(style_name)
    if tag:
        return f"<{tag}>{inner}</{tag}>"
    return f"<p>{inner}</p>"


def flush_code_block(lines: list[str], builder: EpubBuilder) -> None:
    if not lines:
        return
    code = html.escape("\n".join(lines))
    builder.html_parts.append(
        f'<pre><code class="language-javascript">{code}</code></pre>'
    )
    lines.clear()


def process_paragraph(
    paragraph: Paragraph,
    document: Document,
    builder: EpubBuilder,
    code_lines: list[str],
) -> None:
    if is_code_paragraph(paragraph):
        text = get_paragraph_text(paragraph)
        four_space = len(text) - len(text.lstrip(" ")) >= 4 and not paragraph_uses_mono_font(
            paragraph
        )
        line = normalize_code_line(text, four_space_style=four_space)
        if line.strip():
            code_lines.append(line)
        elif code_lines:
            code_lines.append("")
        return

    flush_code_block(code_lines, builder)
    content = paragraph_content_html(paragraph, document, builder)
    if content and not is_code_paragraph(paragraph):
        if content.startswith("<"):
            builder.html_parts.append(content)
        else:
            builder.html_parts.append(f"<p>{html.escape(content)}</p>")


def process_table(table: Table, document: Document, builder: EpubBuilder, code_lines: list[str]) -> None:
    flush_code_block(code_lines, builder)
    rows_html: list[str] = []
    for row in table.rows:
        cells_html: list[str] = []
        for cell in row.cells:
            cell_parts: list[str] = []
            cell_code: list[str] = []
            for paragraph in cell.paragraphs:
                if is_code_paragraph(paragraph):
                    text = get_paragraph_text(paragraph)
                    four_space = (
                        len(text) - len(text.lstrip(" ")) >= 4
                        and not paragraph_uses_mono_font(paragraph)
                    )
                    line = normalize_code_line(text, four_space_style=four_space)
                    if line.strip() or cell_code:
                        cell_code.append(line)
                else:
                    if cell_code:
                        code = html.escape("\n".join(cell_code))
                        cell_parts.append(
                            f'<pre><code class="language-javascript">{code}</code></pre>'
                        )
                        cell_code.clear()
                    content = runs_to_html(paragraph, document, builder).strip()
                    if content:
                        cell_parts.append(f"<p>{content}</p>")
            if cell_code:
                code = html.escape("\n".join(cell_code))
                cell_parts.append(
                    f'<pre><code class="language-javascript">{code}</code></pre>'
                )
            cells_html.append(f"<td>{''.join(cell_parts)}</td>")
        rows_html.append(f"<tr>{''.join(cells_html)}</tr>")
    builder.html_parts.append(f"<table>{''.join(rows_html)}</table>")


def docx_to_html(document: Document, builder: EpubBuilder) -> str:
    code_lines: list[str] = []
    for block in iter_block_items(document):
        if isinstance(block, Paragraph):
            process_paragraph(block, document, builder, code_lines)
        elif isinstance(block, Table):
            process_table(block, document, builder, code_lines)
    flush_code_block(code_lines, builder)
    return "\n".join(builder.html_parts)


def build_epub(docx_path: Path, epub_path: Path) -> None:
    document = Document(docx_path)
    builder = EpubBuilder()
    body_html = docx_to_html(document, builder)

    title = document.core_properties.title or docx_path.stem
    author = document.core_properties.author or "Unknown"
    book_id = document.core_properties.identifier or str(uuid.uuid4())

    book = epub.EpubBook()
    book.set_identifier(book_id)
    book.set_title(title)
    book.set_language("ko")
    book.add_author(author)

    css_item = epub.EpubItem(
        uid="style",
        file_name="style/style.css",
        media_type="text/css",
        content=EPUB_CSS.encode("utf-8"),
    )
    book.add_item(css_item)

    for filename, (blob, content_type) in builder.images.items():
        img_item = epub.EpubItem(
            uid=filename,
            file_name=f"images/{filename}",
            media_type=content_type,
            content=blob,
        )
        book.add_item(img_item)

    chapter = epub.EpubHtml(
        title=title,
        file_name="chapter.xhtml",
        lang="ko",
    )
    chapter_html = (
        '<?xml version="1.0" encoding="utf-8"?>\n'
        '<!DOCTYPE html>\n'
        '<html xmlns="http://www.w3.org/1999/xhtml">\n'
        "<head>\n"
        '  <meta charset="utf-8"/>\n'
        f"  <title>{html.escape(title)}</title>\n"
        '  <link rel="stylesheet" type="text/css" href="style/style.css"/>\n'
        "</head>\n"
        "<body>\n"
        f"{body_html}\n"
        "</body>\n"
        "</html>"
    )
    chapter.set_content(chapter_html.encode("utf-8"))
    chapter.add_item(css_item)
    book.add_item(chapter)

    book.toc = (chapter,)
    book.spine = [chapter]

    epub.write_epub(str(epub_path), book, {})


def convert_all() -> list[Path]:
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    created: list[Path] = []
    docx_files = sorted(RES_DIR.glob("*.docx"))
    if not docx_files:
        raise FileNotFoundError(f"변환할 DOCX 파일이 없습니다: {RES_DIR}")

    for docx_path in docx_files:
        epub_path = OUT_DIR / f"{docx_path.stem}.epub"
        build_epub(docx_path, epub_path)
        created.append(epub_path)
        print(f"변환 완료: {docx_path.name} -> {epub_path.name}")

    return created


def main() -> None:
    convert_all()


if __name__ == "__main__":
    main()
