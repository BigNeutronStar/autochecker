from __future__ import annotations

import re
from dataclasses import dataclass
from typing import Optional

from docx.enum.text import WD_ALIGN_PARAGRAPH

from docx_linter.utils_docx import effective_alignment, paragraph_has_inline_shape


@dataclass(frozen=True)
class ParagraphInfo:
    index: int
    paragraph: object
    kind: str


SECTION_HEADINGS = {"аннотация", "введение", "заключение", "список литературы"}


def _is_section_heading(text: str) -> bool:
    return text.strip().lower() in SECTION_HEADINGS


def _is_title(paragraph, index: int) -> bool:
    text = paragraph.text.strip()
    if index == 1:
        return True
    style_name = (paragraph.style.name or "").lower() if paragraph.style else ""
    if "heading" in style_name and text and text == text.upper():
        return True
    if text and text == text.upper() and effective_alignment(paragraph) == WD_ALIGN_PARAGRAPH.CENTER:
        return True
    return False


def _is_figure_caption(text: str) -> bool:
    return re.match(r"^\s*Рис\.\s*\d+", text) is not None


def _is_table_caption(text: str) -> bool:
    return re.match(r"^\s*Таблица\s+\d+", text) is not None


def classify_paragraphs(document) -> list[ParagraphInfo]:
    paragraphs = list(enumerate(document.paragraphs, start=1))
    infos: list[ParagraphInfo] = []

    # find authors paragraph (first non-empty after title)
    title_index = None
    for idx, p in paragraphs:
        if p.text.strip():
            title_index = idx
            break
    authors_index: Optional[int] = None
    if title_index is not None:
        for idx, p in paragraphs:
            if idx <= title_index:
                continue
            if p.text.strip():
                authors_index = idx
                break

    # find first section heading index
    first_heading_index: Optional[int] = None
    for idx, p in paragraphs:
        if _is_section_heading(p.text):
            first_heading_index = idx
            break

    for idx, p in paragraphs:
        text = p.text.strip()
        kind = "body_text"
        if not text:
            kind = "empty"
        elif _is_title(p, idx):
            kind = "title"
        elif authors_index == idx:
            kind = "authors"
        elif _is_section_heading(text):
            kind = "section_heading"
        elif _is_figure_caption(text):
            kind = "figure_caption"
        elif _is_table_caption(text):
            kind = "table_caption"
        elif paragraph_has_inline_shape(p):
            kind = "figure_paragraph"
        elif authors_index is not None and first_heading_index is not None:
            if authors_index < idx < first_heading_index:
                kind = "organization_line"
        infos.append(ParagraphInfo(index=idx, paragraph=p, kind=kind))

    return infos
