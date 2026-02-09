from __future__ import annotations

from dataclasses import dataclass
from typing import Optional

from docx.section import Section
from docx.oxml.ns import qn


@dataclass(frozen=True)
class ColumnsInfo:
    count: int
    width_cm: float
    spacing_cm: float


def is_within_tolerance(value: float, target: float, tolerance: float) -> bool:
    return abs(value - target) <= tolerance


def get_section_page_size_cm(section: Section) -> tuple[float, float, str]:
    width_cm = section.page_width.cm
    height_cm = section.page_height.cm
    orientation = "portrait" if height_cm >= width_cm else "landscape"
    return width_cm, height_cm, orientation


def get_section_margins_cm(section: Section) -> tuple[float, float, float, float]:
    return (
        section.top_margin.cm,
        section.bottom_margin.cm,
        section.left_margin.cm,
        section.right_margin.cm,
    )


def get_section_columns_info(section: Section) -> Optional[ColumnsInfo]:
    sect_pr = section._sectPr
    cols = sect_pr.find(qn("w:cols"))
    if cols is None:
        return None
    num = int(cols.get(qn("w:num"), "1"))
    space_twips = int(cols.get(qn("w:space"), "0"))
    spacing_cm = twips_to_cm(space_twips)
    width_cm = None
    col_elems = cols.findall(qn("w:col"))
    if col_elems:
        w_twips = int(col_elems[0].get(qn("w:w"), "0"))
        width_cm = twips_to_cm(w_twips)
    if width_cm is None:
        page_width_cm = section.page_width.cm
        left_margin_cm = section.left_margin.cm
        right_margin_cm = section.right_margin.cm
        usable_cm = page_width_cm - left_margin_cm - right_margin_cm
        width_cm = (usable_cm - spacing_cm) / max(num, 1)
    return ColumnsInfo(count=num, width_cm=width_cm, spacing_cm=spacing_cm)


def twips_to_cm(value: int) -> float:
    return value / 567.0


def iter_paragraphs_with_index(document) -> list[tuple[int, object]]:
    return list(enumerate(document.paragraphs, start=1))


def paragraph_has_inline_shape(paragraph) -> bool:
    for run in paragraph.runs:
        if run._element.xpath(".//w:drawing"):
            return True
    return False


def paragraph_keep_with_next(paragraph) -> bool:
    ppr = paragraph._p.pPr
    if ppr is None:
        return False
    keep_next = ppr.find(qn("w:keepNext"))
    return keep_next is not None


def effective_alignment(paragraph):
    if paragraph.alignment is not None:
        return paragraph.alignment
    if paragraph.style and paragraph.style.paragraph_format.alignment is not None:
        return paragraph.style.paragraph_format.alignment
    return None


def effective_first_line_indent(paragraph):
    if paragraph.paragraph_format.first_line_indent is not None:
        return paragraph.paragraph_format.first_line_indent
    if paragraph.style and paragraph.style.paragraph_format.first_line_indent is not None:
        return paragraph.style.paragraph_format.first_line_indent
    return None


def effective_line_spacing(paragraph):
    if paragraph.paragraph_format.line_spacing is not None:
        return paragraph.paragraph_format.line_spacing
    if paragraph.style and paragraph.style.paragraph_format.line_spacing is not None:
        return paragraph.style.paragraph_format.line_spacing
    return None


def effective_line_spacing_rule(paragraph):
    if paragraph.paragraph_format.line_spacing_rule is not None:
        return paragraph.paragraph_format.line_spacing_rule
    if paragraph.style and paragraph.style.paragraph_format.line_spacing_rule is not None:
        return paragraph.style.paragraph_format.line_spacing_rule
    return None


def _font_candidates(run, paragraph, document):
    candidates = []
    if run.font:
        candidates.append(run.font)
    if run.style and run.style.font:
        candidates.append(run.style.font)
    if paragraph.style and paragraph.style.font:
        candidates.append(paragraph.style.font)
    try:
        normal = document.styles["Normal"].font
        candidates.append(normal)
    except Exception:
        pass
    return candidates


def effective_run_font_name(run, paragraph, document) -> Optional[str]:
    for font in _font_candidates(run, paragraph, document):
        if font.name:
            return font.name
    return None


def effective_run_font_size(run, paragraph, document) -> Optional[float]:
    for font in _font_candidates(run, paragraph, document):
        if font.size:
            return font.size.pt
    return None


def effective_run_bold(run, paragraph, document) -> Optional[bool]:
    if run.bold is not None:
        return run.bold
    if run.style and run.style.font.bold is not None:
        return run.style.font.bold
    if paragraph.style and paragraph.style.font.bold is not None:
        return paragraph.style.font.bold
    try:
        normal_bold = document.styles["Normal"].font.bold
        return normal_bold
    except Exception:
        return None


def effective_run_italic(run, paragraph, document) -> Optional[bool]:
    if run.italic is not None:
        return run.italic
    if run.style and run.style.font.italic is not None:
        return run.style.font.italic
    if paragraph.style and paragraph.style.font.italic is not None:
        return paragraph.style.font.italic
    try:
        normal_italic = document.styles["Normal"].font.italic
        return normal_italic
    except Exception:
        return None
