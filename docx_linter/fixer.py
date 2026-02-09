from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Callable, Iterable
import re

from docx import Document
from docx.enum.section import WD_ORIENTATION
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

from docx_linter.docx_classifier import classify_paragraphs
from docx_linter.types import Violation
from docx_linter.utils_docx import paragraph_has_inline_shape, paragraph_keep_with_next


@dataclass(frozen=True)
class FixAction:
    rule_id: str
    location: str
    description: str
    apply: Callable[[Document], None]


def _set_columns(section, count: int, width_cm: float, spacing_cm: float) -> None:
    sect_pr = section._sectPr
    cols = sect_pr.find(qn("w:cols"))
    if cols is None:
        cols = sect_pr.makeelement(qn("w:cols"))
        sect_pr.append(cols)
    cols.set(qn("w:num"), str(count))
    cols.set(qn("w:space"), str(int(spacing_cm * 567)))
    for col in cols.findall(qn("w:col")):
        cols.remove(col)
    for _ in range(count):
        col = cols.makeelement(qn("w:col"))
        col.set(qn("w:w"), str(int(width_cm * 567)))
        cols.append(col)


def propose_fixes(document: Document, violations: Iterable[Violation]) -> list[FixAction]:
    violations = list(violations)
    actions: list[FixAction] = []

    if any(v.rule_id == "page.size" for v in violations):
        def apply_page_size(doc: Document) -> None:
            for section in doc.sections:
                section.page_width = Cm(21)
                section.page_height = Cm(29.7)
                section.orientation = WD_ORIENTATION.PORTRAIT

        actions.append(
            FixAction("page.size", "document", "Установить размер A4 и книжную ориентацию", apply_page_size)
        )

    if any(v.rule_id == "page.margins" for v in violations):
        def apply_margins(doc: Document) -> None:
            for section in doc.sections:
                section.top_margin = Cm(2)
                section.bottom_margin = Cm(2)
                section.left_margin = Cm(2)
                section.right_margin = Cm(2)

        actions.append(
            FixAction("page.margins", "document", "Установить поля 2 см", apply_margins)
        )

    if any(v.rule_id == "page.header_footer" for v in violations):
        def apply_header_footer(doc: Document) -> None:
            for section in doc.sections:
                section.header_distance = Cm(0.5)
                section.footer_distance = Cm(2)

        actions.append(
            FixAction("page.header_footer", "document", "Установить отступы колонтитулов", apply_header_footer)
        )

    if any(v.rule_id == "page.columns" for v in violations):
        def apply_columns(doc: Document) -> None:
            for section in doc.sections:
                _set_columns(section, 2, 8.0, 1.0)

        actions.append(
            FixAction("page.columns", "document", "Установить 2 колонки: 8 см + интервал 1 см", apply_columns)
        )

    if any(v.rule_id == "text.base" for v in violations):
        def apply_base_text(doc: Document) -> None:
            for info in classify_paragraphs(doc):
                if info.kind != "body_text":
                    continue
                paragraph = info.paragraph
                paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                paragraph.paragraph_format.first_line_indent = Cm(0.75)
                for run in paragraph.runs:
                    run.font.name = "Times New Roman"
                    run.font.size = Pt(10)

        actions.append(
            FixAction("text.base", "body_text", "Нормализовать базовый текст", apply_base_text)
        )

    if any(v.rule_id == "objects.figures" for v in violations):
        def apply_figures(doc: Document) -> None:
            for paragraph in doc.paragraphs:
                if paragraph_has_inline_shape(paragraph):
                    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    if not paragraph_keep_with_next(paragraph):
                        paragraph.paragraph_format.keep_with_next = True

        actions.append(
            FixAction("objects.figures", "figure_paragraphs", "Центрировать абзацы с рисунками и keep-with-next", apply_figures)
        )

    if any(v.rule_id == "text.figure_caption" for v in violations):
        def apply_figure_captions(doc: Document) -> None:
            for info in classify_paragraphs(doc):
                if info.kind != "figure_caption":
                    continue
                paragraph = info.paragraph
                text = paragraph.text
                normalized = re.sub(r"Рис\.\s+", "Рис.", text)
                normalized = re.sub(r"^рис\.", "Рис.", normalized)
                normalized = re.sub(r"^Рис\s+(?=\d)", "Рис.", normalized)
                normalized = re.sub(r"^Рис\.\.(?=\d)", "Рис.", normalized)
                paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
                paragraph.paragraph_format.first_line_indent = Cm(0)
                if normalized != text:
                    paragraph.clear()
                    run = paragraph.add_run(normalized)
                    run.font.italic = True
                    run.font.name = "Times New Roman"
                    run.font.size = Pt(10)
                else:
                    for run in paragraph.runs:
                        run.font.italic = True
                        run.font.name = "Times New Roman"
                        run.font.size = Pt(10)

        actions.append(
            FixAction("text.figure_caption", "figure_captions", "Нормализовать подписи к рисункам", apply_figure_captions)
        )

    if any(v.rule_id == "text.figure_refs" for v in violations):
        def apply_figure_refs(doc: Document) -> None:
            for info in classify_paragraphs(doc):
                if info.kind in {"figure_caption", "empty"}:
                    continue
                paragraph = info.paragraph
                text = paragraph.text
                updated = text
                updated = re.sub(r"\bрис\s+(?=\d)", "рис.", updated)
                updated = re.sub(r"\bрис\.\s+(?=\d)", "рис.", updated)
                updated = re.sub(r"\(\s*Рис\.", "(рис.", updated)
                updated = re.sub(r"\bрис\.([1-9]\d*)\.(?=\s*[А-Яа-яA-Za-z])", r"рис.\1", updated)
                if updated != text:
                    paragraph.clear()
                    paragraph.add_run(updated)

        actions.append(
            FixAction("text.figure_refs", "text_paragraphs", "Нормализовать ссылки на рисунки в тексте", apply_figure_refs)
        )

    return actions


def apply_fixes(document: Document, actions: Iterable[FixAction]) -> None:
    for action in actions:
        action.apply(document)


def default_output_path(input_path: Path) -> Path:
    base = input_path.with_suffix("")
    candidate = Path(f"{base}.fixed{input_path.suffix}")
    if not candidate.exists():
        return candidate
    index = 1
    while True:
        candidate = Path(f"{base}.fixed({index}){input_path.suffix}")
        if not candidate.exists():
            return candidate
        index += 1
