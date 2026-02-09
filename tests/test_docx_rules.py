from __future__ import annotations

from pathlib import Path

from docx import Document
from docx.shared import Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH

from docx_linter.config import RulesConfig
from docx_linter.docx_checker import check_docx


def _write_docx(path: Path, configure) -> Path:
    doc = Document()
    configure(doc)
    doc.save(path)
    return path


def _violations_by_rule(path: Path, rule_id: str):
    violations = check_docx(path, RulesConfig(data={}))
    return [v for v in violations if v.rule_id == rule_id]


def test_page_margins_violation(tmp_path: Path) -> None:
    path = tmp_path / "margins.docx"

    def configure(doc: Document) -> None:
        section = doc.sections[0]
        section.page_width = Cm(21)
        section.page_height = Cm(29.7)
        section.left_margin = Cm(3)

    _write_docx(path, configure)
    violations = _violations_by_rule(path, "page.margins")
    assert violations


def test_heading_uppercase_violation(tmp_path: Path) -> None:
    path = tmp_path / "heading.docx"

    def configure(doc: Document) -> None:
        doc.add_paragraph("Not Uppercase")

    _write_docx(path, configure)
    violations = _violations_by_rule(path, "text.heading")
    assert any("uppercase" in v.message.lower() for v in violations)


def test_authors_format_violation(tmp_path: Path) -> None:
    path = tmp_path / "authors.docx"

    def configure(doc: Document) -> None:
        doc.add_paragraph("TITLE")
        doc.add_paragraph("Иванов И. И.")

    _write_docx(path, configure)
    violations = _violations_by_rule(path, "text.authors")
    assert violations


def test_text_lint_double_space(tmp_path: Path) -> None:
    path = tmp_path / "lint.docx"

    def configure(doc: Document) -> None:
        doc.add_paragraph("Двойной  пробел здесь")

    _write_docx(path, configure)
    violations = _violations_by_rule(path, "text.lint")
    assert any("Double spaces" in v.message for v in violations)


def test_page_size_ok_no_violation(tmp_path: Path) -> None:
    path = tmp_path / "page.docx"

    def configure(doc: Document) -> None:
        section = doc.sections[0]
        section.page_width = Cm(21)
        section.page_height = Cm(29.7)

    _write_docx(path, configure)
    violations = _violations_by_rule(path, "page.size")
    assert not violations


def test_style_inheritance_bold_alignment_indent(tmp_path: Path) -> None:
    path = tmp_path / "style_inherit.docx"

    def configure(doc: Document) -> None:
        style = doc.styles.add_style("MyTitle", 1)
        style.font.bold = True
        style.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
        style.paragraph_format.first_line_indent = Cm(0.75)
        p = doc.add_paragraph("TITLE", style=style)
        p.add_run(" MORE")

    _write_docx(path, configure)
    violations = _violations_by_rule(path, "text.heading")
    assert not any("bold" in v.message.lower() for v in violations)


def test_figure_caption_excluded_from_text_base(tmp_path: Path) -> None:
    path = tmp_path / "figure_caption.docx"

    def configure(doc: Document) -> None:
        doc.add_paragraph("TITLE")
        doc.add_paragraph("Авторов А.А.")
        doc.add_paragraph("Рис.1 Подпись")

    _write_docx(path, configure)
    violations = _violations_by_rule(path, "text.base")
    assert not violations


def test_organization_block_detection(tmp_path: Path) -> None:
    path = tmp_path / "org_block.docx"

    def configure(doc: Document) -> None:
        doc.add_paragraph("TITLE")
        doc.add_paragraph("Иванов И.И.")
        doc.add_paragraph("Организация")
        doc.add_paragraph("Аннотация")
        doc.add_paragraph("Текст")

    _write_docx(path, configure)
    violations = _violations_by_rule(path, "text.organization")
    assert any("организа" in v.message.lower() for v in violations)


def test_figure_caption_and_refs_rules(tmp_path: Path) -> None:
    path = tmp_path / "fig_refs.docx"

    def configure(doc: Document) -> None:
        doc.add_paragraph("TITLE")
        doc.add_paragraph("Иванов И.И.")
        doc.add_paragraph("рис.1 подпись")
        doc.add_paragraph("В тексте (Рис.1) и Рис.2 в середине")

    _write_docx(path, configure)
    caption_violations = _violations_by_rule(path, "text.figure_caption")
    refs_violations = _violations_by_rule(path, "text.figure_refs")
    assert caption_violations
    assert refs_violations
