from __future__ import annotations

import re
from dataclasses import dataclass
from typing import Iterable, TYPE_CHECKING

from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING

from docx_linter.config import get_rule
from docx_linter.docx_rules import RuleSetting, parse_rule_setting
from docx_linter.types import Violation
from docx_linter.docx_classifier import classify_paragraphs
from docx_linter.utils_docx import (
    effective_alignment,
    effective_first_line_indent,
    effective_line_spacing,
    effective_line_spacing_rule,
    effective_run_bold,
    effective_run_font_name,
    effective_run_font_size,
    effective_run_italic,
    iter_paragraphs_with_index,
    is_within_tolerance,
)

if TYPE_CHECKING:
    from docx_linter.docx_checker import DocxContext

TNR = "Times New Roman"
CAPTION_START = re.compile(r"^Рис\.[1-9]\d*(?:\.)?(?:\s|$)")


def _get_title_paragraph(context: DocxContext):
    for info in classify_paragraphs(context.document):
        if info.kind == "title":
            return info.index, info.paragraph
    return None, None


def _paragraph_run_fonts(paragraph, document) -> list[str]:
    fonts = []
    for run in paragraph.runs:
        name = effective_run_font_name(run, paragraph, document)
        if name:
            fonts.append(name)
    return fonts


def _paragraph_run_sizes(paragraph, document) -> list[float]:
    sizes = []
    for run in paragraph.runs:
        size = effective_run_font_size(run, paragraph, document)
        if size:
            sizes.append(size)
    return sizes


def _is_bold_italic(paragraph, document) -> bool:
    has_bold = False
    has_italic = False
    for run in paragraph.runs:
        bold = effective_run_bold(run, paragraph, document)
        italic = effective_run_italic(run, paragraph, document)
        if bold:
            has_bold = True
        if italic:
            has_italic = True
    return has_bold and has_italic


@dataclass(frozen=True)
class HeadingsRule:
    rule_id: str = "text.heading"

    def check(self, context: DocxContext) -> Iterable[Violation]:
        setting = parse_rule_setting(get_rule(context.config, self.rule_id, {}))
        if not setting.enabled:
            return []
        violations: list[Violation] = []
        index, paragraph = _get_title_paragraph(context)
        if paragraph is None:
            return violations
        text = paragraph.text
        if text != text.upper():
            violations.append(
                Violation(
                    rule_id=self.rule_id,
                    severity=setting.severity,
                    message="Заголовок должен быть в верхнем регистре",
                    location=f"paragraph {index}",
                    snippet=text,
                )
            )
        if effective_alignment(paragraph) != WD_ALIGN_PARAGRAPH.CENTER:
            violations.append(
                Violation(
                    rule_id=self.rule_id,
                    severity=setting.severity,
                    message="Заголовок должен быть по центру",
                    location=f"paragraph {index}",
                    snippet=text,
                )
            )
        if any(
            effective_run_bold(run, paragraph, context.document) is not True
            for run in paragraph.runs
            if run.text.strip()
        ):
            violations.append(
                Violation(
                    rule_id=self.rule_id,
                    severity=setting.severity,
                    message="Заголовок должен быть полужирным",
                    location=f"paragraph {index}",
                    snippet=text,
                )
            )
        if "\n" in paragraph.text:
            violations.append(
                Violation(
                    rule_id=self.rule_id,
                    severity=setting.severity,
                    message="Заголовок должен быть в одной строке",
                    location=f"paragraph {index}",
                    snippet=text,
                )
            )
        return violations


@dataclass(frozen=True)
class AuthorsRule:
    rule_id: str = "text.authors"

    def check(self, context: DocxContext) -> Iterable[Violation]:
        setting = parse_rule_setting(get_rule(context.config, self.rule_id, {}))
        if not setting.enabled:
            return []
        violations: list[Violation] = []
        paragraph = None
        index = None
        for info in classify_paragraphs(context.document):
            if info.kind == "authors":
                paragraph = info.paragraph
                index = info.index
                break
        if paragraph is None or index is None:
            return violations
        text = paragraph.text.strip()
        if effective_alignment(paragraph) != WD_ALIGN_PARAGRAPH.CENTER:
            violations.append(
                Violation(
                    rule_id=self.rule_id,
                    severity=setting.severity,
                    message="Строка авторов должна быть по центру",
                    location=f"paragraph {index}",
                    snippet=text,
                )
            )
        if not _is_bold_italic(paragraph, context.document):
            violations.append(
                Violation(
                    rule_id=self.rule_id,
                    severity=setting.severity,
                    message="Строка авторов должна быть полужирным курсивом",
                    location=f"paragraph {index}",
                    snippet=text,
                )
            )
        author_pattern = r"[А-ЯЁ][а-яё]+\s[А-ЯЁ]\.[А-ЯЁ]\."
        authors = [a.strip() for a in text.split(",") if a.strip()]
        if not authors or any(not re.fullmatch(author_pattern, a) for a in authors):
            violations.append(
                Violation(
                    rule_id=self.rule_id,
                    severity=setting.severity,
                    message="Авторы должны быть в формате 'Фамилия И.О.' и разделены ', '",
                    location=f"paragraph {index}",
                    snippet=text,
                )
            )
        if "," in text and ", " not in text:
            violations.append(
                Violation(
                    rule_id=self.rule_id,
                    severity=setting.severity,
                    message="Авторы должны быть разделены запятой и пробелом",
                    location=f"paragraph {index}",
                    snippet=text,
                )
            )
        return violations


@dataclass(frozen=True)
class OrganizationRule:
    rule_id: str = "text.organization"

    def check(self, context: DocxContext) -> Iterable[Violation]:
        setting = parse_rule_setting(get_rule(context.config, self.rule_id, {}))
        if not setting.enabled:
            return []
        violations: list[Violation] = []
        for info in classify_paragraphs(context.document):
            if info.kind != "organization_line":
                continue
            paragraph = info.paragraph
            text = paragraph.text.strip()
            if effective_alignment(paragraph) != WD_ALIGN_PARAGRAPH.CENTER:
                violations.append(
                    Violation(
                        rule_id=self.rule_id,
                        severity=setting.severity,
                        message="Строки организации должны быть по центру",
                        location=f"paragraph {info.index}",
                        snippet=text,
                    )
                )
            if not _is_bold_italic(paragraph, context.document):
                violations.append(
                    Violation(
                        rule_id=self.rule_id,
                        severity=setting.severity,
                        message="Строки организации должны быть полужирным курсивом",
                        location=f"paragraph {info.index}",
                        snippet=text,
                    )
                )
        return violations


@dataclass(frozen=True)
class ParagraphBaseRule:
    rule_id: str = "text.base"

    def check(self, context: DocxContext) -> Iterable[Violation]:
        setting = parse_rule_setting(get_rule(context.config, self.rule_id, {}))
        if not setting.enabled:
            return []
        violations: list[Violation] = []
        tolerance = get_rule(context.config, self.rule_id, {}).get("tolerance_cm", 0.1)
        classified = classify_paragraphs(context.document)
        for info in classified:
            if info.kind != "body_text":
                continue
            paragraph = info.paragraph
            if not paragraph.text.strip():
                continue
            if effective_alignment(paragraph) not in (WD_ALIGN_PARAGRAPH.JUSTIFY, None):
                violations.append(
                    Violation(
                        rule_id=self.rule_id,
                        severity=setting.severity,
                        message="Абзац должен быть выровнен по ширине",
                        location=f"paragraph {info.index}",
                        snippet=paragraph.text.strip(),
                    )
                )
            indent = effective_first_line_indent(paragraph)
            if indent is not None:
                indent_cm = indent.cm
                if not is_within_tolerance(indent_cm, 0.75, tolerance):
                    violations.append(
                        Violation(
                            rule_id=self.rule_id,
                            severity=setting.severity,
                            message="Отступ первой строки должен быть 0.75 см",
                            location=f"paragraph {info.index}",
                            snippet=paragraph.text.strip(),
                        )
                    )
            fonts = _paragraph_run_fonts(paragraph, context.document)
            if fonts and any(font != TNR for font in fonts):
                violations.append(
                    Violation(
                        rule_id=self.rule_id,
                        severity=setting.severity,
                        message="Базовый шрифт должен быть Times New Roman",
                        location=f"paragraph {info.index}",
                        snippet=paragraph.text.strip(),
                    )
                )
            sizes = _paragraph_run_sizes(paragraph, context.document)
            if sizes and any(size < 10 for size in sizes):
                violations.append(
                    Violation(
                        rule_id=self.rule_id,
                        severity=setting.severity,
                        message="Размер шрифта должен быть >= 10 pt",
                        location=f"paragraph {info.index}",
                        snippet=paragraph.text.strip(),
                    )
                )
            line_spacing = effective_line_spacing(paragraph)
            line_spacing_rule = effective_line_spacing_rule(paragraph)
            if line_spacing_rule not in (None, WD_LINE_SPACING.SINGLE) or line_spacing not in (None, 1):
                violations.append(
                    Violation(
                        rule_id=self.rule_id,
                        severity=setting.severity,
                        message="Межстрочный интервал должен быть одинарным",
                        location=f"paragraph {info.index}",
                        snippet=paragraph.text.strip(),
                    )
                )
        return violations


@dataclass(frozen=True)
class ReferencesRule:
    rule_id: str = "text.references"

    def check(self, context: DocxContext) -> Iterable[Violation]:
        setting = parse_rule_setting(get_rule(context.config, self.rule_id, {}))
        if not setting.enabled:
            return []
        violations: list[Violation] = []
        bracket_ref = re.compile(r"\[(\d+)(?:[–-](\d+))?\]")
        dash_bad = re.compile(r"\[\d+-\d+\]")
        for index, paragraph in iter_paragraphs_with_index(context.document):
            text = paragraph.text
            if dash_bad.search(text):
                violations.append(
                    Violation(
                        rule_id=self.rule_id,
                        severity=setting.severity,
                        message="Диапазоны должны использовать en-dash (–), а не дефис (-)",
                        location=f"paragraph {index}",
                        snippet=text.strip(),
                    )
                )
            for match in bracket_ref.finditer(text):
                if match.group(2):
                    continue
        bibliography_started = False
        for index, paragraph in iter_paragraphs_with_index(context.document):
            text = paragraph.text.strip()
            if not text:
                continue
            if re.match(r"\d+\.\s", text):
                bibliography_started = True
            if bibliography_started:
                if "//" not in text:
                    violations.append(
                        Violation(
                            rule_id=self.rule_id,
                            severity=setting.severity,
                        message="Запись списка литературы должна содержать //",
                            location=f"paragraph {index}",
                            snippet=text,
                        )
                    )
                if not re.search(r"\b\d{4}\b", text):
                    violations.append(
                        Violation(
                            rule_id=self.rule_id,
                            severity=setting.severity,
                        message="Запись списка литературы должна содержать год YYYY",
                            location=f"paragraph {index}",
                            snippet=text,
                        )
                    )
                if "С." not in text:
                    violations.append(
                        Violation(
                            rule_id=self.rule_id,
                            severity=setting.severity,
                        message="Запись списка литературы должна содержать страницы 'С.'",
                            location=f"paragraph {index}",
                            snippet=text,
                        )
                    )
        return violations


@dataclass(frozen=True)
class TextLinterRule:
    rule_id: str = "text.lint"

    def check(self, context: DocxContext) -> Iterable[Violation]:
        setting_dict = get_rule(context.config, self.rule_id, {"severity": "warn"})
        setting = parse_rule_setting(setting_dict)
        if not setting.enabled:
            return []
        violations: list[Violation] = []
        double_space = re.compile(r"\s{2,}")
        space_before = re.compile(r"\s+[,:;\.]" )
        space_after = re.compile(r"[,.;:](?=\S)")
        for index, paragraph in iter_paragraphs_with_index(context.document):
            text = paragraph.text
            if double_space.search(text):
                violations.append(
                    Violation(
                        rule_id=self.rule_id,
                        severity=setting.severity,
                        message="Обнаружены двойные пробелы",
                        location=f"paragraph {index}",
                        snippet=text.strip(),
                    )
                )
            if space_before.search(text):
                violations.append(
                    Violation(
                        rule_id=self.rule_id,
                        severity=setting.severity,
                        message="Обнаружен пробел перед знаками пунктуации",
                        location=f"paragraph {index}",
                        snippet=text.strip(),
                    )
                )
            if space_after.search(text):
                violations.append(
                    Violation(
                        rule_id=self.rule_id,
                        severity=setting.severity,
                        message="Нет пробела после знаков пунктуации",
                        location=f"paragraph {index}",
                        snippet=text.strip(),
                    )
                )
        return violations


@dataclass(frozen=True)
class FigureCaptionRule:
    rule_id: str = "text.figure_caption"

    def check(self, context: DocxContext) -> Iterable[Violation]:
        setting = parse_rule_setting(get_rule(context.config, self.rule_id, {"enabled": True}))
        if not setting.enabled:
            return []
        violations: list[Violation] = []
        for info in classify_paragraphs(context.document):
            if info.kind != "figure_caption":
                continue
            paragraph = info.paragraph
            text = paragraph.text.strip()
            if effective_alignment(paragraph) != WD_ALIGN_PARAGRAPH.CENTER:
                violations.append(
                    Violation(
                        rule_id=self.rule_id,
                        severity=setting.severity,
                        message="Подпись к рисунку должна быть по центру",
                        location=f"paragraph {info.index}",
                        snippet=text,
                    )
                )
            indent = effective_first_line_indent(paragraph)
            if indent is not None and abs(indent.cm) > 0.01:
                violations.append(
                    Violation(
                        rule_id=self.rule_id,
                        severity=setting.severity,
                        message="В подписи к рисунку не должно быть отступа первой строки",
                        location=f"paragraph {info.index}",
                        snippet=text,
                    )
                )
            if not any(
                effective_run_italic(run, paragraph, context.document)
                for run in paragraph.runs
                if run.text.strip()
            ):
                violations.append(
                    Violation(
                        rule_id=self.rule_id,
                        severity=setting.severity,
                        message="Подпись к рисунку должна быть курсивом",
                        location=f"paragraph {info.index}",
                        snippet=text,
                    )
                )
            caption_issue = _caption_prefix_issue(text)
            if caption_issue:
                violations.append(
                    Violation(
                        rule_id=self.rule_id,
                        severity=setting.severity,
                        message=caption_issue,
                        location=f"paragraph {info.index}",
                        snippet=text,
                    )
                )
        return violations


def _caption_prefix_issue(text: str) -> str | None:
    if CAPTION_START.match(text):
        return None
    trimmed = text.lstrip()
    if re.match(r"^рис\.", trimmed):
        return "wrong_case_caption: подпись должна начинаться с 'Рис.'"
    if re.match(r"^Рис\s*\d", trimmed):
        return "missing_dot_after_ris: нужна точка после 'Рис'"
    if re.match(r"^Рис\.\s+\d", trimmed):
        return "space_between_dot_and_number: между 'Рис.' и номером не должно быть пробела"
    if re.match(r"^Рис\.[1-9]\d*\.\.", trimmed):
        return "double_dot: двойная точка после номера"
    if re.match(r"^Рис\.0\d*", trimmed):
        return "invalid_number: номер должен быть >= 1"
    return "invalid_caption_format: подпись должна начинаться с 'Рис.1'"


@dataclass(frozen=True)
class FigureRefsRule:
    rule_id: str = "text.figure_refs"

    def check(self, context: DocxContext) -> Iterable[Violation]:
        setting = parse_rule_setting(get_rule(context.config, self.rule_id, {"enabled": True}))
        if not setting.enabled:
            return []
        violations: list[Violation] = []
        for info in classify_paragraphs(context.document):
            if info.kind in {"figure_caption", "empty"}:
                continue
            paragraph = info.paragraph
            text = paragraph.text
            violations.extend(_check_in_text_refs(text, info.index, self.rule_id, setting.severity))
        return violations


def _check_in_text_refs(text: str, index: int, rule_id: str, severity: str) -> list[Violation]:
    violations: list[Violation] = []

    for match in re.finditer(r"\(\s*Рис\.[1-9]\d*\s*\)", text):
        violations.append(
            Violation(
                rule_id=rule_id,
                severity=severity,
                message="parentheses_required_case: в скобках должна быть строчная форма 'рис.1'",
                location=f"paragraph {index}",
                snippet=match.group(0),
            )
        )

    for match in re.finditer(r"\b[Рр]ис(?!\.)\s*\d+", text):
        violations.append(
            Violation(
                rule_id=rule_id,
                severity=severity,
                message="missing_dot_after_ris: нет точки после 'рис'",
                location=f"paragraph {index}",
                snippet=match.group(0),
            )
        )

    for match in re.finditer(r"\b[Рр]ис\.\s+\d+", text):
        violations.append(
            Violation(
                rule_id=rule_id,
                severity=severity,
                message="space_between_dot_and_number: между 'рис.' и номером не должно быть пробела",
                location=f"paragraph {index}",
                snippet=match.group(0),
            )
        )

    for match in re.finditer(r"\b[Рр]ис\.0\d*", text):
        violations.append(
            Violation(
                rule_id=rule_id,
                severity=severity,
                message="invalid_number: номер должен быть >= 1",
                location=f"paragraph {index}",
                snippet=match.group(0),
            )
        )

    for match in re.finditer(r"\bрис\.[1-9]\d*\.(?=\s*[А-Яа-яA-Za-z])", text):
        violations.append(
            Violation(
                rule_id=rule_id,
                severity=severity,
                message="dot_after_number_not_end_sentence: точка после номера допустима только в конце предложения",
                location=f"paragraph {index}",
                snippet=match.group(0),
            )
        )

    for match in re.finditer(r"Рис\.[1-9]\d*", text):
        prefix = text[: match.start()]
        if match.start() == 0 or re.search(r"[.!?]\s+$", prefix):
            continue
        violations.append(
            Violation(
                rule_id=rule_id,
                severity=severity,
                message="wrong_case_in_text: в середине предложения должна быть строчная форма 'рис.1'",
                location=f"paragraph {index}",
                snippet=match.group(0),
            )
        )

    return violations
