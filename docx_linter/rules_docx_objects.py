from __future__ import annotations

from dataclasses import dataclass
from typing import Iterable, TYPE_CHECKING

from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx_linter.config import get_rule
from docx_linter.docx_rules import RuleSetting, parse_rule_setting
from docx_linter.types import Violation
from docx_linter.utils_docx import effective_alignment, paragraph_has_inline_shape, paragraph_keep_with_next

if TYPE_CHECKING:
    from docx_linter.docx_checker import DocxContext


@dataclass(frozen=True)
class FiguresRule:
    rule_id: str = "objects.figures"

    def check(self, context: DocxContext) -> Iterable[Violation]:
        setting = parse_rule_setting(get_rule(context.config, self.rule_id, {}))
        if not setting.enabled:
            return []
        violations: list[Violation] = []
        for index, paragraph in enumerate(context.document.paragraphs, start=1):
            if paragraph_has_inline_shape(paragraph):
                if effective_alignment(paragraph) != WD_ALIGN_PARAGRAPH.CENTER:
                    violations.append(
                        Violation(
                            rule_id=self.rule_id,
                            severity=setting.severity,
                            message="Абзац с рисунком должен быть по центру",
                            location=f"paragraph {index}",
                            snippet=paragraph.text.strip(),
                        )
                    )
                if not paragraph_keep_with_next(paragraph):
                    violations.append(
                        Violation(
                            rule_id=self.rule_id,
                            severity=setting.severity,
                            message="Абзац с рисунком должен иметь keep-with-next",
                            location=f"paragraph {index}",
                            snippet=paragraph.text.strip(),
                        )
                    )
        return violations


@dataclass(frozen=True)
class TablesRule:
    rule_id: str = "objects.tables"

    def check(self, context: DocxContext) -> Iterable[Violation]:
        setting = parse_rule_setting(get_rule(context.config, self.rule_id, {}))
        if not setting.enabled:
            return []
        violations: list[Violation] = []
        for t_index, table in enumerate(context.document.tables, start=1):
            for row in table.rows:
                for cell in row.cells:
                    for paragraph in cell.paragraphs:
                        for run in paragraph.runs:
                            if run.font and run.font.size and run.font.size.pt < 10:
                                violations.append(
                                    Violation(
                                        rule_id=self.rule_id,
                                        severity=setting.severity,
                                        message="Текст в таблице должен быть >= 10 pt",
                                        location=f"table {t_index}",
                                        snippet=paragraph.text.strip(),
                                    )
                                )
                                break
        for index, paragraph in enumerate(context.document.paragraphs, start=1):
            if paragraph.text.strip().lower().startswith("таблица"):
                if paragraph.alignment != WD_ALIGN_PARAGRAPH.RIGHT:
                    violations.append(
                        Violation(
                            rule_id=self.rule_id,
                            severity=setting.severity,
                            message="Подпись таблицы должна быть по правому краю",
                            location=f"paragraph {index}",
                            snippet=paragraph.text.strip(),
                        )
                    )
                for run in paragraph.runs:
                    if run.font and run.font.size and run.font.size.pt != 10:
                        violations.append(
                            Violation(
                                rule_id=self.rule_id,
                                severity=setting.severity,
                                message="Размер шрифта подписи таблицы должен быть 10 pt",
                                location=f"paragraph {index}",
                                snippet=paragraph.text.strip(),
                            )
                        )
                        break
        return violations
