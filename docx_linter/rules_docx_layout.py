from __future__ import annotations

from dataclasses import dataclass
from typing import Iterable, TYPE_CHECKING

from docx.shared import Cm

from docx_linter.config import get_rule
from docx_linter.docx_rules import RuleSetting, parse_rule_setting
from docx_linter.types import Violation
from docx_linter.utils_docx import (
    get_section_columns_info,
    get_section_margins_cm,
    get_section_page_size_cm,
    is_within_tolerance,
)

if TYPE_CHECKING:
    from docx_linter.docx_checker import DocxContext


@dataclass(frozen=True)
class PageSetupRule:
    rule_id: str = "page.size"

    def check(self, context: DocxContext) -> Iterable[Violation]:
        setting = parse_rule_setting(get_rule(context.config, self.rule_id, {}))
        if not setting.enabled:
            return []
        violations: list[Violation] = []
        for index, section in enumerate(context.document.sections, start=1):
            width_cm, height_cm, orientation = get_section_page_size_cm(section)
            if not is_within_tolerance(width_cm, 21.0, 0.1) or not is_within_tolerance(height_cm, 29.7, 0.1):
                violations.append(
                    Violation(
                        rule_id=self.rule_id,
                        severity=setting.severity,
                        message=f"Размер страницы должен быть A4 210×297 мм, сейчас {width_cm:.2f}×{height_cm:.2f} см",
                        location=f"section {index}",
                        snippet=None,
                    )
                )
            if orientation != "portrait":
                violations.append(
                    Violation(
                        rule_id=self.rule_id,
                        severity=setting.severity,
                        message="Ориентация страницы должна быть книжной",
                        location=f"section {index}",
                        snippet=None,
                    )
                )
        return violations


@dataclass(frozen=True)
class MarginsRule:
    rule_id: str = "page.margins"

    def check(self, context: DocxContext) -> Iterable[Violation]:
        setting = parse_rule_setting(get_rule(context.config, self.rule_id, {}))
        if not setting.enabled:
            return []
        violations: list[Violation] = []
        tolerance = get_rule(context.config, self.rule_id, {}).get("tolerance_cm", 0.1)
        for index, section in enumerate(context.document.sections, start=1):
            top, bottom, left, right = get_section_margins_cm(section)
            for name, value in ("top", top), ("bottom", bottom), ("left", left), ("right", right):
                if not is_within_tolerance(value, 2.0, tolerance):
                    violations.append(
                        Violation(
                            rule_id=self.rule_id,
                            severity=setting.severity,
                        message=f"Поле {name} должно быть 2.0 см ±{tolerance} см, сейчас {value:.2f} см",
                            location=f"section {index}",
                            snippet=None,
                        )
                    )
        return violations


@dataclass(frozen=True)
class SectionHeaderFooterRule:
    rule_id: str = "page.header_footer"

    def check(self, context: DocxContext) -> Iterable[Violation]:
        setting = parse_rule_setting(get_rule(context.config, self.rule_id, {}))
        if not setting.enabled:
            return []
        violations: list[Violation] = []
        tolerance = get_rule(context.config, self.rule_id, {}).get("tolerance_cm", 0.1)
        for index, section in enumerate(context.document.sections, start=1):
            header_cm = section.header_distance.cm
            footer_cm = section.footer_distance.cm
            if not is_within_tolerance(header_cm, 0.5, tolerance):
                violations.append(
                    Violation(
                        rule_id=self.rule_id,
                        severity=setting.severity,
                        message=f"Верхний колонтитул должен быть 0.5 см ±{tolerance} см, сейчас {header_cm:.2f} см",
                        location=f"section {index}",
                        snippet=None,
                    )
                )
            if not is_within_tolerance(footer_cm, 2.0, tolerance):
                violations.append(
                    Violation(
                        rule_id=self.rule_id,
                        severity=setting.severity,
                        message=f"Нижний колонтитул должен быть 2.0 см ±{tolerance} см, сейчас {footer_cm:.2f} см",
                        location=f"section {index}",
                        snippet=None,
                    )
                )
        return violations


@dataclass(frozen=True)
class ColumnsRule:
    rule_id: str = "page.columns"

    def check(self, context: DocxContext) -> Iterable[Violation]:
        setting = parse_rule_setting(get_rule(context.config, self.rule_id, {}))
        if not setting.enabled:
            return []
        violations: list[Violation] = []
        tolerance = get_rule(context.config, self.rule_id, {}).get("tolerance_cm", 0.1)
        for index, section in enumerate(context.document.sections, start=1):
            columns_info = get_section_columns_info(section)
            if not columns_info:
                violations.append(
                    Violation(
                        rule_id=self.rule_id,
                        severity=setting.severity,
                    message="В секции нет информации о колонках (XML)",
                        location=f"section {index}",
                        snippet=None,
                    )
                )
                continue
            if columns_info.count != 2:
                violations.append(
                    Violation(
                        rule_id=self.rule_id,
                        severity=setting.severity,
                    message=f"Должно быть 2 колонки, сейчас {columns_info.count}",
                        location=f"section {index}",
                        snippet=None,
                    )
                )
            if not is_within_tolerance(columns_info.width_cm, 8.0, tolerance):
                violations.append(
                    Violation(
                        rule_id=self.rule_id,
                        severity=setting.severity,
                    message=f"Ширина колонки должна быть 8.0 см ±{tolerance} см, сейчас {columns_info.width_cm:.2f} см",
                        location=f"section {index}",
                        snippet=None,
                    )
                )
            if not is_within_tolerance(columns_info.spacing_cm, 1.0, tolerance):
                violations.append(
                    Violation(
                        rule_id=self.rule_id,
                        severity=setting.severity,
                    message=f"Интервал между колонками должен быть 1.0 см ±{tolerance} см, сейчас {columns_info.spacing_cm:.2f} см",
                        location=f"section {index}",
                        snippet=None,
                    )
                )
        return violations
