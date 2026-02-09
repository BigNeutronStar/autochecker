from __future__ import annotations

from dataclasses import dataclass
from typing import Iterable, Protocol, TYPE_CHECKING

from docx_linter.types import Violation

if TYPE_CHECKING:
    from docx_linter.docx_checker import DocxContext


class DocxRule(Protocol):
    rule_id: str

    def check(self, context: DocxContext) -> Iterable[Violation]:
        ...


@dataclass(frozen=True)
class RuleSetting:
    enabled: bool = True
    severity: str = "error"


def parse_rule_setting(rule_data: dict) -> RuleSetting:
    data = {"enabled": rule_data.get("enabled", True), "severity": rule_data.get("severity", "error")}
    return RuleSetting(**data)
