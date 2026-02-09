from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Iterable

from docx import Document

from docx_linter.config import RulesConfig
from docx_linter.docx_rules import DocxRule
from docx_linter.rules_registry import DOCX_RULES
from docx_linter.types import Violation


@dataclass(frozen=True)
class DocxContext:
    path: Path
    document: Document
    config: RulesConfig


def check_docx(path: Path, config: RulesConfig) -> list[Violation]:
    document = Document(path)
    context = DocxContext(path=path, document=document, config=config)
    violations: list[Violation] = []
    for rule in DOCX_RULES:
        violations.extend(rule.check(context))
    return violations


def run_rule(rule: DocxRule, context: DocxContext) -> Iterable[Violation]:
    return rule.check(context)
