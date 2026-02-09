from __future__ import annotations

from docx_linter.rules_docx_layout import (
    ColumnsRule,
    MarginsRule,
    PageSetupRule,
    SectionHeaderFooterRule,
)
from docx_linter.rules_docx_text import (
    AuthorsRule,
    FigureCaptionRule,
    FigureRefsRule,
    HeadingsRule,
    OrganizationRule,
    ParagraphBaseRule,
    ReferencesRule,
    TextLinterRule,
)
from docx_linter.rules_docx_objects import FiguresRule, TablesRule

DOCX_RULES = [
    PageSetupRule(),
    MarginsRule(),
    SectionHeaderFooterRule(),
    ColumnsRule(),
    HeadingsRule(),
    AuthorsRule(),
    OrganizationRule(),
    ParagraphBaseRule(),
    FigureCaptionRule(),
    FigureRefsRule(),
    FiguresRule(),
    TablesRule(),
    ReferencesRule(),
    TextLinterRule(),
]
