from __future__ import annotations

import json
from dataclasses import asdict
from pathlib import Path
from typing import Iterable

from rich.console import Console
from rich.table import Table

from docx_linter.types import Violation


def write_json_report(violations: Iterable[Violation], output_path: Path) -> None:
    data = [asdict(v) for v in violations]
    output_path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def print_console_report(violations: Iterable[Violation]) -> None:
    console = Console()
    table = Table(title="Отчёт проверки DOCX")
    table.add_column("Важность", style="bold")
    table.add_column("Правило")
    table.add_column("Место")
    table.add_column("Сообщение")
    table.add_column("Фрагмент")

    any_rows = False
    for v in violations:
        any_rows = True
        table.add_row(v.severity, v.rule_id, v.location, v.message, v.snippet or "")

    if any_rows:
        console.print(table)
    else:
        console.print("Нарушений не найдено.")
