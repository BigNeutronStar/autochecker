from __future__ import annotations

import argparse
from pathlib import Path

from docx import Document

from docx_linter.config import RulesConfig
from docx_linter.docx_checker import check_docx
from docx_linter.fixer import apply_fixes, default_output_path, propose_fixes
from docx_linter.reporting import print_console_report, write_json_report


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(prog="check")
    parser.add_argument("path", type=Path, help="Путь к DOCX файлу")
    parser.add_argument("--rules", type=Path, default=Path("rules.yaml"))
    parser.add_argument("--json", type=Path, default=Path("report.json"))
    return parser


def check_file() -> None:
    parser = _build_parser()
    args = parser.parse_args()
    config = RulesConfig.load(args.rules) if args.rules.exists() else RulesConfig(data={})
    violations = check_docx(args.path, config)
    print_console_report(violations)
    write_json_report(violations, args.json)


def check_dir() -> None:
    parser = argparse.ArgumentParser(prog="check-dir")
    parser.add_argument("path", type=Path, help="Путь к папке")
    parser.add_argument("--rules", type=Path, default=Path("rules.yaml"))
    parser.add_argument("--json", type=Path, default=Path("report.json"))
    args = parser.parse_args()

    config = RulesConfig.load(args.rules) if args.rules.exists() else RulesConfig(data={})
    all_violations = []
    for docx_path in sorted(args.path.rglob("*.docx")):
        all_violations.extend(check_docx(docx_path, config))

    print_console_report(all_violations)
    write_json_report(all_violations, args.json)


def fix_file() -> None:
    parser = argparse.ArgumentParser(prog="fix")
    parser.add_argument("path", type=Path, help="Путь к DOCX файлу")
    parser.add_argument("--rules", type=Path, default=Path("rules.yaml"))
    parser.add_argument("--out", type=Path, default=None)
    parser.add_argument("--json", type=Path, default=Path("report.json"))
    parser.add_argument("--non-interactive", action="store_true")
    args = parser.parse_args()

    config = RulesConfig.load(args.rules) if args.rules.exists() else RulesConfig(data={})
    violations = check_docx(args.path, config)
    print_console_report(violations)
    write_json_report(violations, args.json)

    document = Document(args.path)
    actions = propose_fixes(document, violations)
    if not actions:
        print("Автоисправляемых нарушений не найдено.")
        return

    print("План исправлений:")
    for action in actions:
        print(f"- {action.rule_id}: {action.description} ({action.location})")

    should_apply = args.non_interactive
    if not args.non_interactive:
        reply = input("Применить исправления и сохранить копию? [y/N] ").strip().lower()
        should_apply = reply in {"y", "yes"}

    if not should_apply:
        print("Изменения не применены.")
        return

    apply_fixes(document, actions)
    output_path = args.out or default_output_path(args.path)
    document.save(output_path)
    print(f"Исправленная копия сохранена: {output_path}")

    after_violations = check_docx(output_path, config)
    print(f"до: {len(violations)} → после: {len(after_violations)}")
