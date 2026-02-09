# DOCX Linter

CLI for checking DOCX formatting rules and producing console + JSON reports.

## Install

```bash
python -m venv .venv
source .venv/bin/activate
pip install -e .
```

Optional PDF support:

```bash
pip install -e ".[pdf]"
```

## Usage

### Check a single DOCX

```bash
check ./document.docx
```

Options:

- `--rules ./rules.yaml` — path to the rules configuration file.
- `--json ./report.json` — output path for JSON report.

Example:

```bash
check ./document.docx --rules ./rules.yaml --json ./report.json
```

### Check a directory

```bash
check-dir ./folder
```

This scans all `*.docx` files recursively and writes a combined report.

### Auto-fix (creates a copy)

```bash
fix ./document.docx
```

Workflow:

1. Runs `check` on the input file and prints the report.
2. Builds a Fix Plan from auto-fixable violations.
3. Prompts for confirmation (unless `--non-interactive`).
4. Saves a fixed copy (original is not modified).
5. Re-runs `check` for the fixed copy and prints `before → after` counts.

Options:

- `--rules ./rules.yaml` — path to the rules configuration file.
- `--out ./document.fixed.docx` — explicit output path.
- `--json ./report.json` — output path for JSON report of the pre-fix check.
- `--non-interactive` — apply fixes without prompt.

Default output name:

- `input.fixed.docx`
- if exists: `input.fixed(1).docx`, `input.fixed(2).docx`, ...

Example:

```bash
fix ./document.docx --non-interactive --out ./document.fixed.docx
```

## Not auto-fixed

The fixer does **not** change these classes of issues:

- `text.lint` warnings (double spaces, punctuation spacing) — reported only.
- References/bibliography format issues (`text.references`).
- Authors/organization/title semantic format errors (`text.authors`, `text.organization`, `text.heading`).
- Table-specific formatting beyond font size checks (`objects.tables`).
- Equation formatting (Equation Editor, numbering).
- PDF checks (if enabled) are report-only.

## Figure references rules

The checker distinguishes between figure captions and in-text references:

- **Caption start** must match:
  `^Рис\.[1-9]\d*(?:\.)?(?:\s|$)`
- **In-text references** in body text:
  - mid-sentence: `рис.1` (lowercase)
  - parentheses: `(рис.1)` (lowercase)
  - sentence start: `Рис.1` allowed
  - end-of-sentence: `рис.1.` allowed only when ending the sentence

Auto-fix handles safe normalizations such as `Рис. 2 → Рис.2`, `рис 2 → рис.2`, `( Рис.2 ) → (рис.2)`, and `рис.2.` when a word follows.

## Rules config

Rules are defined in [`rules.yaml`](rules.yaml).

## Tests

```bash
pip install -e ".[test]"
pytest
```
