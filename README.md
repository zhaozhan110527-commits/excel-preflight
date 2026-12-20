# 🩺 Excel Preflight

**Validate your Excel/CSV file locally before importing it into a business system, with every error located by exact row and column.**

Importing grades into a school system, orders into an ERP, customers into a CRM, or products into a store backend — the painful part is not the failure itself, it's the message: *"Import failed. Please check your data."* Thousands of rows, and no hint which row or column is wrong.

Excel Preflight checks your file against import rules before you upload, and tells you exactly: **which row, which column, what value, and what's wrong with it.** Fix it, upload once, done.

![Workflow](assets/workflow.svg)

## ✨ What it checks

| Check | Description | Example |
|---|---|---|
| Required | Columns that must not be empty | Student ID is blank |
| Uniqueness | Duplicate IDs, with the first-seen row | Student ID 2026001 appears twice |
| Types | Number, date, mobile, email, ID card (with checksum) | Mobile number one digit short |
| Numeric range | Minimum / maximum | Score 105 exceeds 100 |
| Allowed values | Enum columns | Gender filled as "Unknown" |
| Header problems | Empty or duplicate headers | Two columns both named "Name" |
| Hidden traps | Leading/trailing spaces, scientific notation, 16+ digit numbers truncated by Excel | ID number ending in zeros |

![Example results](assets/example.svg)

## 🚀 Three ways to use it

### 1. Web version (no install)

**Use it online: https://zhaozhan110527-commits.github.io/excel-preflight/**

Or download and open `web.html`. Drop in your file, set per-column rules, click "Run check". You can also upload the **target system's import template** to match columns and see missing / extra / duplicate columns and order differences. Errors are highlighted in red; export an error report or your data with error marks. **Runs entirely locally — your file is never uploaded to any server.**

### 2. Command line

Zero dependencies, Python standard library only:

```bash
# Auto-guess rules from column names (Score 0-100, Gender Male/Female, ID required+unique...)
python3 scripts/excel_preflight.py data.xlsx

# Use your own rules template and export a report
python3 scripts/excel_preflight.py data.xlsx --rules examples/rules.json --out report.csv

# Header not on row 1 / pick a sheet
python3 scripts/excel_preflight.py data.xlsx --header-row 3 --sheet Grades
```

Exit code `0` = clean, `1` = data errors, `2` = file/rules/usage error — easy to wire into scripts or CI as an import gate. Phone/ID values are masked in output by default (`--show-values` to reveal).

### 3. Agent Skill

Install this repo as a Skill for your AI agent (see `SKILL.md`), then just ask: "Check whether this Excel file is ready to import." The agent runs the check locally and reports back.

## 📋 Rules templates

Rules are JSON, matched by column name — write once, reuse for every similar file:

```json
[
  {"header": "Student ID", "required": true, "unique": true, "type": "text"},
  {"header": "Score", "type": "number", "min": 0, "max": 100},
  {"header": "Gender", "enum": ["Male", "Female"]},
  {"header": "Mobile", "type": "phone"}
]
```

Types: `text` / `number` / `date` / `phone` / `email` / `idcard`.
Industry templates (education, e-commerce orders, CRM customers) live in [`templates/`](templates/) and can be applied in one click in the web version. See [`examples/`](examples/) — `demo.csv` has 7 planted errors to try.

## 🔒 Privacy

All checks run locally: the web version never uploads your file, and the CLI has no dependencies and makes no network calls. Your data stays on your computer.

## ⚠️ Notes

- Auto-guessed rules are a starting point; adjust the template to your target system's real rules before a production import.
- Rule priority in the web version: JSON templates merge per column, industry templates replace all template rules, and for the same column the latest user operation wins (including a manual edit still being typed) — a slow template file finishing late never overwrites a newer rule. Switching file/sheet or applying a different header row discards template uploads still being read; editing the header-row box and restoring the applied value before a read finishes leaves that upload valid.
- Tests: `node tests/web_regressions.mjs` (web, no dependencies) and the Python tests in `tests/test_preflight.py`.
- The CLI supports `.xlsx` / `.csv`; save legacy `.xls` as `.xlsx` or use the web version.

## 📄 License

MIT
