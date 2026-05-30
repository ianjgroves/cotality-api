# AGENT_INSTRUCTIONS.md

## Project

This repository supports local Cotality/CoreLogic API workflows, including:

- template/workbook generation
- valuation upload payload generation
- takeoff upload workflows
- endpoint exploration
- valuation output review
- building value summaries
- building writeups
- local launcher operation
- bug/feature punch list tracking

## Safety Rules

1. Do not expose, print, summarize, or commit API credentials, tokens, secrets, account IDs, or private request data.
2. Do not send real API requests unless the user explicitly approves that specific run.
3. Default all script execution to dry-run, validation, inspection, or read-only mode.
4. Never overwrite xlsx, xlsm, json, csv, docx, pdf, or generated valuation output files without first creating a timestamped backup.
5. Preserve workbook tab names, named ranges, formulas, macros, formatting, and output structure.
6. Prefer openpyxl for Excel workbook edits unless an existing script already uses another library for that specific task.
7. Do not delete files from build/, dist/, valuation_outputs/, backups/, or the project root unless explicitly approved.
8. Do not modify production-like files or generated outputs unless the task explicitly requires it.
9. Keep changes small, reviewable, and focused on the requested task.
10. Before code edits, summarize the intended change and identify files likely to be touched.
11. After code edits, summarize what changed and what checks were run.

## Protected Paths

Treat these as protected from accidental overwrite:

- valuation_outputs/
- valuation_outputs/endpoint_explorer/
- build/
- dist/
- backups/
- Cotality API _ Bugs & Features Punch.xlsx
- *.xlsx
- *.xlsm
- *.json
- *.csv
- *.docx
- *.pdf
- root-level PASS_*.json / FAILED_*.json / getvaluation_response*.json

## API Execution Policy

Do not run these in live mode without explicit approval:

- CoreLogic_TemplateBuilder.py
- CoreLogic_Upload_Takeoffs.py
- CoreLogic_Upload_Simplified.py
- CoreLogic_EndpointExplorer.py

Permitted by default:

- static code inspection
- AST/function/import inspection
- dry-run payload validation, if the script supports it
- syntax checks
- unit tests using sanitized fixtures
- workbook structure inspection with backups/read-only access

## Git Policy

Before edits:

- confirm Git repo exists
- confirm clean working tree or explain existing changes
- create small focused changes
- avoid committing private/generated files

Do not commit:

- secrets
- .env files
- private request/response JSON
- generated valuation outputs
- build/dist artifacts
- backup contents
- Office lock files
- Python caches
- the active bugs/features punch-list workbook unless explicitly approved

## Backup Policy

Use the dedicated backups/ folder for timestamped backups.

Recommended naming convention:

```text
backups/YYYYMMDD_HHMMSS__original_filename.ext
```

Before modifying protected files:

1. Copy the original file to backups/ with a timestamped name.
2. Verify the backup exists and has nonzero size.
3. Only then modify the original or write the approved output.

## Workbook Policy

Before modifying any workbook:

1. Create timestamped backup in backups/.
2. Preserve existing workbook structure.
3. Avoid changing formulas, formatting, macros, named ranges, tab names, and hidden sheets unless explicitly requested.
4. Verify workbook can be opened/loaded after modification.

## Preferred Checks

For Python edits:

- python -m py_compile changed_file.py
- run targeted dry-run or validation command only
- avoid live API calls

For workbook edits:

- load workbook with openpyxl
- inspect sheets/named ranges/formulas
- save only to backup or explicitly approved output path first
