# tasks.md

## Safe Audit Tasks

1. Project structure audit
   - Map scripts, generated files, protected files, and dependencies.

2. Script purpose summary
   - Summarize each Python script by imports, functions, CLI behavior, and output paths.

3. API safety scan
   - Identify scripts that authenticate, send requests, or write private request/response files.
   - Do not print secrets or private payload values.

4. Workbook structure audit
   - Inspect workbook sheets, named ranges, formulas, hidden sheets, and output tabs.
   - Read-only unless explicitly approved.

5. Output folder inventory
   - Summarize generated artifacts by type/date.
   - Do not open or print private output contents unless approved.

## Dry-Run / Validation Tasks

6. Payload builder dry-run
   - Build/validate payload shape using sanitized or dummy data only.
   - Do not send API requests.

7. Workbook validation
   - Check required sheets/columns exist.
   - Report missing/invalid inputs.

8. JSON schema comparison
   - Compare sanitized sample request/response structure.
   - Do not expose private values.

9. Launcher path validation
   - Check launcher default paths and subprocess commands without launching live API scripts.

## Improvement Tasks

10. Add dry-run flags
    - Add --dry-run / --no-api options to upload/explorer scripts.

11. Add backup helper
    - Centralize timestamped backup behavior before protected file overwrite.
    - Use backups/ for backup files.

12. Add config/secrets separation
    - Move credentials to .env or local config excluded from Git.

13. Add sanitized fixtures
    - Create tests/fixtures/sanitized/ with fake payloads and responses.

14. Add tests
    - Unit tests for payload builders, workbook readers, filename sanitizers, and path resolution.

15. Improve launcher safety
    - Add visible live-API confirmation prompts.
    - Add dry-run launch options.

16. Improve logging
    - Redact tokens/account IDs/private data.
    - Save debug logs without secrets.

17. Improve output naming
    - Ensure timestamped, non-overwriting output files.

18. Build packaging review
    - Review PyInstaller spec and dist process.

## Bug/Feature Tracking

19. Punch list review
    - Read or summarize Cotality API _ Bugs & Features Punch.xlsx only after approval.
    - Do not overwrite without backup.
    - Do not commit the workbook unless explicitly approved.

20. Convert punch list to markdown/issues
    - Optional: export sanitized task list to markdown or GitHub issues.

## Live API Tasks

21. Endpoint explorer live run
    - Requires explicit approval for endpoint, payload, output path, and redaction policy.

22. Template builder live run
    - Requires explicit approval and backup/output path confirmation.

23. Upload valuation live run
    - Requires explicit approval and confirmation of workbook/input file.

24. Retrieve valuation/report live run
    - Requires explicit approval and output handling instructions.
