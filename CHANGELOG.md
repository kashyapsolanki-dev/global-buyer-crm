# Changelog

## Unreleased

- Phase 3: added separate blank and fictional sample workbook releases, date-relative demo follow-ups, KPI cards and status guidance on Dashboard, and a grouped 3-section StartHere navigation table.
- Added `docs/COMPATIBILITY_CHECKLIST.md` for Excel and Google Sheets manual sign-off; updated README and user guide with release instructions, sample contents, and the 34-sheet layout.
- Verified with `python -m unittest discover -s testing -v`: 29 tests total, 28 passed and the LibreOffice recalculation test skipped because LibreOffice is not installed. No headless recalculation result is available.
- Blank workbook: 474,903 bytes; SHA-256 `b8bf33c6aee9c977bf10c9814e25a702608d224367632150aa028c1a3e91bec0`. Sample workbook: 483,711 bytes; SHA-256 `f34e60eaa7cd43b63d5906bfd4a6d02aadbd9cff42da1b493d25e53ce52e8ef6`.
- Phase 2: added SampleTracker, formula-driven FollowUpManager, 16 Email/WhatsApp templates, CountryAnalysis, and ProductAnalysis; the workbook now has 34 sheets. Existing sheets and quotation, allocation, FX, unit, acceptance, and cancellation logic are preserved.
- Prepared 200-row tables for the new record/analysis sheets and a 400-row derived follow-up view; updated navigation, documentation, formulas, validations, and artifact/rule tests.
- Verified with `python -m unittest discover -s testing -v`: 27 tests passed. Generated workbook size: 472,511 bytes. SHA-256: `f39ed65f60f123f9ccff0588310c2e0ebe6cbd34ed57795aac7480345d24527d`.
- Phase 1: integrated the preserved v1 workbook and implementation on `development`; added project/branch instructions.
- Verified with `python -m unittest discover -s testing -v`: 23 tests passed on 2026-12-20.
- Workbook SHA-256 after test generation: `6cc62ab022db418acac63da2b980b7349a859eafdc414a522046f96fa08b682e`. This differs from the earlier `438c7e73962e1309e66ad43ab7763390ae88285826d9ff94ef4b0d1a33e8a688` package hash; all XLSX ZIP members and their uncompressed payloads are identical.
- Added the v1 Excel workbook template with Google Sheets import guidance.
- Added canonical table schema, controlled configuration, data dictionary, user guide, and v1 specification.
- Added dependency-free workbook generation and repeatable Python tests for core business rules.
- Recorded pending business approvals and spreadsheet concurrency/security limitations.

## Initial repository

- Set up initial project documentation and directory placeholders.
