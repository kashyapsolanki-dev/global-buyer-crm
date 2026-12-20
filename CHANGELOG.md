# Changelog

## Unreleased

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
