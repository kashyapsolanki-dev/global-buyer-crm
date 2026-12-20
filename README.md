# Global Buyer CRM - Exporter Edition

A spreadsheet-first CRM for exporters and manufacturers. V1 includes buyer and lead tracking, product interests, activities, sample tracking, formula-driven follow-ups, outreach templates, quotation versions and acceptance history, allocation pools, confirmed orders, cancellations, and country/product analysis. Invoices, payments, and shipment management are out of scope.

## Status

The v1 workbook, generator, specification, guidance, and repeatable Python tests are integrated on `development`. The 34-sheet release includes a clean blank workbook and a separate fictional international sample workbook; record tables have 200 prepared rows and the formula-only follow-up queue has 400 rows. Spreadsheet validation is advisory and does not provide database transaction guarantees.

Generate release workbooks with `python development/build_workbook.py --release`. Use `global-buyer-crm-v1-blank.xlsx` for live records and `global-buyer-crm-v1-sample.xlsx` only for exploration. `global-buyer-crm-v1.xlsx` remains a blank compatibility copy. Excel and Google Sheets behavior still requires manual sign-off using `docs/COMPATIBILITY_CHECKLIST.md`.

## Branch workflow

- `main` is the stable release branch. Do not push development work directly to it.
- `development` is the primary integration branch.
- `legendary-adventure` is the preserved v1 source branch; do not delete, rebase, or rewrite its history.
- Base new work on `development`, use feature branches where practical, and open pull requests targeting `development`.
- Promote reviewed releases from `development` to `main` through a separate pull request.

This workflow guidance does not itself enforce branch permissions. Follow repository branch protections when available.

## Start here

- Excel workbook: [`deliverables/excel/global-buyer-crm-v1.xlsx`](deliverables/excel/global-buyer-crm-v1.xlsx)
- Google Sheets import guidance: [`deliverables/google-sheets/README.md`](deliverables/google-sheets/README.md)
- V1 rules and data model: [`docs/V1_SPECIFICATION.md`](docs/V1_SPECIFICATION.md)
- User and operations guide: [`docs/USER_GUIDE.md`](docs/USER_GUIDE.md)
- Data dictionary: [`docs/DATA_DICTIONARY.md`](docs/DATA_DICTIONARY.md)
- Implementation plan and remaining approvals: [`docs/IMPLEMENTATION_PLAN.md`](docs/IMPLEMENTATION_PLAN.md)
- Workbook generation: `python development/build_workbook.py`
- Rule tests: `python -m unittest discover -s testing -v`
- Acceptance test procedure: [`testing/ACCEPTANCE_TEST_PLAN.md`](testing/ACCEPTANCE_TEST_PLAN.md)

Review provisional settings and pending business decisions before using real customer or commercial data.
