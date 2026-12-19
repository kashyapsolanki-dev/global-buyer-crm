# Global Buyer CRM - Exporter Edition

A spreadsheet-based CRM template for exporters and manufacturers. V1 includes buyer and lead tracking, product interests, activities, quote versions and acceptance history, allocation pools, confirmed orders, cancellations, and forecast reporting. Invoices, payments, and shipments are out of scope.

## Status

The initial repository contained planning documentation and placeholder directories only. The v1 workbook template, generator, specification, guidance, and repeatable rule tests are now present. This is a spreadsheet implementation: validations are advisory and do not provide database transaction guarantees.

## Start here

- Excel workbook: [`deliverables/excel/global-buyer-crm-v1.xlsx`](deliverables/excel/global-buyer-crm-v1.xlsx)
- Google Sheets import guidance: [`deliverables/google-sheets/README.md`](deliverables/google-sheets/README.md)
- V1 rules and data model: [`docs/V1_SPECIFICATION.md`](docs/V1_SPECIFICATION.md)
- User and operations guide: [`docs/USER_GUIDE.md`](docs/USER_GUIDE.md)
- Data dictionary: [`docs/DATA_DICTIONARY.md`](docs/DATA_DICTIONARY.md)
- Implementation plan and remaining approvals: [`docs/IMPLEMENTATION_PLAN.md`](docs/IMPLEMENTATION_PLAN.md)
- Workbook generation: `python development/build_workbook.py`
- Rule validation: `python -m unittest discover -s testing -v`
- Acceptance test procedure: [`testing/ACCEPTANCE_TEST_PLAN.md`](testing/ACCEPTANCE_TEST_PLAN.md)

The workbook is dependency-free to regenerate and imports into Google Sheets. Review all provisional settings and pending business decisions before using real customer or commercial data.
