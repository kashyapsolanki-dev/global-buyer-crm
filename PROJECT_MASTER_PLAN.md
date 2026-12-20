# Project Master Plan

## Project

**Global Buyer CRM - Exporter Edition** is a cross-platform spreadsheet CRM for exporters and manufacturers.

## Scope

V1 covers buyers, contacts, leads, lead product interests, activities and follow-up queue, products and product analysis, sample tracking, outreach templates, country analysis, quotation series and immutable versions, acceptance history, allocation pools, order drafts and confirmations, order charges, cancellations, exchange-rate and unit-conversion snapshots, and forecast reporting.

Invoices, payments, and shipment management are out of scope.

## Current delivery state

- [x] Repository structure and baseline documentation.
- [x] V1 data model, workbook schema, controlled values, and provisional decisions.
- [x] Excel workbook template with filters, formula columns, validations, and guidance.
- [x] Google Sheets import guidance.
- [x] User guide and serialized confirmation/cancellation procedure.
- [x] Repeatable tests for core acceptance, allocation, normalization, charge allocation, forecast, and cancellation rules.
- [x] Sample tracking, formula-driven follow-up queue, outreach templates, country/product analysis, and in-workbook navigation/data dictionary.
- [ ] Open the workbook in supported Excel versions and Google Sheets, inspect import behavior, and document verified application compatibility.
- [ ] Obtain business decisions listed in `docs/IMPLEMENTATION_PLAN.md`.
- [ ] Define organization-specific access-control, backup, and recovery procedures.

## Design and operational caveats

Workbook validation is advisory. A single authoritative workbook and one authorized confirmer at a time are required for v1 operations, but spreadsheets cannot guarantee atomic transactions under concurrent edits, offline copies, sync conflicts, or stale imports. Do not treat worksheet protection as security.

The workbook contains provisional defaults. Obtain approval for currency precision, rounding, authorization roles, material scope criteria, conversion compatibility within a pool, and any charge-policy exceptions before production use.

## Reproducible commands

- Generate workbook: `python development/build_workbook.py`
- Run core rule tests: `python -m unittest discover -s testing -v`

See `docs/V1_SPECIFICATION.md` for detailed field and formula rules.
