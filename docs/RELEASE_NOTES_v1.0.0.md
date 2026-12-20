# Global Buyer CRM — Exporter Edition v1.0.0

**Release date:** 2026-12-20

## What's included

The spreadsheet-first v1 release has 34 sheets total: 15 Daily CRM Workspace sheets, 5 Analysis & Dashboards sheets, 13 Advanced / Governance Controls sheets, and StartHere. It covers buyers and contacts, lead/product interests, activities and follow-ups, samples, reusable outreach templates, quotation versions and acceptance history, allocation pools, FX and unit snapshots, confirmed orders and cancellation events, forecast buckets, and country/product analysis.

The sample workbook demonstrates 8 international buyers, 12 contacts, 6 products, 10 leads, 6 sample records, 6 quotation series/versions with FX snapshots and fixed charges, 4 confirmed orders (including two partial/repeat orders from one accepted version), and 12 activities. Sample names, rates, amounts, dates, email addresses, phone numbers, and tracking references are fictional.

Invoices, payments, and shipment management are outside this release.

## Release workbooks

| File | Purpose | Size | SHA-256 |
|---|---|---:|---|
| `deliverables/excel/global-buyer-crm-v1-blank.xlsx` | Clean starting workbook for company records | 474,903 bytes | `af0a6306696811e18f6c642c1922971cb99a510f6073e14dcac19cef8abd1d64` |
| `deliverables/excel/global-buyer-crm-v1-sample.xlsx` | Fictional data for demonstration and exploration | 483,711 bytes | `8f32c9c53cf8f56604cc0081f4aa8cd9ca889adaa326fa6ccecee90c00ed6572` |

`deliverables/excel/global-buyer-crm-v1.xlsx` is retained as a blank compatibility copy. Rebuild the release files with `python development/build_workbook.py --release`.

## Verification

Command: `python -m unittest discover -s testing -v`

Result: **29 tests total: 28 passed, 1 skipped.** The skipped test is the headless recalculation/error scan because LibreOffice/soffice is not installed in the build environment. The workbook package, XML, sheet count, formulas/validations, sample row counts, and sample cross-references were checked by the Python suite; this is not a substitute for opening and recalculating the workbook in Excel or Sheets.

## Known limitations

- **Manual compatibility remains pending:** Excel and Google Sheets formula recalculation, dropdowns, named ranges, protection, formatting, and print/PDF layout have not been signed off in the target applications. Record results in `docs/COMPATIBILITY_CHECKLIST.md`.
- **Prepared capacity:** principal record and analysis tables have 200 prepared rows. `FollowUpManager` derives up to 400 rows from 200 Leads and 200 Activities. Expand dependent formulas, validations, names, and tables together before exceeding capacity.
- **Spreadsheet controls:** validations are advisory; sheet/range protection deters accidental edits but does not provide access control or atomic transactions. Use platform permissions and the serialized confirmation procedure.
- **Scope:** no invoices, payments, or shipment-management features are included.
- **Business approvals:** provisional currency rounding, scope-change criteria, authorization roles, and system-of-record decisions remain subject to the approval log.
