# Changelog

## [1.0.0] - 2026-12-20

- Released the 34-sheet Global Buyer CRM — Exporter Edition for Excel and Google Sheets import.
- Added sample and blank workbook releases:
  - `deliverables/excel/global-buyer-crm-v1-blank.xlsx` — SHA-256: `af0a6306696811e18f6c642c1922971cb99a510f6073e14dcac19cef8abd1d64`
  - `deliverables/excel/global-buyer-crm-v1-sample.xlsx` — SHA-256: `8f32c9c53cf8f56604cc0081f4aa8cd9ca889adaa326fa6ccecee90c00ed6572`
- Retained `deliverables/excel/global-buyer-crm-v1.xlsx` as a blank compatibility copy.
- Includes buyer/contact and lead management, product interests, activities/follow-ups, sample tracking, outreach templates, immutable quotation versions and acceptance history, allocation pools, FX/unit snapshots, orders/cancellations, forecasting, dashboards, and country/product analysis.
- Verification: `python -m unittest discover -s testing -v` — 29 tests total, 28 passed and 1 skipped because LibreOffice is unavailable for headless recalculation.
- Known limitations: Excel/Google Sheets application-level verification remains pending; principal tables are prepared for 200 rows and FollowUpManager derives up to 400 rows. See `docs/RELEASE_NOTES_v1.0.0.md` and `docs/COMPATIBILITY_CHECKLIST.md`.

## [Unreleased]

- No changes yet.

## Initial repository

- Set up initial project documentation and directory placeholders.
