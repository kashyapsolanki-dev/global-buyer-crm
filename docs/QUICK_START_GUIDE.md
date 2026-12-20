# Quick Start — Global Buyer CRM, Exporter Edition

## Choose the right workbook

- **Blank:** `deliverables/excel/global-buyer-crm-v1-blank.xlsx` is the clean starting point for your own company records.
- **Sample:** `deliverables/excel/global-buyer-crm-v1-sample.xlsx` contains fictional international buyers, contacts, products, leads, samples, quotations, orders, and activities. Use it to explore the layout and formulas; do not treat its sample prices, FX rates, contacts, or tracking references as real.

Both contain the same 34-sheet structure. The older `global-buyer-crm-v1.xlsx` is also maintained as a blank compatibility copy. The sample's follow-up due dates are generated relative to its build date.

## Your first 10 minutes

**Minutes 0–2 — Open and orient.** Open the blank workbook in Excel, or upload it to Google Drive and choose **Open with Google Sheets**. Start at `StartHere`. Read the control warning: spreadsheet validation is advisory, sheet protection only deters accidental edits, and confirmation requires one authoritative workbook and one authorized confirmer at a time.

**Minutes 2–4 — Set company controls.** Review `Config`, `CurrencyRules`, and `Decisions`. Choose the reporting base currency, have the appropriate business owner approve currency precision/rounding and authorization roles, and assign an ID steward. Leave unresolved settings pending; do not silently treat provisional values as approved.

**Minutes 4–6 — Add reference records.** In `Products`, add a small set of real products with stable `ProductID`s, canonical units, scope keys, and default currencies. Record approved conversion factors in `UnitConversionSnapshots`. Use immutable text IDs such as `PRD-000001`; never derive them from row numbers.

**Minutes 6–8 — Add your first buyer.** Create one company in `Buyers`, then its people in `Contacts` using the `BuyerID`. Respect contact preferences and do-not-contact status. Restrict workbook access through your organization's Google Drive or OneDrive permissions before adding personal or commercial data.

**Minutes 8–10 — Start a lead and action.** Add a lead linked to the buyer in `Leads`; add one `LeadProductInterests` row per product of interest. Log the next call or email in `Activities`. Check `FollowUpManager` for the derived due-action queue and `Dashboard` for summary cards. Do not type into formula-driven analysis or queue cells.

## Find your way around

- **Daily CRM Workspace:** buyers, contacts, leads, product interests, activities, follow-ups, samples, templates, products, quotations, orders, and allocations.
- **Analysis & Dashboards:** Dashboard, Forecast, QuotationStatus, CountryAnalysis, and ProductAnalysis.
- **Advanced / Governance Controls:** configuration, currency and unit snapshots, allocation pools, append-only acceptance/cancellation history, charges, decisions, and the data dictionary.

The `StartHere` sheet lists each sheet and its purpose. In the first release, record tables have 200 prepared rows; FollowUpManager derives up to 400 rows from 200 leads plus 200 activities. Extending capacity requires extending related tables, formulas, validations, and named ranges together.

For Google Sheets import checks, formula/validation review, or printable output, use [`COMPATIBILITY_CHECKLIST.md`](COMPATIBILITY_CHECKLIST.md). Application-level compatibility has not yet been signed off. Invoices, payments, and shipment management are outside v1.
