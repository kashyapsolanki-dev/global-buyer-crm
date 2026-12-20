# Project Master Instructions

## Vision

Build and maintain **Global Buyer CRM - Exporter Edition**, a spreadsheet-first CRM for small exporters and manufacturers using Excel and Google Sheets. The workbook is the v1 deliverable; this repository is not a request to build a web application or database-backed CRM.

## Branch rules

- `main` is the stable release branch. Do not push development work directly to it.
- `development` is the primary integration branch. New work should be based on it and integrated through review.
- `legendary-adventure` is the preserved v1 source branch. Preserve its commits and workbook/business logic; do not delete, rebase, force-push, or rewrite its history.
- Use focused feature branches from `development` where practical. Target development pull requests at `development`; promote reviewed releases to `main` in a separate pull request.

## Non-destructive workflow

- Preserve existing commits, branches, pull requests, workbook sheets, formulas, snapshots, and event history unless a user explicitly authorizes a scoped change.
- Prefer new commits over rewriting existing history. Do not force-push or delete branches.
- Do not merge a pull request unless explicitly authorized. Keep `main` unchanged during development and phase-specific work that excludes release promotion.
- Before changing workbook logic, inspect the existing specification, implementation, and tests; preserve v1 quotation-version, acceptance, allocation-pool, exchange-rate, unit-conversion, order, cancellation, and forecast behavior.
- Keep changes within the requested phase. Do not begin later CRM modules merely because they appear in the long-term vision.

## Current v1 baseline and scope

V1 on `development` is a 34-sheet Excel workbook with corresponding Google Sheets import guidance; it preserves the original 29-sheet baseline and adds SampleTracker, FollowUpManager, Templates, CountryAnalysis, and ProductAnalysis. Principal record tables have 200 prepared data rows (rows 2-201); FollowUpManager combines the 200-row Leads and Activities capacities into a 400-row formula-only view. Formulas, validations, and named ranges are sized for these capacities. Extending them requires deliberate updates to dependent formulas, ranges, and validations.

The baseline covers buyers and contacts, leads and product interests, activities and follow-ups, sample tracking, reusable outreach templates, quotation series and immutable versions, append-only acceptance history, allocation pools and line allocations, exchange-rate and unit-conversion snapshots, orders, cancellation events/reversals, charges, and forecast/analysis views. Preserve this existing workbook and its business rules when integrating or extending the project.

Invoices, payments, and shipment management are outside v1 scope. Spreadsheet validation and sheet protection are advisory, not access control or atomic transaction enforcement. Operational confirmations require one authoritative workbook and a serialized process with one authorized confirmer at a time.

## Verification expectations

Run the Python test suite after relevant changes and report the exact command and result. For workbook changes, report the generated artifact's SHA-256. Do not claim Excel or Google Sheets application compatibility unless those applications have actually been used to verify it.
