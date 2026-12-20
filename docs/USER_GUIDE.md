# User and Operations Guide

## Setup

1. For live records, use `deliverables/excel/global-buyer-crm-v1-blank.xlsx`. Use `deliverables/excel/global-buyer-crm-v1-sample.xlsx` only to explore fictional example data. `global-buyer-crm-v1.xlsx` remains a blank compatibility copy.
2. Generate all releases with `python development/build_workbook.py --release`; generate a single sample workbook with `python development/build_workbook.py --sample-data`. The builder creates ISO date values as spreadsheet date serials.
3. Read `StartHere`, `Config`, `Decisions`, and `docs/V1_SPECIFICATION.md`.
4. Decide the base currency, approve or replace the provisional precision and rounding method for each currency in `CurrencyRules`, and assign authorized confirmer and correction roles.
5. Set up reference data first: countries/currencies, products, canonical units, approved unit conversions, buyers, and users/owners.
6. Formula columns and append-only event/snapshot sheets are protected against routine edits. The authorized confirmer temporarily unprotects an append-only sheet to add an event/snapshot, then protects it again. After submitting a quotation or confirming an order, lock the completed record row. These steps deter accidental edits, not authorized tampering. Set actual user access using Drive/OneDrive permissions.
7. Confirm the named ranges and data validations survived import to Sheets. Recreate them if needed; do not assume import preserved protection or validation behavior.

Do not use live customer data until pending business decisions are approved and backup/recovery ownership is assigned.

## Workbook releases and layout

The workbook has 34 sheets in three `StartHere` navigation groups:

- **Daily CRM Workspace:** Buyers, Contacts, Leads, LeadProductInterests, Activities, FollowUpManager, SampleTracker, Templates, Products, QuotationSeries, QuotationVersions, QuotationVersionLines, Orders, OrderLines, Allocations.
- **Analysis & Dashboards:** Dashboard, Forecast, QuotationStatus, CountryAnalysis, ProductAnalysis.
- **Advanced / Governance Controls:** Config, CurrencyRules, AllocationPools, AcceptanceHistory, ExchangeRateSnapshots, UnitConversionSnapshots, QuoteCharges, QuoteLineChargeShares, OrderCharges, CancellationEvents, CancellationLineReversals, Decisions, DataDictionary.

The blank release contains no buyer, lead, product, sample, quote, order, or activity demo records; reference/configuration rows and reusable message templates remain. The fictional sample release demonstrates 8 buyers in the US, UK, UAE, Germany, Australia, Canada, France, and Japan; 12 contacts, 6 products, 10 leads, 6 samples, 6 quotation series/versions with FX snapshots and fixed charges, 4 confirmed orders, and 12 activities. One accepted quotation produces two partial/repeat orders from the same pool. Follow-up example dates are generated relative to the build date so overdue, due-today, and upcoming buckets are represented when the file is built. Sample contact details, rates, tracking references, and order history are illustrative only.

Use `docs/COMPATIBILITY_CHECKLIST.md` to record application/version, reviewer, test date, artifact hash, formula and import checks, dropdowns, named ranges, protection, print/PDF layout, issues, and final sign-off for both Excel and Google Sheets. Compatibility has not been verified until that checklist is completed in each target application.

## Record IDs

Use immutable text IDs, for example `BUY-000001`, `LEAD-000001`, `QTS-000001`, `QTV-000001`, `QSL-000001`, `ORD-000001`.

Recommended manual procedure:

1. Assign an authorized ID steward or serialized entry process.
2. Search the full table and the ID register for the prefix's highest issued value.
3. Reserve the next value in the register before entering the record.
4. Paste it as a text value into the record; never calculate IDs from row position.
5. Do not reuse IDs after cancellation, deletion, or correction; keep retired IDs reserved.

Formula-generated sequences and workbook validations are not concurrency-safe. Two editors can reserve the same ID; use one steward or an external ID service if simultaneous creation is required.

## Data-entry order

1. Create a Buyer; create Contacts linked by `BuyerID`.
2. Create Leads linked to a Buyer.
3. Add one `LeadProductInterests` row per interested product.
4. Log activities using explicit entity-ID columns; fill the relevant reference and leave other optional entity columns blank.
5. Create a QuotationSeries and one or more immutable QuotationVersions.
6. Create allocation pools and quote lines. Every version line must reference a pool.
7. Record separately quoted charges with their approved treatment and exact line charge shares.
8. Submit/lock a quote version and append an Accepted event only after customer acceptance is evidenced.
9. Create an order draft from the current accepted version.
10. Use the serialized confirmation procedure before confirming.
11. Record cancellations as events and detailed line reversals; do not delete confirmed orders.

## Samples, follow-ups, templates, and analysis

- Record one sample request or dispatch in `SampleTracker`. Status, quantity, cost, buyer, lead, product, and optional converted order are tracked here. Courier and tracking number are references only; shipment execution and management remain out of scope.
- Use `FollowUpManager` as a read-only, formula-driven queue. It combines eligible open leads with all activities; lead actions are generated from the lead name, while activity dates and next actions come from `Activities`. Do not enter duplicate follow-up records in this sheet. Its KPI counts group rows into Overdue, Due Today, Due Next 7 Days, Upcoming, and Completed/No Date. No due date is grouped with completed activities under the requested combined bucket.
- Copy an appropriate Email or WhatsApp message from `Templates`, then replace every `{{Placeholder}}`. Check do-not-contact preferences and verify quotation/order references before sending.
- `CountryAnalysis` is seeded with the supported country codes; enter/update country keys in the prepared rows if extending the list, then review the formula-driven rollups. It reports submitted quote values and confirmed order values net of cancellation reversals.
- `ProductAnalysis` follows the product rows in `Products`; update the product master rather than editing its formula fields. Quoted quantities include submitted quotation versions only. Ordered quantity/value are net of cancellation reversals. `OrderedValueTransaction` is blank when more than one transaction currency would make a combined total misleading.
- Principal record tables have 200 prepared rows. `FollowUpManager` has 400 formula rows to cover up to 200 leads plus 200 activities. Extending capacity requires extending and checking the associated formulas, tables, validations, and named ranges.

## Acceptance history

Enter an `Accepted` event only for a submitted version in its own series. Sequence numbers must increase within the series. A `Withdrawn` event must reference the current, unwithdrawn acceptance event. Withdrawal leaves no current accepted version. To use an older version again, append a new Accepted event; never edit a prior event or set a current flag manually.

Corrections require configured authorization and an append-only correction record with actor, timestamp, reason, and target event. If orders depend on the target, do not invalidate or silently reinterpret their eligibility; escalate for approved compensating events.

## Allocation pools and orders

Each pool (`QuotationSeriesLineID`) is the capacity ledger across quote revisions. A quote price change retains the pool. A genuinely different scope needs a separate pool, scope reason, and authorization. The company must approve scope-change criteria; do not create a new pool merely to make capacity available.

For each allocation, verify:

- Same product and canonical base unit.
- Quote/order transaction currency match.
- Conversion factor snapshots are valid and positive.
- Proposed quantity is in base units.
- `RemainingCapacityBase = current accepted capacity - confirmed allocations + cancellations` stays non-negative.

Draft allocations do not consume capacity. At confirmation, recheck all allocations across versions in the pool. A revision's total is the pool's cumulative authorized cap, not an increment on top of the former version.

If the draft source version is no longer current, do not confirm it. Review the current version's prices, quantities, units, and charges; explicitly relink; preserve the draft's original source field; recalculate and revalidate.

## Serialized confirmation and cancellation

Spreadsheet validation is advisory. For each acceptance, order confirmation, or cancellation:

1. Confirm this is the authoritative shared workbook and no other confirmer is processing a capacity-affecting transaction.
2. Refresh/reopen current workbook state and temporarily lock the acceptance, allocation, and cancellation sections.
3. Re-read current acceptance history, pool capacities, confirmed allocations, canceled quantities, exchange-rate snapshots, conversion snapshots, currencies, and event sequence.
4. Resolve all validation errors. Calculate and display the remaining capacity and financial/charge effects.
5. Temporarily unprotect only the necessary append-only sheets, record the event and order/allocation or cancellation/reversal lines together in one controlled session, then protect the sheets and lock the completed record rows.
6. Recheck that references and totals reconcile; then release the temporary lock.

Record cancellations as partial/full reversal events at original order prices, charges, and FX rates. The original booking remains visible. Cancellation releases quantity; it increases Accepted-unbooked only when a current accepted quotation exists.

If edits, sync, or imports occur during confirmation, stop and re-open the workbook to repeat all checks. This process reduces stale-state risk but cannot provide atomic locking or prevent all race conditions.

## Forecast interpretation

- Pipeline uses one source per opportunity: lead estimate or open quotation. The displayed pipeline forecast is probability weighted.
- Accepted-unbooked is only the remaining current accepted quote value, including eligible fixed-apportioned charge shares.
- Booked sales uses confirmed order prices/charges less recorded cancellations.

Do not sum accepted quotes into Pipeline. Do not add a lead estimate when the opportunity uses an open quote. Forecast measures are not accounting revenue.

## Formula/validation maintenance

The template has 200 prepared entry rows. Before adding records beyond row 201, extend the Excel table, formulas, validations, and named ranges together. In Google Sheets, extend formulas and validations manually and retest summaries.

`MAXIFS` requires Excel 2019/Microsoft 365; Google Sheets supports it. If using older Excel, upgrade or replace the current-acceptance formula with a tested compatible equivalent before use.

## Access, protection, and backup

- Protect formula columns, snapshot columns, and event history from routine edits.
- Worksheet/range protection only deters accidental edits; it is not access control.
- Restrict workbook access through OneDrive/SharePoint or Google Drive permissions. Give edit access only to authorized users.
- Use platform version history and organization-approved backup/retention. Avoid uncontrolled email attachments and local copies.
- Do not place credentials or sensitive payment data in this workbook. Payment records are outside v1.

## Google Sheets-specific steps

- Import the `.xlsx` and inspect sheet names, formulas, currency/date formats, filters, named ranges, and validation rules.
- Reapply protected ranges using Sheets controls; Excel sheet protection may not transfer.
- Confirm formulas recalculate after import; do not assume equivalent behavior based solely on a successful upload.
- Use the same single-authorized-confirmer process. Google Sheets sharing does not make capacity updates atomic.
