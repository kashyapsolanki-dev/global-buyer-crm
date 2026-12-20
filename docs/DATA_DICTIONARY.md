# Data Dictionary Overview

The workbook's `DataDictionary` tab lists every defined entity field, field class, and reference. The following is the entity/relationship index; use that tab and `development/workbook_schema.py` as the exact column inventory.

| Sheet/table | Primary ID | Purpose and key relationships |
|---|---|---|
| Buyers | `BuyerID` | Buyer organization, status, market, owner, and commercial defaults. |
| Contacts | `ContactID` | Buyer people; references `BuyerID`. |
| Leads | `LeadID` | Opportunity, owner, stage, forecast source, lead estimate, and optional active open quotation. References Buyer. |
| Products | `ProductID` | Product catalog and canonical base unit. |
| LeadProductInterests | `LeadProductInterestID` | Lead/product junction; references Lead and Product. |
| Activities | `ActivityID` | Follow-up/task history with explicit optional Buyer, Contact, Lead, QuotationSeries, and Order IDs. |
| SampleTracker | `SampleID` | Sample request, dispatch reference, status, feedback, and optional order conversion link. Courier and tracking details are references only; shipment management is out of scope. |
| FollowUpManager | — | Formula-only queue combining lead follow-up dates and activity due dates/next actions; does not duplicate manual entry. |
| Templates | `TemplateID` | Ready-to-copy Email and WhatsApp outreach/follow-up templates with placeholders. |
| QuotationSeries | `QuotationSeriesID` | Stable commercial opportunity series; current acceptance fields are derived. |
| QuotationVersions | `QuotationVersionID` | Immutable submitted quote terms, FX snapshot, and status; references series. |
| QuotationVersionLines | `QuotationVersionLineID` | Product, quoted quantity/price, conversion snapshot, and persistent allocation pool. |
| AllocationPools | `QuotationSeriesLineID` | Cross-version quantity cap for a compatible commercial line scope. |
| AcceptanceHistory | `AcceptanceEventID` | Append-only Accepted, Withdrawn, and authorized correction history. |
| ExchangeRateSnapshots | `ExchangeRateSnapshotID` | Immutable rate, where 1 transaction currency = X base currency. |
| UnitConversionSnapshots | `UnitConversionSnapshotID` | Product-specific source-unit-to-base-unit factor snapshots. |
| QuoteCharges | `QuoteChargeID` | Fixed, included, or contingent quote charges and validation. |
| QuoteLineChargeShares | `QuoteLineChargeShareID` | Deterministically apportioned charge share per version line and remaining share. |
| Orders | `OrderID` | Order draft/confirmation, exact accepted version/event references, order FX snapshot. |
| OrderLines | `OrderLineID` | Order product, quantity, unit/price snapshots, and derived base values. |
| Allocations | `AllocationID` | Order-to-quote-version-line linkage, pool capacity consumption, and charge consumed. |
| OrderCharges | `OrderChargeID` | Separately entered charges confirmed for an order. |
| CancellationEvents | `CancellationEventID` | Append-only order cancellation event. |
| CancellationLineReversals | `CancellationReversalID` | Detailed canceled quantity/value and released pool amount. |
| Config | Setting key | Base currency, provisional defaults, roles, and pending policy values. |
| CurrencyRules | CurrencyCode | Per-currency minor-unit precision and rounding method; seeded values are provisional. |
| Decisions | `DecisionID` | Unresolved business approval log with owner, status, and impact. |
| Forecast | — | Three separate measures: Pipeline, Accepted-unbooked, and Booked sales. |
| Dashboard | — | High-level forecast, acceptance, draft, and pool-exception summary. |
| CountryAnalysis | — | Country rollups for buyers, active leads, weighted pipeline, submitted quotes, samples sent, confirmed orders, net order base value, and closed-lead win rate. |
| ProductAnalysis | — | Product rollups for lead interest, submitted quoted quantity, samples, and net confirmed order quantity/value. Transaction-value totals are blank when multiple currencies would otherwise be mixed. |
| QuotationStatus | — | Draft/open/current/withdrawn/superseded/invalid quotation summary. |

`Leads`, `QuotationVersions`, `QuotationVersionLines`, `Orders`, and `OrderLines` append formula-derived analysis helpers at the end of their existing columns. The helpers link buyer country, parent quotation/order status, and net confirmed values after cancellation reversals; original v1 fields and calculations remain in place.

## Field classes

- **User-entered:** operational data or controlled choice.
- **Derived formula:** workbook formula; protect against routine edits.
- **Snapshot:** immutable conversion/rate/price data captured on submission or confirmation.
- **Historical event:** append-only fact with actor, timestamp, reason, and references.
- **Primary key:** unique immutable text ID.
- **Foreign key/reference:** must point to a valid record of the expected parent type.

## Conventions

- IDs are text values such as `BUY-000001`; never use row numbers.
- Currency amounts are paired with transaction and base currency identifiers. FX direction is always `1 transaction currency = X base currency`.
- Quantities are stored with entered unit and canonical base quantity. Factor direction is `1 source unit = F canonical base units`.
- Suffix `[DERIVED]` in the workbook denotes formula columns.
- Event/financial snapshots must not be overwritten. Use a new version, correction, or reversal event.
