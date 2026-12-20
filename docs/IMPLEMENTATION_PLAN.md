# V1 Implementation Plan and Approval Log

## Delivered in repository

- Cross-platform workbook template and generator.
- Table schema, input guidance, formulas/validations, and data dictionary.
- Acceptance, allocation, conversion, charge, cancellation, forecast, and concurrency rules.
- Repeatable tests for core business rules.
- Dashboard and quotation-status summary sheets.
- SampleTracker, formula-only FollowUpManager, Templates, CountryAnalysis, and ProductAnalysis.
- Navigation and in-workbook data dictionary entries for all five modules.
- JSON fixture and repeatable acceptance-test procedure.

## Remaining work before production

| Decision / activity | Provisional default | Status |
|---|---|---|
| Materially different product/scope criteria for new pools | No automatic rule; reason and authorized review required | Business approval required |
| Conversion-factor variation inside one pool | Per-line snapshot; same canonical unit required | Business approval required |
| Base currency | Blank; configure for organization | Business approval required |
| Currency minor-unit precision and rounding | Per-currency values in `CurrencyRules` (2 digits for listed currencies; JPY 0; half away from zero), all marked provisional | Business approval required |
| Fixed-charge forecast treatment | Include fixed, separate, eligible charges; no undocumented exceptions | Approve or configure explicit exceptions |
| Charge classification policy | Use `IncludedInUnitPrice`, `FixedSeparateApportioned`, or `VariableOrContingentExcluded`; no separate row for included amounts | Business approval required |
| Cancellation authorization | Required provisionally; role not assigned | Business approval required |
| Acceptance/correction authorization | Authorized role/process required; role not assigned | Business approval required |
| Confirmation concurrency | One authoritative workbook, one confirmer at a time | Confirm operational owner |
| Workbook as system of record | Single authoritative shared workbook provisionally | Business approval required |
| Excel/Google Sheets compatibility | Importable template; app-level verification not yet performed | Must be manually verified |
| Access, backups, retention, recovery | Use platform permissions/version history and approved organization policy | Assign owner and policy |

## Implementation caveats

- No macros, scripts, external services, or hidden automation are part of the workbook.
- Spreadsheet checks are advisory. A single-confirmer procedure reduces but cannot eliminate concurrent-edit risks.
- The 200 prepared data rows, validations, formulas, and ID named ranges must be extended together before capacity is exceeded. FollowUpManager combines two 200-row sources into a 400-row formula-only view.
- Any production expansion should add automated validation for cross-series event integrity, allocation race handling, and charge-allocation snapshots, or move those actions to a transactional system if atomicity is required.

## Future migration considerations

- Keep immutable IDs and parent IDs unchanged when importing into a database/CRM.
- Preserve version, acceptance, cancellation, conversion, and exchange-rate snapshots as event/history data.
- Migrate formula outputs alongside input facts during reconciliation, then recalculate and compare under the target system.
- Do not collapse versions or event histories into a single current-status field.
