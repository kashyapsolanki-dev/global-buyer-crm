# V1 acceptance test plan

Run the repeatable suite:

```bash
python -m unittest discover -s testing -v
python development/build_workbook.py
```

The suite is a manual/reproducible rule check, not an Excel or Google Sheets application test.

## Automated cases

| Case | Test/check |
|---|---|
| Cross-version capacity | V1 100 base units, 40 confirmed, V2 120 gives 80 remaining. |
| Capacity reduction guard | Proposed capacity below existing net allocations is rejected. |
| Repricing | Same allocation pool remains attached to existing allocations. |
| Pool scope | A materially incompatible scope requires a separate pool. |
| Unit normalization | 10 cartons × 12 pieces/carton = 120 pieces; 60-piece order leaves 60. |
| Cancellation | 10 units canceled from a 40-unit allocation leaves 30 net and 10 released. |
| Charge rounding | 0.02 split across equal positive lines uses 0.01, 0.01; tie-break uses ascending line ID. Zero-value lines receive zero. |
| Positive fixed charge | A positive charge with no positive merchandise subtotal is rejected. |
| Forecast exclusivity | Lead estimate or open quotation is selected once; accepted quotations are not Pipeline. |
| Acceptance history | Withdrawal leaves no current accepted version; reacceptance requires a new event. |
| Invalid acceptance events | Duplicate IDs/sequences, cross-series versions, drafts, non-current withdrawals, self references, and unauthorized corrections are rejected. |
| Order confirmation | Superseded source, currency mismatch, product mismatch, unit mismatch, or insufficient capacity is blocked. |
| Workbook artifact | Required sheets exist, formulas/validations/protection are embedded, and the XLSX package/XML is structurally valid. |

The JSON fixture at `testing/fixtures/v1_acceptance_cases.json` provides fixed numbers for cross-version, unit, cancellation, charge, and forecast examples.

## Manual workbook checks

Excel:

1. Open the generated `.xlsx`.
2. Verify filters, frozen header rows, tables, named ranges, data validation, formula recalculation, and sheet protection.
3. Enter one test scenario in each entity table and confirm blocked actions are understandable.
4. Use the serialized confirmation/cancellation process and recheck all totals before and after the transaction.

Google Sheets:

1. Upload/import the `.xlsx`.
2. Verify all sheets and named ranges exist.
3. Reapply protected ranges and data validation if import changes or drops them.
4. Re-enter formulas or equivalent formulas if Sheets does not preserve Excel formulas.
5. Recheck formula values and blocked-action explanations with the same fixture values.

No Excel or Google Sheets application test has been claimed until these checks are performed manually or by an application automation runner.
