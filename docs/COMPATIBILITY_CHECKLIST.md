# Excel and Google Sheets Compatibility Sign-off

Use this checklist on a copy of the workbook after generating the release artifacts. Record the exact file name and build SHA-256. Do not mark an item complete based only on package/XML tests; formula, protection, validation, and print behavior require opening the workbook in the target application.

## Test record

| Field | Entry |
|---|---|
| Workbook file and SHA-256 | |
| Application and version | |
| Tester / reviewer | |
| Test date | |
| Issues or deviations | |
| Final disposition | Pending / Approved / Blocked |

## Microsoft Excel

| Check | Result | Notes |
|---|---|---|
| Workbook opens without repair or compatibility warnings | [ ] Pass [ ] Fail [ ] N/A | |
| All 34 expected sheets are present and named correctly | [ ] Pass [ ] Fail [ ] N/A | |
| Formula cells recalculate; inspect Dashboard, Forecast, FollowUpManager, CountryAnalysis, ProductAnalysis, quotation status, and pool checks | [ ] Pass [ ] Fail [ ] N/A | |
| No `#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, or `#N/A` formula errors appear | [ ] Pass [ ] Fail [ ] N/A | |
| Formula behavior and date boundaries are correct after recalculation | [ ] Pass [ ] Fail [ ] N/A | |
| Dropdowns work for statuses, currencies, countries, IDs, charge treatments, and other controlled fields | [ ] Pass [ ] Fail [ ] N/A | |
| Named ranges resolve to the intended prepared rows; added rows remain within documented capacity | [ ] Pass [ ] Fail [ ] N/A | |
| Sheet protection prevents routine edits to formulas and event/snapshot fields without implying access control | [ ] Pass [ ] Fail [ ] N/A | |
| Filters, frozen headers, column widths, wrapped text, and navigation are usable | [ ] Pass [ ] Fail [ ] N/A | |
| Print preview/PDF has readable scaling, repeated headers where appropriate, and no clipped columns or dashboard cards | [ ] Pass [ ] Fail [ ] N/A | |
| Reopen the saved workbook and confirm formulas, validations, names, and protection persist | [ ] Pass [ ] Fail [ ] N/A | |

## Google Sheets

| Check | Result | Notes |
|---|---|---|
| Import/open the `.xlsx` and confirm all 34 sheets are present and correctly named | [ ] Pass [ ] Fail [ ] N/A | |
| Formula recalculation succeeds in the imported workbook; inspect the same summary and control sheets | [ ] Pass [ ] Fail [ ] N/A | |
| No `#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, or `#N/A` formula errors appear | [ ] Pass [ ] Fail [ ] N/A | |
| Date, currency, percentage, and quantity formats remain readable and values remain numeric | [ ] Pass [ ] Fail [ ] N/A | |
| Dropdown validations and named-range references survive import; recreate and retest any that do not | [ ] Pass [ ] Fail [ ] N/A | |
| Formula-only fields and append-only event/snapshot ranges are protected with Sheets controls where appropriate | [ ] Pass [ ] Fail [ ] N/A | |
| Table filters, frozen rows, widths, wrapped guidance, and navigation remain usable | [ ] Pass [ ] Fail [ ] N/A | |
| Print/PDF output is readable and does not clip the Dashboard, StartHere navigation, or wide data tables | [ ] Pass [ ] Fail [ ] N/A | |
| Reopen the imported workbook and confirm formulas, validations, names, and protected ranges persist | [ ] Pass [ ] Fail [ ] N/A | |

## Final sign-off

| Field | Entry |
|---|---|
| Excel reviewer and date | |
| Google Sheets reviewer and date | |
| Blocking issues resolved / accepted by | |
| Approved for live data use? | Yes / No |

Spreadsheet checks and protection are advisory/accidental-edit controls. This sign-off does not provide access control or atomic transaction guarantees; use platform sharing permissions and the serialized confirmation procedure in the user guide.
