# Google Sheets version

The cross-platform source workbook is [`../excel/global-buyer-crm-v1.xlsx`](../excel/global-buyer-crm-v1.xlsx). Upload it to Google Drive and choose **Open with Google Sheets**, then save a Sheets copy.

After import, verify all sheet tabs, formulas, named ranges, data validation, number formats, filters, and frozen headers. Reapply protected ranges in Google Sheets; Excel protection settings may not transfer. The template uses common formulas, including `SUMIFS`, `INDEX/MATCH`, `LOOKUP`, and `MAXIFS`; verify recalculation in the target Google account before production.

No separate native Google Sheets file or Apps Script is included. This avoids an unapproved automation/dependency and retains one schema source. See [`../../docs/USER_GUIDE.md`](../../docs/USER_GUIDE.md) and [`../../docs/V1_SPECIFICATION.md`](../../docs/V1_SPECIFICATION.md).
