# Open the workbook in Google Sheets

The `.xlsx` files are cross-platform templates, not native Google Sheets files. Upload one of them to Google Drive and let Google Sheets convert it before using it.

## Step-by-step

1. Choose a file:
   - For your own records, use [`../excel/global-buyer-crm-v1-blank.xlsx`](../excel/global-buyer-crm-v1-blank.xlsx).
   - To explore the workflow, use [`../excel/global-buyer-crm-v1-sample.xlsx`](../excel/global-buyer-crm-v1-sample.xlsx). Its buyers, contacts, rates, amounts, and tracking references are fictional; do not use them operationally.
2. Sign in to the Google account or Workspace that should own the workbook. Use an organization-controlled Drive location and set access permissions before adding confidential company or contact data.
3. In Google Drive, choose **New → File upload** and select the chosen `.xlsx` file from your device.
4. After upload, right-click the file and choose **Open with → Google Sheets**.
5. In the opened workbook, choose **File → Save as Google Sheets** to create a native Sheets copy (or confirm the conversion prompt if shown). Keep the uploaded `.xlsx` as an unchanged backup; make edits in the converted copy.
6. Check that all 34 sheet tabs appear. Start with `StartHere`, then review the Dashboard and the 3-group navigation.
7. Complete the Google Sheets section of [`../../docs/COMPATIBILITY_CHECKLIST.md`](../../docs/COMPATIBILITY_CHECKLIST.md) before relying on calculations or entering production data. Check formulas, dropdowns, named ranges, protected ranges, date/currency formats, filters, and print/PDF output.
8. Give edit permission only to authorized users. Reapply protected ranges in Google Sheets if needed; Excel worksheet protection may not transfer. Use one authoritative workbook and the serialized confirmation procedure in the user guide.

## Expected import differences

Google Sheets may convert Excel Tables into ordinary filtered ranges, alter table styling, column widths, frozen rows, date/currency formatting, named-range validation, or print scaling. Formula results recalculate in the target application and should be reviewed; a successful upload alone does not establish compatibility. The workbook uses common functions and no VBA/macros, but this is not a claim that every function or validation has been verified in every Sheets account.

No separate native `.gs` file or Apps Script is included. Invoices, payments, and shipment management are outside v1. See [`../../docs/USER_GUIDE.md`](../../docs/USER_GUIDE.md), [`../../docs/QUICK_START_GUIDE.md`](../../docs/QUICK_START_GUIDE.md), and [`../../docs/V1_SPECIFICATION.md`](../../docs/V1_SPECIFICATION.md).
