# Generate Invoices from Preview

- [x] Parse preview data — read `invoice-preview` sheet, group line items by client (skip TOTAL rows)
- [x] Copy & populate template — for each client, duplicate `invoice-template`, replace `{{CLIENT_NAME}}` and `{{DATE}}`, find table boundaries dynamically
- [x] Populate line items — insert/remove rows as needed between header (ITEN) and TOTAL DUE, fill item data
- [x] Update TOTAL DUE value for each client invoice
- [x] Export as PDF — use Sheets export URL + UrlFetchApp to generate PDF per client, save to Drive folder
- [x] Show download links — display a modal with links to the generated PDFs
- [x] Cleanup — delete temporary invoice sheets after PDF export
