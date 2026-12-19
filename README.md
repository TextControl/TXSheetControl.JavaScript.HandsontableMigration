# Replace Handsontable with TX Sheet Control in JavaScript

A plain JavaScript order-entry application showing how to migrate object data, column settings, validation, sorting/filtering, events, read-only formulas, and Excel export into a workbook. The application does not load Handsontable, HyperFormula, or a framework.

## Run the application

Use TX Sheet Control 2.0.0 browser files with a suitable Trial, Developer, or OEM license and Node.js 22 or later for the local host.

1. Copy the complete supplied `browser` folder to `public/sheet`, retaining the fonts, languages, and notices.
2. Put your signed `tx-sheet-control.license` beside `server.mjs`.
3. Run `npm start` and open `http://127.0.0.1:5239`.

Alternatively set `SHEET_ASSETS` and `SHEET_LICENSE` to the product asset folder and signed license path. `PORT` overrides 5239. The host binds to `127.0.0.1`; workbook calculations and Excel conversion run in the browser.

## Try the migration scenarios

- Change the Desk lamp quantity from 12 to 16. The total changes from $5,080.00 to $5,278.00.
- Choose Sort by amount. The entire record, including its ID, dates, booleans, and adjusted formula, moves within the worksheet.
- Choose Show open orders. Only matching rows are displayed, but Save records reads all six records. The SUM total includes all orders.
- Select a Status cell and use Cell Choices to select Open, In progress, or Completed. Approved uses a Yes/No combo box whose values remain booleans.
- Choose Protect calculated cells. Only the green input cells remain editable. IDs, product labels, and formulas remain locked. Filtering stays permitted and the application disables sorting under this policy. Choose Remove sheet protection to return to unrestricted editing.
- Choose Save records, then reload the page to reopen them. The sample writes validated records to ignored `Data/orders.json`.
- Choose Download Excel for an XLSX workbook containing the table, formulas, dates, and validation rules.
- Expand Verify the migration sample and choose Run verification to run independent checks in a standalone browser `Workbook` without modifying your open orders.

This example intentionally maps a fixed six-record schema. If your application permits inserting/deleting rows, changing columns, paging remote records, or importing arbitrary workbooks, extend schema validation and record tracking accordingly.

## Files and responsibilities

- `public/order-model.js`: explicit JSON-to-cell mapping, ISO-date conversion, native formulas, real Excel table, validation, boolean choice controls, freeze panes, ID-based updates, sorting/filtering, and protection.
- `public/app.js`: creates a headless `Workbook`, mounts it in a `Spreadsheet`, observes changes, saves JSON, exports XLSX, and releases subscriptions with the view.
- `public/verify.js`: runs the behavior checks using public APIs and a separate standalone browser workbook.
- `server.mjs`: static hosting, license delivery, and the sample GET/POST order endpoint.
- `public/orders.json`: immutable synthetic fixture.
- `Examples/`: generated XLSX and TXWB documents, verification results, and the installed SDK's public API/function inventory.

The sample endpoint validates the complete record set and allowed IDs, restores product names from server-owned data, and accepts only valid quantities, prices, statuses, dates, and booleans. It does not accept a client-calculated amount. Add your application's authentication, authorization, concurrency control, and database persistence when adopting this workflow.

`CAPTURE_RESULTS=1` enables the bounded loopback QA capture endpoint and writes output under ignored `results/`. It is not required for normal use.

## Migration details

- Handsontable object-property bindings become an explicit mapping to a cell matrix. Editing the workbook does not mutate the source JSON objects automatically.
- A worksheet row number is a document position. Save and update by the stable Order ID rather than retaining a row index across sorting.
- `sortRange`, `setAutoFilter`, and `clearFilters` act on the active worksheet. The application selects Orders through `editor.ui.selectSheet` first; the shared helpers check the active sheet.
- Dates in this modern-date fixture are Excel 1900-system serial numbers formatted as `yyyy-mm-dd`. Conversion to/from JSON uses UTC to preserve date-only values. Adapt the conversion for historical dates or another date system.
- `events.on('changed')` supplies source, sheet ID, and affected addresses, rather than Handsontable's old/new-value tuples. `calculationCompleted` refreshes dependent totals. Both subscriptions return cleanup functions.
- `book.batch` groups synchronous mutations. Undo/redo use `book.history`; `recalculateAsync` waits for settled results.
- Read-only behavior combines locked cell formatting with worksheet protection. Ribbon visibility and protection do not replace application authorization.
- The sample uses built-in choice controls. Handsontable DOM renderers and editors require an explicit port to TX Sheet Control's custom cell APIs; they are not reused as callbacks unchanged. Application callbacks must be registered for each runtime and are not serialized into the workbook.

## API review and verification scope

The migration was reviewed against the public JavaScript and TypeScript declarations shipped with TX Sheet Control 2.0.0, the editor/document-processing guides, and the runtime function catalogue. [Examples/api-inventory.json](Examples/api-inventory.json) records the public exports and 522 function definitions, including argument bounds and provider/approximation flags where present. Catalogue presence is not a guarantee of matching every argument, locale, or error case in another engine.

[Examples/verification.json](Examples/verification.json) records 15 checks: typed data/date mapping, totals, dependent updates, undo/redo, record sorting, ID-based updates, filtering, validation rejection, permitted protected filtering, formula protection, editable inputs, and TXWB/XLSX round trips. The XLSX importer reports that worksheet extensions were preserved. The checks verify this fixture rather than universal Handsontable or Excel compatibility.

Browser testing also exercised the boolean dropdown, editing after sorting, saving all records while filtered, and reopening the saved records. No performance comparison is made.

Review custom renderers/editors, async validators, source hooks, merged/nested headers, row hierarchies, column moves, remote data/paging, clipboard rules, accessibility, and keyboard behavior against the requirements of your existing application. The repository is a migration example, not a plugin compatibility layer.

## Tutorial and documentation

- [Migration tutorial](https://www.textcontrol.com/blog/2026/12/19/replace-handsontable-with-tx-sheet-control-javascript/)
- [JavaScript setup](https://docs.textcontrol.com/tx-sheet-control/getting-started/spreadsheet-editor/javascript/)
- [Cells and ranges](https://docs.textcontrol.com/tx-sheet-control/spreadsheets/cells/)
- [Sorting and filtering](https://docs.textcontrol.com/tx-sheet-control/spreadsheets/sorting-filtering/)
- [Data validation and custom cell types](https://docs.textcontrol.com/tx-sheet-control/spreadsheets/validation/)
- [Worksheet protection](https://docs.textcontrol.com/tx-sheet-control/spreadsheets/protection/)
- [Workbook events](https://docs.textcontrol.com/tx-sheet-control/spreadsheet-editor/events/)
- [Native formula functions and custom callbacks](https://docs.textcontrol.com/tx-sheet-control/spreadsheets/formulas/)

The sample and synthetic data use the MIT license. TX Sheet Control is a separately licensed commercial product. Product binaries, license tokens, dependencies, and local saved data are excluded from the repository.
