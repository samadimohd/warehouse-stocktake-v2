# Third-party notices

Libraries in `vendor/` are served from this site; there are no external requests
(no web fonts, no CDNs, no analytics). All data stays on the device (IndexedDB)
unless the user exports a file.

| File | Library | Licence | Used for |
|---|---|---|---|
| `vendor/zxing.min.js` | @zxing/library 0.21.3 | Apache-2.0 | reading barcodes where the browser has no reader (iPhone) |
| `vendor/exceljs.min.js` | ExcelJS 4.4.0 | MIT | the Excel export with photos |
| `vendor/xlsx.min.js` | SheetJS CE 0.18.5 | Apache-2.0 | reading .xls and .xlsx material lists |
