# Third-party notices

This application uses **no third-party libraries** and makes **no external requests**
(no web fonts, no CDNs, no analytics). Barcode scanning uses the browser's built-in
`BarcodeDetector` API when available; Excel (.xlsx) import/export is implemented
locally in `xlsx.js`. All data stays on the device (IndexedDB) unless the user
exports a file.
