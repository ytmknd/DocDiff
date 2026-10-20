# DocDiff

A browser-only web app that shows the differences between two Excel, Word or PDF files. Files are processed entirely in your browser and are never uploaded (the page's CSP `connect-src 'self'` also blocks external requests).

- **Live demo (GitHub Pages):** https://ytmknd.github.io/DocDiff/
- **Source:** https://github.com/ytmknd/DocDiff

The UI is localized: Japanese when the browser language is Japanese, English otherwise.

## Usage
```
npm install
npm run build   # generates dist/
npm start       # http://127.0.0.1:8080/
```
`dist/` contains only static files, so it can also be placed on any static hosting.

## Supported formats
- **Excel (xlsx / xlsm / xls / csv):** rows are aligned before comparing; changed cells are shown as old → new; formula changes are detected; added/removed sheets are reported.
- **Word (docx):** body text and tables are compared paragraph by paragraph, with word-level highlighting.
- **PDF:** the text layer is compared line by line. Word and PDF files can be compared with each other.
- **Options:** ignore whitespace / case / full-width vs. half-width, collapse unchanged parts, jump to previous/next difference, side-by-side or unified view, save the result as an HTML report.

## Limitations
- PDFs must be served over http(s); opening `index.html` directly via `file://` does not work for PDF (Excel and Word do work).
- Images, formatting and text in scanned PDFs are not compared.
- A column insertion in Excel is shown as per-cell differences within rows.
- The legacy `.doc` format is not supported.
- Excel parsing uses SheetJS 0.18.5 (the latest on npm), which has known vulnerability reports; be careful with untrusted files.
