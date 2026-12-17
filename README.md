# Excel file splitter

A static page that splits an Excel or CSV file into smaller `.xlsx` files, each with the header row. Everything runs in the browser: there is no server, and no data is stored.

## Run locally

Serve the folder over HTTP, because browsers block Web Workers when `index.html` is opened directly:

    python3 -m http.server 8000

Run the tests with `node --test`.

## How it splits

- The header is the first row that has data. Rows per file does not count the header.
- Values, number and date formats, and column widths are kept. Colours, fonts and merged cells are not.
- Formulas are replaced by the results saved in the file.
- One split makes at most 500 files.

## Libraries

Bundled in `vendor/`: [SheetJS CE](https://sheetjs.com) 0.20.3 (Apache-2.0) and [fflate](https://github.com/101arrowz/fflate) 0.8.2 (MIT).
