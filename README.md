# Excel File Merger

A small browser-based tool for combining multiple Excel (`.xlsx`, `.xls`) or CSV files into a single workbook. Everything runs client-side — files never leave your browser.

## Usage

Open `index.html` in a browser (or serve the folder with any static file server, e.g. `python3 -m http.server`).

1. Drag & drop files onto the page, or click **Choose Files**.
2. Pick a merge mode:
   - **Stack rows** — combines the first sheet of every file into one sheet. Columns are matched by header name, so files don't need identical column order. Missing values are left blank. Optionally adds a "Source File" column.
   - **One sheet per file** — keeps every sheet from every input file, placed side by side in a single output workbook.
3. Set an output file name and click **Merge & Download**.

## Tech

Plain HTML/CSS/JS using [SheetJS](https://sheetjs.com/) (loaded from a CDN) to read and write spreadsheet files.
