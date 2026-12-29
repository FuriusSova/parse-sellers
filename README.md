# Kaspi seller workbook exporter

A Node.js command-line utility that reads Kaspi merchant profiles and creates [an Excel workbook in the sellers directory](sellers/). The sheet `Продавцы` contains the seller name, contact number and store link.

## Before running

The current [index.js](index.js) checks a fixed range of 1,000 candidate IDs. It skips profiles without a displayed name and revisits the collected links for details. The final row count can therefore be much smaller than 1,000. The terminal prompt at the end simply waits for Enter.

Only use the exporter with permission to collect and store the contact information. For development, use a small set of approved test pages. **Move any previous `sellers/sellers.xlsx` elsewhere** because the exporter deletes it before writing a new workbook.

## Run from source

With Node.js, npm and a Chromium-compatible environment, run `npm ci` and `npm start` from the project root. Keep the `sellers/` directory present and writable.

If the workbook contains only headers, check the terminal output and compare Cheerio's profile selectors with an approved sample page. ExcelJS writes the sheet even when the result list is empty.
