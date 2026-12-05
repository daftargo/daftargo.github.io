# DaftarGo

Turn a supplier price list into a product import file for Shopify or WooCommerce. Excel, CSV or PDF.

Live: https://daftargo.github.io/

Arabic first (RTL), works with English files too. Everything runs in the browser: the file is never uploaded to a server.

## What it does

**New products.** Upload the Excel, CSV or PDF your supplier sent. The app detects the header row, maps the columns, groups sizes and colours into variants, and writes a Shopify product CSV or a WooCommerce CSV. Products go in as Draft by default.

**Price updates.** Upload your store product export (Shopify or WooCommerce) plus the supplier's new price list. Rows are matched by SKU (or barcode), and the output holds only the rows whose price or stock changed.

## The rule: it never guesses

A row is held, and kept out of the import file, when:

- there is no product name, or the name is over 255 characters
- the price cannot be read, or is zero or negative
- the SKU repeats inside the supplier file
- the same size/colour appears twice in one product
- (price updates) the SKU is not in your store file
- (price updates) the change is bigger than the limit you set, 50% by default

Held rows are listed with their reason in the app and in the downloadable review report. Nothing is invented: no generated descriptions, no guessed prices, no image lookups.

## Handles real supplier files

- Arabic-Indic digits (١٢٣), Arabic decimal separators, comma decimals
- Windows-1256 encoded CSV exports
- title rows above the table, merged-looking headers, junk columns
- SKUs such as `000123` kept as text, not turned into `123`
- markup %, fixed amount, currency factor, rounding (nearest, 5, 10, .99)
- PDF price lists with a text layer: the table is rebuilt from the text positions, and a repeated header on later pages is ignored

## Import into Shopify

1. Products, then Import, and choose the file you downloaded.
2. New products: keep them Draft the first time, check a few, then set them Active with the bulk editor.
3. Price updates: the same Products, then Import, with the update file. Shopify matches by Handle and SKU.
4. Export your products before a price update so you have a copy to go back to.

WooCommerce: Products, then Import, and choose the WooCommerce file.

## Layout

```
public/          dev copy of the app (loads the vendored SheetJS build)
site-flat/       the deployed build (loads SheetJS from a CDN)
src/engine.js    conversion, matching and CSV writing
server.js        optional local server
cli.js           optional command-line conversion
test/            engine tests, node --test test/engine.test.mjs
fixtures/        PDF fixtures and their pdf.js text runs, used by the PDF tests
samples/         sample supplier files
```

`src/engine.js` is the source of truth for the conversion logic. After editing it, copy it to `public/engine.js` and `site-flat/engine.js`.

## Run locally

```bash
npm install
npm test              # engine tests
npm start             # serves public/ on http://localhost:3000
node cli.js samples/sample-arabic.xlsx --out out.csv --markup 30
```

## Limits

- PDF input needs a text layer. A scanned or photo PDF is refused with a message, never guessed at.
- PDF limits: 40 pages, 60,000 text runs. Very wide tables with wrapped cells can split a row; those rows fail the price check and are held.
- If a PDF's header row cannot be recognized, the app asks you to pick the header row or upload Excel instead.
- No store connection and no scheduled sync: you upload the store export each time.
- Files up to 20 MB. Shopify's own importer has limits too, so split very large files.
- The deployed page loads SheetJS from jsDelivr, and pdf.js only when a PDF is dropped. If either is blocked, the app shows an error instead of failing silently.

## Not affiliated with Shopify

DaftarGo is an independent tool. Always review the file before importing. Prices are the merchant's responsibility.
