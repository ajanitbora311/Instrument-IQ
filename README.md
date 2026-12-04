# Instrumentation Estimator

The fixed catalog was built from the supplied **Rate Analysis of Inst Misc SOR Jobs.xls** and five **Material PO Report** exports from 2022–2026, eleven **C46/C47 material PO** exports, and the **C46.txt** and **C47.txt** service PO exports. It contains 48 rate-analysis entries, 52,865 material PO items, and 14,080 service lines. The landing page accepts one Excel take-off and provides a dashboard and Excel download after generation. There is no user-facing source picker.

## Run this package locally

Extract all files together. From the extracted folder run:

```sh
python -m http.server 8000 --bind 127.0.0.1
```

Open http://localhost:8000. Use **Download blank template** for the five input columns. The app reads `catalog.json` and all `catalog-material-*.json` files from the same folder and processes the estimate in the browser.

## Deploy the GitHub package

**This package includes NRL rate data.** Upload it only to an approved private repository and an access-controlled deployment. A private GitHub repository alone does not guarantee a private GitHub Pages site. If private Pages is unavailable for your account or organisation, use an approved internal host or run locally. Anyone with access to the website can retrieve the published catalog.

1. Extract the package and place its contents in the same directory as your existing Pages `index.html`. Commit the files to the branch configured under **Settings → Pages**.
2. Remove the previous `catalog-builder.html`, `catalog-builder.js`, and `catalog-builder.css` from the published folder if you previously uploaded them.
3. After Pages redeploys, open **Visit site**, upload your take-off, and select **Generate estimate**. Use **View dashboard** to see the rate, amount, source filename, sheet, row, reference, match method and any conversion. **Download Excel** exports the same estimate.

## Matching and source rules

The matcher first checks exact descriptions and then known equivalent instrumentation terms such as “JB” and “junction box.” It preserves specifications such as sizes, ratings and materials. For a single unqualified action, the matcher also recognizes equivalent active and passive wording such as “Install the tank level transmitter” and “The tank level transmitter shall be installed.” Related records are ranked using weighted concept similarity and shown separately for review. If there is no direct match, the first related PO with a compatible unit and an available INR rate supplies the rate and amount for Review.

The supplied rate-analysis workbook provides work rates. For each PO source tier, the short description is searched first, followed by the long description when needed. The first eligible record for the matching field in fixed catalog order supplies the rate. A matching scope and compatible unit are required. Material purchase prices do not estimate service work. Matched PO rows show their rate and calculated amount and are marked Review. If multiple eligible rate-analysis or SOR records match, the first rate is also shown for Review. Only rows marked Priced are included in the total. The original PO reference and rate remain visible for checking. Rows stay blank if the catalog has no related PO with a usable rate. A missing quantity leaves the amount blank. Rows missing a quantity can show the matched rate while the amount stays blank.

The export retains populated take-off rows from every recognized worksheet in source order, including unpriced rows. The Input Sheet and Input Row columns identify each original line.

The dashboard marks Review rows in red. Add an optional **Item Code** column to look up a source reference, such as the rate-analysis workbook serial, or a material code to find a PO rate. If both an item code and description are present, the pricing match must agree with both. The take-off serial number remains a row identifier.

Foreign-currency PO matches show the original rate and currency and an INR conversion when the bundled historical rate is available. Rates use the PO date or the preceding available rate within seven days. USD uses FRED DEXINUS. EUR and GBP use same-day USD cross rates from DEXUSEU and DEXUSUK. JPY uses DEXINUS divided by DEXJPUS. The source, date and arithmetic appear in the Exchange Rate Audit. When no verified rate is available, the original currency remains visible and INR is blank.

## Excel templates and formulas

The landing page offers the original service take-off template and the material BOE template, plus a filled example for the selected mode. Generate an estimate to see the calculated fields. Select a rated cell in Excel to inspect the source rate and unit or currency factors in the formula bar. Amounts use quantity × rate, rounded to two decimals. The total sums only rows marked Priced. The downloaded workbook retains the calculated values for previews. Rows with no defensible rate have blank rate and amount cells.

If a review row still has no rate, open **Related source records** to compare the descriptions and reported rates. **Use this rate for review** applies the selected source to the row and the downloaded Excel file where the source unit and scope permit it. The estimate still marks the selection Review and excludes it from the priced total. The automatic matcher also recognizes common formatting differences in source tags and part numbers.

## Material + service tab

Select **Material + service**, then upload the supplied **BOE.xlsx** format. Fill Sl. No., Item Description, QTY and UOM. Item Code is optional. A blank code uses description matching. The app calculates Offered Rate and Amount for the material component. The **Download filled example** link switches to a sample material take-off. The estimator uses the material PO catalog for supply rates and the service crosswalk for Rate Analysis job rates. Unambiguous standard links can populate automatically. For analogies, bundled jobs, or size and scope dependent items, choose the applicable job and confirm the scope in the dashboard. Service quantities are derived from the take-off only when units are compatible and can be edited separately. Material-only is also available per row.

The pie compares the available material and service amounts, including material PO benchmarks marked for review. Confirmed bundled jobs, such as the specified 750 mm ladder tray, appear once on the service side. Excel preserves the first eight BOE columns and adds the service rate and amount, combined amount, material PO reference, original Rate Analysis cell, formula amounts, and service scope basis. A project item code is retained as entered. If it is not a known PO/item or material code, the material description is used for matching. Deploy `material-estimate.js` and `service-links.json` with the updated app.

### Service PO rates on Material + service

The dashboard can use service lines from the 43-series PO catalog. Clear Rate Analysis links apply automatically. Otherwise, an exact PO scope can be suggested; when no Rate Analysis rule is found, related service POs can also be suggested. To use another catalogued line, open **Find or use a service PO** and choose a related option or enter the full PO / item / service-line reference. Check the scope and confirm the service quantity. If the PO rate already includes material, select **PO rate includes material** so it is counted once. Excel records the service rate source, file, source location, PO date, and full service-line reference.
