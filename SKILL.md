---
name: poco-shopify-products-csv-builder
description: Generate a Shopify Products CSV for Poco Blush-style seasonal fashion catalogs by merging an English cargo workbook or enriched merchandising workbook, an ERP inventory workbook, and optionally an existing Shopify export. Use when Codex needs to (1) infer and backfill the custom Clothing Fit field into a cargo workbook copy, (2) preserve existing Shopify handles/status while updating matching SKUs when a Shopify export exists, (3) create first-upload new-product CSVs when no Shopify export exists yet, and (4) emit review and summary files for unresolved joins or retry imports.
---

# Poco Shopify Products Csv Builder

Run the bundled script to produce a cargo workbook copy with `Clothing Fit`, a Shopify import CSV, a review CSV, and a summary JSON. For first-upload catalogs with no existing Shopify export yet, build a fresh import CSV from the merchandising workbook plus ERP data and use a sample Shopify import header as the template.

## Inputs

- English cargo workbook `.xlsx` in either supported Poco layout:
  - newer layout: sheet `All`, header row 4
  - older 2024 layout: workbook like `2024SS-EN`, header row 1
- ERP inventory workbook `.xlsx` containing at least:
  - `款式编码`
  - `商品编码`
  - `颜色`
  - `规格`
  - `图片`
- Existing Shopify export `.csv` used as the update base when products already exist in Shopify.
- If there is no existing Shopify export because the catalog has never been uploaded:
  - use a Shopify sample import CSV as the header template
  - generate new handles
  - default product `Status` to `draft`
- Seasonal workspace with optional `模特/` folders for extra `Clothing Fit` hints.
- ERP note:
  - some ERP `.xlsx` exports store headers and text as `inlineStr` and may have broken worksheet dimensions when opened with `openpyxl`
  - prefer XML-level parsing that handles `inlineStr`

## Run

Use defaults when the files keep their current names:

```bash
python3 scripts/build_shopify_products.py
```

Pass explicit paths when needed:

```bash
python3 scripts/build_shopify_products.py \
  --cargo "/abs/path/Poco Blush - 2025 SS Collection - EN - All.xlsx" \
  --erp "/abs/path/商品资料_20260309183508_146437075_1.xlsx" \
  --existing "/abs/path/Shopify已上品.csv" \
  --cargo-out "/abs/path/Poco Blush - 2025 SS Collection - EN - All.with-clothing-fit.xlsx" \
  --out "/abs/path/shopify_products_25ss.csv" \
  --review-out "/abs/path/shopify_products_25ss_review.csv" \
  --summary-out "/abs/path/shopify_products_25ss_summary.json"
```

## Workflow

1. Auto-detect the cargo sheet/header layout and normalize older 2024 column names into the script's canonical field names.
2. Infer the custom `Clothing Fit` string from cargo copy, fabric text, product text, and matching `模特/` folder names.
3. Write a new cargo workbook copy with an appended `Clothing Fit` column.
4. Use the existing Shopify export as the truth source for `Handle`, `Status`, `Published`, and current variant structure.
5. Update rows where `ERP 商品编码 == Shopify Variant SKU`.
6. Create new products or missing variants for ERP-only SKUs when they map cleanly to cargo `Art- Nr.` rows.
7. Use the ERP workbook `图片` column as the primary `Image Src` source.
8. Clear image metadata when `Image Src` is blank so Shopify does not reject the CSV with `Missing image source data`.
9. Write unresolved joins to the review CSV and aggregate counts in the summary JSON.
10. When there is no Shopify export, generate a first-upload CSV from the merch workbook and ERP instead of attempting an update merge.

## Outputs

- Cargo copy with `Clothing Fit`, default:
  - `Poco Blush - 2025 SS Collection - EN - All.with-clothing-fit.xlsx`
- Shopify import CSV:
  - `shopify_products_25ss.csv`
- Review CSV for unresolved mappings:
  - `shopify_products_25ss_review.csv`
- Summary JSON with counts:
  - `shopify_products_25ss_summary.json`

## Behavior

- Preserve the source cargo workbook.
- Preserve existing Shopify product handles and publish state.
- When no Shopify export exists, generate new handles and keep all products as `draft`.
- Add the custom metafield column:
  - `Clothing Fit (product.metafields.custom.clothing_fit)`
- Keep `Clothing Fit` as one single-line string in the controlled `Key: Value; Key: Value` format embedded in the script.
- Auto-detect older 2024 EN cargo workbooks and map headers such as `Product name`, `Color`, `Fabric composition`, and `Design Details`.
- For non-apparel products such as socks, hosiery, hats, bags, and similar accessories, set `Product Category` to `Apparel & Accessories > Clothing Accessories`.
- Populate `Image Src` from ERP `图片`; if no image exists, clear `Image Position` and `Image Alt Text` for that row.
- If ERP `款式编码` looks like a set-level code or otherwise mismatches the product sheet, resolve products by longest `商品编码` prefix match against known product model codes before falling back to `款式编码`.
- Re-run the script after manual review updates; it overwrites the generated outputs with fresh data.
- Use pure Python standard library XML handling for `.xlsx` files. Do not add a dependency on `openpyxl` unless the environment changes and the user asks for it.

## Review Loop

When `shopify_products_25ss_review.csv` contains unresolved rows:

1. Fix the upstream source data or decide on a manual mapping strategy.
2. Re-run `python3 scripts/build_shopify_products.py`.
3. Check that the review row count drops and that the summary JSON reflects the new totals.

## Shopify Import Notes

- If Shopify reports `Missing image source data`, inspect rows where `Image Src` is blank but `Image Position` or `Image Alt Text` is populated. The script now clears those fields automatically.
- If Shopify reports `Owner subtype does not match the metafield definition's constraints`, prepare a retry CSV that clears Shopify standard metafield columns for the failed product blocks.
- If the same error appears with `Value require that you select a metaobject`, clear all Shopify standard product metafield columns such as `product.metafields.shopify.*`, `product.metafields.mm-google-shopping.*`, and `product.metafields.shopify--discovery--*` for the failed product blocks and retry only those handles.
- If Shopify reports `The variant ... already exists`, prepare a retry CSV scoped only to the failed handles:
  - keep one visible variant per option combination
  - usually drop `D`-suffix duplicates when the non-`D` SKU is present
  - for bags/accessories that would otherwise create repeated `Default Title`, convert to explicit size-like option values (`L`, `M`, `S`) when needed
- If Shopify reports `Price can't be blank`, backfill the failed rows from cargo MSRP before retrying.
- If Shopify rejects a non-apparel category such as socks/hosiery, retry those rows with `Product Category` set to `Apparel & Accessories > Clothing Accessories`.
- If only non-apparel accessory handles still fail after clearing standard metafields, prepare a narrow retry CSV for just those failed handles, set `Product Category` to `Apparel & Accessories > Clothing Accessories`, and clear all remaining product metafield values for those rows before retrying.
- Keep retry CSVs narrow: include only the failed product blocks instead of re-importing the full catalog.

## Resource

- `scripts/build_shopify_products.py`: end-to-end generator for the cargo copy, Shopify CSV, review CSV, and summary JSON.
