# Excel Product Synchronization

A reusable CLI that updates an existing product catalogue using a farmer delivery workbook:

- Overwrite Sale Price and MRP.
- Add Delivered Quantity to existing stock.
- Report unmatched, ambiguous and invalid records separately.
- Keep original input files unchanged.

## Install and run

Requires **Node.js 22+** and npm. Run from the project folder:

```bash
npm ci --ignore-scripts
npm run sync -- --products "./XL/Product Details XL.xls" --farmer "./XL/Farmer Extract XL.xls" --output "./output-review"
```

Replace the input paths to process other XLS or XLSX workbooks. The tool detects the actual format, recognizes common column headers and supports header overrides through `--config`.

## Where is the output?

**`--output` chooses the destination.** Relative paths start from the folder where the command is run.

- **Submitted results:** `output/updated_products.xlsx` and the reports beside it.
- **Fresh run using the command above:** `output-review/updated_products.xlsx` and its reports.

Use a new or empty destination for each run. Existing deliverables are never overwritten. No additional nested output folder is created automatically.

For validation and matching without saving an updated catalogue:

```bash
npm run sync -- --products "./XL/Product Details XL.xls" --farmer "./XL/Farmer Extract XL.xls" --output "./output-preview" --dry-run
npm run sync -- --help
```

## Matching and update logic

1. **Validate the data:** find the relevant headers and check names, prices and delivered quantities. Empty rows are skipped.
2. **Try shared identifiers:** prioritize SKU, barcode or product ID when available. The supplied farmer file has none.
3. **Normalize names:** handle case, spaces, punctuation, Unicode, unit abbreviations, slash-separated alternatives and supported descriptive phrases such as `Natural` or `For Curry`.
4. **Compare names:** try exact normalized names, reordered words, then spelling similarity using character and token comparisons.
5. **Check attributes:** validate package size, units, variants, brand and category wherever available. Update only a unique, sufficiently confident candidate.
6. **Apply and verify:** change only the approved price and stock cells, then reopen the output and check unrelated values and formulas.

For these inputs, catalogue `price` comes from farmer `Sale Price`, `mrp_price` comes from `MRP`, and `stock` increases by `Delivered Qnty`. Original product names remain unchanged.

**Different package sizes are separate products.** A Yellow Capsicum 250g delivery updates only the 250g row. The 500g row keeps its own prices and stock. Equivalent units such as 0.25kg and 250g are recognized; prices for other sizes are never calculated automatically.

Stock adds **Delivered Quantity**, not Ordered Quantity or Count of Pack. The supplied Yellow Capsicum therefore adds **2**, even though its calculated pack count is 8.

## Edge cases

| Case | Handling |
|---|---|
| Spelling or word-order differences | Normalize and compare, then check confidence and attributes |
| Wrong package size or uncertain variant | Withhold for manual review |
| Multiple plausible matches | **AMBIGUOUS**; do not update |
| No suitable product | **UNMATCHED**; do not add a catalogue row |
| Missing required values, invalid numbers, negative values or MRP below Sale Price | **INVALID**; do not update |
| Explicit zero values | Accept when other checks pass; blanks never become zero |
| Numbers stored as text | Parse valid decimal numbers and correctly grouped thousands separators |
| Conflicting prices for the same target | Withhold the whole group |
| Multiple deliveries to one target without distinct delivery line IDs | Withhold to prevent double-counting |
| Repeated delivery line ID | Invalidate every occurrence |
| Distinct delivery line IDs with agreeing prices | Apply each delivery once and add quantities |
| Invalid catalogue stock or formulas in target update cells | Block the update |

A piece-based product can match a weight-based package only with explicit evidence: its package weight range must have the same midpoint as the farmer package and be within ±10%. This allows Papaya's `950–1050 gm` one-piece package to match 1kg. It does **not** assume every piece equals 1kg.

Defaults: **0.92** automatic confidence, **0.65** review threshold and **0.08** minimum margin over the next eligible candidate. Configure them with `--threshold`, `--review-threshold` and `--margin`. These are conservative heuristics, not statistical guarantees.

## Output files

| File | Contents |
|---|---|
| `updated_products.xlsx` | Updated catalogue; omitted in dry-run mode |
| `unmatched_products.xlsx` | Products with no suitable match |
| `ambiguous_matches.xlsx` | Candidate products, scores and review reasons |
| `invalid_records.xlsx` | Invalid farmer records and separate existing catalogue issues |
| `update_report.xlsx` | Source/target references, matching strategy and before/after values |
| `summary.json` | Counts, warnings, thresholds, hashes and verification results |

## Results from the supplied files

Both `.xls` files actually contain XLSX workbooks. The catalogue has **814 products** on `Products`; the farmer extract has **9 records** on `Product Orders`.

**4 matched, 1 ambiguous, 4 unmatched, 0 invalid farmer records.**

| Product | Sale Price | MRP | New stock |
|---|---:|---:|---|
| Palak | 29 | 30 | 990 + 45 = **1035** |
| Yellow Capsicum 250g | 55 | 55 | 0 + 2 = **2** |
| Raw Banana | 21 | 25 | 1 + 4 = **5** |
| Papaya | 55 | 55 | 3 + 5 = **8** |

Rose Apple requires review: the requested 250g size is absent. Cauliflower, Lettuce Green, Mint Leaves and Beetroot Ooty remain unmatched. Three existing catalogue issues are reported separately.

Verification checked **11,439 cells**; only seven values changed. Both original file hashes remain unchanged. No fuzzy update was needed for this extract; fuzzy matching is tested with synthetic cases.

## Tools and structure

Built with **Node.js, strict TypeScript, SheetJS, Commander, Zod and Vitest**. SheetJS's official 0.20.2 distribution is vendored in `vendor/` with integrity provenance. `fflate` patches approved XLSX cells while retaining other workbook archive contents.

```text
src/        Matching, validation, updates, workbook I/O and reports
scripts/    Inspection and verification utilities
tests/      Unit and integration tests
XL/         Original supplied inputs
output/     Submitted updated catalogue and reports
analysis/   Inspection and verification evidence
vendor/     Official SheetJS distribution
```

## Checks and limitations

```bash
npm run typecheck
npm test
npm run build
npm run verify
```

**85 automated tests passed**, covering matching, package sizes, validation, duplicates, stock calculations, preservation, dry runs, true XLS conversion and the supplied files. `npm run verify` checks `output/`; `npm run verify -- ./output-review` checks a fresh run of the supplied files with default thresholds.

- Reprocessing deliveries against an already-updated catalogue can double-count stock; there is no persistent delivery ledger.
- Existing filters and hidden rows are preserved. Clear filters or unhide rows to view everything; hidden products are still processed.
- XLSX updates preserve contents outside approved cells. Binary XLS is converted automatically, but unsupported legacy formatting or metadata may be lost; a warning is emitted.
- Formulas are preserved, not recalculated. Farmer formulas use cached values. Unsupported layouts and uncertain matches may require configuration or manual review.
