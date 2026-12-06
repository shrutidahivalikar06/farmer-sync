# Farmer Extract → Product Excel Updater

Automatically updates a product catalogue (Excel) from a farmer delivery extract (Excel).

| Field | Rule |
|---|---|
| Sale Price (`price`) | Overwritten with farmer Sale Price |
| MRP (`mrp_price`) | Overwritten with farmer MRP |
| Stock (`stock`) | Existing stock **+** delivered stock (see "Stock rule") |
| Everything else | Untouched (verified automatically after every run) |

## Tools
Python 3.9+, `openpyxl` (edits the workbook in place, so formatting and other cells survive),
`rapidfuzz` (fuzzy text matching), `pytest` (tests). No paid API or internet needed.

## Approach
1. **Load & validate.** Detects the real file format (the supplied `.xls` files are actually `.xlsx`),
   finds the header row and maps columns by alias, so small header changes don't break it.
   Rows in Category `Not Used` are never match targets; blank rows are ignored.
2. **Match the product name (fuzzy).** Names are normalised (lower-case, noise words such as
   "Natural/Organic/Fresh" removed, plurals stemmed, synonyms applied). A catalogue name such as
   `Palak / Spinach - Natural` is split into aliases (`palak`, `spinach`). Scoring uses RapidFuzz
   token-sort/token-set, so it tolerates typos and word order. A category check stops a vegetable
   matching a non-produce item (e.g. beetroot vs. a beetroot *drink*).
3. **Match the variant.** One product has several pack sizes. The farmer's pack (0.25 kg) is converted
   to a base unit and compared with each variant's quantity/unit (250 gm). If the variant is only
   described by a weight range in its name (`950-1050 gm`), that is used as an "approximate" match
   and noted in the report.
4. **Decide.**
   * score >= 88 and a clear winner -> update
   * 68-88, a close runner-up, or no variant with that pack size -> **Needs Review** (nothing written)
   * < 68 -> **Unmatched** (additional product)
5. **Validate values.** Blank prices keep the existing value; negative/missing delivered quantity,
   Sale Price > MRP, non-whole pack counts, or `Count of Pack` disagreeing with Delivered / Pack Size
   -> Needs Review. Duplicate farmer lines for one product are merged (or reviewed if prices conflict).
6. **Write & verify.** Only price/MRP/stock cells of matched rows are written. The output is then
   compared cell-by-cell with the original; the run fails if anything else changed.

### Stock rule
The catalogue counts stock **per pack/variant**, while the farmer file gives kilograms plus a pack size.
Default `packs`: add `Delivered / Pack Size` (= the farmer's `Count of Pack`), e.g. 2 kg of 250 gm
packs -> +8. Use `--stock-mode delivered` to add the delivered quantity exactly as written.

## Run
```bash
pip install -r requirements.txt
python update_products.py --products input/Product_Details_XL.xlsx --farmer input/Farmer_Extract_XL.xlsx --out-dir output
python -m pytest -q          # run the tests
```
Options: `--stock-mode packs|delivered`, `--config my.json` (override thresholds, noise words,
synonyms, column aliases, excluded categories), `--product-sheet`, `--farmer-sheet`, `-v`.

## Outputs (in `--out-dir`)
* `<Product file>_Updated.xlsx` - updated catalogue (saved as `.xlsx`)
* `Update_Report.xlsx` - sheets: **Summary**, **Updated** (old -> new values), **Needs Review**,
  **Unmatched**, **Warnings**
* `run.log` - full run log

## Result on the supplied files
| Farmer product | Outcome |
|---|---|
| Palak, Yellow Capsicum (250 gm), Raw Banana, Papaya | Updated |
| Rose Apple | Needs review: farmer pack 250 gm, catalogue only has 500 gm and 1 kg |
| Cauliflower, Lettuce Green, Mint Leaves, Beetroot Ooty | Unmatched: not in catalogue |

## Assumptions & limitations
* Catalogue rows are identified by Excel row number, because `product_id` is not unique.
* Matching is name-based. Names with no lexical overlap (e.g. a local-language name) need an entry
  in `synonyms`. Uncertain matches are never auto-applied.
* openpyxl may drop Excel-only extensions (a warning is shown); cell values are verified unchanged.
* Possible extensions: LLM-assisted review of ambiguous matches, scheduled runs, creating the
  unmatched products automatically after approval.