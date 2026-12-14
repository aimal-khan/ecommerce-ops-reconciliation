# E-commerce order and inventory reconciliation

Which paid orders can ship, and which listings need attention? This Python job compares an order export with a stock and price snapshot. It creates a filterable Excel workbook for an operator to review before fulfillment. It never changes a store or sends an order.

[Download the sample workbook](sample/review.xlsx?raw=true) · [Order export](sample/orders.csv) · [Inventory response](sample/inventory.json)

## What the example catches

The synthetic batch has **13 lines**. Five are ready, five need investigation and three have already shipped, been cancelled or been returned.

| Case | Decision | Reason |
|---|---|---|
| A100, lines 001 and 002 | Hold 002 | Four of five units went to the first line. The next order needs three. |
| B200, repeated line 003 | Hold both copies | The source system must resolve the duplicate before either copy consumes stock. |
| X900, line 007 | Check SKU | The warehouse feed has no matching record. |
| C300, line 009 | Hold | The listing shows one unit but the warehouse has none. |

Two listings have stock discrepancies and three fall below the pricing floor. These are separate checks. For example, A100 costs 1,600 cents. At a 10% fee and a target margin of 20% of sales, the lowest acceptable price is 2,286 cents. The listed price is 2,100 cents. Review the supplier cost or selling price before the next sale.

## Run locally

From the project root in a fresh Python 3.12 environment:

```sh
python -m pip install -r requirements.txt
python reconcile.py
```

Open **review.xlsx**. Start with Summary, investigate held lines in Exceptions, trace decisions in Orders and filter Inventory by stock_gap or action. Positive gaps indicate that the listing exceeds available stock before allocation. Prices are integer cents in one currency. A successful run replaces the output file. Choose a different filename with `--output daily.xlsx`.

## Try the HTTP import

Serve the sample directory locally in one terminal. Run the second command from another terminal in the project root.

```sh
python -m http.server 8765 --bind 127.0.0.1 --directory sample
python reconcile.py --inventory http://127.0.0.1:8765/inventory.json --output http-review.xlsx
```

The importer uses Requests with timeouts and HTTP status checks. Supply a trusted JSON endpoint with the same array structure or a local JSON file. This demo uses a mock feed. It does not connect to a live seller account.

## Rules and limits

- Pass a CSV with `--orders`. Use a unique line_id per order line, a case-sensitive sku, positive whole units and a status of paid, shipped, cancelled or returned. Use one current record per line. Duplicate IDs take precedence over status.
- The snapshot must contain one row per SKU with nonnegative whole numbers for available, listed, cost_cents and price_cents. Supply available stock before this batch. Returns require inspection and never add stock automatically.
- Allocate complete lines in file order. A held line reserves nothing. Later smaller lines can still ship. There is no whole-order grouping or persistent reservation across runs.
- Price floor = cost / (1 − fee rate − target margin), rounded up to a cent. Include shipping and other fixed unit costs in cost_cents. Rates are illustrative. Pricing alerts do not block paid orders.
- The input files are synthetic. Counts illustrate the rules and are not business results.

## Tests

```sh
python -m pip install openpyxl
python -m unittest -v
```

Tests cover allocation, invalid data, API failures, cent rounding and workbook contents, including preservation of leading zeros and formula-like text.
