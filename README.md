# E-commerce order and inventory reconciliation

**Can we ship this order? Can we afford to match a competitor’s price?** This Python workflow checks paid orders against warehouse stock and calculates the supplier discount needed to protect a target margin. It produces a filterable Excel workbook without changing store records.

[Download the sample workbook](sample/review.xlsx?raw=true) · [Order export](sample/orders.csv) · [Inventory response](sample/inventory.json)

![Excel summary showing five held lines and the next steps for each exception](sample/preview.png)

## One SKU, two decisions

**Fulfillment.** A100 lists eight units, but the warehouse has five. Line 001 reserves four. Line 002 requests three, so it is two units short. The Exceptions sheet shows the balance at the moment of allocation and the next step.

**Pricing.** At a selling price of $21.00, a 10% fee takes $2.10 and a 20% target margin requires $4.20. That leaves $14.70 for unit costs. With a current cost of $16.00, the buyer can negotiate **$1.30 off per unit** or review a new selling price of **$22.86**. The pricing alert applies to future sales and does not stop the first paid line.

## What the example catches

The synthetic batch has **13 lines**. Five are ready, five need investigation and three have already shipped, been cancelled or been returned.

| Case | Decision | Reason |
|---|---|---|
| A100, lines 001 and 002 | Hold 002 | Four of five units went to the first line. The next order needs three. |
| B200, repeated line 003 | Hold both copies | The source system must resolve the duplicate before either copy consumes stock. |
| X900, line 007 | Check SKU | The warehouse feed has no matching record. |
| C300, line 009 | Hold | The listing shows one unit but the warehouse has none. |

## Run locally

From the project root in a fresh Python 3.12 environment:

```sh
python -m pip install -r requirements.txt
python reconcile.py
```

Open **review.xlsx**. Start with Summary, investigate held lines in Exceptions, trace decisions in Orders and filter Inventory by stock_action or price_action. Positive gaps indicate that the listing exceeds available stock before allocation. Prices are integer cents in one currency. A successful run replaces the output file. Choose a different filename with `--output daily.xlsx`.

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

## Performance check

Run `python benchmark.py` to generate 50,000 paid lines across 1,000 SKUs. Each SKU has 45 units for 50 one-unit requests. The script checks that 5,000 lines are held and all balances finish at zero.

| Stage | One local run |
|---|---:|
| Validation, allocation and pricing | 0.083 s |
| Excel export | 2.243 s |

Measured on macOS arm64 with Python 3.12.16, pandas 2.2.3 and XlsxWriter 3.2.9. Inputs start in memory. Timings exclude network and input preparation. Excel export took most of the time in this run.

## Tests

```sh
python -m pip install openpyxl
python -m unittest -v
```

Tests cover allocation, invalid data, API failures, cent rounding and workbook contents, including preservation of leading zeros and formula-like text.
