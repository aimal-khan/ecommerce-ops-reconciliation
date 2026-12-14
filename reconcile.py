"""Review a batch of order lines against one inventory snapshot."""
import argparse
import json
import os
from pathlib import Path
from tempfile import NamedTemporaryFile

import pandas as pd
import requests


def load_inventory(source):
    if source.startswith(("https://", "http://")):
        response = requests.get(source, timeout=(3, 10))
        response.raise_for_status()
        data = response.json()
    else:
        data = json.loads(Path(source).read_text(encoding="utf-8"))
    if not isinstance(data, list) or not all(isinstance(row, dict) for row in data):
        raise ValueError("Expected a JSON array of inventory records")
    return pd.DataFrame(data)


def validate(df, keys, numbers):
    if df.empty or not set(keys + numbers) <= set(df.columns):
        raise ValueError(f"Expected rows with {keys + numbers}")
    for col in keys:
        if not df[col].map(lambda v: isinstance(v, str) and bool(v.strip())).all():
            raise ValueError(f"Missing or non-text {col}")
        df[col] = df[col].str.strip()
    for col in numbers:
        if not df[col].astype(str).str.fullmatch(r"[0-9]{1,9}").all():
            raise ValueError(f"Expected nonnegative integers up to nine digits in {col}")
        df[col] = df[col].astype("int64")


def reconcile(orders, stock):
    orders, stock = orders.copy(), stock.copy()
    validate(orders, ["line_id", "sku", "status"], ["units"])
    validate(stock, ["sku"], ["available", "listed", "cost_cents", "price_cents"])
    if stock.sku.duplicated().any() or (orders.units == 0).any():
        raise ValueError("Require unique inventory SKUs and positive order units")
    orders["status"] = orders.status.str.lower()
    if not orders.status.isin(["paid", "cancelled", "returned", "shipped"]).all():
        raise ValueError("Unrecognized order status")

    remaining = stock.set_index("sku").available.to_dict()
    duplicates = set(orders.loc[orders.line_id.duplicated(), "line_id"])
    decisions = []
    for row in orders.itertuples():
        if row.line_id in duplicates:
            result = "Review duplicate"
        elif row.status != "paid":
            result = "Skip"
        elif row.sku not in remaining:
            result = "Unknown SKU"
        elif row.units > remaining[row.sku]:
            result = "Short stock"
        else:
            remaining[row.sku] -= row.units
            result = "Ready"
        decisions.append(result)
    orders["decision"] = decisions
    stock["after_allocation"] = stock.sku.map(remaining)
    stock["stock_gap"] = stock.listed - stock.available
    # Round up to the next cent to preserve a 20% margin after a 10% sales fee.
    stock["floor_cents"] = (stock.cost_cents * 100 + 69) // 70
    stock["action"] = "Keep"
    stock.loc[stock.price_cents < stock.floor_cents, "action"] = "Review price"
    holds = orders.loc[~orders.decision.isin(["Ready", "Skip"])]
    return {"Exceptions": holds, "Orders": orders, "Inventory": stock}


def export(tables, path):
    if path.suffix.lower() != ".xlsx":
        raise ValueError("Output must be an .xlsx file")
    options = {"strings_to_formulas": False, "strings_to_urls": False}
    with NamedTemporaryFile(dir=path.parent, suffix=".xlsx", delete=False) as tmp:
        temp = Path(tmp.name)
    try:
        with pd.ExcelWriter(temp, engine="xlsxwriter", engine_kwargs={"options": options}) as writer:
            book = writer.book
            title = book.add_format(dict(bold=True, font_size=15, font_color="white", bg_color="#153047", valign="vcenter"))
            label = book.add_format(dict(bold=True, font_color="white", bg_color="#086D70"))
            flag = book.add_format(dict(bg_color="#FFE8C2", font_color="#843A08"))
            orders, stock = tables["Orders"], tables["Inventory"]
            metrics = [
                ("Order lines", len(orders)), ("Ready to fulfill", int((orders.decision == "Ready").sum())),
                ("Held for review", len(tables["Exceptions"])), ("Skipped", int((orders.decision == "Skip").sum())),
                ("Stock discrepancies", int((stock.stock_gap != 0).sum())),
                ("Prices below floor", int((stock.action == "Review price").sum()))]
            summary = book.add_worksheet("Summary")
            summary.set_column("A:A", 31)
            summary.set_column("B:B", 48)
            summary.merge_range("A1:B1", "Order and inventory review", title)
            summary.set_row(0, 32)
            for i, (name, count) in enumerate(metrics, 2):
                summary.write(i, 0, name, label)
                summary.write(i, 1, count)
            summary.write("A11", "Price rule", label)
            summary.write("B11", "10% fee and 20% target margin. Prices in cents.")
            summary.write("A12", "Stock gap", label)
            summary.write("B12", "Listed minus available before allocation.")
            for name, frame in tables.items():
                frame.to_excel(writer, sheet_name=name, index=False, header=False, startrow=1)
                sheet = writer.sheets[name]
                sheet.freeze_panes(1, 1)
                sheet.write_row(0, 0, frame.columns.tolist(), label)
                sheet.set_row(0, 24)
                sheet.set_column(0, len(frame.columns)-1, 21)
                if frame.empty:
                    continue
                sheet.autofilter(0, 0, len(frame), len(frame.columns)-1)
                for col, rule in [("stock_gap", dict(type="cell", criteria="!=", value=0)),
                                  ("action", dict(type="text", criteria="containing", value="Review"))]:
                    if col in frame:
                        j = frame.columns.get_loc(col)
                        sheet.conditional_format(1, j, len(frame), j, {**rule, "format": flag})
        os.replace(temp, path)
    finally:
        temp.unlink(missing_ok=True)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--orders", default="sample/orders.csv")
    parser.add_argument("--inventory", default="sample/inventory.json")
    parser.add_argument("--output", type=Path, default=Path("review.xlsx"))
    args = parser.parse_args()
    try:
        lines = pd.read_csv(args.orders, dtype=str, keep_default_na=False)
        result = reconcile(lines, load_inventory(args.inventory))
        export(result, args.output)
        print(f"{args.output}: {len(lines)} lines, {len(result['Exceptions'])} held")
    except (ValueError, OSError, requests.RequestException) as exc:
        parser.error(str(exc))
