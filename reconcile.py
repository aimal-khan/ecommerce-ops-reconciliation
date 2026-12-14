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
    decisions, balances = [], []
    orders = orders[["line_id", "sku", "units", "status"]].copy()
    stock = stock[["sku", "available", "listed", "cost_cents", "price_cents"]].copy()
    for row in orders.itertuples():
        balances.append(remaining.get(row.sku))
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
    orders["stock_before"] = pd.array(balances, dtype="Int64")
    orders["units_short"] = (orders.units - orders.stock_before).where(orders.decision == "Short stock")
    orders["next_step"] = orders.decision.map({
        "Ready": "Release for picking", "Skip": "No allocation",
        "Unknown SKU": "Verify SKU mapping", "Review duplicate": "Confirm line ID with source",
        "Short stock": "Check replenishment date"})
    stock["after_allocation"] = stock.sku.map(remaining)
    stock["stock_gap"] = stock.listed - stock.available
    # Round up to the next cent to preserve a 20% margin after a 10% sales fee.
    stock["floor_cents"] = (stock.cost_cents * 100 + 69) // 70
    stock["cost_cut_cents"] = (stock.cost_cents - stock.price_cents * 70 // 100).clip(lower=0)
    stock["stock_action"] = stock.stock_gap.map(
        lambda gap: "Reduce listing" if gap > 0 else "Verify surplus" if gap < 0 else "Matched")
    stock["price_action"] = "Keep"
    stock.loc[stock.price_cents < stock.floor_cents, "price_action"] = "Review price"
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
                ("Prices below floor", int((stock.price_action == "Review price").sum()))]
            summary = book.add_worksheet("Summary")
            summary.hide_gridlines(2)
            summary.set_column("A:A", 30)
            summary.set_column("B:B", 12)
            summary.set_column("C:C", 55)
            summary.set_landscape()
            summary.fit_to_pages(1, 1)
            summary.set_margins(.3, .3, .3, .3)
            summary.merge_range("A1:C1", "   Fulfillment   /   Order and inventory review", title)
            summary.set_row(0, 38)
            summary.write_row("A2", ["  Batch overview", "  Count", "  Review guide"], label)
            summary.set_row(1, 24)
            def band(color, bold=False):
                return book.add_format(dict(bg_color=color, font_color="#153047", bold=bold,
                                            valign="vcenter", indent=1, font_size=11))
            plain, stripe, attention = band("#F1F5F9"), band("#E1EDF1"), band("#FFE8C2", True)
            hints = ["Orders in file sequence", "Release reserved units for picking",
                     "See Exceptions for the next step", "Shipped, cancelled or returned",
                     "Compare listed and available units", "Check supplier costs or revise prices"]
            for i, (name, count) in enumerate(metrics, 2):
                fmt = stripe if i % 2 else plain
                summary.set_row(i, 26)
                summary.write(i, 0, name, fmt)
                summary.write(i, 1, count, attention if count and i in (4, 6, 7) else fmt)
                summary.write(i, 2, hints[i-2], fmt)
            summary.write_row("A10", ["  Held lines", "  Count", "  Next step"], label)
            summary.set_row(9, 24)
            for i, reason in enumerate(["Short stock", "Review duplicate", "Unknown SKU"], 10):
                subset = orders[orders.decision == reason]
                summary.set_row(i, 25)
                summary.write_row(i, 0, [reason, len(subset), subset.next_step.iloc[0] if len(subset) else "Clear"],
                                  stripe if i % 2 else plain)
            summary.merge_range("A15:C15", "  Pricing   /   10% sales fee   •   20% target margin   •   All amounts in cents", label)
            summary.set_row(14, 24)
            summary.merge_range("A16:C16", "Cost cut = unit cost reduction needed to keep the current selling price at target margin.", plain)
            summary.set_row(15, 26)
            for name, frame in tables.items():
                if len(frame) > 1048575:
                    raise ValueError("Batch exceeds Excel row limit")
                frame.to_excel(writer, sheet_name=name, index=False, header=False, startrow=1)
                sheet = writer.sheets[name]
                sheet.set_landscape()
                sheet.fit_to_pages(1, 0)
                sheet.repeat_rows(0)
                sheet.set_column(0, len(frame.columns)-1, 18)
                if "next_step" in frame:
                    sheet.set_column("H:H", 32)
                sheet.freeze_panes(1, 1)
                sheet.write_row(0, 0, frame.columns.tolist(), label)
                sheet.set_row(0, 24)

                if frame.empty:
                    continue
                sheet.autofilter(0, 0, len(frame), len(frame.columns)-1)
                for col, rule in [("units_short", dict(type="cell", criteria=">", value=0)),
                                  ("stock_gap", dict(type="cell", criteria="!=", value=0)),
                                  ("price_action", dict(type="text", criteria="containing", value="Review"))]:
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
