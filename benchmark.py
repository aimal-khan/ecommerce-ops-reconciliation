"""Time allocation and Excel export separately on a repeatable synthetic batch."""
from pathlib import Path
from tempfile import TemporaryDirectory
from time import perf_counter

import pandas as pd

from reconcile import export, reconcile


if __name__ == "__main__":
    skus = [f"S{i:04}" for i in range(1000)]
    inventory = pd.DataFrame(dict(sku=skus, available=45, listed=50,
                                  cost_cents=1600, price_cents=2100))
    orders = pd.DataFrame(dict(line_id=list(map(str, range(50000))), sku=skus * 50,
                               units=1, status="paid"))
    with TemporaryDirectory() as folder:
        start = perf_counter()
        tables = reconcile(orders, inventory)
        allocated = perf_counter()
        assert len(tables["Exceptions"]) == 5000
        assert tables["Inventory"].after_allocation.eq(0).all()
        export(tables, Path(folder) / "review.xlsx")
        print(f"50,000 lines | 1,000 SKUs | 5,000 held | allocation {allocated-start:.3f}s | Excel {perf_counter()-allocated:.3f}s")
