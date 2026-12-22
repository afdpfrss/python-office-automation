import os
from datetime import datetime

import pandas as pd
import pytest

COLS = {"date": "日付", "store": "店舗", "product": "商品", "quantity": "数量", "unit_price": "単価"}


@pytest.fixture
def sales_dir(tmp_path):
    d = tmp_path / "sales"
    d.mkdir()
    pd.DataFrame({"日付": ["2026-01-05", "2026-01-20", "2026-02-03"], "店舗": ["A", "A", "A"],
                  "商品": ["x", "y", "x"], "数量": [1, 2, 3], "単価": [100, 200, 100]}).to_excel(d / "a.xlsx", index=False)
    pd.DataFrame({"日付": ["2026-01-07", "2026-02-10"], "店舗": ["B", "B"], "商品": ["x", "y"],
                  "数量": [4, 1], "単価": [100, 200]}).to_csv(d / "b.csv", index=False, encoding="cp932")
    return d


@pytest.fixture
def inbox(tmp_path):
    d = tmp_path / "inbox"
    d.mkdir()
    for name, ymd in [("a.pdf", "2026-03-01"), ("b.xlsx", "2026-03-15"), ("c.png", "2026-04-02"),
                      ("d.zip", "2026-04-02"), ("請求書_2026-05-09.pdf", "2026-01-01")]:
        (d / name).write_bytes(b"x")
        t = datetime.fromisoformat(ymd).timestamp()
        os.utime(d / name, (t, t))
    return d
