"""架空のサンプルデータを作る(乱数の種を固定しているので毎回同じ)。

    uv run python scripts/make_samples.py
"""
import os
import random
from datetime import date, datetime, timedelta
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parent.parent
random.seed(42)

PRODUCTS = {"ドリップコーヒー豆 200g": 980, "紅茶ティーバッグ 20個": 720, "手ぬぐい(桜柄)": 1480,
            "マグカップ": 1800, "焼き菓子セット": 2200, "ギフト缶": 3200}

sales = ROOT / "samples" / "sales"
sales.mkdir(parents=True, exist_ok=True)
for store, kind in [("駅前店", "xlsx"), ("港町店", "xlsx"), ("オンライン店", "csv")]:
    rows, seen = [], set()
    d = date(2026, 7, 1)
    while d <= date(2026, 12, 15):
        for _ in range(random.randint(0, 3)):
            p = random.choice(list(PRODUCTS))
            q = random.randint(1, 6)
            if (d, p, q) in seen:
                continue
            seen.add((d, p, q))
            rows.append({"日付": d.isoformat(), "店舗": store, "商品": p,
                         "数量": q, "単価": PRODUCTS[p]})
        d += timedelta(days=1)
    df = pd.DataFrame(rows)
    path = sales / f"売上_{store}.{kind}"
    if kind == "xlsx":
        df.to_excel(path, index=False)
    else:
        df.to_csv(path, index=False, encoding="cp932")  # 実務でよくある Shift_JIS

inbox = ROOT / "samples" / "inbox"
inbox.mkdir(parents=True, exist_ok=True)
files = {
    "請求書_2026-10-05.pdf": "2026-10-05", "見積書_20261112.pdf": "2026-11-12", "議事録_2026-11-20.docx": "2026-11-20",
    "売上メモ_2026-09-30.csv": "2026-09-30", "在庫表_20261001.xlsx": "2026-10-01", "店頭ポップ.png": "2026-11-03",
    "商品写真_01.jpg": "2026-11-03", "商品写真_02.jpg": "2026-12-02", "メモ.txt": "2026-12-10", "backup.zip": "2026-08-15",
}
for name, ymd in files.items():
    f = inbox / name
    f.write_bytes(b"sample")  # 中身はダミー(架空)
    t = datetime.fromisoformat(ymd).timestamp()
    os.utime(f, (t, t))
(inbox / "請求書_2026-10-05(コピー).pdf").write_bytes(b"sample")
print("samples/ を作成しました")
