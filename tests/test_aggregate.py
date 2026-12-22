import pandas as pd
import pytest
from openpyxl import load_workbook

from office_auto import aggregate
from office_auto.errors import UserError

from conftest import COLS


def test_aggregate_values_and_formats(sales_dir, tmp_path):
    out = tmp_path / "o" / "s.xlsx"
    aggregate.run(sales_dir, "*.xlsx,*.csv", COLS, out, dry_run=False)
    m = pd.read_excel(out, sheet_name="月別集計")
    m = m[m["月"] != "合計"].set_index("月")
    assert m.loc["2026-01", "A"] == 100 + 400 and m.loc["2026-01", "B"] == 400
    assert m.loc["2026-02", "合計"] == 300 + 200
    wb = load_workbook(out)
    ws = wb["月別集計"]
    assert ws.freeze_panes == "A2" and len(ws._charts) == 2
    assert ws["B2"].number_format == '#,##0"円"'
    assert ws.cell(ws.max_row, 1).value == "合計"
    assert set(wb.sheetnames) == {"月別集計", "商品別", "明細"}


def test_dry_run_writes_nothing(sales_dir, tmp_path):
    out = tmp_path / "s.xlsx"
    aggregate.run(sales_dir, "*.xlsx,*.csv", COLS, out, dry_run=True)
    assert not out.exists()


def test_missing_column_message(tmp_path):
    d = tmp_path / "in"
    d.mkdir()
    pd.DataFrame({"日付": ["2026-01-01"], "店舗": ["A"]}).to_csv(d / "bad.csv", index=False)
    with pytest.raises(UserError, match="必要な列がありません"):
        aggregate.run(d, "*.csv", COLS, tmp_path / "o.xlsx", False)


def test_no_files_and_no_folder(tmp_path):
    (tmp_path / "e").mkdir()
    with pytest.raises(UserError, match="対象のファイル"):
        aggregate.run(tmp_path / "e", "*.csv", COLS, tmp_path / "o.xlsx", False)
    with pytest.raises(UserError, match="見つかりません"):
        aggregate.run(tmp_path / "zz", "*.csv", COLS, tmp_path / "o.xlsx", False)


def test_bad_rows_are_dropped_duplicates_kept(tmp_path):
    d = tmp_path / "in"
    d.mkdir()
    pd.DataFrame({"日付": ["2026-01-01", "2026-01-01", "xx", "2026-01-02"], "店舗": ["A"] * 4,
                  "商品": ["x"] * 4, "数量": [1, 1, 1, "abc"], "単価": [100] * 4}).to_csv(d / "a.csv", index=False)
    data = aggregate.load_all([d / "a.csv"], COLS)
    assert len(data) == 2  # 不正な 2 行を除外、同一内容の 2 行は残す
