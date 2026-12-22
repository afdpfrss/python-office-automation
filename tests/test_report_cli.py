import pandas as pd
import pytest

from office_auto import report
from office_auto.cli import main
from office_auto.errors import UserError


def make_cfg(tmp_path, sales_dir, inbox):
    cfg = tmp_path / "config.toml"
    cfg.write_text(f'''
[organize]
source = "{inbox.as_posix()}"
dest = "out/org"
[organize.types]
"書類" = [".pdf"]
[aggregate]
input = "{sales_dir.as_posix()}"
output = "out/s.xlsx"
[aggregate.columns]
date = "日付"
store = "店舗"
product = "商品"
quantity = "数量"
unit_price = "単価"
[report]
input = "out/s.xlsx"
output = "out/r.pdf"
title = "テスト"
''', encoding="utf-8")
    return cfg


def test_full_flow_and_pdf(tmp_path, sales_dir, inbox):
    cfg = make_cfg(tmp_path, sales_dir, inbox)
    assert main(["-c", str(cfg), "all"]) == 0
    pdf = (tmp_path / "out" / "r.pdf").read_bytes()
    assert pdf.startswith(b"%PDF") and len(pdf) > 2000


def test_cli_organize_and_dry_run(tmp_path, sales_dir, inbox):
    cfg = make_cfg(tmp_path, sales_dir, inbox)
    assert main(["-c", str(cfg), "-n", "organize"]) == 0
    assert not (tmp_path / "out" / "org").exists()
    assert main(["-c", str(cfg), "organize"]) == 0
    assert any((tmp_path / "out" / "org").rglob("a.pdf"))


def test_report_without_aggregate(tmp_path, sales_dir, inbox):
    cfg = make_cfg(tmp_path, sales_dir, inbox)
    assert main(["-c", str(cfg), "report"]) == 2


def test_cli_errors_are_exit_2(tmp_path, capsys):
    assert main(["-c", str(tmp_path / "none.toml"), "organize"]) == 2
    bad = tmp_path / "bad.toml"
    bad.write_text("[organize\n", encoding="utf-8")
    assert main(["-c", str(bad), "organize"]) == 2
    empty = tmp_path / "e.toml"
    empty.write_text("x = 1\n", encoding="utf-8")
    assert main(["-c", str(empty), "aggregate"]) == 2


def test_report_rejects_foreign_xlsx(tmp_path):
    p = tmp_path / "x.xlsx"
    pd.DataFrame({"a": [1]}).to_excel(p, index=False)
    with pytest.raises(UserError):
        report.read_summary(p)
