"""複数の Excel/CSV をまとめて集計し、書式・グラフ付きの Excel に出力する。"""
from __future__ import annotations

import logging
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .errors import UserError
from .organize import short as organize_short

log = logging.getLogger("office_auto")

HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(bold=True, color="FFFFFF")
TOTAL_FILL = PatternFill("solid", fgColor="DDEBF7")
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

INTERNAL = ["date", "store", "product", "quantity", "unit_price"]


def find_files(folder: Path, patterns: str) -> list[Path]:
    if not folder.is_dir():
        raise UserError(f"集計する入力フォルダが見つかりません: {folder}")
    files: set[Path] = set()
    for pat in (p.strip() for p in patterns.split(",") if p.strip()):
        files.update(p for p in folder.glob(pat) if p.is_file() and not p.name.startswith(("~$", ".")))
    if not files:
        raise UserError(f"{folder} に対象のファイル({patterns})がありません。")
    return sorted(files)


def read_file(path: Path) -> pd.DataFrame:
    try:
        if path.suffix.lower() == ".csv":
            for enc in ("utf-8-sig", "cp932"):
                try:
                    return pd.read_csv(path, encoding=enc)
                except UnicodeDecodeError:
                    continue
            raise UserError(f"{path.name}: 文字コードを判別できません(UTF-8 か Shift_JIS にしてください)。")
        return pd.read_excel(path)
    except UserError:
        raise
    except Exception as e:  # 壊れたファイル・他アプリで開いているファイルなど
        raise UserError(f"{path.name} を読み込めませんでした: {e}") from e


def load_all(files: list[Path], columns: dict[str, str]) -> pd.DataFrame:
    rename = {columns[k]: k for k in INTERNAL}
    frames = []
    for f in files:
        df = read_file(f)
        missing = [name for name in rename if name not in df.columns]
        if missing:
            raise UserError(
                f"{f.name} に必要な列がありません: {', '.join(missing)}\n"
                f"  ファイルにある列: {', '.join(map(str, df.columns))}"
            )
        df = df[list(rename)].rename(columns=rename)
        df["source"] = f.name
        frames.append(df)
        log.info("読み込み: %s(%d 行)", f.name, len(df))
    data = pd.concat(frames, ignore_index=True)
    return clean(data)


def clean(data: pd.DataFrame) -> pd.DataFrame:
    data["date"] = pd.to_datetime(data["date"], errors="coerce")
    data["quantity"] = pd.to_numeric(data["quantity"], errors="coerce")
    data["unit_price"] = pd.to_numeric(data["unit_price"], errors="coerce")
    bad = data[["date", "quantity", "unit_price", "store", "product"]].isna().any(axis=1)
    if bad.any():
        for idx, row in data[bad].iterrows():
            log.warning("除外(欠損・形式エラー): %s の %s 行目付近", row["source"], idx)
        data = data[~bad]
    dup = data.duplicated(subset=["date", "store", "product", "quantity", "unit_price", "source"], keep=False)
    if dup.any():  # 同じ内容の行は実際の別売上のこともあるので、消さずに知らせるだけ
        log.warning("同じ内容の行が %d 行あります(消さずに集計に含めます)。二重取り込みでないか確認してください。", int(dup.sum()))
    data = data.copy()
    if data.empty:
        raise UserError("集計できる行がありません。列の中身(日付・数値)を確認してください。")
    data["amount"] = data["quantity"] * data["unit_price"]
    data["month"] = data["date"].dt.strftime("%Y-%m")
    return data.sort_values(["date", "store"]).reset_index(drop=True)


def summarize(data: pd.DataFrame) -> dict[str, pd.DataFrame]:
    monthly = data.pivot_table(index="month", columns="store", values="amount", aggfunc="sum", fill_value=0)
    monthly["合計"] = monthly.sum(axis=1)
    monthly = monthly.reset_index().rename(columns={"month": "月"})
    product = (
        data.groupby("product")
        .agg(数量=("quantity", "sum"), 売上=("amount", "sum"))
        .sort_values("売上", ascending=False)
        .reset_index()
        .rename(columns={"product": "商品"})
    )
    product["構成比"] = product["売上"] / product["売上"].sum()
    detail = data[["date", "store", "product", "quantity", "unit_price", "amount", "source"]].copy()
    detail.columns = ["日付", "店舗", "商品", "数量", "単価", "金額", "元ファイル"]
    detail["日付"] = detail["日付"].dt.date
    return {"月別集計": monthly, "商品別": product, "明細": detail}


def _style_table(ws, money_cols: list[int], pct_cols: list[int] = (), int_cols: list[int] = ()):
    for c in ws[1]:
        c.fill, c.font, c.border = HEADER_FILL, HEADER_FONT, BORDER
        c.alignment = Alignment(horizontal="center", vertical="center")
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.border = BORDER
            if c.column in money_cols:
                c.number_format = '#,##0"円"'
            elif c.column in pct_cols:
                c.number_format = "0.0%"
            elif c.column in int_cols:
                c.number_format = "#,##0"
    for col in ws.columns:
        width = max(len(str(c.value)) if c.value is not None else 0 for c in col)
        # 全角は幅 2 として概算
        wide = max(sum(2 if ord(ch) > 255 else 1 for ch in str(c.value or "")) for c in col)
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(max(wide, width) + 4, 40)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def write_excel(sheets: dict[str, pd.DataFrame], output: Path) -> None:
    output.parent.mkdir(parents=True, exist_ok=True)
    try:
        with pd.ExcelWriter(output, engine="openpyxl") as xw:
            for name, df in sheets.items():
                df.to_excel(xw, sheet_name=name, index=False)
    except PermissionError as e:
        raise UserError(f"{output} に書き込めません。Excel で開いている場合は閉じてください。") from e

    wb = load_workbook(output)
    m = wb["月別集計"]
    n_cols = m.max_column
    last = m.max_row
    m.append(["合計"] + [f"=SUM({get_column_letter(c)}2:{get_column_letter(c)}{last})" for c in range(2, n_cols + 1)])
    for c in m[m.max_row]:
        c.fill, c.font, c.border = TOTAL_FILL, Font(bold=True), BORDER
        if c.column > 1:
            c.number_format = '#,##0"円"'
    _style_table(m, money_cols=list(range(2, n_cols + 1)))
    m.auto_filter.ref = f"A1:{get_column_letter(n_cols)}{last}"
    for c in range(2, n_cols + 1):
        m.column_dimensions[get_column_letter(c)].width = 16

    # 店舗別の積み上げ縦棒 + 合計の推移
    bar = BarChart()
    bar.type, bar.grouping, bar.overlap = "col", "stacked", 100
    bar.title, bar.y_axis.title, bar.x_axis.title = "月別売上(店舗別)", "売上(円)", "月"
    bar.add_data(Reference(m, min_col=2, max_col=n_cols - 1, min_row=1, max_row=last), titles_from_data=True)
    bar.set_categories(Reference(m, min_col=1, min_row=2, max_row=last))
    bar.height, bar.width = 9, 18
    bar.x_axis.delete = bar.y_axis.delete = False
    m.add_chart(bar, f"A{last + 4}")

    line = LineChart()
    line.title, line.y_axis.title = "月別売上合計の推移", "売上(円)"
    line.add_data(Reference(m, min_col=n_cols, min_row=1, max_row=last), titles_from_data=True)
    line.set_categories(Reference(m, min_col=1, min_row=2, max_row=last))
    line.series[0].smooth = False
    line.height, line.width = 9, 14
    line.x_axis.delete = line.y_axis.delete = False
    m.add_chart(line, f"J{last + 4}")

    p = wb["商品別"]
    _style_table(p, money_cols=[3], pct_cols=[4], int_cols=[2])
    pie_bar = BarChart()
    pie_bar.type, pie_bar.title, pie_bar.legend = "bar", "商品別売上", None
    pie_bar.add_data(Reference(p, min_col=3, min_row=1, max_row=p.max_row), titles_from_data=True)
    pie_bar.set_categories(Reference(p, min_col=1, min_row=2, max_row=p.max_row))
    pie_bar.x_axis.delete = pie_bar.y_axis.delete = False
    pie_bar.height, pie_bar.width = 9, 16
    p.add_chart(pie_bar, "G2")

    d = wb["明細"]
    _style_table(d, money_cols=[5, 6], int_cols=[4])
    for ws in wb.worksheets:  # 印刷・PDF 化したとき横 1 ページに収める
        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
    wb.save(output)


def run(input_dir: Path, patterns: str, columns: dict[str, str], output: Path, dry_run: bool) -> pd.DataFrame:
    for k in INTERNAL:
        if k not in columns:
            raise UserError(f"設定ファイルの [aggregate.columns] に「{k}」がありません。")
    files = find_files(input_dir, patterns)
    data = load_all(files, columns)
    sheets = summarize(data)
    total = int(data["amount"].sum())
    log.info("集計対象: %d ファイル / %d 行 / 売上合計 %s 円", len(files), len(data), f"{total:,}")
    if dry_run:
        log.info("[ドライラン] 書き出し予定: %s", organize_short(output))
    else:
        write_excel(sheets, output)
        log.info("書き出し: %s", organize_short(output))
    return data
