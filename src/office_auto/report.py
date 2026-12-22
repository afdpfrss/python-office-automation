"""集計結果の Excel から PDF の帳票を作る。"""
from __future__ import annotations

import logging
from datetime import date
from pathlib import Path

import pandas as pd
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.cidfonts import UnicodeCIDFont
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle
from reportlab.graphics.charts.barcharts import VerticalBarChart
from reportlab.graphics.shapes import Drawing

from .errors import UserError
from .organize import short

log = logging.getLogger("office_auto")

FONT = "HeiseiKakuGo-W5"  # reportlab 組み込みの日本語フォント(ファイル不要)
pdfmetrics.registerFont(UnicodeCIDFont(FONT))
NAVY = colors.HexColor("#1F4E78")


def read_summary(path: Path) -> dict[str, pd.DataFrame]:
    if not path.exists():
        raise UserError(f"集計結果が見つかりません: {path}\n  先に `office-auto aggregate` を実行してください。")
    try:
        monthly = pd.read_excel(path, sheet_name="月別集計")
        product = pd.read_excel(path, sheet_name="商品別")
    except ValueError as e:
        raise UserError(f"{path.name} は aggregate が作った Excel ではありません({e})。") from e
    monthly = monthly[monthly["月"] != "合計"]
    return {"monthly": monthly, "product": product}


def yen(v) -> str:
    return f"{int(round(v)):,}円"


def build_pdf(summary: dict[str, pd.DataFrame], output: Path, title: str, author: str) -> None:
    monthly, product = summary["monthly"], summary["product"]
    output.parent.mkdir(parents=True, exist_ok=True)
    h1 = ParagraphStyle("h1", fontName=FONT, fontSize=20, leading=26, textColor=NAVY)
    h2 = ParagraphStyle("h2", fontName=FONT, fontSize=13, leading=18, textColor=NAVY, spaceBefore=12, spaceAfter=4)
    body = ParagraphStyle("body", fontName=FONT, fontSize=10, leading=15)

    total = monthly["合計"].sum()
    best_month = monthly.loc[monthly["合計"].idxmax()]
    top = product.iloc[0]
    story = [
        Paragraph(title, h1),
        Paragraph(f"{monthly['月'].iloc[0]} 〜 {monthly['月'].iloc[-1]}  /  作成日 {date.today():%Y-%m-%d}  /  {author}", body),
        Spacer(1, 8),
        Paragraph("サマリー", h2),
        Paragraph(
            f"期間合計の売上は <b>{yen(total)}</b> です。月別で最も多かったのは {best_month['月']}"
            f"({yen(best_month['合計'])})、商品別では「{top['商品']}」が {yen(top['売上'])}"
            f"(構成比 {top['構成比']:.1%})で最大です。",
            body,
        ),
    ]

    # 月別の棒グラフ
    d = Drawing(170 * mm, 55 * mm)
    ch = VerticalBarChart()
    ch.x, ch.y, ch.width, ch.height = 15 * mm, 8 * mm, 145 * mm, 42 * mm
    ch.data = [list(monthly["合計"] / 10000)]
    ch.categoryAxis.categoryNames = [m[2:] for m in monthly["月"]]
    ch.categoryAxis.labels.fontName = ch.valueAxis.labels.fontName = FONT
    ch.categoryAxis.labels.fontSize = ch.valueAxis.labels.fontSize = 7
    ch.bars[0].fillColor = NAVY
    ch.bars[0].strokeColor = None
    ch.valueAxis.valueMin = 0
    d.add(ch)
    story += [Paragraph("月別売上(万円)", h2), d]

    stores = [c for c in monthly.columns if c not in ("月", "合計")]
    rows = [["月", *stores, "合計"]] + [[r["月"], *[yen(r[s]) for s in stores], yen(r["合計"])] for _, r in monthly.iterrows()]
    rows.append(["合計", *[yen(monthly[s].sum()) for s in stores], yen(total)])
    story += [Paragraph("月別・店舗別の売上", h2), _table(rows, right_from=1, total_row=True)]

    prows = [["商品", "数量", "売上", "構成比"]] + [
        [r["商品"], f"{int(r['数量']):,}", yen(r["売上"]), f"{r['構成比']:.1%}"] for _, r in product.iterrows()
    ]
    story += [Paragraph("商品別の売上", h2), _table(prows, right_from=1)]

    def footer(canvas, doc):
        canvas.saveState()
        canvas.setFont(FONT, 8)
        canvas.setFillColor(colors.grey)
        canvas.drawRightString(A4[0] - 18 * mm, 10 * mm, f"{doc.page} ページ  ※架空のサンプルデータ")
        canvas.restoreState()

    try:
        SimpleDocTemplate(
            str(output), pagesize=A4, title=title, author=author,
            leftMargin=18 * mm, rightMargin=18 * mm, topMargin=18 * mm, bottomMargin=18 * mm,
        ).build(story, onFirstPage=footer, onLaterPages=footer)
    except PermissionError as e:
        raise UserError(f"{output} に書き込めません。PDF を開いている場合は閉じてください。") from e


def _table(rows: list[list[str]], right_from: int, total_row: bool = False) -> Table:
    t = Table(rows, repeatRows=1)
    style = [
        ("FONTNAME", (0, 0), (-1, -1), FONT),
        ("FONTSIZE", (0, 0), (-1, -1), 9),
        ("BACKGROUND", (0, 0), (-1, 0), NAVY),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("GRID", (0, 0), (-1, -1), 0.25, colors.HexColor("#BFBFBF")),
        ("ALIGN", (right_from, 0), (-1, -1), "RIGHT"),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F3F8FC")]),
        ("TOPPADDING", (0, 0), (-1, -1), 3),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
    ]
    if total_row:
        style += [("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#DDEBF7"))]
    t.setStyle(TableStyle(style))
    return t


def run(input_xlsx: Path, output: Path, title: str, author: str, dry_run: bool) -> None:
    summary = read_summary(input_xlsx)
    log.info("読み込み: %s(%d か月分)", short(input_xlsx), len(summary["monthly"]))
    if dry_run:
        log.info("[ドライラン] 書き出し予定: %s", short(output))
        return
    build_pdf(summary, output, title, author)
    log.info("書き出し: %s", short(output))
