# office-auto — Python 事務作業の自動化ツール

フォルダ整理・Excel/CSV の集計・PDF 帳票の作成を、コマンド1つで行う Python 製の CLI ツールです。
(個人制作のポートフォリオです。サンプルデータはすべて**架空**です)

![ターミナルでの実行結果](docs/images/terminal.png)

| 集計結果の Excel(書式・合計行・グラフ付き) | PDF 帳票(1ページ目) |
|---|---|
| ![Excel](docs/images/excel-summary.png) | ![PDF](docs/images/pdf-report.png) |

## こんな業務・ご依頼に

- **毎月の売上ファイルの集計**: 店舗ごとにバラバラの Excel / CSV(Shift_JIS 含む)を1つにまとめ、月別・商品別に集計して Excel に出したい
- **ダウンロードフォルダ・共有フォルダの整理**: 請求書・見積書・画像が混ざったフォルダを「年月/種類」に自動で振り分けたい
- **毎回同じ形式の帳票作り**: 集計結果から、そのまま提出できる PDF のレポートを作りたい

## アピールする技術

| 技術 | この作品での使いどころ |
|---|---|
| Python 3.12 | 型ヒント、`tomllib`、`pathlib`、dataclass を使った読みやすい構成 |
| pandas | 複数ファイルの結合、欠損・形式エラー行の除外、ピボット集計 |
| openpyxl | ヘッダー色・罫線・桁区切り・列幅・先頭行固定・フィルター・合計行(Excel 数式)・棒グラフと折れ線グラフ |
| reportlab | 日本語 PDF の帳票(表・棒グラフ・サマリー文)。日本語フォントは reportlab 組み込みで、別途の用意が不要 |
| CLI 設計 | argparse のサブコマンド、`--dry-run`(確認だけ)、ログのファイル出力、終了コード |
| 設定ファイル(TOML) | 振り分けルール・入力列名・出力先を、コードを触らずに変更できる |
| エラー対応 | 列の不足・文字コード・開いたままのファイルなどを、日本語で原因と対処つきで表示 |
| pytest / GitHub Actions | 17 件のテストと、push 時に自動実行する CI |

## 機能一覧

- `organize` … ファイルを「年月/種類」「種類」「年月」で振り分け(コピー or 移動)。日付は更新日時、またはファイル名の日付(`2026-01-15`、`20260115`)から取得。同名ファイルは連番を付けるかスキップ
- `aggregate` … 複数の Excel/CSV を結合し、月別×店舗別・商品別・明細の3シートを持つ Excel を出力。不正な行は警告を出して除外
- `report` … 集計 Excel から A4 の PDF 帳票(サマリー文・月別グラフ・月別表・商品別表)を作成
- `all` … `aggregate` → `report` を続けて実行
- 共通: `-n/--dry-run`、`-v/--verbose`、`--log-file`、`-c/--config`

## 使い方

必要なもの: Python 3.12 以上と [uv](https://docs.astral.sh/uv/)(venv + pip でも動きます)

```bash
uv sync                                   # 依存のインストール
uv run python scripts/make_samples.py     # 架空のサンプルデータを作る(samples/ は同梱済み)

uv run office-auto -n organize            # まず確認だけ(ファイルは動かさない)
uv run office-auto organize               # 実行 → out/organized/ に振り分け
uv run office-auto aggregate              # 集計 → out/sales_summary.xlsx
uv run office-auto report                 # 帳票 → out/sales_report.pdf
uv run office-auto all                    # aggregate + report
```

自分のデータで使うときは、`config.toml` の `source` / `input` / 列名(`[aggregate.columns]`)を書き換えるだけです。

## 構成

```
src/office_auto/
  cli.py        サブコマンド・ログ設定・エラーの終了コード(利用者のミスは 2、想定外は 1)
  config.py     TOML の読み込み(相対パスは設定ファイル基準)
  organize.py   振り分け(plan → execute の2段階。dry-run は plan だけ表示)
  aggregate.py  読み込み → 整形 → 集計 → Excel 書き出し
  report.py     集計 Excel → PDF
  errors.py     UserError(日本語で説明するエラー)
config.toml     設定例
samples/        架空のサンプルデータ(売上の Excel/CSV、整理用のダミーファイル)
tests/          pytest
```

設計の要点: 「何をするか決める処理」と「実際にファイルを触る処理」を分け、ドライランで安全に確かめられるようにしています。
同じ内容の行は実際の別売上のこともあるため、自動では消さず、警告で知らせるだけにしています。

## テスト

```bash
uv run pytest -q     # 17 passed
```

振り分け(日付・種類・衝突・ドライラン・移動)、集計(金額・書式・グラフ・列不足・不正行)、帳票(PDF の生成)、CLI(終了コード・設定ミス)を確認しています。
画像は、実際に動かした結果を LibreOffice・pdftoppm・ブラウザで画像化したものです。

## 制作について

個人制作です。設計・実装に Claude Code(AI)を活用しています。
ライセンスは閲覧のみ・無断利用禁止(`LICENSE` を参照)です。
同様の自動化(ファイル整理・集計・データ変換・帳票作成)のご依頼は、クラウドワークス / ランサーズ / ココナラの Suno12 までご連絡ください。
