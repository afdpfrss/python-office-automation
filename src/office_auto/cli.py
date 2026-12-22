from __future__ import annotations

import argparse
import logging
import sys
from pathlib import Path

from . import __version__, aggregate, organize, report
from .config import load_config, require, resolve, section
from .errors import UserError

log = logging.getLogger("office_auto")


def setup_logging(verbose: bool, log_file: Path | None) -> None:
    handlers: list[logging.Handler] = [logging.StreamHandler(sys.stdout)]
    if log_file:
        log_file.parent.mkdir(parents=True, exist_ok=True)
        handlers.append(logging.FileHandler(log_file, encoding="utf-8"))
    logging.basicConfig(
        level=logging.DEBUG if verbose else logging.INFO,
        format="%(asctime)s %(levelname)-7s %(message)s",
        datefmt="%H:%M:%S",
        handlers=handlers,
        force=True,
    )


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(prog="office-auto", description="事務作業の自動化ツール(整理・集計・帳票)")
    p.add_argument("--version", action="version", version=f"office-auto {__version__}")
    p.add_argument("-c", "--config", type=Path, default=Path("config.toml"), help="設定ファイル(既定: config.toml)")
    p.add_argument("-n", "--dry-run", action="store_true", help="実際には変更せず、やることだけ表示する")
    p.add_argument("-v", "--verbose", action="store_true", help="詳しいログを出す")
    p.add_argument("--log-file", type=Path, help="ログをファイルにも書き出す")
    sub = p.add_subparsers(dest="command", required=True)
    sub.add_parser("organize", help="日付・種類でファイルを振り分ける")
    sub.add_parser("aggregate", help="複数の Excel/CSV を集計して Excel に出力する")
    sub.add_parser("report", help="集計結果から PDF の帳票を作る")
    sub.add_parser("all", help="aggregate → report をまとめて実行する")
    return p


def cmd_organize(cfg: dict, dry: bool) -> None:
    s = section(cfg, "organize")
    source, dest = resolve(cfg, require(s, "source", "organize")), resolve(cfg, require(s, "dest", "organize"))
    actions = organize.plan(
        source, dest, s.get("by", "date_type"), s.get("date_source", "mtime"),
        s.get("types", {}), s.get("on_conflict", "rename"),
    )
    if not actions:
        log.info("整理するファイルがありません: %s", source)
        return
    done, skipped = organize.execute(actions, bool(s.get("move", False)), dry)
    log.info("完了: %d 件%s、スキップ %d 件", done, "(ドライラン)" if dry else "", skipped)


def cmd_aggregate(cfg: dict, dry: bool) -> None:
    s = section(cfg, "aggregate")
    aggregate.run(
        resolve(cfg, require(s, "input", "aggregate")), s.get("pattern", "*.xlsx,*.csv"),
        require(s, "columns", "aggregate"), resolve(cfg, require(s, "output", "aggregate")), dry,
    )


def cmd_report(cfg: dict, dry: bool) -> None:
    s = section(cfg, "report")
    report.run(
        resolve(cfg, require(s, "input", "report")), resolve(cfg, require(s, "output", "report")),
        s.get("title", "集計レポート"), s.get("author", ""), dry,
    )


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    setup_logging(args.verbose, args.log_file)
    try:
        cfg = load_config(args.config)
        if args.command == "organize":
            cmd_organize(cfg, args.dry_run)
        elif args.command == "aggregate":
            cmd_aggregate(cfg, args.dry_run)
        elif args.command == "report":
            cmd_report(cfg, args.dry_run)
        else:
            cmd_aggregate(cfg, args.dry_run)
            if args.dry_run:
                log.info("[ドライラン] aggregate が未実行のため report は確認のみ省略します。")
            else:
                cmd_report(cfg, False)
    except UserError as e:
        log.error("%s", e)
        return 2
    except Exception:
        log.exception("想定外のエラーが起きました。--log-file を付けて再実行し、ログを共有してください。")
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
