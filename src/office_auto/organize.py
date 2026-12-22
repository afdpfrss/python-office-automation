"""フォルダ内のファイルを、日付・種類で振り分ける。"""
from __future__ import annotations

import logging
import re
import shutil
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path

from .errors import UserError

log = logging.getLogger("office_auto")

_NAME_DATE = re.compile(r"(20\d{2})[-_.]?(0[1-9]|1[0-2])[-_.]?(0[1-9]|[12]\d|3[01])")


@dataclass
class Action:
    src: Path
    dst: Path | None  # None = スキップ
    note: str = ""


def short(p: Path) -> str:
    try:
        return str(p.relative_to(Path.cwd()))
    except ValueError:
        return str(p)


def classify(path: Path, types: dict[str, list[str]]) -> str:
    ext = path.suffix.lower()
    for label, exts in types.items():
        if ext in [e.lower() for e in exts]:
            return label
    return "その他"


def file_month(path: Path, date_source: str) -> str:
    if date_source == "name":
        m = _NAME_DATE.search(path.stem)
        if m:
            return f"{m.group(1)}-{m.group(2)}"
        log.warning("ファイル名に日付がないため更新日時を使います: %s", path.name)
    return datetime.fromtimestamp(path.stat().st_mtime).strftime("%Y-%m")


def _unique(dst: Path, reserved: set[Path]) -> Path:
    if not dst.exists() and dst not in reserved:
        return dst
    n = 1
    while True:
        cand = dst.with_name(f"{dst.stem}_{n}{dst.suffix}")
        if not cand.exists() and cand not in reserved:
            return cand
        n += 1


def plan(source: Path, dest: Path, by: str, date_source: str, types: dict, on_conflict: str) -> list[Action]:
    if not source.is_dir():
        raise UserError(f"整理するフォルダが見つかりません: {source}")
    if by not in ("date_type", "type", "date"):
        raise UserError(f"by の値が正しくありません(date_type / type / date のどれか): {by}")
    if on_conflict not in ("rename", "skip"):
        raise UserError(f"on_conflict の値が正しくありません(rename / skip のどちらか): {on_conflict}")
    actions: list[Action] = []
    reserved: set[Path] = set()
    for f in sorted(p for p in source.iterdir() if p.is_file() and not p.name.startswith(".")):
        parts: list[str] = []
        if by in ("date_type", "date"):
            parts.append(file_month(f, date_source))
        if by in ("date_type", "type"):
            parts.append(classify(f, types))
        dst = dest.joinpath(*parts, f.name)
        if dst.exists() or dst in reserved:
            if on_conflict == "skip":
                actions.append(Action(f, None, "同名のファイルがあるためスキップ"))
                continue
            dst = _unique(dst, reserved)
        reserved.add(dst)
        actions.append(Action(f, dst))
    return actions


def execute(actions: list[Action], move: bool, dry_run: bool) -> tuple[int, int]:
    done = skipped = 0
    for a in actions:
        if a.dst is None:
            log.info("スキップ: %s(%s)", a.src.name, a.note)
            skipped += 1
            continue
        verb = "移動" if move else "コピー"
        if dry_run:
            log.info("[ドライラン] %s: %s -> %s", verb, a.src.name, short(a.dst))
        else:
            a.dst.parent.mkdir(parents=True, exist_ok=True)
            (shutil.move if move else shutil.copy2)(a.src, a.dst)
            log.info("%s: %s -> %s", verb, a.src.name, short(a.dst))
        done += 1
    return done, skipped
