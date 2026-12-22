from __future__ import annotations

import tomllib
from pathlib import Path

from .errors import UserError


def load_config(path: Path) -> dict:
    """TOML 設定を読み込む。相対パスは設定ファイルの場所を基準にする。"""
    if not path.exists():
        raise UserError(f"設定ファイルが見つかりません: {path}")
    try:
        with path.open("rb") as f:
            cfg = tomllib.load(f)
    except tomllib.TOMLDecodeError as e:
        raise UserError(f"設定ファイルの書き方に誤りがあります: {path}({e})") from e
    cfg["_base"] = path.resolve().parent
    return cfg


def section(cfg: dict, name: str) -> dict:
    sec = cfg.get(name)
    if not isinstance(sec, dict):
        raise UserError(f"設定ファイルに [{name}] の項目がありません。")
    return sec


def resolve(cfg: dict, value: str | Path) -> Path:
    p = Path(value)
    return p if p.is_absolute() else cfg["_base"] / p


def require(sec: dict, key: str, section_name: str):
    if key not in sec:
        raise UserError(f"設定ファイルの [{section_name}] に「{key}」がありません。")
    return sec[key]
