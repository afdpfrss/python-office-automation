import pytest

from office_auto import organize
from office_auto.errors import UserError

TYPES = {"書類": [".pdf"], "表計算": [".xlsx"], "画像": [".png"], "その他": []}


def test_classify():
    from pathlib import Path
    assert organize.classify(Path("a.PDF"), TYPES) == "書類"
    assert organize.classify(Path("a.zip"), TYPES) == "その他"


def test_plan_date_type(inbox, tmp_path):
    acts = organize.plan(inbox, tmp_path / "out", "date_type", "mtime", TYPES, "rename")
    dsts = {a.src.name: a.dst.relative_to(tmp_path / "out").as_posix() for a in acts}
    assert dsts["a.pdf"] == "2026-03/書類/a.pdf"
    assert dsts["c.png"] == "2026-04/画像/c.png"
    assert dsts["d.zip"] == "2026-04/その他/d.zip"


def test_date_from_filename(inbox, tmp_path):
    acts = organize.plan(inbox, tmp_path / "out", "date", "name", TYPES, "rename")
    d = {a.src.name: a.dst.parent.name for a in acts}
    assert d["請求書_2026-05-09.pdf"] == "2026-05"


def test_dry_run_changes_nothing(inbox, tmp_path):
    out = tmp_path / "out"
    acts = organize.plan(inbox, out, "type", "mtime", TYPES, "rename")
    done, _ = organize.execute(acts, move=False, dry_run=True)
    assert done == 5 and not out.exists()


def test_copy_and_move(inbox, tmp_path):
    out = tmp_path / "out"
    organize.execute(organize.plan(inbox, out, "type", "mtime", TYPES, "rename"), move=False, dry_run=False)
    assert (out / "書類" / "a.pdf").exists() and (inbox / "a.pdf").exists()
    out2 = tmp_path / "out2"
    organize.execute(organize.plan(inbox, out2, "type", "mtime", TYPES, "rename"), move=True, dry_run=False)
    assert (out2 / "書類" / "a.pdf").exists() and not (inbox / "a.pdf").exists()


def test_conflict_rename_and_skip(inbox, tmp_path):
    out = tmp_path / "out"
    organize.execute(organize.plan(inbox, out, "type", "mtime", TYPES, "rename"), False, False)
    acts = organize.plan(inbox, out, "type", "mtime", TYPES, "rename")
    assert any(a.dst.name == "a_1.pdf" for a in acts)
    acts = organize.plan(inbox, out, "type", "mtime", TYPES, "skip")
    assert all(a.dst is None for a in acts)


def test_errors(tmp_path, inbox):
    with pytest.raises(UserError):
        organize.plan(tmp_path / "none", tmp_path, "type", "mtime", TYPES, "rename")
    with pytest.raises(UserError):
        organize.plan(inbox, tmp_path, "bad", "mtime", TYPES, "rename")
