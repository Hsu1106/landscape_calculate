"""命令列：

    python -m landscape_calc template 標準匯入範本.xlsx
    python -m landscape_calc summary 我的資料.xlsx 個案總表.xlsx [--mask] [--force] [--overwrite]
    python -m landscape_calc demo examples/
"""
from __future__ import annotations

import argparse
import sys
import zipfile
from pathlib import Path

from .importer import load_records, make_import_template
from .summary import export_summary_xlsx


def _check_output(out: str, overwrite: bool, inputs: tuple[str, ...] = ()) -> Path:
    path = Path(out)
    if path.suffix.lower() != ".xlsx":
        raise SystemExit(f"輸出檔要是 .xlsx：{out}")
    for i in inputs:
        if Path(i).resolve() == path.resolve():
            raise SystemExit("輸出檔和輸入檔是同一個，會把原始資料蓋掉。請換一個輸出檔名。")
    if path.exists() and not overwrite:
        raise SystemExit(f"{out} 已經存在。要覆蓋請加 --overwrite。")
    return path


def _save(fn, *args, **kwargs) -> Path:
    try:
        return fn(*args, **kwargs)
    except PermissionError:
        raise SystemExit("沒辦法寫入輸出檔：檔案可能正被 Excel 開著，請先關掉再試一次。")


def main(argv: list[str] | None = None) -> int:
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8")
        except (AttributeError, ValueError):
            pass

    ap = argparse.ArgumentParser(prog="landscape_calc")
    sub = ap.add_subparsers(dest="cmd", required=True)
    t = sub.add_parser("template", help="產生空白標準匯入 Excel")
    t.add_argument("out")
    t.add_argument("--overwrite", action="store_true", help="輸出檔已存在時覆蓋")
    s = sub.add_parser("summary", help="讀標準匯入 Excel，產生個案總表")
    s.add_argument("input")
    s.add_argument("out")
    s.add_argument("--mask", action="store_true", help="遮蔽自然人姓名和身分證（要給更多人看時用）")
    s.add_argument("--force", action="store_true", help="有「錯誤」也照樣產生")
    s.add_argument("--overwrite", action="store_true", help="輸出檔已存在時覆蓋")
    d = sub.add_parser("demo", help="用合成資料產生範例檔（範本 + 總表）")
    d.add_argument("out_dir")
    a = ap.parse_args(argv)

    if a.cmd == "template":
        out = _check_output(a.out, a.overwrite)
        print(f"已產生：{_save(make_import_template, out)}")
    elif a.cmd == "summary":
        out = _check_output(a.out, a.overwrite, (a.input,))
        try:
            project, issues = load_records(a.input)
        except FileNotFoundError:
            raise SystemExit(f"找不到檔案：{a.input}")
        except (zipfile.BadZipFile, KeyError, OSError) as e:
            raise SystemExit(f"讀不了 {a.input}，請確認是用 Excel 存成的 .xlsx 檔（{type(e).__name__}）")
        except Exception as e:  # 壞掉的 xlsx 內容
            raise SystemExit(f"讀 {a.input} 時出錯，檔案可能損壞：{type(e).__name__}: {e}")
        for i in issues:
            print(i)
        errors = [i for i in issues if i.level == "錯誤"]
        if errors and not a.force:
            print(f"有 {len(errors)} 個錯誤，先修正再產生總表（或加 --force）。", file=sys.stderr)
            return 1
        print(f"已產生：{_save(export_summary_xlsx, project, out, issues, mask=a.mask)}")
    elif a.cmd == "demo":
        from .demo import write_demo
        for p in _save(write_demo, a.out_dir):
            print(f"已產生：{p}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
