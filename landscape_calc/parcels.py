"""地號的正規化、排序、範圍壓縮。"""
from __future__ import annotations

import re


def normalize_parcel(text: str | int | float) -> str:
    """各種寫法 → 總表寫法。

    "0955-0000" → "955"、"0291-0001" → "291-1"、"291之1" → "291-1"、42 → "42"
    """
    if isinstance(text, float) and text.is_integer():
        text = int(text)
    s = str(text).translate(str.maketrans("０１２３４５６７８９－", "0123456789-"))
    s = re.sub(r"\s", "", s).replace("之", "-").replace("地號", "")
    s = re.sub(r"^(\d+)\.0+$", r"\1", s)   # Excel 把 42 存成文字 "42.0"
    m = re.fullmatch(r"(\d+)(?:-(\d+))?", s)
    if not m:
        raise ValueError(f"看不懂的地號：{text!r}")
    main = int(m.group(1))
    sub = int(m.group(2)) if m.group(2) else 0
    if main == 0:
        raise ValueError(f"地號不能是 0：{text!r}")
    return f"{main}-{sub}" if sub else str(main)


def parcel_sort_key(parcel: str) -> tuple[int, int]:
    """'291-1' → (291, 1)，讓 9 排在 10 前面、291 排在 291-1 前面。"""
    main, _, sub = parcel.partition("-")
    return (int(main), int(sub or 0))


def compress_parcels(parcels: list[str]) -> str:
    """連續的地號壓成範圍：34,35,...,42,164 → "34~42+164"；289,290,291,291-1 → "289~291-1"。"""
    keys = sorted({parcel_sort_key(p) for p in parcels})
    if not keys:
        return ""

    def fmt(k: tuple[int, int]) -> str:
        return f"{k[0]}-{k[1]}" if k[1] else str(k[0])

    def follows(prev: tuple[int, int], cur: tuple[int, int]) -> bool:
        return cur == (prev[0] + 1, 0) or cur == (prev[0], prev[1] + 1)

    runs: list[list[tuple[int, int]]] = [[keys[0]]]
    for k in keys[1:]:
        if follows(runs[-1][-1], k):
            runs[-1].append(k)
        else:
            runs.append([k])
    return "+".join(fmt(r[0]) if len(r) == 1 else f"{fmt(r[0])}~{fmt(r[-1])}" for r in runs)
