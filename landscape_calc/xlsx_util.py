"""寫 Excel 的共用函式：使用者資料一律當文字寫入。"""
from __future__ import annotations

from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE


def put(ws, row: int, col: int, value):
    """寫入儲存格：去掉 Excel 不接受的控制字元；字串一律當文字（開頭是 = 也不會變成公式）。"""
    if isinstance(value, str):
        value = ILLEGAL_CHARACTERS_RE.sub("", value)
    cell = ws.cell(row=row, column=col, value=value)
    if isinstance(value, str) and value.startswith("="):
        cell.data_type = "s"
    return cell


def append(ws, values: list) -> int:
    """像 ws.append，但每格都經過 put。回傳寫入的列號。"""
    row = ws.max_row + 1 if (ws.max_row > 1 or ws.cell(1, 1).value is not None) else 1
    for c, v in enumerate(values, start=1):
        if v is not None:
            put(ws, row, c, v)
    return row
