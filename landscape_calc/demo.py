"""合成的範例資料，給測試和展示用。

全部是虛構的：人名、地址、段名、地號、面積、公告現值、建號都和任何真實案件無關。
假身分證刻意讓檢查碼「錯誤」，保證不會剛好是某個真人的號碼（tests 會檢查）。
"""
from __future__ import annotations

from decimal import Decimal
from fractions import Fraction
from pathlib import Path

from .models import Building, Encumbrance, Land, Owner, Project, Share

SEC = "範例段"
CITY, DISTRICT = "範例市", "範例區"

_LETTER_CODES = {c: v for c, v in zip("ABCDEFGHJKLMNPQRSTUVXYWZIO", range(10, 36))}


def id_checksum_ok(id_no: str) -> bool:
    """中華民國身分證檢查碼是否正確。"""
    if len(id_no) != 10 or id_no[0] not in _LETTER_CODES or not id_no[1:].isdigit():
        return False
    code = _LETTER_CODES[id_no[0]]
    digits = [code // 10, code % 10] + [int(c) for c in id_no[1:]]
    weights = [1, 9, 8, 7, 6, 5, 4, 3, 2, 1, 1]
    return sum(d * w for d, w in zip(digits, weights)) % 10 == 0


def fake_id(n: int) -> str:
    """產生檢查碼一定錯誤的假身分證。"""
    body = f"{'ABEFH'[n % 5]}{1 + n % 2}{(n * 7919 + 1234) % 10**7:07d}"
    for last in range(10):
        if not id_checksum_ok(body + str(last)):
            return body + str(last)
    raise AssertionError("unreachable")


def _o(name: str, n: int, addr: str) -> Owner:
    return Owner(name, fake_id(n), f"{CITY}{DISTRICT}範例里{addr}")


def demo_project() -> Project:
    p = Project(city=CITY, district=DISTRICT)
    p.lands = [
        Land(SEC, "12", Decimal("61.38"), "住宅區", 156000),
        Land(SEC, "13", Decimal("97.24"), "住宅區", 156000),
        Land(SEC, "14", Decimal("128.55"), "住宅區", 156000),
        Land(SEC, "15", Decimal("40.16"), "住宅區", 156000),
        Land(SEC, "15-1", Decimal("6.92"), "道路用地", 78000),
    ]
    wang = _o("王大明", 1, "2鄰範例路8巷3號二樓")
    zhang1 = _o("張小華", 2, "2鄰範例路8巷3號三樓")
    zhang2 = _o("張美玲", 3, "2鄰範例路8巷3號四樓")
    heirs = [_o(n, 10 + i, f"5鄰範例街21號{f}樓")
             for i, (n, f) in enumerate([("徐一郎", "三"), ("徐二郎", "五"), ("徐三郎", "二"),
                                         ("徐四郎", "三"), ("徐五郎", "五")])]
    chen1 = _o("陳志明", 20, "7鄰範例路30巷6號二樓")
    lin1 = _o("林淑芬", 21, "7鄰範例路30巷6號")
    chen2 = _o("陳建宏", 22, "7鄰範例路30巷6號三樓")
    lin2 = _o("林俊傑", 23, "7鄰範例路30巷6號四樓")
    chen3 = _o("陳怡君", 24, "7鄰範例路30巷7號")
    chen4 = _o("陳家豪", 25, "1鄰範例大道55號三樓")
    wang2, wu, li = (_o("王文雄", 30, "9鄰範例路二段18號"), _o("吳雅婷", 31, "7鄰範例路30巷8號三樓"),
                     _o("李宗翰", 32, "7鄰範例路30巷8號"))
    chen5 = _o("陳美惠", 33, "7鄰範例路30巷8號二樓")
    wu2 = _o("吳承恩", 34, "7鄰範例路30巷8號三樓")
    chen6 = _o("陳柏宇", 35, "7鄰範例路30巷***")
    chen7 = _o("陳靜宜", 36, "7鄰範例路30巷8號五樓")
    city = Owner(CITY, "", "")

    def S(par, n, d, owners, joint=False):
        return Share(SEC, par, Fraction(n, d), owners, joint, display_den=d)

    p.shares = [
        S("12", 1, 4, heirs, joint=True),
        S("12", 1, 4, [wang]), S("12", 1, 4, [zhang1]), S("12", 1, 4, [zhang2]),
        S("13", 4, 40, [chen4]), S("13", 1, 10, [lin1]),
        S("13", 1, 5, [chen1]), S("13", 1, 5, [chen2]), S("13", 1, 5, [lin2]), S("13", 1, 5, [chen3]),
        S("14", 1, 10, [wang2, wu, li], joint=True),
        S("14", 1, 5, [chen5]), S("14", 1, 5, [wu2]), S("14", 3, 10, [chen6]), S("14", 1, 5, [chen7]),
        S("15", 1, 2, [wang]), S("15", 1, 2, [lin1]),
        S("15-1", 1, 1, [city]),
    ]
    p.encumbrances = [
        Encumbrance(SEC, "12", zhang1, "抵押權", _o("張志遠", 40, ""), 3_000_000),
        Encumbrance(SEC, "14", wu2, "最高限額抵押權", Owner("範例商業銀行", "12345678"), 1_800_000),
    ]

    def B(no, addr, owner, par):
        return Building(no, f"{CITY}{DISTRICT}範例路{addr}", owner, [(SEC, par)])

    p.buildings = [
        B("1001", "30巷6號三樓", chen4, "13"), B("1002", "30巷6號", lin1, "13"),
        B("1003", "30巷6號二樓", chen1, "13"), B("1004", "30巷6號三樓", chen2, "13"),
        B("1005", "30巷6號四樓", lin2, "13"), B("1006", "30巷7號", chen3, "13"),
        B("1011", "30巷8號二樓", chen5, "14"), B("1012", "30巷8號三樓", wu2, "14"),
        B("1013", "30巷***", chen6, "14"), B("1014", "30巷8號五樓", chen7, "14"),
        B("1015", "二段18號", wang2, "14"),
        B("1016", "30巷8號四樓", _o("黃國華", 50, ""), "14"),  # 有建物、沒有土地持分
    ]
    return p


def write_demo(out_dir: str | Path) -> list[Path]:
    from .importer import load_records, make_import_template
    from .summary import export_summary_xlsx

    out = Path(out_dir)
    blank = make_import_template(out / "標準匯入範本_空白.xlsx")
    filled = make_import_template(out / "標準匯入範本_範例資料.xlsx", demo_project())
    project, issues = load_records(filled)   # 走一次完整流程：範本 → 讀取 → 總表
    summary = export_summary_xlsx(project, out / "個案總表_範例.xlsx", issues)
    return [blank, filled, summary]
