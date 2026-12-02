"""標準匯入 Excel：產生空白範本、讀進來、驗證。

不管資料原本來自謄本 PDF、別人的 Excel 還是紙本，最後都先整理成這份標準格式，
再由 load_records 讀成程式裡的資料結構。
"""
from __future__ import annotations

from collections import defaultdict
from decimal import Decimal, InvalidOperation
from fractions import Fraction
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

from .calc import check_share_sum, parse_share_raw
from .models import Building, Encumbrance, Issue, Land, Owner, Project, Share, Source
from .parcels import normalize_parcel
from .xlsx_util import append, put

# 每個分頁的欄位：(欄名, 必填, 說明)
SHEETS: dict[str, list[tuple[str, bool, str]]] = {
    "案件": [
        ("項目", True, ""),
        ("內容", False, ""),
    ],
    "土地": [
        ("段", True, "例：○○段"),
        ("地號", True, "例：42、291-1、0955-0000 都可以"),
        ("面積(㎡)", True, "土地標示部的面積"),
        ("使用分區", True, "例：住宅區"),
        ("公告現值(元/㎡)", True, "整數"),
        ("來源", False, "檔名、頁碼，方便回查"),
    ],
    "持分": [
        ("段", True, ""),
        ("地號", True, ""),
        ("所有權人", True, ""),
        ("統一編號", False, "遮蔽過的也可以，例：F120*****1"),
        ("地址", False, ""),
        ("權利範圍", True, "例：4分之1、40分之4、全部"),
        ("公同共有群組", False, "分別共有留空；公同共有的人填同一個代號（例：G1），權利範圍每人都填整個群組的持分"),
        ("來源", False, ""),
    ],
    "他項權利": [
        ("段", True, ""),
        ("地號", True, ""),
        ("設定義務人", True, "要和「持分」分頁的所有權人姓名一致"),
        ("義務人統一編號", False, ""),
        ("權利種類", True, "例：抵押權、最高限額抵押權"),
        ("權利人", True, "例：○○銀行"),
        ("權利人統一編號", False, ""),
        ("擔保債權總金額(元)", True, "整數，例：5000000"),
        ("共同擔保地號", False, "多筆用「、」分隔"),
        ("來源", False, ""),
    ],
    "建物": [
        ("建號", True, ""),
        ("建物門牌", False, ""),
        ("所有權人", False, ""),
        ("統一編號", False, ""),
        ("基地坐落段", True, ""),
        ("基地坐落地號", True, "多筆用「、」分隔"),
        ("樓地板面積(㎡)", False, ""),
        ("來源", False, ""),
    ],
}

CASE_FIELDS = [("縣市", "例：○○市"), ("鄉鎮市區", "例：○○區"), ("總表標題", "選填；留空會自動產生")]

HEADER_FILL = PatternFill("solid", fgColor="DDEBF7")
REQUIRED_FONT = Font(bold=True, color="C00000")
HEADER_FONT = Font(bold=True)


# ---------------------------------------------------------------- 產生範本

def make_import_template(path: str | Path, project: Project | None = None) -> Path:
    """產生標準匯入 Excel。給 project 就把資料填進去（產生範例用）。"""
    wb = Workbook()
    wb.remove(wb.active)
    _write_instructions(wb.create_sheet("說明"))

    for name, cols in SHEETS.items():
        ws = wb.create_sheet(name)
        for c, (col, required, note) in enumerate(cols, start=1):
            cell = ws.cell(row=1, column=c, value=col)
            cell.fill = HEADER_FILL
            cell.font = REQUIRED_FONT if required else HEADER_FONT
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            ws.column_dimensions[cell.column_letter].width = max(12, len(col) * 2.2 + 2)
        ws.freeze_panes = "A2"

    case = wb["案件"]
    for r, (field, note) in enumerate(CASE_FIELDS, start=2):
        case.cell(row=r, column=1, value=field)
        case.cell(row=r, column=3, value=note).font = Font(color="808080")
    case.column_dimensions["B"].width = 40

    if project:
        _fill_project(wb, project)
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    return path


def _write_instructions(ws) -> None:
    lines = [
        ("標準匯入 Excel 填寫說明", True),
        ("", False),
        ("1. 每個分頁第一列是欄名，請不要改欄名、不要插入空白列。紅色欄名是必填。", False),
        ("2. 「案件」分頁填縣市、鄉鎮市區，總表標題會自動產生。", False),
        ("3. 「土地」分頁一筆地號一列；「持分」分頁一位所有權人一列。", False),
        ("4. 公同共有（例如繼承未分割）：同一群組的人「公同共有群組」填同一個代號，", False),
        ("   權利範圍每人都填整個群組的持分（例：5 人公同共有 4分之1，5 列都填 4分之1）。", False),
        ("5. 權利範圍照謄本寫即可：4分之1、40分之4、全部、1/4 都可以；星號會自動去掉。", False),
        ("6. 「他項權利」分頁的設定義務人要和「持分」分頁的姓名、統一編號一致，才對得起來。", False),
        ("7. 「建物」分頁可先留空；有建物謄本後再補。", False),
        ("8. 「來源」欄填檔名、頁碼，之後檢核出問題才能回頭查。", False),
        ("", False),
        ("個資提醒：這份檔案填入真實資料後含有個資，不要上傳到 GitHub 或公開分享。", True),
    ]
    for r, (text, bold) in enumerate(lines, start=1):
        cell = ws.cell(row=r, column=1, value=text)
        if bold:
            cell.font = Font(bold=True, size=13 if r == 1 else 11, color="000000" if r == 1 else "C00000")
    ws.column_dimensions["A"].width = 100


def _fill_project(wb: Workbook, p: Project) -> None:
    case = wb["案件"]
    for r, (field, _) in enumerate(CASE_FIELDS, start=2):
        put(case, r, 2, {"縣市": p.city, "鄉鎮市區": p.district, "總表標題": p.title}[field] or None)

    for land in p.lands:
        append(wb["土地"], [land.section, land.parcel, float(land.area), land.zoning,
                         land.announced_value, str(land.source) or None])

    group_no = 0
    for s in p.shares:
        group = None
        if s.joint:
            group_no += 1
            group = f"G{group_no}"
        den = s.display_den or s.share.denominator
        text = f"{den}分之{int(s.share * den)}" if s.share != 1 else "全部"
        for o in s.owners:
            append(wb["持分"], [s.section, s.parcel, o.name, o.id_no or None, o.address or None,
                             text, group, str(s.source) or None])

    for e in p.encumbrances:
        append(wb["他項權利"], [e.section, e.parcel, e.obligor.name, e.obligor.id_no or None, e.right_type,
                            e.holder.name, e.holder.id_no or None, e.amount,
                            "、".join(e.joint_parcels) or None, str(e.source) or None])

    for b in p.buildings:
        append(wb["建物"], [b.building_no, b.address or None,
                         b.owner.name if b.owner else None, b.owner.id_no if b.owner else None,
                         "、".join(sec for sec, _ in b.site_parcels), "、".join(par for _, par in b.site_parcels),
                         float(b.floor_area) if b.floor_area is not None else None, str(b.source) or None])


# ---------------------------------------------------------------- 讀取

def _text(v) -> str:
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


MAX_NUMBER = Decimal("1e12")   # 面積、現值、金額的合理上限，超過多半是打錯
MAX_ROWS = 20000               # 每個分頁最多讀幾列
BLANK_STREAK_STOP = 500        # 連續這麼多空白列就當作資料結束（避免格式殘留讓程式跑很久）


def _decimal(v) -> Decimal:
    if isinstance(v, bool):
        raise ValueError(f"不是數字：{v!r}")
    s = _text(v).replace("*", "").replace("＊", "").replace(",", "").replace(" ", "")
    try:
        d = Decimal(s)
    except InvalidOperation:
        raise ValueError(f"不是數字：{v!r}")
    if not d.is_finite():
        raise ValueError(f"不是數字：{v!r}")
    if d <= 0:
        raise ValueError(f"必須大於 0：{v!r}")
    if d > MAX_NUMBER:
        raise ValueError(f"數字太大，請確認是否打錯：{v!r}")
    return d


def _int(v) -> int:
    d = _decimal(v)
    if d != d.to_integral_value():
        raise ValueError(f"必須是整數：{v!r}")
    return int(d)


def _split(v) -> list[str]:
    return [x.strip() for x in _text(v).replace(",", "、").replace("，", "、").split("、") if x.strip()]


def _rows(wb, sheet: str, issues: list[Issue]):
    """逐列讀，回傳 (列號, {欄名: 值})；欄名對不上就報錯。"""
    if sheet not in wb.sheetnames:
        if sheet != "建物" and sheet != "他項權利":
            issues.append(Issue("錯誤", sheet, None, "找不到這個分頁"))
        return
    ws = wb[sheet]
    header = [_text(v) for v in next(ws.iter_rows(min_row=1, max_row=1, values_only=True), ())]
    while header and header[-1] == "":
        header.pop()
    expected = [c for c, _, _ in SHEETS[sheet]]
    missing = [c for c in expected if c not in header]
    if missing:
        issues.append(Issue("錯誤", sheet, 1, f"缺少欄位：{'、'.join(missing)}"))
        return
    idx = {c: header.index(c) for c in expected}
    blanks = 0
    for r, row in enumerate(ws.iter_rows(min_row=2, max_col=max(len(header), 1), values_only=True), start=2):
        if all(v is None or _text(v) == "" for v in row):
            blanks += 1
            if blanks >= BLANK_STREAK_STOP:
                break
            continue
        blanks = 0
        if r > MAX_ROWS + 1:
            issues.append(Issue("錯誤", sheet, r, f"超過 {MAX_ROWS} 列，後面的資料沒有讀"))
            break
        rec = {c: (row[i] if i < len(row) else None) for c, i in idx.items()}
        for col, required, _ in SHEETS[sheet]:
            if required and _text(rec[col]) == "":
                issues.append(Issue("錯誤", sheet, r, f"「{col}」是必填"))
                rec = None
                break
        if rec is not None:
            yield r, rec


def load_records(path: str | Path) -> tuple[Project, list[Issue]]:
    """讀標準匯入 Excel → Project + 問題清單。有「錯誤」就不該拿去產總表。"""
    path = Path(path)
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        return _load(wb, path)
    finally:
        wb.close()   # read_only 模式會一直開著檔案，Windows 上不關就沒辦法覆蓋或刪除


def _load(wb, path: Path) -> tuple[Project, list[Issue]]:
    issues: list[Issue] = []
    p = Project()
    fname = path.name

    if "案件" in wb.sheetnames:
        for row in wb["案件"].iter_rows(min_row=2, values_only=True):
            if not row:
                continue
            key, val = _text(row[0]), _text(row[1] if len(row) > 1 else None)
            if key == "縣市":
                p.city = val
            elif key == "鄉鎮市區":
                p.district = val
            elif key == "總表標題":
                p.title = val

    # 土地
    seen: dict[tuple[str, str], int] = {}
    for r, rec in _rows(wb, "土地", issues):
        try:
            land = Land(section=_text(rec["段"]), parcel=normalize_parcel(rec["地號"]),
                        area=_decimal(rec["面積(㎡)"]), zoning=_text(rec["使用分區"]),
                        announced_value=_int(rec["公告現值(元/㎡)"]),
                        source=Source(_text(rec["來源"]) or fname, f"土地!第{r}列"))
        except (ValueError, ArithmeticError) as e:
            issues.append(Issue("錯誤", "土地", r, str(e)))
            continue
        if land.key in seen:
            issues.append(Issue("錯誤", "土地", r, f"地號 {land.parcel} 重複（第{seen[land.key]}列已經有）"))
            continue
        seen[land.key] = r
        p.lands.append(land)

    # 持分：公同共有同一群組合併成一個 Share
    groups: dict[tuple[str, str, str], Share] = {}
    group_rows: dict[tuple[str, str, str], int] = {}
    for r, rec in _rows(wb, "持分", issues):
        try:
            section, parcel = _text(rec["段"]), normalize_parcel(rec["地號"])
            num, den = parse_share_raw(_text(rec["權利範圍"]))
        except (ValueError, ArithmeticError) as e:
            issues.append(Issue("錯誤", "持分", r, str(e)))
            continue
        if (section, parcel) not in seen:
            issues.append(Issue("錯誤", "持分", r, f"{section} {parcel} 地號不在「土地」分頁"))
            continue
        owner = Owner(_text(rec["所有權人"]), _text(rec["統一編號"]), _text(rec["地址"]))
        share = Fraction(num, den)
        group = _text(rec["公同共有群組"]).upper()
        src = Source(_text(rec["來源"]) or fname, f"持分!第{r}列")
        if group:
            gk = (section, parcel, group)
            if gk in groups:
                if groups[gk].share != share:
                    issues.append(Issue("錯誤", "持分", r,
                                        f"公同共有群組 {group} 的權利範圍和第{group_rows[gk]}列不一樣"))
                    continue
                groups[gk].owners.append(owner)
                continue
            s = Share(section, parcel, share, [owner], joint=True, display_den=den, source=src)
            groups[gk], group_rows[gk] = s, r
        else:
            s = Share(section, parcel, share, [owner], display_den=den, source=src)
        p.shares.append(s)
    for gk, s in groups.items():
        if len(s.owners) == 1:
            issues.append(Issue("警告", "持分", group_rows[gk],
                                f"公同共有群組 {gk[2]} 只有 1 個人，請確認是不是漏填"))

    # 他項權利
    owners_by_parcel: dict[tuple[str, str], list[Owner]] = defaultdict(list)
    for s in p.shares:
        owners_by_parcel[s.land_key].extend(s.owners)
    for r, rec in _rows(wb, "他項權利", issues):
        try:
            section, parcel = _text(rec["段"]), normalize_parcel(rec["地號"])
            amount = _int(rec["擔保債權總金額(元)"])
            joint = [normalize_parcel(x) for x in _split(rec["共同擔保地號"])]
        except (ValueError, ArithmeticError) as e:
            issues.append(Issue("錯誤", "他項權利", r, str(e)))
            continue
        obligor = Owner(_text(rec["設定義務人"]), _text(rec["義務人統一編號"]))
        match = [o for o in owners_by_parcel.get((section, parcel), [])
                 if o.name == obligor.name and (not obligor.id_no or o.normalized_id == obligor.normalized_id)]
        if (section, parcel) not in seen:
            issues.append(Issue("警告", "他項權利", r, f"{section} {parcel} 地號不在「土地」分頁，總表不會顯示這筆設定"))
        elif not match:
            issues.append(Issue("警告", "他項權利", r,
                                f"{parcel} 地號的持分裡找不到設定義務人 {obligor.name}，總表不會顯示這筆設定"))
        elif len(match) > 1:
            issues.append(Issue("警告", "他項權利", r,
                                f"{parcel} 地號有 {len(match)} 位同名的 {obligor.name}，請填義務人統一編號"))
        else:
            obligor = match[0]
        p.encumbrances.append(Encumbrance(section, parcel, obligor, _text(rec["權利種類"]),
                                          Owner(_text(rec["權利人"]), _text(rec["權利人統一編號"])),
                                          amount, joint, Source(_text(rec["來源"]) or fname, f"他項權利!第{r}列")))

    # 建物
    for r, rec in _rows(wb, "建物", issues):
        try:
            secs = _split(rec["基地坐落段"])
            pars = [normalize_parcel(x) for x in _split(rec["基地坐落地號"])]
            floor = _decimal(rec["樓地板面積(㎡)"]) if _text(rec["樓地板面積(㎡)"]) else None
        except (ValueError, ArithmeticError) as e:
            issues.append(Issue("錯誤", "建物", r, str(e)))
            continue
        if not pars:
            issues.append(Issue("錯誤", "建物", r, "沒有任何基地坐落地號"))
            continue
        if len(secs) == 1:
            secs = secs * len(pars)
        if len(secs) != len(pars):
            issues.append(Issue("錯誤", "建物", r, "基地坐落段和地號的數量對不起來"))
            continue
        missing = [f"{sec} {par}" for sec, par in zip(secs, pars) if (sec, par) not in seen]
        if missing:
            issues.append(Issue("警告", "建物", r,
                                f"基地坐落 {'、'.join(missing)} 不在「土地」分頁，總表上看不到這筆地號的這棟建物"))
        name = _text(rec["所有權人"])
        owner = Owner(name, _text(rec["統一編號"])) if name else None
        p.buildings.append(Building(_text(rec["建號"]), _text(rec["建物門牌"]), owner,
                                    list(zip(secs, pars)), floor,
                                    Source(_text(rec["來源"]) or fname, f"建物!第{r}列")))

    issues.extend(validate_project(p))
    return p, issues


def validate_project(p: Project) -> list[Issue]:
    """資料都讀進來之後的整體檢核。"""
    issues: list[Issue] = []
    if not p.lands:
        issues.append(Issue("錯誤", "土地", None, "沒有任何土地資料"))
    for (section, parcel), diff in sorted(check_share_sum(p.shares).items()):
        word = "超過" if diff > 0 else "不足"
        issues.append(Issue("警告", "持分", None,
                            f"{section} {parcel} 地號持分總和{word} 1，差 {abs(diff)}（{float(abs(diff)):.6f}）"))
    nos: dict[str, int] = defaultdict(int)
    for b in p.buildings:
        nos[b.building_no] += 1
    for no, count in sorted(nos.items()):
        if count > 1:
            issues.append(Issue("警告", "建物", None, f"建號 {no} 出現 {count} 次，請確認是不是重複"))
    with_share = {s.land_key for s in p.shares}
    for land in p.lands:
        if land.key not in with_share:
            issues.append(Issue("警告", "土地", None, f"{land.section} {land.parcel} 地號沒有任何持分資料"))
    return issues
