"""個案總表：一筆地號一個區塊，每位所有權人兩列一組。

版面（照紙本總表）：
  編號 | 分區 | 地號 | 總面積 | 公告現值 | 持分面積 | 總現值/持分現值 | 所有權人 | 地址 | 設定 | 建號 | 建物門牌
- 地號資料（編號、分區、地號、總面積、公告現值、總現值）只寫在該地號第一位所有權人那一組
- 總面積兩列：㎡ / 坪
- 持分面積兩列：權利範圍 / 持分面積
- 總現值/持分現值兩列：總現值（只有第一組）/ 持分現值
- 公同共有：群組第一位寫持分和金額，其他人空白，設定欄寫「公同共有」
- 預設不遮蔽（給危老案的少數關係人看）；mask=True 時，自然人姓名留第一個字、身分證留前 4 碼和最後 1 碼
- 使用者資料一律當文字寫入，開頭是「=」也不會變成 Excel 公式
"""
from __future__ import annotations

from dataclasses import dataclass, field
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .calc import (format_share, round_half_up, share_area, share_sum_by_parcel, share_value,
                   sqm_to_ping, total_value)
from .models import Building, Issue, Owner, Project, Share
from .parcels import compress_parcels, parcel_sort_key
from .xlsx_util import append, put

COLUMNS = [("編號", 6), ("分區", 8), ("地號", 8), ("總面積", 12), ("公告現值", 11),
           ("持分面積", 13), ("總現值\n持分現值", 14), ("所有權人", 12), ("地址", 30),
           ("設定", 18), ("建號", 8), ("建物門牌", 24)]
C = {name.split("\n")[0]: i + 1 for i, (name, _) in enumerate(COLUMNS)}  # 欄名 → 欄號


def mask_name(name: str) -> str:
    return name[:1] + "**" if len(name) >= 2 else name


def mask_id(id_no: str) -> str:
    s = Owner("", id_no).normalized_id
    return s[:4] + "**" + s[-1] if len(s) >= 6 else ("**" if s else "")


def person_label(o: Owner, mask: bool, sep: str = "\n") -> str:
    """所有權人、抵押權人的顯示：姓名 + 統一編號（機關、公司不列統編）。"""
    if o.is_organization:
        return o.name
    name, id_no = (mask_name(o.name), mask_id(o.id_no)) if mask else (o.name, o.id_no)
    return f"{name}{sep}{id_no}" if id_no else name


def owner_label(o: Owner, mask: bool) -> str:
    return person_label(o, mask)




def format_amount_wan(amount: int) -> str:
    """5000000 → 500萬；2165000 → 216.5萬。"""
    wan = Decimal(amount) / 10000
    return f"{wan.normalize():f}萬"


def build_title(p: Project) -> str:
    if p.title:
        return p.title
    sections: dict[str, list[str]] = {}
    for land in p.lands:
        sections.setdefault(land.section, []).append(land.parcel)
    parts = "、".join(f"{sec}{compress_parcels(pars)}" for sec, pars in sections.items())
    return f"{p.city}{p.district}{parts}地號(共{len(p.lands)}筆)個案總表"


@dataclass
class OwnerBlock:
    """總表上的一組（兩列）。"""
    owner: Owner | None
    share_text: str = ""
    share_area: Decimal | None = None   # 已四捨五入到 2 位，顯示用
    share_value: int | None = None
    note: str = ""                      # 設定欄
    building_no: str = ""
    building_addr: str = ""


@dataclass
class ParcelBlock:
    no: int
    zoning: str
    parcel: str
    area: Decimal
    ping: Decimal
    announced_value: int
    total_value: int
    owners: list[OwnerBlock] = field(default_factory=list)


def _owner_matches(a: Owner, b: Owner) -> bool:
    if a.id_no and b.id_no:
        return a.name == b.name and a.id_no.replace("＊", "*") == b.id_no.replace("＊", "*")
    return a.name == b.name


def build_summary_rows(p: Project, mask: bool = False) -> list[ParcelBlock]:
    lands = sorted(p.lands, key=lambda l: (l.section, parcel_sort_key(l.parcel)))
    shares_by_land: dict[tuple[str, str], list[Share]] = {}
    for s in p.shares:
        shares_by_land.setdefault(s.land_key, []).append(s)

    blocks: list[ParcelBlock] = []
    for no, land in enumerate(lands, start=1):
        pb = ParcelBlock(no, land.zoning, land.parcel, land.area, sqm_to_ping(land.area),
                         land.announced_value, total_value(land.area, land.announced_value))
        buildings_here: list[Building] = [b for b in p.buildings if land.key in b.site_parcels]
        used_buildings: set[str] = set()

        for s in shares_by_land.get(land.key, []):
            exact = share_area(land.area, s.share)
            for i, o in enumerate(s.owners):
                ob = OwnerBlock(o)
                if i == 0:
                    ob.share_text = format_share(s.share, s.display_den)
                    ob.share_area = round_half_up(exact, 2)
                    ob.share_value = share_value(exact, land.announced_value)
                notes = ["公同共有"] if s.joint else []
                for e in p.encumbrances:
                    if (e.section, e.parcel) == land.key and _owner_matches(e.obligor, o):
                        holder = person_label(e.holder, mask, sep=" ")
                        notes.append(f"{holder} {format_amount_wan(e.amount)}")
                ob.note = "\n".join(notes)
                for b in buildings_here:
                    if b.owner and b.building_no not in used_buildings and _owner_matches(b.owner, o):
                        ob.building_no, ob.building_addr = b.building_no, b.address
                        used_buildings.add(b.building_no)
                        break
                pb.owners.append(ob)

        # 蓋在這筆地上、但找不到對應土地持分的建物，列在最後（紙本總表也是這樣）
        for b in buildings_here:
            if b.building_no not in used_buildings:
                pb.owners.append(OwnerBlock(None, building_no=b.building_no, building_addr=b.address))
        if not pb.owners:
            pb.owners.append(OwnerBlock(None))
        blocks.append(pb)
    return blocks


# ---------------------------------------------------------------- 輸出 Excel

THIN = Side(style="thin", color="000000")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
HAIR_BOTTOM = Border(left=THIN, right=THIN, top=THIN, bottom=Side(style="hair", color="808080"))
HAIR_TOP = Border(left=THIN, right=THIN, top=Side(style="hair", color="808080"), bottom=THIN)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)
RIGHT = Alignment(horizontal="right", vertical="center")
FONT = Font(name="標楷體", size=10)
HEADER_FILL = PatternFill("solid", fgColor="F2F2F2")


def export_summary_xlsx(p: Project, path: str | Path, issues: list[Issue] | None = None,
                        mask: bool = False) -> Path:
    blocks = build_summary_rows(p, mask)
    wb = Workbook()
    ws = wb.active
    ws.title = "個案總表"

    ncol = len(COLUMNS)
    put(ws, 1, 1, build_title(p)).font =Font(name="標楷體", size=16, bold=True)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)
    ws.cell(row=1, column=1).alignment = CENTER
    ws.row_dimensions[1].height = 30

    for c, (name, width) in enumerate(COLUMNS, start=1):
        cell = ws.cell(row=2, column=c, value=name)
        cell.font = Font(name="標楷體", size=11, bold=True)
        cell.alignment, cell.border, cell.fill = CENTER, BORDER, HEADER_FILL
        ws.column_dimensions[get_column_letter(c)].width = width
    ws.row_dimensions[2].height = 32

    row = 3
    for pb in blocks:
        for k, ob in enumerate(pb.owners):
            top, bot = row, row + 1
            first = k == 0
            vals_top = {
                "編號": pb.no if first else None,
                "分區": pb.zoning if first else None,
                "地號": pb.parcel if first else None,
                "總面積": f"{round_half_up(pb.area, 2):.2f} ㎡" if first else None,
                "公告現值": pb.announced_value if first else None,
                "持分面積": ob.share_text or None,
                "總現值": pb.total_value if first else None,
                "所有權人": owner_label(ob.owner, mask) if ob.owner else None,
                "地址": ob.owner.address if ob.owner and ob.owner.address else None,
                "設定": ob.note or None,
                "建號": ob.building_no or None,
                "建物門牌": ob.building_addr or None,
            }
            vals_bot = {
                "總面積": f"{pb.ping:.2f} 坪" if first else None,
                "持分面積": f"{ob.share_area:.2f} ㎡" if ob.share_area is not None else None,
                "總現值": ob.share_value,
            }
            for name, col in C.items():
                t = put(ws, top, col, vals_top.get(name))
                b = put(ws, bot, col, vals_bot.get(name))
                for cell in (t, b):
                    cell.font = FONT
                split = name in ("總面積", "持分面積", "總現值")
                if not split:
                    ws.merge_cells(start_row=top, start_column=col, end_row=bot, end_column=col)
                    t.border = BORDER
                    b.border = BORDER
                    t.alignment = LEFT if name in ("地址", "設定", "建物門牌") else CENTER
                else:
                    t.border, b.border = HAIR_BOTTOM, HAIR_TOP
                    t.alignment = b.alignment = RIGHT if name == "總現值" else CENTER
                if name in ("公告現值", "總現值"):
                    t.number_format = b.number_format = "#,##0"
            ws.row_dimensions[top].height = 22
            ws.row_dimensions[bot].height = 22
            row += 2

    ws.freeze_panes = "A3"
    ws.print_title_rows = "1:2"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_options.horizontalCentered = True
    ws.oddFooter.center.text = "第 &P 頁，共 &N 頁"

    _write_check_sheet(wb.create_sheet("檢核"), p, blocks, issues or [], mask)

    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    return path


def _write_check_sheet(ws, p: Project, blocks: list[ParcelBlock], issues: list[Issue], mask: bool) -> None:
    """每筆地號的持分總和、交叉驗算，加上匯入時的問題清單。"""
    bold = Font(bold=True)
    put(ws, 1, 1, "地號檢核").font = Font(bold=True, size=13)
    r = append(ws, ["編號", "段", "地號", "持分總和", "持分總和=1", "總現值", "持分現值合計", "差額(四捨五入造成)"])
    for c in ws[r]:
        c.font, c.fill = bold, HEADER_FILL
    sums = share_sum_by_parcel(p.shares)
    lands = sorted(p.lands, key=lambda l: (l.section, parcel_sort_key(l.parcel)))
    for pb, land in zip(blocks, lands):
        total = sums.get(land.key, 0)
        value_sum = sum(ob.share_value or 0 for ob in pb.owners)
        r = append(ws, [pb.no, land.section, land.parcel, str(total), "✓" if total == 1 else "✗",
                        pb.total_value, value_sum, pb.total_value - value_sum])
        for col in (6, 7, 8):
            ws.cell(row=r, column=col).number_format = "#,##0"

    r = ws.max_row + 2
    put(ws, r, 1, "匯入問題").font = Font(bold=True, size=13)
    r = append(ws, ["等級", "分頁", "列", "說明"])
    for c in ws[r]:
        c.font, c.fill = bold, HEADER_FILL
    if not issues:
        append(ws, ["", "", "", "沒有問題"])
    names = _person_names(p) if mask else []
    for i in issues:
        msg = i.message
        for n in names:   # 遮蔽模式下，訊息裡的人名也要遮
            msg = msg.replace(n, mask_name(n))
        append(ws, [i.level, i.sheet, i.row, msg])
    for col, w in zip("ABCDEFGH", (8, 10, 8, 60, 12, 14, 14, 18)):
        ws.column_dimensions[col].width = w


def _person_names(p: Project) -> list[str]:
    """專案裡所有自然人的姓名，長的排前面（避免「王大」先換掉「王大明」的一部分）。"""
    people = [o for s in p.shares for o in s.owners] + [e.holder for e in p.encumbrances] + \
        [e.obligor for e in p.encumbrances] + [b.owner for b in p.buildings if b.owner]
    return sorted({o.name for o in people if o.is_natural_person and len(o.name) >= 2}, key=len, reverse=True)
