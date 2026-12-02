from openpyxl import load_workbook

from landscape_calc.demo import demo_project, id_checksum_ok
from landscape_calc.importer import load_records, make_import_template
from landscape_calc.summary import build_summary_rows, build_title, export_summary_xlsx, mask_id, mask_name


def test_round_trip_keeps_data(tmp_path):
    src = demo_project()
    path = make_import_template(tmp_path / "in.xlsx", src)
    p, issues = load_records(path)
    assert [i for i in issues if i.level == "錯誤"] == []
    assert len(p.lands) == len(src.lands)
    assert len(p.shares) == len(src.shares)           # 公同共有群組讀回來還是一個 Share
    assert sum(len(s.owners) for s in p.shares) == sum(len(s.owners) for s in src.shares)
    assert len(p.encumbrances) == 2 and len(p.buildings) == len(src.buildings)


def test_blank_template_reports_no_land(tmp_path):
    p, issues = load_records(make_import_template(tmp_path / "blank.xlsx"))
    assert any(i.level == "錯誤" and "沒有任何土地" in i.message for i in issues)


def test_validation_catches_bad_rows(tmp_path):
    path = make_import_template(tmp_path / "in.xlsx", demo_project())
    wb = load_workbook(path)
    wb["持分"].append(["範例段", "12", "多出來的人", None, None, "4分之1", None, None])
    wb["持分"].append(["範例段", "999", "不存在地號", None, None, "4分之1", None, None])
    wb["持分"].append(["範例段", "12", "亂寫", None, None, "一半", None, None])
    wb["土地"].append(["範例段", "12", 10, "住宅區", 1000, None])
    wb.save(path)
    _, issues = load_records(path)
    msgs = [str(i) for i in issues]
    assert any("持分總和超過 1" in m and "12" in m for m in msgs)
    assert any("999" in m and "不在「土地」" in m for m in msgs)
    assert any("一半" in m for m in msgs)
    assert any("重複" in m for m in msgs)


def test_summary_blocks():
    blocks = {b.parcel: b for b in build_summary_rows(demo_project())}
    b12 = blocks["12"]
    assert b12.total_value == 9_575_280
    assert [o.share_value for o in b12.owners] == [2_393_820, None, None, None, None,
                                                   2_393_820, 2_393_820, 2_393_820]
    assert b12.owners[1].note == "公同共有"
    assert "300萬" in b12.owners[6].note
    b13 = blocks["13"]
    assert b13.owners[0].share_text == "40 分之 4" and b13.owners[0].building_no == "1001"
    b14 = blocks["14"]
    assert b14.owners[-1].owner is None and b14.owners[-1].building_no == "1016"  # 有建物沒持分


def test_title():
    assert build_title(demo_project()) == "範例市範例區範例段12~15-1地號(共5筆)個案總表"


def test_demo_ids_are_never_valid():
    ids = {o.id_no for s in demo_project().shares for o in s.owners if o.id_no}
    ids |= {b.owner.id_no for b in demo_project().buildings if b.owner}
    assert ids and not any(id_checksum_ok(i) for i in ids)
    # 檢查碼函式本身要對：同一個前 9 碼，10 個最後一碼裡剛好 1 個合法
    assert sum(id_checksum_ok(f"A10000000{d}") for d in range(10)) == 1


def test_masking():
    assert mask_name("王大明") == "王**"
    assert mask_id("F103456780") == "F103**0"
    assert mask_id("F120*****1") == "F120**1"


def _sheet_text(path, sheet="個案總表"):
    ws = load_workbook(path)[sheet]
    return "\n".join(str(c.value) for row in ws.iter_rows() for c in row if c.value is not None)


def test_export_default_is_unmasked(tmp_path):
    p = demo_project()
    text = _sheet_text(export_summary_xlsx(p, tmp_path / "sum.xlsx"))
    wang = p.shares[1].owners[0]
    assert "王大明" in text and wang.id_no in text
    assert "張志遠" in text   # 抵押權人也是全名


def test_export_mask_option(tmp_path):
    p = demo_project()
    out = export_summary_xlsx(p, tmp_path / "sum.xlsx", mask=True)
    text = _sheet_text(out)
    wang = p.shares[1].owners[0]
    assert "王大明" not in text and "王**" in text
    assert wang.id_no not in text and wang.id_no[:4] + "**" + wang.id_no[-1] in text
    assert "張志遠" not in text
    assert "範例商業銀行" in text and "範例市" in text   # 機關、銀行不遮蔽
    assert "檢核" in load_workbook(out).sheetnames
