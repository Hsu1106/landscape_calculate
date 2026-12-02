"""資料邊界測試：全部是合成資料。

- 一般測試 = 行為正確；test_design_* = 已知的設計決定，把目前行為記錄下來。
- 這些測試原本標 xfail 的 bug 都已修好，現在是一般的迴歸測試。
"""
from __future__ import annotations

import random
from decimal import Decimal as D
from fractions import Fraction as F

import pytest
from openpyxl import load_workbook

from landscape_calc.calc import (check_share_sum, format_share, parse_share, parse_share_raw,
                                 round_half_up, share_area, share_value, sqm_to_ping, total_value)
from landscape_calc.demo import fake_id
from landscape_calc.importer import load_records, make_import_template
from landscape_calc.models import Encumbrance, Land, Owner, Project, Share
from landscape_calc.parcels import compress_parcels, normalize_parcel, parcel_sort_key
ID_A, ID_B, ID_C, ID_F = (fake_id(n) for n in (1, 2, 3, 4))   # 檢查碼一定錯誤的假身分證

from landscape_calc.summary import (build_summary_rows, export_summary_xlsx, format_amount_wan,
                                    owner_label)

# ======================================================================== parse_share


@pytest.mark.parametrize("text,expected", [
    ("40分之4", (4, 40)),
    ("４０分之４", (4, 40)),                       # 全形數字
    ("４　分之　１", (1, 4)),                       # 全形空白
    (" 4 分 之 1 ", (1, 4)),                        # 空白夾在中間
    ("****109000分之27259*****", (27259, 109000)),
    ("＊＊109000分之27259＊＊", (27259, 109000)),   # 全形星號
    ("四分之一", (1, 4)),
    ("貳拾伍分之壹", (1, 25)),
    ("二十五分之三", (3, 25)),
    ("兩萬分之一", (1, 20000)),
    ("一萬零九百分之三百", (300, 10900)),
    ("一萬零九百分之三百零五", (305, 10900)),
    ("二千零二十分之二千", (2000, 2020)),
    ("一千萬分之一", (1, 10_000_000)),
    ("十萬分之一", (1, 100_000)),
    ("百分之一", (1, 100)),
    ("千分之一", (1, 1000)),
    ("1分之1", (1, 1)),
    ("4/4", (4, 4)),
    ("１／４", (1, 4)),
    ("1 / 4", (1, 4)),
    ("全部", (1, 1)),
    ("全", (1, 1)),
    ("全部公同共有", (1, 1)),
    ("公同共有4分之1", (1, 4)),
    ("4分之壹", (1, 4)),
    ("1,000分之1", (1, 1000)),                       # 千分位
    ("一〇九分之二七", (27, 109)),                    # 全國字 → 逐位讀
    ("萬分之一", (1, 10000)),
])
def test_parse_share_accepts(text, expected):
    assert parse_share_raw(text) == expected
    assert parse_share(text) == F(*expected)


@pytest.mark.parametrize("bad", [
    "", "   ", None, "分之", "三分之", "分之三", "一半", "abc", "1:4", "1.5分之1", "1分之0.5",
    "0分之0", "零分之一", "4分之0", "0/4", "4分之5", "5/4", "-1分之4", "4分之-1", "-1/4",
    "1/0", "一億分之一", "4分之1分之2", "1/4/4",
    1, 0, 0.25, 1.0, True, False, "True", "NaN", "inf", "²分之1",
])
def test_parse_share_rejects(bad):
    with pytest.raises(ValueError):
        parse_share_raw(bad)


def test_parse_share_does_not_reduce_raw_but_reduces_fraction():
    assert parse_share_raw("40分之4") == (4, 40)
    assert parse_share("40分之4") == F(1, 10)
    assert format_share(F(1, 10), 40) == "40 分之 4"
    assert format_share(F(1, 10)) == "10 分之 1"
    assert format_share(F(1, 3), 10) == "3 分之 1"       # 原分母湊不出整數 → 退回約分
    assert format_share(F(1), 1) == "1 分之 1"


def test_parse_share_huge_denominators():
    big = 10 ** 400
    assert parse_share_raw(f"{big}分之{big - 1}") == (big - 1, big)
    assert parse_share(f"{big}分之{big}") == 1
    d4000 = "9" * 4000
    assert parse_share_raw(f"{d4000}分之1") == (1, int(d4000))
    # 超過 Python 的 4300 位數上限：要丟 ValueError，不是別種例外
    with pytest.raises(ValueError):
        parse_share_raw("1" + "0" * 5000 + "分之1")


@pytest.mark.parametrize("text", ["𝟒分之1", "٤分之1"])
def test_parse_share_other_unicode_digits_are_read_as_digits(text):
    # str.isdigit/int 會把其他書寫系統的數字也當數字；不報錯、值也對
    assert parse_share_raw(text) == (1, 4)


def test_parse_share_positional_chinese_digits_are_not_silently_wrong():
    for text, ok in [("一〇九分之二七", (27, 109)), ("五三分之一", (1, 53)), ("一二三分之一", (1, 123)),
                     ("十十分之一", None), ("三百百分之一", None)]:
        try:
            got = parse_share_raw(text)
        except ValueError:
            continue
        assert got == ok, f"{text} 被默默讀成 {got}"


def test_parse_share_wan_without_coefficient():
    assert parse_share_raw("萬分之一") == (1, 10000)


# ======================================================================== 四捨五入與金額


@pytest.mark.parametrize("x,n,expected", [
    (D("0.125"), 2, D("0.13")),
    (D("2.675"), 2, D("2.68")),           # 浮點的 round(2.675, 2) 會是 2.67
    (D("0.5"), 0, D("1")),
    (D("1.5"), 0, D("2")),
    (D("2.5"), 0, D("3")),                # 不是銀行家捨入
    (D("13.005"), 2, D("13.01")),
    (D("13.0049999"), 2, D("13.00")),
    (F(1, 8), 2, D("0.13")),
    (F(5, 2), 0, D("3")),
    (F(1, 3), 4, D("0.3333")),
    (F(2, 3), 4, D("0.6667")),
    (7, 0, D("7")),
    (D("0"), 2, D("0.00")),
])
def test_round_half_up(x, n, expected):
    assert round_half_up(x, n) == expected


def test_value_uses_unrounded_share_area():
    # 13.005 ㎡ × 全部 × 156000：用未四捨五入面積 = 2,028,780；用 13.01 會變 2,029,560
    exact = share_area(D("13.005"), F(1))
    assert exact == F(13005, 1000)
    assert share_value(exact, 156000) == 2_028_780
    assert total_value(D("13.005"), 156000) == 2_028_780


def test_value_ties_round_up():
    # 0.01 ㎡ × 1/2 × 100 = 0.5 元 → 1
    assert share_value(share_area(D("0.01"), F(1, 2)), 100) == 1
    # 13.01 × 1/2 × 100 = 650.5 → 651
    assert share_value(share_area(D("13.01"), F(1, 2)), 100) == 651
    assert total_value(D("0.01"), 50) == 1                      # 0.5
    assert total_value(D("0.01"), 49) == 0                      # 0.49


def test_area_with_more_than_two_decimals_and_ping():
    assert sqm_to_ping(D("61.38")) == D("18.57")                # 18.56745
    assert sqm_to_ping(D("0.01")) == D("0.00")
    assert sqm_to_ping(D("1.6529")) == D("0.50")                # 0.49999... → 0.50
    assert sqm_to_ping(D("33.0578")) == D("10.00")
    assert round_half_up(share_area(D("10.005"), F(1, 2)), 2) == D("5.00")   # 5.0025


def test_large_but_plausible_values():
    area, value = D("99999999.99"), 99_999_999          # 約 100 平方公里、每㎡ 1 億
    exact = D(area) * value                              # 9999999890000001.01...，精確乘法
    assert total_value(area, value) == int(exact.quantize(D(1)))
    assert share_value(share_area(area, F(1, 3)), value) == int(round_half_up(F(exact) / 3, 0))


def test_total_value_beyond_28_digits_does_not_crash():
    assert total_value(D("1e20"), 10 ** 9) == 10 ** 29


def test_check_share_sum_exact_fractions():
    shares = [Share("S", "1", F(27259, 109000), []), Share("S", "1", F(81741, 109000), [])]
    assert check_share_sum(shares) == {}          # 剛好 1 → 不列出
    shares.append(Share("S", "1", F(1, 109000), []))
    assert check_share_sum(shares) == {("S", "1"): F(1, 109000)}


def test_check_share_sum_reports_sign():
    over = check_share_sum([Share("S", "1", F(1), []), Share("S", "1", F(1, 3), [])])
    under = check_share_sum([Share("S", "2", F(1, 3), [])])
    assert over == {("S", "1"): F(1, 3)} and under == {("S", "2"): F(-2, 3)}


# ======================================================================== 地號


@pytest.mark.parametrize("raw,expected", [
    ("0955-0000", "955"), ("0291-0001", "291-1"), ("291之1", "291-1"), ("291-01", "291-1"),
    ("０９５５－０００１", "955-1"), ("42地號", "42"), ("  42  ", "42"),
    (42, "42"), (42.0, "42"), (291.0, "291"), ("0042", "42"), ("10-10", "10-10"),
])
def test_normalize_parcel_accepts(raw, expected):
    assert normalize_parcel(raw) == expected


@pytest.mark.parametrize("bad", [None, "", "abc", "-5", "291-", "-1", "955-0000-1", 42.5, True, "4.2",
                                 "291之一", "第42號", "42,43"])
def test_normalize_parcel_rejects(bad):
    with pytest.raises(ValueError):
        normalize_parcel(bad)


def test_normalize_parcel_rejects_zero():
    for z in ("0000-0000", "0", "００"):
        with pytest.raises(ValueError):
            normalize_parcel(z)


def test_parcel_string_forms_from_excel_are_accepted():
    assert normalize_parcel("42.0") == "42" and normalize_parcel("291 之 1") == "291-1"


def test_parcel_sort_key_numeric_not_lexical():
    ps = ["10", "9", "9-1", "291-1", "291", "2", "100", "9-10", "9-2"]
    assert sorted(ps, key=parcel_sort_key) == ["2", "9", "9-1", "9-2", "9-10", "10", "100", "291", "291-1"]


def test_compress_parcels_cases():
    assert compress_parcels([]) == ""
    assert compress_parcels(["42"]) == "42"
    assert compress_parcels(["42", "42"]) == "42"                                  # 重複
    assert compress_parcels(["44", "42", "43"]) == "42~44"                         # 沒排序
    assert compress_parcels(["34", "35", "42", "164"]) == "34~35+42+164"          # 有縫
    assert compress_parcels(["289", "290", "291", "291-1"]) == "289~291-1"
    assert compress_parcels(["291-1", "291-2", "291-3"]) == "291-1~291-3"          # 只有子號
    assert compress_parcels(["291", "291-2"]) == "291+291-2"                       # 子號有縫
    assert compress_parcels(["43", "43-2"]) == "43+43-2"
    assert compress_parcels(["42", "43-1"]) == "42+43-1"                           # 43 不在，43-1 不能接 42
    assert compress_parcels(["0955-0000", "0956-0000"]) == "955~956"               # 沒正規化也能吃
    assert compress_parcels(["9", "10", "11"]) == "9~11"                           # 9→10 不是字串排序
    assert compress_parcels(["1", "3", "2"]) == "1~3"


def test_design_compress_range_hides_missing_subparcels():
    # 291、292 之間若實際還有 291-1 但沒列進來，壓成 291~292 看不出來（範圍語意含糊）。這是設計取捨，記錄下來。
    assert compress_parcels(["291", "292"]) == "291~292"
    assert compress_parcels(["291-1", "292"]) == "291-1~292"


# ======================================================================== 匯入 Excel


def _book(tmp_path, lands=(), shares=(), encs=(), blds=(), case=None, drop=(), rename=None,
          insert_col_in=None, name="in.xlsx"):
    path = make_import_template(tmp_path / name)
    wb = load_workbook(path)
    for r in lands:
        wb["土地"].append(list(r))
    for r in shares:
        wb["持分"].append(list(r))
    for r in encs:
        wb["他項權利"].append(list(r))
    for r in blds:
        wb["建物"].append(list(r))
    if case:
        for r, v in enumerate(case, start=2):
            wb["案件"].cell(row=r, column=2, value=v)
    if rename:
        sheet, old, new = rename
        for c in wb[sheet][1]:
            if c.value == old:
                c.value = new
    if insert_col_in:
        wb[insert_col_in].insert_cols(1)
        wb[insert_col_in].cell(row=1, column=1, value="備註")
    for s in drop:
        del wb[s]
    wb.save(path)
    return path


def L(parcel="42", area=100, zoning="住宅區", value=1000, section="S"):
    return (section, parcel, area, zoning, value, None)


def SH(owner="甲", share="全部", group=None, parcel="42", id_=None, addr=None, section="S"):
    return (section, parcel, owner, id_, addr, share, group, None)


def ENC(obligor="甲", parcel="42", id_=None, amount=5_000_000, joint=None, holder="某銀行", section="S"):
    return (section, parcel, obligor, id_, "抵押權", holder, None, amount, joint, None)


def BLD(no="100", sections="S", parcels="42", owner="甲", addr="某路1號", area=30):
    return (no, addr, owner, None, sections, parcels, area, None)


def errors(issues):
    return [i for i in issues if i.level == "錯誤"]


def msgs(issues):
    return [str(i) for i in issues]


def test_import_clean_minimal(tmp_path):
    p, issues = load_records(_book(tmp_path, [L()], [SH()]))
    assert issues == [] and len(p.lands) == 1 and p.shares[0].share == 1


def test_import_blank_rows_in_the_middle_are_skipped_and_row_numbers_stay_right(tmp_path):
    path = _book(tmp_path,
                 [L("42"), (None,) * 6, ("  ", "", None, None, None, None), L("43")],
                 [SH(), (None,) * 8, SH("乙", parcel="43")])
    p, issues = load_records(path)
    assert issues == [] and [l.parcel for l in p.lands] == ["42", "43"]
    # 空白列之後出錯，列號要是 Excel 的真實列號（土地第 5 列）
    path = _book(tmp_path, [L("42"), (None,) * 6, (None,) * 6, ("S", "44", 10, None, 1000, None)], [SH()],
                 name="b.xlsx")
    _, issues = load_records(path)
    assert any(i.sheet == "土地" and i.row == 5 and "使用分區" in i.message for i in issues)


@pytest.mark.parametrize("bad_row,field", [
    (("", "42", 100, "住", 1000, None), "段"),
    (("S", None, 100, "住", 1000, None), "地號"),
    (("S", "42", None, "住", 1000, None), "面積"),
    (("S", "42", 100, "", 1000, None), "使用分區"),
    (("S", "42", 100, "住", None, None), "公告現值"),
])
def test_import_missing_required_land_cell(tmp_path, bad_row, field):
    p, issues = load_records(_book(tmp_path, [bad_row], [SH()]))
    assert p.lands == []
    assert any(i.level == "錯誤" and i.sheet == "土地" and field in i.message and i.row == 2 for i in issues)


def test_import_missing_required_share_cells(tmp_path):
    p, issues = load_records(_book(tmp_path, [L()], [SH(owner=None), SH(share=None, owner="乙")]))
    assert p.shares == []
    assert sum(1 for i in issues if i.sheet == "持分" and i.level == "錯誤") == 2


def test_import_wrong_header_names_reported_not_crashed(tmp_path):
    for old, new in [("面積(㎡)", "面積"), ("面積(㎡)", "面積（㎡）"), ("地號", "地  號")]:
        p, issues = load_records(_book(tmp_path, [L()], [SH()], rename=("土地", old, new), name=f"{new}.xlsx"))
        assert any("缺少欄位" in i.message and i.sheet == "土地" for i in issues)
        assert p.lands == []


def test_import_extra_and_reordered_columns(tmp_path):
    # 最左邊插入一欄：欄位靠欄名對應，不能靠位置
    path = _book(tmp_path, [L()], [SH()], insert_col_in="土地")
    wb = load_workbook(path)
    wb["土地"].cell(row=2, column=1, value="隨便寫")
    wb["土地"].cell(row=1, column=20, value="多的欄位")
    wb["土地"].cell(row=2, column=20, value="多的資料")
    wb.save(path)
    p, issues = load_records(path)
    assert issues == [] and p.lands[0].area == D(100)


def test_import_numbers_as_text(tmp_path):
    p, issues = load_records(_book(tmp_path,
                                   [("S", "0042-0000", "1,234.50 ", "住", "1,000", None),
                                    ("S", "43", "**100.5**", "住", "*2000*", None),
                                    ("S", 44.0, 10.0, "住", 1000.0, None)],
                                   [SH()]))
    assert errors(issues) == []
    assert [(l.parcel, l.area, l.announced_value) for l in p.lands] == [
        ("42", D("1234.50"), 1000), ("43", D("100.5"), 2000), ("44", D("10"), 1000)]


@pytest.mark.parametrize("area,value", [
    (0, 1000), (-5, 1000), ("abc", 1000), (True, 1000), ("61.38㎡", 1000), ("1.2.3", 1000),
    (10, 0), (10, -1), (10, 1000.5), (10, "1,000.5"), (10, "abc"), (10, "約1000"),
])
def test_import_bad_numbers_are_errors(tmp_path, area, value):
    p, issues = load_records(_book(tmp_path, [("S", "42", area, "住", value, None)], [SH()]))
    assert p.lands == [] and any(i.level == "錯誤" and i.sheet == "土地" for i in issues)


def test_import_nan_area_is_an_error_not_a_crash(tmp_path):
    _, issues = load_records(_book(tmp_path, [("S", "42", "NaN", "住", 1000, None)], [SH()]))
    assert any(i.level == "錯誤" for i in issues)


def test_import_infinite_area_is_an_error(tmp_path):
    _, issues = load_records(_book(tmp_path, [("S", "42", "Infinity", "住", 1000, None)], [SH()]))
    assert any(i.level == "錯誤" for i in issues)


def test_import_duplicate_parcels_in_different_spellings(tmp_path):
    p, issues = load_records(_book(tmp_path, [L("42"), L("0042-0000"), L(42.0), L("42地號")], [SH()]))
    assert len(p.lands) == 1 and sum("重複" in i.message for i in issues) == 3


def test_import_same_parcel_number_in_two_sections_is_not_duplicate(tmp_path):
    p, issues = load_records(_book(tmp_path, [L("42", section="A"), L("42", section="B")],
                                   [SH(section="A"), SH(section="B")]))
    assert issues == [] and len(p.lands) == 2


def test_import_share_references_unknown_parcel_or_section(tmp_path):
    p, issues = load_records(_book(tmp_path, [L("42")], [SH(parcel="99"), SH(section="別段"), SH()]))
    assert len(p.shares) == 1
    assert sum("不在「土地」" in i.message for i in issues) == 2


def test_import_joint_group_merges_and_checks(tmp_path):
    p, issues = load_records(_book(tmp_path, [L()], [SH("甲", "2分之1", "G1"), SH("乙", "2分之1", "G1"),
                                                     SH("丙", "2分之1")]))
    assert issues == [] and len(p.shares) == 2
    assert p.shares[0].joint and [o.name for o in p.shares[0].owners] == ["甲", "乙"]
    # 同一群組寫法不同但值相等（2分之1 vs 4分之2）也算一致
    p, issues = load_records(_book(tmp_path, [L()], [SH("甲", "2分之1", "G1"), SH("乙", "4分之2", "G1"),
                                                     SH("丙", "2分之1")], name="b.xlsx"))
    assert issues == [] and len(p.shares[0].owners) == 2


def test_import_joint_group_inconsistent_share(tmp_path):
    p, issues = load_records(_book(tmp_path, [L()], [SH("甲", "2分之1", "G1"), SH("乙", "4分之1", "G1"),
                                                     SH("丙", "2分之1")]))
    assert any(i.level == "錯誤" and "和第2列不一樣" in i.message and i.row == 3 for i in issues)
    assert [o.name for s in p.shares for o in s.owners] == ["甲", "丙"]      # 不一致那列沒進來
    assert any("只有 1 個人" in i.message for i in issues)                   # 剩 1 人，也有提醒


def test_import_joint_group_single_member_warns(tmp_path):
    _, issues = load_records(_book(tmp_path, [L()], [SH("甲", "全部", "G1")]))
    assert [i.level for i in issues] == ["警告"] and "只有 1 個人" in issues[0].message


def test_import_same_group_code_on_different_parcels_stays_separate(tmp_path):
    p, issues = load_records(_book(tmp_path, [L("42"), L("43")],
                                   [SH("甲", "2分之1", "G1", "42"), SH("乙", "2分之1", "G1", "42"),
                                    SH("丙", "2分之1", "G1", "43"), SH("丁", "2分之1", "G1", "43"),
                                    SH("戊", "2分之1", None, "42"), SH("己", "2分之1", None, "43")]))
    assert issues == [] and len(p.shares) == 4
    assert sorted((s.parcel, len(s.owners)) for s in p.shares if s.joint) == [("42", 2), ("43", 2)]


def test_import_group_code_is_case_insensitive(tmp_path):
    p, issues = load_records(_book(tmp_path, [L()], [SH("甲", "2分之1", "G1"), SH("乙", "2分之1", "g1"), SH("丙", "2分之1")]))
    assert issues == [] and len(p.shares) == 2 and len(p.shares[0].owners) == 2


def test_import_share_sum_not_one(tmp_path):
    _, under = load_records(_book(tmp_path, [L()], [SH("甲", "3分之1")]))
    _, over = load_records(_book(tmp_path, [L()], [SH("甲"), SH("乙", "3分之1")], name="b.xlsx"))
    _, ok = load_records(_book(tmp_path, [L()], [SH("甲", "109000分之27259"), SH("乙", "109000分之81741")],
                               name="c.xlsx"))
    assert any("不足" in i.message and "2/3" in i.message for i in under)
    assert any("超過" in i.message and "1/3" in i.message for i in over)
    assert ok == []


def test_import_parcel_with_no_shares_warns(tmp_path):
    _, issues = load_records(_book(tmp_path, [L("42"), L("43")], [SH()]))
    assert [i.level for i in issues] == ["警告"] and "43" in issues[0].message


def test_import_missing_optional_sheets(tmp_path):
    p, issues = load_records(_book(tmp_path, [L()], [SH()], drop=["他項權利", "建物", "案件"]))
    assert issues == [] and p.encumbrances == [] and p.buildings == [] and p.city == ""


def test_import_missing_required_sheets(tmp_path):
    _, issues = load_records(_book(tmp_path, [L()], drop=["持分"]))
    assert any(i.sheet == "持分" and "找不到這個分頁" in i.message for i in issues)
    _, issues = load_records(_book(tmp_path, drop=["土地"], name="b.xlsx"))
    assert any(i.sheet == "土地" and "找不到這個分頁" in i.message for i in issues)
    assert any("沒有任何土地" in i.message for i in issues)


def test_import_case_sheet_values(tmp_path):
    p, _ = load_records(_book(tmp_path, [L()], [SH()], case=["範例市", "範例區", "我的標題"]))
    assert (p.city, p.district, p.title) == ("範例市", "範例區", "我的標題")


def test_import_encumbrance_obligor_matching(tmp_path):
    shares = [SH("王", "2分之1", id_=ID_A), SH("王", "2分之1", id_=ID_B)]
    # 找不到
    p, issues = load_records(_book(tmp_path, [L()], [SH()], encs=[ENC("路人")]))
    assert len(p.encumbrances) == 1 and any("找不到設定義務人" in i.message for i in issues)
    # 同名兩人、沒填統編 → 警告
    _, issues = load_records(_book(tmp_path, [L()], shares, encs=[ENC("王")], name="b.xlsx"))
    assert any("2 位同名" in i.message for i in issues)
    # 同名兩人、有填統編 → 對得起來、沒有警告
    p, issues = load_records(_book(tmp_path, [L()], shares, encs=[ENC("王", id_=ID_B)], name="c.xlsx"))
    assert issues == [] and p.encumbrances[0].obligor.id_no == ID_B
    # 統編寫錯 → 警告
    _, issues = load_records(_book(tmp_path, [L()], shares, encs=[ENC("王", id_=ID_C)], name="d.xlsx"))
    assert any("找不到設定義務人" in i.message for i in issues)


def test_import_encumbrance_bad_cells(tmp_path):
    p, issues = load_records(_book(tmp_path, [L()], [SH()], encs=[
        ENC(amount="500萬"), ENC(amount=0), ENC(amount=-1), ENC(amount=100.5), ENC(joint="abc"),
        ENC(parcel="99"), ENC(amount="5,000,000"), ENC(joint="43、44，45,46")]))
    assert len(p.encumbrances) == 3                       # 99 號（只警告）、5,000,000、共同擔保 43..46
    assert sum(1 for i in issues if i.level == "錯誤" and i.sheet == "他項權利") == 5
    assert p.encumbrances[-1].joint_parcels == ["43", "44", "45", "46"]
    assert any(i.level == "警告" and "99" in i.message and "不在「土地」分頁" in i.message for i in issues)


def test_import_building_with_multiple_site_parcels(tmp_path):
    p, issues = load_records(_book(tmp_path, [L("42"), L("43")], [SH(), SH(parcel="43")],
                                   blds=[BLD(parcels="42、43"), BLD("101", sections="S、S", parcels="42,43")]))
    assert issues == [] and p.buildings[0].site_parcels == [("S", "42"), ("S", "43")]
    assert p.buildings[1].site_parcels == [("S", "42"), ("S", "43")]
    blocks = {b.parcel: b for b in build_summary_rows(p)}
    # 同一棟、跨兩筆地：兩筆地都會列出（設計取捨）
    assert blocks["42"].owners[0].building_no == "100" and blocks["43"].owners[0].building_no == "100"


def test_import_building_section_parcel_count_mismatch(tmp_path):
    p, issues = load_records(_book(tmp_path, [L()], [SH()], blds=[BLD(sections="S、T", parcels="42")]))
    assert p.buildings == [] and any("對不起來" in i.message for i in issues)


def test_import_building_optional_fields(tmp_path):
    p, issues = load_records(_book(tmp_path, [L()], [SH()], blds=[BLD(owner=None, addr=None, area=None)]))
    assert issues == [] and p.buildings[0].owner is None and p.buildings[0].floor_area is None


def test_import_building_on_unknown_parcel_is_reported(tmp_path):
    _, issues = load_records(_book(tmp_path, [L()], [SH()], blds=[BLD(parcels="999")]))
    assert any("999" in i.message for i in issues)


def test_import_building_with_no_site_parcel_is_reported(tmp_path):
    p, issues = load_records(_book(tmp_path, [L()], [SH()], blds=[BLD(sections="、", parcels="、")]))
    assert issues or p.buildings == []
    assert issues


def test_import_obligor_id_fullwidth_asterisk_matches(tmp_path):
    _, issues = load_records(_book(tmp_path, [L()], [SH("王", id_=ID_A[:3] + "*****" + ID_A[-2:])],
                                   encs=[ENC("王", id_=ID_A[:3] + "＊＊＊＊＊" + ID_A[-2:])]))
    assert not any("找不到設定義務人" in i.message for i in issues)


def test_import_duplicate_building_numbers_warn(tmp_path):
    _, issues = load_records(_book(tmp_path, [L()], [SH()], blds=[BLD("100"), BLD("100")]))
    assert [i.level for i in issues] == ["警告"] and "建號 100" in issues[0].message


def test_design_duplicate_owner_rows_with_sum_one_are_not_flagged(tmp_path):
    # 同一人同一份持分列兩次、總和剛好 1：沒有任何警告（無法判斷是不是漏填另一個人）
    _, issues = load_records(_book(tmp_path, [L()], [SH("甲", "2分之1"), SH("甲", "2分之1")]))
    assert issues == []


def test_import_sheet_with_no_header_row(tmp_path):
    path = _book(tmp_path, [L()], [SH()])
    wb = load_workbook(path)
    wb["持分"].delete_rows(1, 5)
    wb.save(path)
    _, issues = load_records(path)
    assert any(i.sheet == "持分" and "缺少欄位" in i.message for i in issues)


def test_import_roundtrip_keeps_display_denominator(tmp_path):
    p, _ = load_records(_book(tmp_path, [L()], [SH("甲", "40分之4"), SH("乙", "****40分之36****")]))
    assert [format_share(s.share, s.display_den) for s in p.shares] == ["40 分之 4", "40 分之 36"]


# ======================================================================== 總表輸出


def _text(path):
    ws = load_workbook(path)["個案總表"]
    return "\n".join(str(c.value) for row in ws.iter_rows() for c in row if c.value is not None)


def _proj(owners_shares, area="100", value=1000, enc=()):
    p = Project(lands=[Land("S", "1", D(area), "住宅區", value)])
    p.shares = [Share("S", "1", sh, os_, joint=len(os_) > 1) for sh, os_ in owners_shares]
    p.encumbrances = list(enc)
    return p


NAT = Owner("王大明", ID_A, "某市某路1號")


def test_export_default_is_unmasked(tmp_path):
    t = _text(export_summary_xlsx(_proj([(F(1), [NAT])]), tmp_path / "o.xlsx"))
    assert "王大明" in t


def test_export_check_sheet_masks_names_when_mask_true(tmp_path):
    p, issues = load_records(_book(tmp_path, [L()], [SH()], encs=[ENC("路人張")]))   # 找不到義務人 → 警告訊息含姓名
    assert any("路人張" in i.message for i in issues)

    def check_text(mask):
        wb = load_workbook(export_summary_xlsx(p, tmp_path / f"o{mask}.xlsx", issues, mask=mask))
        return " ".join(str(c.value) for row in wb["檢核"].iter_rows() for c in row if c.value is not None)

    assert "路人張" in check_text(False)
    assert "路人張" not in check_text(True)


def test_export_control_chars_are_removed_not_crash(tmp_path):
    p = _proj([(F(1), [Owner("名甲", "")])])
    t = _text(export_summary_xlsx(p, tmp_path / "o.xlsx"))
    assert "名甲" in t


def test_export_masks_natural_persons_but_not_organisations(tmp_path):
    comp = Owner("某某股份有限公司", "12345678", "公司地址")
    gov = Owner("新北市", "", "")
    bank = Owner("某銀行", "03077208", "")
    p = _proj([(F(1, 4), [NAT]), (F(1, 4), [comp]), (F(1, 4), [gov]), (F(1, 4), [bank])])
    t = _text(export_summary_xlsx(p, tmp_path / "o.xlsx", mask=True))
    assert "王**" in t and "王大明" not in t and ID_A not in t and ID_A[:4] + "**" + ID_A[-1] in t
    assert "某某股份有限公司" in t and "新北市" in t and "某銀行" in t
    assert "12345678" not in t and "03077208" not in t          # 機關、公司不列統編


def test_export_mask_false_shows_everything(tmp_path):
    t = _text(export_summary_xlsx(_proj([(F(1), [NAT])]), tmp_path / "o.xlsx", mask=False))
    assert "王大明" in t and ID_A in t


def test_export_owner_without_address_and_parcel_without_shares(tmp_path):
    p = _proj([(F(1), [Owner("無地址的人", "")])])
    p.lands.append(Land("S", "2", D("50"), "住宅區", 2000))
    out = export_summary_xlsx(p, tmp_path / "o.xlsx")
    ws = load_workbook(out)["個案總表"]
    assert ws["I3"].value is None
    assert ws["C5"].value == "2" and ws["H5"].value is None            # 沒持分的地號仍輸出一組空白列
    chk = load_workbook(out)["檢核"]
    assert (chk["E4"].value, chk["D4"].value, chk["F4"].value, chk["G4"].value) == ("✗", "0", 100000, 0)


def test_export_very_long_owner_name_and_address(tmp_path):
    long = "名" * 300
    p = _proj([(F(1), [Owner(long, "", "址" * 500)])])
    t = _text(export_summary_xlsx(p, tmp_path / "o.xlsx"))
    assert long in t and "址" * 500 in t


def test_export_one_char_name_masking_is_noop():
    # 單字姓名遮不了（會露出全名）；這是已知限制
    assert owner_label(Owner("林", ID_F), True).startswith("林" + chr(10))


def test_organization_and_natural_person_detection():
    for o in (Owner("某某股份有限公司", ""), Owner("某某銀行", ""), Owner("新北市", ""), Owner("王大明", "12345678"),
              Owner("範例區公所", ""), Owner("財團法人某基金會", ""), Owner("某某農會", "")):
        assert o.is_organization and not o.is_natural_person, o.name
    for o in (Owner("王大明", ""), Owner("王大明", ID_A), Owner("王大明", ID_A[:3] + "*****" + ID_A[-2:]),
              Owner("王大明", "AB12345678")):
        assert o.is_natural_person and not o.is_organization, o.id_no


def test_natural_person_without_id_is_masked(tmp_path):
    t = _text(export_summary_xlsx(_proj([(F(1), [Owner("王大明", "")])]), tmp_path / "o.xlsx", mask=True))
    assert "王大明" not in t and "王**" in t


def test_design_address_is_never_masked(tmp_path):
    t = _text(export_summary_xlsx(_proj([(F(1), [NAT])]), tmp_path / "o.xlsx", mask=True))
    assert "某市某路1號" in t


def test_export_mask_false_also_unmasks_encumbrance_holder(tmp_path):
    e = Encumbrance("S", "1", NAT, "抵押權", Owner("張志遠", ID_F), 5_000_000)
    t = _text(export_summary_xlsx(_proj([(F(1), [NAT])], enc=[e]), tmp_path / "o.xlsx", mask=False))
    assert "張志遠" in t


def test_export_encumbrance_holder_masked_when_mask_true(tmp_path):
    e = Encumbrance("S", "1", NAT, "抵押權", Owner("張志遠", ID_F), 5_000_000)
    t = _text(export_summary_xlsx(_proj([(F(1), [NAT])], enc=[e]), tmp_path / "o.xlsx", mask=True))
    assert "張志遠" not in t and ID_F not in t and "500萬" in t


def test_export_strings_starting_with_equals_are_not_formulas(tmp_path):
    p = _proj([(F(1), [Owner("=1+1", "", '=HYPERLINK("http://x","y")')])])
    p.lands[0].zoning = "=2+2"
    out = export_summary_xlsx(p, tmp_path / "o.xlsx")
    ws = load_workbook(out)["個案總表"]
    assert [c.coordinate for row in ws.iter_rows() for c in row if c.data_type == "f"] == []


def test_export_total_area_display_rounds_half_up(tmp_path):
    out = export_summary_xlsx(_proj([(F(1), [NAT])], area="13.005"), tmp_path / "o.xlsx")
    assert load_workbook(out)["個案總表"]["D3"].value == "13.01 ㎡"


def test_export_share_area_display_rounds_half_up(tmp_path):
    out = export_summary_xlsx(_proj([(F(1), [NAT])], area="13.005", value=156000), tmp_path / "o.xlsx")
    ws = load_workbook(out)["個案總表"]
    assert ws["F4"].value == "13.01 ㎡" and ws["G3"].value == 2_028_780 and ws["G4"].value == 2_028_780


def test_export_joint_group_shows_values_only_on_first_member(tmp_path):
    owners = [Owner(f"人{i}", "") for i in range(5)]
    p = _proj([(F(1, 4), owners), (F(3, 4), [NAT])], area="61.38", value=156000)
    blocks = build_summary_rows(p)[0]
    assert [o.share_value for o in blocks.owners] == [2_393_820, None, None, None, None, 7_181_460]
    assert all(o.note == "公同共有" for o in blocks.owners[:5])


def test_summary_value_sum_differs_from_total_only_by_rounding():
    rng = random.Random(314)
    for _ in range(300):
        den = rng.choice([7, 12, 40, 360, 1000, 109000])
        n = rng.randint(1, min(12, den))
        cuts = sorted(rng.sample(range(1, den), n - 1)) if n > 1 else []
        parts = [b - a for a, b in zip([0] + cuts, cuts + [den])]
        p = Project(lands=[Land("S", "1", D(rng.randint(1, 10 ** 7)) / 100, "住", rng.randint(1, 10 ** 6))])
        p.shares = [Share("S", "1", F(x, den), [Owner(f"人{i}", "")]) for i, x in enumerate(parts)]
        assert check_share_sum(p.shares) == {}
        pb = build_summary_rows(p)[0]
        diff = pb.total_value - sum(o.share_value for o in pb.owners)
        assert abs(diff) <= (n + 1) / 2, (parts, den, diff)


def test_summary_value_sum_exact_when_value_is_multiple_of_denominator():
    p = Project(lands=[Land("S", "1", D("100.00"), "住", 1000)])
    p.shares = [Share("S", "1", F(1, 4), [Owner("a")]), Share("S", "1", F(3, 4), [Owner("b")])]
    pb = build_summary_rows(p)[0]
    assert sum(o.share_value for o in pb.owners) == pb.total_value == 100000


def test_check_sheet_diff_column_matches_rounding_only(tmp_path):
    # 3 人各 1/3、面積×現值 = 100 → 各 33 元，合計 99，差 1
    p = Project(lands=[Land("S", "1", D("0.10"), "住", 1000)])
    p.shares = [Share("S", "1", F(1, 3), [Owner(n)]) for n in "abc"]
    ws = load_workbook(export_summary_xlsx(p, tmp_path / "o.xlsx"))["檢核"]
    row = [c.value for c in ws[3]]
    assert row[3] == "1" and row[4] == "✓" and row[5] == 100 and row[6] == 99 and row[7] == 1


def test_export_unsorted_lands_and_sections_get_stable_numbering(tmp_path):
    p = Project(lands=[Land("S", "10", D(1), "住", 1), Land("S", "9-1", D(1), "住", 1), Land("S", "9", D(1), "住", 1)])
    assert [b.parcel for b in build_summary_rows(p)] == ["9", "9-1", "10"]
    assert [b.no for b in build_summary_rows(p)] == [1, 2, 3]
    export_summary_xlsx(p, tmp_path / "o.xlsx")          # 沒有任何持分也不能崩


def test_design_encumbrance_repeats_on_each_share_row_of_the_same_owner(tmp_path):
    # 同一個人在同一地號有兩份持分列時，他項權利會在兩列都顯示（金額看起來像設定了兩次）
    o = Owner("王", ID_A)
    e = Encumbrance("S", "1", o, "抵押權", Owner("某銀行", "03077208"), 5_000_000)
    p = _proj([(F(1, 2), [o]), (F(1, 2), [o])], enc=[e])
    notes = [ob.note for ob in build_summary_rows(p)[0].owners]
    assert notes == ["某銀行 500萬", "某銀行 500萬"]


def test_design_duplicate_name_encumbrance_attaches_to_all_same_name_owners(tmp_path):
    a, b = Owner("王", ID_A), Owner("王", ID_B)
    e = Encumbrance("S", "1", Owner("王"), "抵押權", Owner("某銀行"), 5_000_000)   # 沒統編
    notes = [ob.note for ob in build_summary_rows(_proj([(F(1, 2), [a]), (F(1, 2), [b])], enc=[e]))[0].owners]
    assert notes == ["某銀行 500萬", "某銀行 500萬"]       # 匯入時有「同名」警告，但輸出仍兩人都掛


def test_design_joint_parcels_of_encumbrance_are_not_used_in_summary(tmp_path):
    p, _ = load_records(_book(tmp_path, [L("42"), L("43")], [SH(), SH(parcel="43")],
                              encs=[ENC(joint="43")]))
    blocks = {b.parcel: b for b in build_summary_rows(p)}
    assert blocks["42"].owners[0].note and blocks["43"].owners[0].note == ""      # 共同擔保的 43 號沒顯示


@pytest.mark.parametrize("amount,text", [(5_000_000, "500萬"), (2_165_000, "216.5萬"), (12_345, "1.2345萬"),
                                         (1, "0.0001萬"), (10_000, "1萬"), (10 ** 12, "100000000萬")])
def test_format_amount_wan(amount, text):
    assert format_amount_wan(amount) == text


def test_full_pipeline_with_crafted_workbook(tmp_path):
    shares = [SH("甲", "109000分之27259", id_=ID_A, parcel="955"), SH("乙", "109000分之81741", parcel="955")]
    p, issues = load_records(_book(tmp_path, [L("0955-0000", area="1,234.56", value="12,345")], shares,
                                   encs=[ENC("甲", "955")], blds=[BLD(parcels="0955-0000")]))
    assert issues == [] and p.lands[0].parcel == "955"
    out = export_summary_xlsx(p, tmp_path / "o.xlsx", issues, mask=True)
    blocks = build_summary_rows(p)
    assert blocks[0].total_value == int(round_half_up(D("1234.56") * 12345, 0))
    assert "甲" in _text(out) and ID_A not in _text(out)   # 單字姓名遮不了，但統編有遮
    assert blocks[0].owners[0].building_no == "100" and "500萬" in blocks[0].owners[0].note
