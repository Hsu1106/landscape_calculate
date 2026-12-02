from decimal import Decimal
from fractions import Fraction

import pytest

from landscape_calc.calc import (check_share_sum, format_share, parse_share, round_half_up, share_area,
                                 share_value, sqm_to_ping, total_value)
from landscape_calc.models import Owner, Share
from landscape_calc.parcels import compress_parcels, normalize_parcel, parcel_sort_key


@pytest.mark.parametrize("text, expected", [
    ("4分之1", Fraction(1, 4)),
    ("4 分之 1", Fraction(1, 4)),
    ("40分之4", Fraction(1, 10)),
    ("****109000分之27259*****", Fraction(27259, 109000)),
    ("４分之１", Fraction(1, 4)),
    ("四分之一", Fraction(1, 4)),
    ("一萬分之三百", Fraction(3, 100)),
    ("全部", Fraction(1)),
    ("1/4", Fraction(1, 4)),
    ("公同共有4分之1", Fraction(1, 4)),
])
def test_parse_share(text, expected):
    assert parse_share(text) == expected


@pytest.mark.parametrize("bad", ["", None, "一半", "4分之5", "0分之1", "abc"])
def test_parse_share_rejects(bad):
    with pytest.raises(ValueError):
        parse_share(bad)


def test_format_share_keeps_original_denominator():
    assert format_share(Fraction(1, 10), 40) == "40 分之 4"
    assert format_share(Fraction(1, 4)) == "4 分之 1"


def test_round_half_up_not_bankers():
    assert round(2.675, 2) == 2.67           # float 的 2.675 其實是 2.67499…，內建 round 會捨去
    assert round_half_up(Decimal("2.675"), 2) == Decimal("2.68")
    assert round_half_up(Decimal("13.005"), 2) == Decimal("13.01")
    assert round_half_up(Decimal("0.125"), 2) == Decimal("0.13")  # 不是銀行家捨入（0.12）


# 合成數字（和任何真實案件無關），預期值用 Fraction 精確計算後 ROUND_HALF_UP 得出
@pytest.mark.parametrize("area, ping, total", [
    ("61.38", "18.57", 9_575_280),
    ("97.24", "29.42", 15_169_440),
    ("128.55", "38.89", 20_053_800),
])
def test_parcel_totals(area, ping, total):
    assert sqm_to_ping(Decimal(area)) == Decimal(ping)
    assert total_value(Decimal(area), 156000) == total


@pytest.mark.parametrize("area, share, shown_area, value", [
    ("61.38", "4分之1", "15.35", 2_393_820),     # 要用 15.345 算，不是 15.35（會變 2,394,600）
    ("97.24", "40分之4", "9.72", 1_516_944),
    ("97.24", "5分之1", "19.45", 3_033_888),
    ("128.55", "10分之1", "12.86", 2_005_380),
    ("128.55", "5分之1", "25.71", 4_010_760),
    ("128.55", "10分之3", "38.57", 6_016_140),
])
def test_share_area_and_value(area, share, shown_area, value):
    exact = share_area(Decimal(area), parse_share(share))
    assert round_half_up(exact, 2) == Decimal(shown_area)
    assert share_value(exact, 156000) == value


def test_check_share_sum_counts_joint_group_once():
    o = Owner("x")
    shares = [Share("段", "42", Fraction(1, 4), [o, o, o, o, o], joint=True)] + \
             [Share("段", "42", Fraction(1, 4), [o]) for _ in range(3)] + \
             [Share("段", "43", Fraction(1, 2), [o])]
    assert check_share_sum(shares) == {("段", "43"): Fraction(-1, 2)}


@pytest.mark.parametrize("raw, norm", [("0955-0000", "955"), ("0291-0001", "291-1"), ("291之1", "291-1"),
                                       (42, "42"), (42.0, "42"), ("１６４", "164")])
def test_normalize_parcel(raw, norm):
    assert normalize_parcel(raw) == norm


def test_parcel_sort_and_compress():
    assert sorted(["291-1", "10", "9", "291"], key=parcel_sort_key) == ["9", "10", "291", "291-1"]
    parcels = [str(n) for n in range(34, 43)] + [str(n) for n in range(164, 189)] + ["289", "290", "291", "291-1"]
    assert compress_parcels(parcels) == "34~42+164~188+289~291-1"


@pytest.mark.parametrize("text, value", [
    ("三萬二", 32000), ("一百二", 120), ("一千二", 1200), ("三萬二千五", 32500),   # 省略寫法照口語
    ("一百零二", 102), ("三萬零二", 30002), ("三萬零二百", 30200), ("三萬零兩百零二", 30202),  # 有「零」照字面
    ("二十一", 21), ("一萬零九百", 10900), ("一千零二十", 1020),
])
def test_chinese_number_abbreviations(text, value):
    assert parse_share(f"{text}分之一") == Fraction(1, value)
