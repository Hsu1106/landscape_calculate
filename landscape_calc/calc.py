"""計算規則：持分解析、坪換算、持分面積、現值、持分總和檢核。

重點：
- 持分面積「不」四捨五入就拿去乘現值（15.345 × 156,000，不是 15.35 × 156,000）
- 四捨五入一律用 Decimal ROUND_HALF_UP（Python 的 round(2.675, 2) 會得到 2.67）
"""
from __future__ import annotations

import re
from collections import defaultdict
from decimal import ROUND_HALF_UP, Decimal, localcontext
from fractions import Fraction

from .models import Share

PING_PER_SQM = Decimal("0.3025")

_FULLWIDTH = str.maketrans("０１２３４５６７８９／－", "0123456789/-")
_CN_DIGITS = {"零": 0, "〇": 0, "一": 1, "壹": 1, "二": 2, "貳": 2, "兩": 2, "三": 3, "參": 3,
              "四": 4, "肆": 4, "五": 5, "伍": 5, "六": 6, "陸": 6, "七": 7, "柒": 7,
              "八": 8, "捌": 8, "九": 9, "玖": 9}
_CN_UNITS = {"十": 10, "拾": 10, "百": 100, "佰": 100, "千": 1000, "仟": 1000}


def _cn_to_int(s: str) -> int:
    """數字文字轉整數。

    - 阿拉伯數字，可以有千分位：「109000」「1,000」
    - 逐位寫法：「一〇九」= 109、「二七」= 27
    - 單位寫法，到「萬」：「四十」「一萬零九百」「萬」= 10000
    - 省略寫法照口語：結尾數字沒有「零」，就是上一個單位的下一位
      「三萬二」= 32000、「一百二」= 120、「三萬二千五」= 32500
      有「零」就是照字面：「一百零二」= 102、「三萬零二」= 30002、「三萬零兩百零二」= 30202
    不合文法就報錯：「十十」、「三百百」、「一二百」。
    """
    s = s.replace(",", "")
    if s.isdecimal():
        return int(s)
    if s and all(ch in _CN_DIGITS for ch in s):
        return int("".join(str(_CN_DIGITS[ch]) for ch in s))

    bad = ValueError(f"看不懂的數字：{s!r}")
    total, section = 0, 0
    num: int | None = None      # 還沒被單位用掉的數字
    last_unit = 10**9           # 這一段（萬以下）上一個單位，單位必須越來越小
    prev_zero = False
    seen_wan = False
    for ch in s:
        if ch in _CN_DIGITS:
            d = _CN_DIGITS[ch]
            if num is not None and not prev_zero:
                raise bad       # 兩個數字連在一起，例如「一二百」
            num, prev_zero = d, d == 0
        elif ch in _CN_UNITS:
            u = _CN_UNITS[ch]
            if u >= last_unit or num == 0:
                raise bad
            section += (1 if num is None else num) * u
            last_unit, num, prev_zero = u, None, False
        elif ch == "萬":
            if seen_wan:
                raise bad
            n = section + (num or 0)
            total = (n or 1) * 10000
            section, num, last_unit, prev_zero, seen_wan = 0, None, 10**9, False, True
        else:
            raise bad
    if num:
        if last_unit == 10 or _ends_with_zero_digit(s):
            section += num                    # 二十一、一百零二、三萬零二：照字面
        elif last_unit == 10**9:
            section += num * 1000             # 三萬二 = 三萬二千
        else:
            section += num * last_unit // 10  # 一百二 = 一百二十、一千二 = 一千二百
    return total + section


def _ends_with_zero_digit(s: str) -> bool:
    """倒數第二個字是「零／〇」。"""
    return len(s) >= 2 and s[-2] in ("零", "〇")


def parse_share(text: str) -> Fraction:
    """權利範圍文字 → 分數。

    "40分之4" → 1/10、"4 分之 1"、"****109000分之27259*****"、"全部"、"1/4"、"四分之一"。
    認不出來就丟 ValueError，不要猜。
    """
    num, den = parse_share_raw(text)
    return Fraction(num, den)


def parse_share_raw(text: str) -> tuple[int, int]:
    """權利範圍文字 → (分子, 分母)，不約分。"""
    if text is None or str(text).strip() == "":
        raise ValueError("權利範圍是空的")
    s = str(text).translate(_FULLWIDTH)
    s = re.sub(r"[\s*＊]", "", s)
    s = s.replace("公同共有", "")
    if s in ("全部", "全"):
        return (1, 1)
    m = re.fullmatch(r"(.+?)分之(.+)", s)
    if m:
        den, num = _cn_to_int(m.group(1)), _cn_to_int(m.group(2))
    else:
        m = re.fullmatch(r"(\d+)/(\d+)", s)
        if not m:
            raise ValueError(f"看不懂的權利範圍：{text!r}")
        num, den = int(m.group(1)), int(m.group(2))
    if den <= 0 or num <= 0 or num > den:
        raise ValueError(f"權利範圍不合理：{text!r}")
    return (num, den)


def format_share(f: Fraction, original_den: int | None = None) -> str:
    """分數 → 總表寫法「4 分之 1」。有原始分母就照原樣寫（40 分之 4，不約分）。"""
    if original_den and (f * original_den).denominator == 1:
        return f"{original_den} 分之 {int(f * original_den)}"
    return f"{f.denominator} 分之 {f.numerator}"


def round_half_up(x: Decimal | Fraction | int, ndigits: int = 0) -> Decimal:
    with localcontext() as ctx:
        ctx.prec = 100   # 預設 28 位有效數字，大數字會出錯
        if isinstance(x, Fraction):
            x = Decimal(x.numerator) / Decimal(x.denominator)
        q = Decimal(1).scaleb(-ndigits)
        return Decimal(x).quantize(q, rounding=ROUND_HALF_UP)


def sqm_to_ping(sqm: Decimal) -> Decimal:
    """㎡ → 坪，四捨五入到小數 2 位。"""
    return round_half_up(Decimal(sqm) * PING_PER_SQM, 2)


def share_area(area: Decimal, share: Fraction) -> Fraction:
    """持分面積的精確值（不四捨五入）。顯示時再用 round_half_up(..., 2)。"""
    return Fraction(Decimal(area)) * share


def total_value(area: Decimal, announced_value: int) -> int:
    """總現值 = 總面積 × 公告現值，四捨五入到元。"""
    return int(round_half_up(Decimal(area) * announced_value, 0))


def share_value(exact_share_area: Fraction, announced_value: int) -> int:
    """持分現值 = 精確持分面積 × 公告現值，四捨五入到元。"""
    return int(round_half_up(exact_share_area * announced_value, 0))


def share_sum_by_parcel(shares: list[Share]) -> dict[tuple[str, str], Fraction]:
    """每筆地號的持分總和。公同共有是一個 Share 物件，本來就只算一次。"""
    sums: dict[tuple[str, str], Fraction] = defaultdict(Fraction)
    for s in shares:
        sums[s.land_key] += s.share
    return dict(sums)


def check_share_sum(shares: list[Share]) -> dict[tuple[str, str], Fraction]:
    """回傳持分總和「不等於 1」的地號 → 差額（正數 = 超過、負數 = 不足）。"""
    return {k: v - 1 for k, v in share_sum_by_parcel(shares).items() if v != 1}
