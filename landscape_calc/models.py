"""資料結構：土地、所有權人、持分、他項權利、建物。

數值的存法：
- 面積用 Decimal（謄本上是兩位小數，不能有浮點誤差）
- 持分用 Fraction（像 109000分之27259 這種分母，用小數一定有誤差）
- 公告現值、金額用 int（元）
"""
from __future__ import annotations

import unicodedata
from dataclasses import dataclass, field
from decimal import Decimal
from fractions import Fraction


@dataclass(frozen=True)
class Source:
    """資料從哪裡來，出錯時才能回頭查。"""
    file: str = ""
    location: str = ""  # 例如「持分!第5列」或「第3頁」

    def __str__(self) -> str:
        return f"{self.file} {self.location}".strip()


@dataclass
class Land:
    section: str          # 段，例如「○○段」
    parcel: str           # 地號（文字），例如「42」「291-1」
    area: Decimal         # 面積 ㎡
    zoning: str           # 使用分區
    announced_value: int  # 公告現值 元/㎡
    source: Source = field(default_factory=Source)

    @property
    def key(self) -> tuple[str, str]:
        return (self.section, self.parcel)


# 名稱裡出現就算機關／公司
ORG_KEYWORDS = ("銀行", "公司", "合作社", "農會", "漁會", "信託", "保險", "基金會", "協會", "管理委員會",
                "祭祀公業", "神明會", "教會", "政府", "公所", "國有", "財團法人", "社團法人")
# 單字只看結尾（「新北市」是機關，「林鎮宇」不是）
ORG_SUFFIXES = ("市", "縣", "鄉", "鎮", "部", "署", "局", "處", "寺", "宮", "廟")


@dataclass(frozen=True)
class Owner:
    name: str
    id_no: str = ""    # 統一編號；第二類謄本會是遮蔽過的
    address: str = ""

    @property
    def normalized_id(self) -> str:
        """全形轉半形、去空白、轉大寫、＊ → *。"""
        return unicodedata.normalize("NFKC", self.id_no).replace(" ", "").upper()

    @property
    def is_organization(self) -> bool:
        """機關、公司、銀行：統一編號是 8 碼數字，或名稱帶有機關／公司字樣。"""
        s = self.normalized_id
        if len(s) == 8 and s.isdigit():
            return True
        name = self.name.strip()
        return any(k in name for k in ORG_KEYWORDS) or (len(name) >= 3 and name.endswith(ORG_SUFFIXES))

    @property
    def is_natural_person(self) -> bool:
        """不是機關、公司就當作自然人（寧可多遮，不要漏遮）。"""
        return bool(self.name) and not self.is_organization


@dataclass
class Share:
    """一筆持分。公同共有時，owners 有多人、共同擁有這一份 share。"""
    section: str
    parcel: str
    share: Fraction
    owners: list[Owner]
    joint: bool = False   # 公同共有
    display_den: int | None = None  # 謄本原本的分母（40分之4 要照寫，不約分成 10分之1）
    source: Source = field(default_factory=Source)

    @property
    def land_key(self) -> tuple[str, str]:
        return (self.section, self.parcel)


@dataclass
class Encumbrance:
    """他項權利（抵押權等），掛在某位所有權人的持分上。"""
    section: str
    parcel: str
    obligor: Owner        # 設定義務人（就是土地所有權人）
    right_type: str       # 權利種類，例如「抵押權」「最高限額抵押權」
    holder: Owner         # 權利人，例如銀行
    amount: int           # 擔保債權總金額（元）
    joint_parcels: list[str] = field(default_factory=list)  # 共同擔保地號
    source: Source = field(default_factory=Source)


@dataclass
class Building:
    building_no: str           # 建號
    address: str               # 建物門牌
    owner: Owner | None
    site_parcels: list[tuple[str, str]]  # 基地坐落 [(段, 地號)]
    floor_area: Decimal | None = None
    source: Source = field(default_factory=Source)


@dataclass
class Project:
    """一個案子的全部資料。"""
    city: str = ""       # 縣市
    district: str = ""   # 鄉鎮市區
    title: str = ""      # 有填就直接當總表標題
    lands: list[Land] = field(default_factory=list)
    shares: list[Share] = field(default_factory=list)
    encumbrances: list[Encumbrance] = field(default_factory=list)
    buildings: list[Building] = field(default_factory=list)


@dataclass
class Issue:
    """驗證或檢核發現的問題。level：錯誤（不能算）／警告（能算但要人看）。"""
    level: str
    sheet: str
    row: int | None
    message: str

    def __str__(self) -> str:
        where = f"{self.sheet}" + (f" 第{self.row}列" if self.row else "")
        return f"[{self.level}] {where}：{self.message}"
