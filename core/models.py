# -*- coding: utf-8 -*-
"""项目数据模型与派生字段。"""
import re
from dataclasses import asdict, dataclass, field
from datetime import date, timedelta, datetime
from typing import List, Optional

from .money import fmt_amount, rmb_upper

CONTRACT_TYPES = ["施工合同", "材料采购合同", "服务合同"]


@dataclass
class Item:
    name: str = ""
    model: str = ""
    unit: str = ""
    qty: float = 0.0
    note: str = ""
    price: float = 0.0
    qty_text: str = ""          # 文字型数量，如“8天”“3人/天”

    @property
    def amount(self) -> float:
        try:
            return round(float(self.qty) * float(self.price), 2)
        except (TypeError, ValueError):
            return 0.0

    @property
    def qty_display(self):
        """写进 Excel / 表格里显示的数量。"""
        if self.qty_text:
            return self.qty_text
        if not self.qty:
            return ""
        f = float(self.qty)
        return int(f) if f == int(f) else f

    @property
    def qty_input(self) -> str:
        """编辑框里回显的文字。"""
        return self.qty_text or ("" if not self.qty else
                                 (str(int(self.qty)) if float(self.qty) == int(self.qty) else str(self.qty)))


def cn_date(d: Optional[date]) -> str:
    if not d:
        return ""
    return f"{d.year}年{d.month}月{d.day}日"


def dot_date(d: Optional[date]) -> str:
    if not d:
        return ""
    return f"{d.year}.{d.month}.{d.day}"


def parse_date(value) -> Optional[date]:
    # 注意：datetime 是 date 的子类，必须先判 datetime
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if not value:
        return None
    s = str(value).strip()
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%Y.%m.%d", "%Y年%m月%d日", "%Y%m%d"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    return None


def strip_suffix(s: str, suffixes) -> str:
    s = (s or "").strip()
    for suf in suffixes:
        if suf and s.endswith(suf):
            return s[: -len(suf)]
    return s


def normalize_location(value: str):
    """把用户输入的地点规范成 (短地点, 详细地点)，自动补“天津市武清区”。

    '北运河（前进道-老米店闸）'      -> ('天津市武清区北运河（前进道-老米店闸）',
                                       '天津市武清区北运河（前进道-老米店闸）段。')
    '武清区北运河…'                  -> 同上
    '天津市武清区北运河…'            -> 原样
    """
    v = (value or "").strip()
    if not v:
        return "", ""
    if "天津市" not in v:
        v = ("天津市" + v) if "武清" in v else ("天津市武清区" + v)
    short = strip_suffix(v, ["段。", "段", "。"]).strip()
    return short, short + "段。"


def strip_leading_year(name: str) -> str:
    return re.sub(r"^\s*\d{2,4}\s*年\s*", "", (name or "").strip())


def tidy_text(s):
    """去掉中文标点前的多余空格，如“80% ，” -> “80%，”。"""
    if not s:
        return s or ""
    import re as _re
    s = _re.sub(r"[ \t\u3000]+([，。；：、！？）】》”])", r"\1", s)
    s = _re.sub(r"([（【《“])[ \t\u3000]+", r"\1", s)
    return s.strip()


def to_workday(d, forward=True):
    """不是工作日就往后（或往前）挪到最近的工作日。"""
    if d is None:
        return None
    step = 1 if forward else -1
    for _ in range(10):
        if d.weekday() < 5:
            return d
        d = d + timedelta(days=step)
    return d


_DUR_TAIL = r"(?:内)?(?:完工|竣工|完成|结束|交货|供货|服务|养护)"


def duration_days(text: str):
    """工期天数。支持“5天/15个工作日/2周/1个月/二十天”。

    优先取紧挨“完工/竣工/工期/周期/供货”的那个数字；
    解析不出来返回 None（调用方不得再硬塞默认值）。
    """
    t = (text or "").strip()
    if not t:
        return None
    # 1) 紧邻结束语的天数：30天内完工
    m = re.search(r"(\d+)\s*(?:个)?\s*(?:日历\s*)?天\s*" + _DUR_TAIL, t)
    if m:
        return int(m.group(1))
    # 2) 工作日 / 周 / 月
    m = re.search(r"(\d+)\s*个?\s*工作日", t)
    if m:
        return int(m.group(1))
    m = re.search(r"(\d+)\s*周", t)
    if m:
        return int(m.group(1)) * 7
    m = re.search(r"(\d+)\s*个?\s*月", t)
    if m:
        return int(m.group(1)) * 30
    # 3) 中文数字 + 天
    cn = {"一": 1, "二": 2, "两": 2, "三": 3, "四": 4, "五": 5, "六": 6,
          "七": 7, "八": 8, "九": 9, "十": 10}
    m = re.search(r"([一二两三四五六七八九十]{1,3})\s*天", t)
    if m:
        g = m.group(1)
        if g in cn:
            return cn[g]
        if g.startswith("十"):
            return 10 + cn.get(g[1:], 0)
        if len(g) == 2 and g[0] == "二" and g[1] == "十":
            return 20
        if g.endswith("十") and g[0] in cn:
            return cn[g[0]] * 10
        if len(g) == 3 and g[1] == "十":
            return cn.get(g[0], 0) * 10 + cn.get(g[2], 0)
    # 4) 兜底：任意“X天”
    m = re.search(r"(\d+)\s*(?:个)?\s*(?:日历\s*)?天", t)
    return int(m.group(1)) if m else None


def guess_location(name: str) -> str:
    """从项目名称里猜地点，只认“XX（YY）”这种括注，猜不准就返回空。"""
    s = strip_leading_year(name or "")
    m = re.search(r"([\u4e00-\u9fa5]{2,10})（([^）]{2,40})）", s)
    if m:
        return f"{m.group(1)}（{m.group(2)}）"
    return ""


@dataclass
class ProjectData:
    # ---- 基本信息 ----
    parent_name: str = "景观河道绿化养管及水面保洁项目"
    project_name: str = ""
    short_name: str = ""
    location_input: str = ""
    content: str = ""

    # ---- 承包方 / 金额 ----
    contractor: str = ""
    amount: float = 0.0
    tax_rate: str = "9"
    taxpayer: str = "一般纳税人"
    audit_amount: float = 0.0        # 核算表/综合单价出来的核算金额（招标任务书用）
    content_source: str = "auto"     # 工程内容来源：auto=按清单拼 / cost_sheet=核算表 / manual=手改
    apply_date_mode: str = "next"    # 用章申请日期：award=中标通知书当天 / next=次日
    manual_fields: list = field(default_factory=list)
    list_file: str = ""      # 第①步放进来的工程量清单原件
    price_file: str = ""     # 第③步放进来的综合单价表原件   # 用户手改过的字段，自动填充不得覆盖
    contract_type: str = "施工合同"

    # ---- 日期 ----
    sign_date: Optional[date] = None
    start_date: Optional[date] = None
    end_date: Optional[date] = None
    cost_date: Optional[date] = None
    seal_date: Optional[date] = None
    audit_date: str = ""

    # ---- 文本字段 ----
    warranty: str = "无"
    duration: str = "签订合同后5天内完工。"
    need_audit: bool = True          # 是否需要报核算申请（False=核算部直接出核算表）
    bid_method: str = "谈判"
    pm_name: str = ""
    pm_phone: str = ""
    pm_id: str = ""
    payment: str = "工程竣工验收合格，且结算完成，付清全部工程款。"

    # ---- 服务合同 ----
    work_days: int = 15

    # ---- 材料采购合同 ----
    purchase_content: str = ""
    delivery_start: Optional[date] = None
    delivery_end: Optional[date] = None
    warranty_days: int = 365
    warranty_start: Optional[date] = None
    payment_extra: str = "结算完成后支付至合同价款的95%，质保结束后支付剩余5%尾款。"

    # ---- 其他 ----
    service_qual: str = ""           # 测绘资质等级等
    outputs: dict = field(default_factory=dict)   # 每步生成过哪些文件
    sign_place_date: Optional[date] = None   # 签字处的日期（默认同签订日期）
    seal_bid_date: Optional[date] = None     # 招标文件盖章申请日期（默认同合同用章日期）
    party_a: str = "天津雍阳园林绿化有限公司"

    # ---- 清单 ----
    items: List[Item] = field(default_factory=list)
    folder_name: str = ""

    # ---------------- 派生 ----------------
    @property
    def base_name(self) -> str:
        return strip_suffix(self.project_name, ["工程"])

    @property
    def full_name(self) -> str:
        if not self.project_name:
            return ""
        return f"{self.parent_name}-{self.project_name}"

    @property
    def item_total(self) -> float:
        return round(sum(i.amount for i in self.items), 2)

    @property
    def short_location(self) -> str:
        return normalize_location(self.location_input)[0]

    @property
    def full_location(self) -> str:
        return normalize_location(self.location_input)[1]

    @property
    def apply_date(self):
        """合同用章申请日期：中标通知书次日（顺延到工作日）。"""
        if self.apply_date_mode == "manual":
            return self.seal_date
        if self.seal_bid_date:
            if self.apply_date_mode == "award":
                return to_workday(self.seal_bid_date)
            return to_workday(self.seal_bid_date + timedelta(days=1))
        if self.sign_date:
            return to_workday(self.sign_date - timedelta(days=1), forward=False)
        return None

    # ---- 统一日期链：中标 -> 用章申请 -> 签订 -> 开工 -> 竣工 ----
    @property
    def valid_sign(self):
        """签订日期必须晚于中标通知书日期，否则当作没填。"""
        if not self.sign_date:
            return None
        if self.seal_bid_date and self.sign_date <= self.seal_bid_date:
            return None
        return self.sign_date

    @property
    def chain_apply(self):
        """合同用章申请 = 中标通知书次日；没有中标日则取签订日前一个工作日。"""
        if self.apply_date_mode == "manual":
            return self.seal_date
        if self.seal_bid_date:
            if self.apply_date_mode == "award":
                return to_workday(self.seal_bid_date)
            return to_workday(self.seal_bid_date + timedelta(days=1))
        if self.sign_date:
            return to_workday(self.sign_date - timedelta(days=1), forward=False)
        return self.seal_date

    @property
    def chain_start(self):
        """开工 = 签订次日（工作日）；签订日期不合法（≤中标日）时用填的开工日期。"""
        if "start_date" in (self.manual_fields or []) and self.start_date:
            return self.start_date
        if self.valid_sign:
            return to_workday(self.valid_sign + timedelta(days=1))
        return self.start_date

    @property
    def chain_end(self):
        """竣工 = 开工 + 工期 - 1（含开工当天）。

        手改过就用手改值；工期认不出来时退回手填竣工日，不硬塞 10 天。
        """
        if "end_date" in (self.manual_fields or []) and self.end_date:
            return self.end_date
        s = self.chain_start
        if not s:
            return self.end_date
        n = duration_days(self.duration)
        if not n:
            return self.end_date
        return s + timedelta(days=max(0, n - 1))

    @property
    def price_category(self) -> str:
        """报价类别：施工类 / 服务类 / 材料采购类（按各自模板的性质分）。

        施工类  ：施工、劳务分包、养护分包、养护合同、机械租赁
        服务类  ：服务、测绘踏勘、绿植租摆、设计
        采购类  ：材料采购
        """
        t = self.contract_type or ""
        if "材料" in t and ("采购" in t or "购销" in t):
            return "材料采购类"
        for kw in ("养护", "劳务", "机械", "施工"):
            if kw in t:
                return "施工类"
        for kw in ("服务", "测绘", "踏勘", "绿植", "租摆", "设计"):
            if kw in t:
                return "服务类"
        return "施工类"

    @property
    def project_type(self) -> str:
        cat = self.price_category
        return "工程施工类" if cat == "施工类" else cat

    @property
    def main_item_names(self, limit: int = 4):
        """挑"主要工作内容"：同名合并，按金额（没单价就按数量）从大到小取前几项。"""
        total = {}
        order = []
        for it in self.items:
            n = (it.name or "").strip()
            if not n:
                continue
            if n not in total:
                total[n] = 0.0
                order.append(n)
            total[n] += float(it.amount) if it.price else float(it.qty or 0)
        if not order:
            return []
        ranked = sorted(order, key=lambda n: (-total[n], order.index(n)))
        picked = ranked[:max(1, limit)]
        # 选出来之后，按在清单里出现的先后顺序排，读着顺
        return [n for n in order if n in picked]

    @property
    def auto_content(self) -> str:
        names = self.main_item_names
        head = f"含{self.base_name}"
        if names:
            verb = "及更换" if self.contract_type == "施工合同" else "及"
            head += verb + "、".join(names)
        tail = "等工程范围内全部工作内容" if self.contract_type == "服务合同" \
            else "等施工范围内全部工作内容"
        return head + tail + "且包含施工所需全部安措费"

    @property
    def auto_duration(self) -> str:
        if self.start_date and self.end_date:
            return f"{cn_date(self.start_date)}-{cn_date(self.end_date)}"
        return self.duration

    def tokens(self) -> dict:
        sd = self.sign_date
        return {
            "工程名称": self.parent_name,
            "项目全称": self.full_name,
            "施工项目": self.project_name,
            "施工项目_无工程": self.base_name,
            "项目地点": self.short_location,
            "工程地点": self.full_location,
            "工程内容": self.content or self.auto_content,
            "承包方": self.contractor,
            "合同金额": fmt_amount(self.amount),
            "核算金额": fmt_amount(self.audit_amount or self.item_total or self.amount),
            "项目类型": self.project_type,
            "报价类别": self.price_category,
            "金额大写": rmb_upper(self.amount),
            "税率": self.tax_rate,
            "签订日期": cn_date(sd),
            "签订年": sd.year if sd else "",
            "签订月": sd.month if sd else "",
            "签订日": sd.day if sd else "",
            "开工日期": cn_date(self.chain_start),
            "竣工日期": cn_date(self.chain_end),
            "质保期": self.warranty,
            "工期说明": self.duration,
            "工期天数": self.work_days,
            "招标方式": self.bid_method,
            "出成本时间": cn_date(self.cost_date),
            "项目经理": self.pm_name,
            "项目经理电话": self.pm_phone,
            "项目经理身份证": self.pm_id,
            "付款方式": tidy_text(self.payment),
            "用章申请日期": cn_date(self.chain_apply),
            "签约日期": cn_date(self.sign_place_date or self.sign_date),
            "核算申请日期": self.audit_date,
            # 材料采购
            "采购内容": self.purchase_content or self.short_name,
            "交货开始": cn_date(self.delivery_start),
            "交货结束": cn_date(self.delivery_end),
            "质保天数": self.warranty_days,
            "质保起算": dot_date(self.warranty_start),
            "付款补充": self.payment_extra,
            # 其他合同类型用
            "甲方名称": self.party_a,
            "服务资质": self.service_qual,
            "服务期间": (f"{cn_date(self.chain_start)} 至 {cn_date(self.chain_end)}"
                         if self.chain_start and self.chain_end else ""),
        }

    # ---- 供 excel 使用 ----
    def price_rows(self):
        return [
            {
                "no": i + 1,
                "name": it.name,
                "model": it.model,
                "unit": it.unit,
                "qty": it.qty_display,
                "note": it.note,
                "price": it.price if it.price else None,
                "amount": it.amount if it.price else None,
            }
            for i, it in enumerate(self.items)
        ]

    def material_rows(self):
        return [
            [it.name, it.model, it.unit, it.qty_display,
             it.price if it.price else "", it.amount if it.price else "", it.note]
            for it in self.items
        ]

    def seal_form_cells(self) -> dict:
        b5 = (
            "分包合同主要内容及金额：\n"
            f"1、{self.project_name}\n"
            f"{self.contractor}（开工时间：{cn_date(self.chain_start)}，"
            f"竣工时间：{cn_date(self.chain_end)}。质保期：{self.warranty}）"
            f"合同金额：{fmt_amount(self.amount)}元。\n\n"
        )
        return {
            "Sheet1!C3": f"申请时间：    {cn_date(self.chain_apply)}",
            "Sheet1!B4": f"工程名称：{self.parent_name}",
            "Sheet1!B5": b5,
            "Sheet2!B3": self.parent_name,
            "Sheet2!C3": self.project_name,
            "Sheet2!F3": self.contractor,
            "Sheet2!G3": float(self.amount),
        }

    # ---- 序列化 ----
    def to_dict(self) -> dict:
        d = asdict(self)
        for k in ("sign_date", "start_date", "end_date", "cost_date",
                  "seal_date", "delivery_start", "delivery_end", "warranty_start",
                  "sign_place_date", "seal_bid_date"):
            v = getattr(self, k)
            d[k] = v.isoformat() if v else None
        return d

    @classmethod
    def from_dict(cls, d: dict) -> "ProjectData":
        obj = cls()
        item_keys = {"name", "model", "unit", "qty", "note", "price", "qty_text"}
        for k, v in (d or {}).items():
            if k == "items":
                obj.items = [Item(**{kk: vv for kk, vv in (it or {}).items() if kk in item_keys})
                             for it in (v or [])]
            elif k in ("sign_date", "start_date", "end_date", "cost_date",
                       "seal_date", "delivery_start", "delivery_end", "warranty_start",
                       "sign_place_date", "seal_bid_date"):
                setattr(obj, k, parse_date(v))
            elif hasattr(obj, k):
                setattr(obj, k, v)
        return obj
