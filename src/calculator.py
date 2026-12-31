"""
核心数据读取与计算引擎：
- 严格按照《数据逻辑.docx》及《每日通报2026-1213.xlsx》实现分站、县区级及分县区到站排名全流程指标计算。
- 支持 130% 封顶规则：基础品类完成率（权重40%）与累月营业额完成率（权重10%）均按 130% 封顶，毛利完成率（权重50%）不封顶。
- 全面采用 openpyxl read_only + reset_dimensions 高速流式读取，并支持实时进度回调供 UI 进度条展示。
"""

import calendar
import datetime
import os
import re
from collections import defaultdict
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Tuple

import openpyxl

from default_data import DISTRICTS_ALL, DISTRICTS_CORE

ProgressCB = Optional[Callable[[int, str], None]]


def _emit(cb: ProgressCB, pct: int, msg: str) -> None:
    if cb is not None:
        cb(pct, msg)


def _to_float(val: Any) -> float:
    if val is None or val == "":
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip().replace(",", "")
    if s in ("", "-", "--", "None", "#DIV/0!", "#N/A", "#VALUE!"):
        return 0.0
    if s.endswith("%"):
        try:
            return float(s[:-1]) / 100.0
        except Exception:
            return 0.0
    try:
        return float(s)
    except Exception:
        return 0.0


def _norm_code(val: Any) -> str:
    if val is None:
        return ""
    if isinstance(val, float) and val.is_integer():
        return str(int(val))
    s = str(val).strip()
    if s.endswith(".0"):
        s = s[:-2]
    return s


def canonicalize_station_name(name: str) -> str:
    """将不同系统的站点名称归一化为无歧义核心名，便于跨系统精准匹配。"""
    s = (name or "").strip()
    if not s:
        return ""
    if s in ("市本部", "示范市公司", "示范市本部"):
        return "市本部"
    s = re.sub(r"[（(]含网点[）)]", "", s)
    s = re.sub(r"(_z|_w|_t)+$", "", s, flags=re.IGNORECASE)
    for token in [
        "石油分公司",
        "示范市",
        "示范",
        "城东片区",
        "西郊片区",
        "南湖片区",
        "经营部",
        "加油（加气）站",
        "加油(加气)站",
        "加油站",
        "便利店",
        "站",
    ]:
        s = s.replace(token, "")
    s = s.replace("第", "")
    s = re.sub(r"[\s_\-（）()]+", "", s)
    return s


class StationMatcher:
    """多键跨系统站点匹配器：标准编码 -> 组织编码 -> 精确名称/别名 -> 归一化核心名。"""

    def __init__(self, stations: List[Dict[str, Any]]):
        self.stations = stations
        self.by_std_code: Dict[str, str] = {}
        self.by_org_code: Dict[str, str] = {}
        self.by_exact_name: Dict[str, str] = {}
        self.by_canon: Dict[str, str] = {}

        for st in stations:
            name = st["name"]
            std = _norm_code(st.get("std_code", ""))
            org = _norm_code(st.get("org_code", ""))
            if std:
                self.by_std_code[std] = name
            if org:
                self.by_org_code[org] = name
            self.by_exact_name[name] = name
            short = str(st.get("short_name", "") or "").strip()
            if short:
                self.by_exact_name.setdefault(short, name)
            for alias in st.get("aliases", []):
                a = str(alias or "").strip()
                if a:
                    self.by_exact_name[a] = name
                    ck_a = canonicalize_station_name(a)
                    if ck_a and ck_a not in self.by_canon:
                        self.by_canon[ck_a] = name
            ck = canonicalize_station_name(name)
            if ck and ck not in self.by_canon:
                self.by_canon[ck] = name

    def match(self, std_code: str = "", org_code: str = "", name: str = "") -> Optional[str]:
        sc = _norm_code(std_code)
        oc = _norm_code(org_code)
        nm = (name or "").strip()

        if sc and sc in self.by_std_code:
            return self.by_std_code[sc]
        if sc and sc in self.by_org_code:
            return self.by_org_code[sc]
        if oc and oc in self.by_org_code:
            return self.by_org_code[oc]
        if oc and oc in self.by_std_code:
            return self.by_std_code[oc]
        if nm and nm in self.by_exact_name:
            return self.by_exact_name[nm]
        if nm:
            ck = canonicalize_station_name(nm)
            if ck and ck in self.by_canon:
                return self.by_canon[ck]
        return None


def auto_discover_files(folder_path: str) -> Dict[str, str]:
    """扫描目录，自动识别日报所需各类 Excel 数据源。"""
    found: Dict[str, str] = {
        "dangqi_quan": "",
        "dangqi_ling": "",
        "yangcheka": "",
        "dianzi_quan": "",
        "sheng_jianbiao": "",
        "crm": "",
    }
    p = Path(folder_path)
    if not p.exists() or not p.is_dir():
        return found

    xlsx_files = [
        f for f in sorted(p.iterdir())
        if f.is_file() and f.suffix.lower() in (".xlsx", ".xlsm") and not f.name.startswith("~$")
    ]
    for f in xlsx_files:
        n = f.name
        n_low = n.lower()
        if "当期全" in n and not found["dangqi_quan"]:
            found["dangqi_quan"] = str(f)
        elif "当期零" in n and not found["dangqi_ling"]:
            found["dangqi_ling"] = str(f)
        elif "养车卡" in n and not found["yangcheka"]:
            found["yangcheka"] = str(f)
        elif "电子券" in n and not found["dianzi_quan"]:
            found["dianzi_quan"] = str(f)
        elif ("日通报简表" in n or "发地市" in n or "券匹配" in n) and not found["sheng_jianbiao"]:
            found["sheng_jianbiao"] = str(f)
        elif "crm" in n_low and not found["crm"]:
            found["crm"] = str(f)
    return found


def infer_report_date_from_folder(folder_path: str, files: Dict[str, str]) -> Optional[datetime.date]:
    """尝试从文件夹名或文件名/养车卡下单日期推断报表日期。"""
    p = Path(folder_path)
    if p.exists() and p.is_dir():
        for f in p.iterdir():
            m = re.search(r"(20\d{2})[-._]?(\d{2})(\d{2})", f.name)
            if m and "每日通报" in f.name:
                try:
                    return datetime.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
                except ValueError:
                    pass
    yck = files.get("yangcheka", "")
    if yck and os.path.exists(yck):
        try:
            wb = openpyxl.load_workbook(yck, data_only=True, read_only=True)
            ws = wb.active
            ws.reset_dimensions()
            rows_iter = ws.iter_rows(values_only=True)
            headers = [str(x or "").strip() for x in next(rows_iter, ())]
            if "下单日期" in headers:
                idx = headers.index("下单日期")
                max_d: Optional[datetime.date] = None
                for i, row in enumerate(rows_iter):
                    if i > 200:
                        break
                    val = row[idx] if idx < len(row) else None
                    if isinstance(val, datetime.datetime):
                        d = val.date()
                    elif isinstance(val, datetime.date):
                        d = val
                    elif isinstance(val, str):
                        m = re.match(r"(\d{4})[-/](\d{1,2})[-/](\d{1,2})", val.strip())
                        d = datetime.date(int(m.group(1)), int(m.group(2)), int(m.group(3))) if m else None
                    else:
                        d = None
                    if d and (max_d is None or d > max_d):
                        max_d = d
                wb.close()
                if max_d:
                    return max_d
            wb.close()
        except Exception:
            pass
    m = re.fullmatch(r"(\d{2})(\d{2})", p.name.strip())
    if m:
        today = datetime.date.today()
        try:
            return datetime.date(today.year, int(m.group(1)), int(m.group(2)))
        except ValueError:
            pass
    return None


def _iter_fast_rows(file_path: str, sheet_name: Optional[str] = None):
    """使用 openpyxl read_only + reset_dimensions 高速流式读取，避免大表格卡顿。"""
    wb = openpyxl.load_workbook(file_path, data_only=True, read_only=True)
    ws = wb[sheet_name] if (sheet_name and sheet_name in wb.sheetnames) else wb.active
    ws.reset_dimensions()
    it = ws.iter_rows(values_only=True)
    header_row = next(it, ())
    headers = [str(x or "").strip() for x in header_row]
    return wb, headers, it


@dataclass
class ParsedSourceData:
    sales_raw: Dict[str, float] = field(default_factory=dict)
    profit_raw: Dict[str, float] = field(default_factory=dict)
    wash_coupon: Dict[str, float] = field(default_factory=dict)
    retail_no_tobacco: Dict[str, float] = field(default_factory=dict)
    yangcheka_auto: Dict[str, float] = field(default_factory=dict)
    ecoupon: Dict[str, float] = field(default_factory=dict)
    crm_coupon: Dict[str, float] = field(default_factory=dict)
    coupon_rules_count: int = 0
    warnings: List[str] = field(default_factory=list)
    stats: Dict[str, Any] = field(default_factory=dict)


@dataclass
class StationRowResult:
    seq: int
    name: str
    short_name: str
    std_code: str
    district: str
    sales_raw: float
    yck_auto_add: float
    sales_manual_add: float
    sales_manual_sub: float
    sales_total_adj: float
    crm_coupon: float
    wash_coupon: float
    ecoupon: float
    coupon_total: float
    sales_after_coupon: float
    profit_raw: float
    profit_auto_add: float
    profit_manual_add: float
    profit_manual_sub: float
    profit_total_adj: float
    profit_after_coupon: float
    retail_raw: float
    retail_manual_add: float
    retail_manual_sub: float
    retail_adj: float
    oil_monthly: float
    oil_daily: float
    oil_progress: float
    ton_oil_sales: float


@dataclass
class StationRankRow:
    """分片区到站完成率排名行（与《到站（城东片区）》《到站（西郊、南湖）》一一对应）。"""
    rank: int
    district: str
    name: str
    short_name: str
    ton_oil_sales: float             # 元/吨
    retail_wan: float                # 万元
    base_target_wan: float           # 万元
    base_incl_wan: float             # 万元（含非非互促赠券）
    base_excl_wan: float             # 万元（剔除非非互促赠券）
    base_rate: float                 # 实际基础品类完成率
    base_rate_capped: float          # 130% 封顶后用于算综合完成率的值
    base_capped: bool                # 是否触发基础品类 130% 封顶
    profit_target_wan: float         # 万元
    profit_incl_wan: float           # 万元
    profit_excl_wan: float           # 万元
    profit_rate: float               # 毛利完成率（不封顶）
    gross_margin: float              # 毛利率
    prev_cum_target_wan: float       # 年初至上月累计目标
    prev_cum_actual_wan: float       # 年初至上月累计实际
    cum_target_wan: float            # 年初至当月累计目标
    cum_actual_wan: float            # 年初至当月累计实际
    cum_rate: float                  # 实际累月完成率
    cum_rate_capped: float           # 130% 封顶后用于算综合完成率的值
    cum_capped: bool                 # 是否触发累月完成率 130% 封顶
    composite_rate: float            # 综合完成率 = min(基础,1.3)*40% + 毛利*50% + min(累月,1.3)*10%


@dataclass
class DistrictRowResult:
    row_type: str  # "total" | "district" | "hebi" | "shangke"
    seq_label: str
    unit: str
    oil_monthly: float
    oil_daily: float
    oil_progress: float
    ton_oil_sales: Optional[float]
    retail_wan: float
    base_target_wan: Optional[float]
    base_incl_wan: float
    base_excl_wan: float
    base_rate: Optional[float]
    profit_target_wan: Optional[float]
    profit_incl_wan: float
    profit_excl_wan: float
    profit_rate: Optional[float]
    gross_margin: Optional[float]
    cum_target_wan: Optional[float]
    cum_actual_wan: float
    cum_rate: Optional[float]
    composite_rate: Optional[float]
    rank_label: str = ""


@dataclass
class ReportResult:
    report_date: datetime.date
    days_in_month: int
    month_progress: float
    station_rows: List[StationRowResult]
    district_rows: List[DistrictRowResult]  # 固定6行：合计 + 3核心片区 + 市本部 + 商客
    ranked_districts: List[DistrictRowResult]
    district_station_rankings: Dict[str, List[StationRankRow]] = field(default_factory=dict)  # 各核心片区 -> 排名列表
    warnings: List[str] = field(default_factory=list)


def _find_header_index(headers: List[str], candidates: List[str]) -> Optional[int]:
    for cand in candidates:
        for idx, h in enumerate(headers):
            if h == cand:
                return idx
    for cand in candidates:
        for idx, h in enumerate(headers):
            if cand in h:
                return idx
    return None


def load_coupon_rules(sheng_jianbiao_path: str) -> Tuple[Dict[str, Tuple[float, float]], str]:
    """从省公司日通报简表读取《券匹配》规则表（流式高速读取）。"""
    wb = openpyxl.load_workbook(sheng_jianbiao_path, data_only=True, read_only=True)
    target_sheet = None
    for sname in wb.sheetnames:
        if "券匹配" in sname or "劵匹配" in sname:
            target_sheet = sname
            break
    if not target_sheet:
        for sname in wb.sheetnames:
            if sname.strip() in ("券", "劵") or "电子券" in sname:
                target_sheet = sname
                break
    if not target_sheet:
        target_sheet = wb.sheetnames[0]

    ws = wb[target_sheet]
    ws.reset_dimensions()
    it = ws.iter_rows(values_only=True)
    headers = [str(x or "").strip() for x in next(it, ())]
    idx_code = _find_header_index(headers, ["电子券规则编码", "规则编码"])
    idx_kaohe = _find_header_index(headers, ["考核剔非非（不含洗衣洗车）", "考核剔非非", "考核剔"])
    idx_weiqi = _find_header_index(headers, ["尾气券", "尾气劵", "尾气"])

    if idx_code is None or idx_kaohe is None:
        wb.close()
        raise ValueError(f"在《{os.path.basename(sheng_jianbiao_path)}》的工作表“{target_sheet}”中未找到“电子券规则编码”或“考核剔非非”列。")

    rules: Dict[str, Tuple[float, float]] = {}
    for row in it:
        if idx_code >= len(row):
            continue
        code = str(row[idx_code] or "").strip()
        if not code:
            continue
        kaohe = _to_float(row[idx_kaohe]) if idx_kaohe < len(row) else 0.0
        weiqi = _to_float(row[idx_weiqi]) if (idx_weiqi is not None and idx_weiqi < len(row)) else 0.0
        rules[code] = (kaohe, weiqi)
    wb.close()
    return rules, target_sheet


def parse_all_sources(
    files: Dict[str, str],
    stations: List[Dict[str, Any]],
    cached_coupon_rules: Optional[Dict[str, Tuple[float, float]]] = None,
    progress_cb: ProgressCB = None,
) -> Tuple[ParsedSourceData, Optional[Dict[str, Tuple[float, float]]]]:
    """
    高速流式解析全部源 Excel 文件，并通过 progress_cb 实时汇报当前步骤与进度百分比。
    """
    matcher = StationMatcher(stations)
    parsed = ParsedSourceData()
    new_rules: Optional[Dict[str, Tuple[float, float]]] = None

    # 1. 当期全（必填）
    dq_quan = files.get("dangqi_quan", "").strip()
    if not dq_quan or not os.path.exists(dq_quan):
        raise FileNotFoundError("请先选择“当期全”Excel 文件！")

    _emit(progress_cb, 18, "正在解析《当期全》销售、毛利与洗车券明细...")
    wb, headers, it = _iter_fast_rows(dq_quan)
    i_org_code = _find_header_index(headers, ["编码|组织", "组织编码", "门店编码"])
    i_org_name = _find_header_index(headers, ["名称|组织", "组织名称", "门店名称", "站点名称"])
    i_prod_name = _find_header_index(headers, ["名称|商品", "商品名称"])
    i_sales = _find_header_index(headers, ["含税|销售金额", "含税销售金额", "销售金额"])
    i_profit = _find_header_index(headers, ["含税|毛利金额", "含税毛利金额", "毛利金额"])

    if i_org_name is None or i_sales is None or i_profit is None:
        wb.close()
        raise ValueError("《当期全》缺少必要列（名称|组织、含税|销售金额、含税|毛利金额）。")

    sales_map: Dict[str, float] = defaultdict(float)
    profit_map: Dict[str, float] = defaultdict(float)
    wash_raw_map: Dict[str, float] = defaultdict(float)
    unmatched_quan = set()
    quan_rows = 0

    for row in it:
        rlen = len(row)
        org_name = str(row[i_org_name] or "").strip() if i_org_name < rlen else ""
        org_code = _norm_code(row[i_org_code]) if (i_org_code is not None and i_org_code < rlen) else ""
        if not org_name and not org_code:
            continue
        if org_name in ("合计", "总计"):
            continue
        quan_rows += 1
        st_name = matcher.match(org_code=org_code, name=org_name)
        if not st_name:
            unmatched_quan.add(f"{org_code} {org_name}".strip())
            continue
        s_val = _to_float(row[i_sales]) if i_sales < rlen else 0.0
        p_val = _to_float(row[i_profit]) if i_profit < rlen else 0.0
        sales_map[st_name] += s_val
        profit_map[st_name] += p_val
        if i_prod_name is not None and i_prod_name < rlen:
            pn = str(row[i_prod_name] or "")
            if "油非互动洗车券15元1张" in pn:
                wash_raw_map[st_name] += s_val
    wb.close()

    parsed.sales_raw = dict(sales_map)
    parsed.profit_raw = dict(profit_map)
    parsed.wash_coupon = {k: v * 0.4 for k, v in wash_raw_map.items()}
    parsed.stats["dangqi_quan_rows"] = quan_rows
    if unmatched_quan:
        parsed.warnings.append(f"《当期全》中有 {len(unmatched_quan)} 个未匹配站点：{', '.join(sorted(unmatched_quan)[:5])}")

    # 2. 当期零（必填）
    dq_ling = files.get("dangqi_ling", "").strip()
    if not dq_ling or not os.path.exists(dq_ling):
        raise FileNotFoundError("请先选择“当期零”Excel 文件！")

    _emit(progress_cb, 42, "正在解析《当期零》剔除烟草后的零售明细...")
    wb, headers, it = _iter_fast_rows(dq_ling)
    i_org_code = _find_header_index(headers, ["编码|组织", "组织编码"])
    i_org_name = _find_header_index(headers, ["名称|组织", "组织名称", "站点名称"])
    i_cat_code = _find_header_index(headers, ["编码|品类", "品类编码"])
    i_sales = _find_header_index(headers, ["含税|销售金额", "含税销售金额", "销售金额"])

    if i_org_name is None or i_cat_code is None or i_sales is None:
        wb.close()
        raise ValueError("《当期零》缺少必要列（名称|组织、编码|品类、含税|销售金额）。")

    retail_map: Dict[str, float] = defaultdict(float)
    unmatched_ling = set()
    ling_rows = 0
    for row in it:
        rlen = len(row)
        org_name = str(row[i_org_name] or "").strip() if i_org_name < rlen else ""
        org_code = _norm_code(row[i_org_code]) if (i_org_code is not None and i_org_code < rlen) else ""
        if not org_name and not org_code:
            continue
        if org_name in ("合计", "总计"):
            continue
        cat_code = _norm_code(row[i_cat_code]) if i_cat_code < rlen else ""
        if cat_code == "20":
            continue
        ling_rows += 1
        st_name = matcher.match(org_code=org_code, name=org_name)
        if not st_name:
            unmatched_ling.add(f"{org_code} {org_name}".strip())
            continue
        retail_map[st_name] += _to_float(row[i_sales]) if i_sales < rlen else 0.0
    wb.close()

    parsed.retail_no_tobacco = dict(retail_map)
    parsed.stats["dangqi_ling_rows"] = ling_rows
    if unmatched_ling:
        parsed.warnings.append(f"《当期零》中有 {len(unmatched_ling)} 个未匹配站点：{', '.join(sorted(unmatched_ling)[:5])}")

    # 3. 养车卡
    _emit(progress_cb, 60, "正在解析《养车卡》未售后订单自动调整...")
    yck_path = files.get("yangcheka", "").strip()
    if yck_path and os.path.exists(yck_path):
        wb, headers, it = _iter_fast_rows(yck_path)
        i_dept = _find_header_index(headers, ["所属部门", "站点名称", "员工所属门店"])
        i_after = _find_header_index(headers, ["售后状态"])
        i_amt = _find_header_index(headers, ["商品销售金额", "销售金额"])

        if i_dept is None or i_after is None or i_amt is None:
            wb.close()
            raise ValueError("《养车卡》缺少必要列（所属部门、售后状态、商品销售金额）。")

        yck_map: Dict[str, float] = defaultdict(float)
        unmatched_yck = set()
        yck_cnt = 0
        for row in it:
            rlen = len(row)
            after_status = str(row[i_after] or "").strip() if i_after < rlen else ""
            if after_status != "未售后":
                continue
            dept = str(row[i_dept] or "").strip() if i_dept < rlen else ""
            if not dept:
                continue
            yck_cnt += 1
            st_name = matcher.match(name=dept)
            if not st_name:
                unmatched_yck.add(dept)
                continue
            yck_map[st_name] += _to_float(row[i_amt]) if i_amt < rlen else 0.0
        wb.close()
        parsed.yangcheka_auto = dict(yck_map)
        parsed.stats["yangcheka_orders"] = yck_cnt
        if unmatched_yck:
            parsed.warnings.append(f"《养车卡》中有 {len(unmatched_yck)} 个未匹配部门：{', '.join(sorted(unmatched_yck)[:5])}")
    else:
        parsed.warnings.append("未选择《养车卡》文件，养车卡自动调整增加额默认按 0 处理。")

    # 4. 省公司券匹配 + 电子券
    dzq_path = files.get("dianzi_quan", "").strip()
    sheng_path = files.get("sheng_jianbiao", "").strip()
    coupon_rules: Dict[str, Tuple[float, float]] = {}

    if sheng_path and os.path.exists(sheng_path):
        _emit(progress_cb, 72, "正在读取省公司《券匹配》规则表...")
        coupon_rules, used_sheet = load_coupon_rules(sheng_path)
        new_rules = coupon_rules
        parsed.coupon_rules_count = len(coupon_rules)
        parsed.stats["coupon_rules_sheet"] = used_sheet
    elif cached_coupon_rules:
        coupon_rules = cached_coupon_rules
        parsed.coupon_rules_count = len(coupon_rules)
        if dzq_path:
            parsed.warnings.append(f"未选择本次省公司简表，已自动沿用上次缓存的 {len(coupon_rules)} 条《券匹配》规则。")

    if dzq_path and os.path.exists(dzq_path):
        if not coupon_rules:
            raise ValueError("已选择《电子券》文件，但未提供省公司《日通报简表（含券匹配）》且无历史缓存规则，请先选择省公司简表！")
        _emit(progress_cb, 84, "正在核算《电子券》分站剔除金额...")
        wb, headers, it = _iter_fast_rows(dzq_path)
        i_id = _find_header_index(headers, ["id"])
        i_time = _find_header_index(headers, ["用券时间"])
        i_st_code = _find_header_index(headers, ["用券站点编码", "站点编码", "标准编码"])
        i_st_name = _find_header_index(headers, ["用券站点名称", "站点名称"])
        i_rule = _find_header_index(headers, ["电子券规则编码", "规则编码"])
        i_amt = _find_header_index(headers, ["拆分后商品用券金额", "拆分后用券金额", "用券金额"])

        if i_rule is None or i_amt is None or (i_st_code is None and i_st_name is None):
            wb.close()
            raise ValueError("《电子券》缺少必要列（用券站点编码/名称、电子券规则编码、拆分后商品用券金额）。")

        ec_map: Dict[str, float] = defaultdict(float)
        unmatched_ec_st = set()
        missing_rules: Dict[str, float] = defaultdict(float)
        ec_cnt = 0

        for row in it:
            rlen = len(row)
            if i_id is not None and i_id < rlen and str(row[i_id] or "").strip() == "-":
                continue
            if i_time is not None and i_time < rlen and str(row[i_time] or "").strip() in ("总计", "合计"):
                continue
            scode = _norm_code(row[i_st_code]) if (i_st_code is not None and i_st_code < rlen) else ""
            sname = str(row[i_st_name] or "").strip() if (i_st_name is not None and i_st_name < rlen) else ""
            rcode = str(row[i_rule] or "").strip() if i_rule < rlen else ""
            if not scode and not sname and not rcode:
                continue
            ec_cnt += 1
            st_name = matcher.match(std_code=scode, name=sname)
            if not st_name:
                unmatched_ec_st.add(f"{scode} {sname}".strip())
                continue
            amt = _to_float(row[i_amt]) if i_amt < rlen else 0.0
            if rcode in coupon_rules:
                kaohe, weiqi = coupon_rules[rcode]
                ec_map[st_name] += amt * kaohe + amt * weiqi
            else:
                missing_rules[rcode] += amt
        wb.close()

        parsed.ecoupon = dict(ec_map)
        parsed.stats["ecoupon_rows"] = ec_cnt
        if unmatched_ec_st:
            parsed.warnings.append(f"《电子券》中有 {len(unmatched_ec_st)} 个未匹配站点：{', '.join(sorted(unmatched_ec_st)[:5])}")
        if missing_rules:
            total_miss = sum(missing_rules.values())
            parsed.warnings.append(
                f"《电子券》中有 {len(missing_rules)} 个规则编码在《券匹配》表中未找到（涉及用券金额 {total_miss:.2f} 元，按0剔除）："
                + ", ".join(list(missing_rules.keys())[:4])
            )
    else:
        parsed.warnings.append("未选择《电子券》文件，新零售电子券剔除额默认按 0 处理。")

    # 5. CRM券（可选）
    crm_path = files.get("crm", "").strip()
    if crm_path and os.path.exists(crm_path):
        _emit(progress_cb, 91, "正在解析《CRM》优惠券分摊金额...")
        wb, headers, it = _iter_fast_rows(crm_path)
        i_st_code = _find_header_index(headers, ["用券站点编码", "站点编码", "标准编码", "编码|组织", "油站编码"])
        i_st_name = _find_header_index(headers, ["用券站点名称", "站点名称", "名称|组织", "油站名称", "门店名称"])
        i_amt = _find_header_index(headers, ["拆分后用券金额", "拆分后商品用券金额", "用券金额"])
        i_ratio = _find_header_index(headers, ["非油分摊比例", "非油比例", "分摊比例"])

        if i_amt is None or i_ratio is None or (i_st_code is None and i_st_name is None):
            wb.close()
            raise ValueError("《CRM》文件缺少必要列（站点编码/名称、拆分后用券金额、非油分摊比例）。")

        crm_map: Dict[str, float] = defaultdict(float)
        unmatched_crm = set()
        crm_cnt = 0
        for row in it:
            rlen = len(row)
            scode = _norm_code(row[i_st_code]) if (i_st_code is not None and i_st_code < rlen) else ""
            sname = str(row[i_st_name] or "").strip() if (i_st_name is not None and i_st_name < rlen) else ""
            if not scode and not sname:
                continue
            if sname in ("合计", "总计"):
                continue
            crm_cnt += 1
            st_name = matcher.match(std_code=scode, name=sname)
            if not st_name:
                unmatched_crm.add(f"{scode} {sname}".strip())
                continue
            amt = _to_float(row[i_amt]) if i_amt < rlen else 0.0
            ratio = _to_float(row[i_ratio]) if i_ratio < rlen else 0.0
            crm_map[st_name] += amt * ratio
        wb.close()
        parsed.crm_coupon = dict(crm_map)
        parsed.stats["crm_rows"] = crm_cnt
        if unmatched_crm:
            parsed.warnings.append(f"《CRM》文件中有 {len(unmatched_crm)} 个未匹配站点：{', '.join(sorted(unmatched_crm)[:5])}")

    _emit(progress_cb, 95, "正在汇总 44 站及分县区综合排名...")
    return parsed, new_rules


def compute_report(
    parsed: ParsedSourceData,
    stations: List[Dict[str, Any]],
    monthly_config: Dict[str, Any],
    manual_adjustments: Dict[str, Dict[str, Any]],
    report_date: datetime.date,
) -> ReportResult:
    """
    基于已解析的源数据 + 月初参数 + 当月手动调整，计算：
    1. 44 站明细（附表）
    2. 6 行县区级进度表与排名（每日通报）
    3. 城东片区 / 西郊片区 / 南湖片区 分片区到站完成率与综合排名（基础品类完成率 130% 封顶 + 累月营业额完成率 130% 封顶）
    """
    days_in_month = calendar.monthrange(report_date.year, report_date.month)[1]
    day_num = report_date.day
    month_progress = day_num / days_in_month

    station_rows: List[StationRowResult] = []
    dist_agg: Dict[str, Dict[str, float]] = {
        d: {
            "sales_incl": 0.0,
            "sales_excl": 0.0,
            "profit_incl": 0.0,
            "profit_excl": 0.0,
            "retail_adj": 0.0,
            "oil_monthly_sum": 0.0,
        }
        for d in DISTRICTS_ALL
    }
    raw_station_ranks: Dict[str, List[StationRankRow]] = {d: [] for d in DISTRICTS_CORE}

    for st in stations:
        name = st["name"]
        short_name = str(st.get("short_name") or "").strip() or name.replace("示范市", "").replace("便利店", "").split("_")[0]
        dist = st.get("district", "其他")
        if dist not in dist_agg:
            dist_agg[dist] = {
                "sales_incl": 0.0, "sales_excl": 0.0,
                "profit_incl": 0.0, "profit_excl": 0.0,
                "retail_adj": 0.0, "oil_monthly_sum": 0.0,
            }

        adj = manual_adjustments.get(name, {})
        s_raw = parsed.sales_raw.get(name, 0.0)
        yck_add = parsed.yangcheka_auto.get(name, 0.0)
        s_m_add = _to_float(adj.get("sales_add", 0.0))
        s_m_sub = _to_float(adj.get("sales_sub", 0.0))
        s_adj = s_raw + yck_add + s_m_add - s_m_sub

        crm_v = parsed.crm_coupon.get(name, 0.0)
        wash_v = parsed.wash_coupon.get(name, 0.0)
        ec_v = parsed.ecoupon.get(name, 0.0)
        coupon_tot = crm_v + wash_v + ec_v
        s_after = s_adj - coupon_tot

        p_raw = parsed.profit_raw.get(name, 0.0)
        p_m_add = _to_float(adj.get("profit_add", 0.0))
        p_m_sub = _to_float(adj.get("profit_sub", 0.0))
        p_adj = p_raw + yck_add + p_m_add - p_m_sub
        p_after = p_adj - coupon_tot

        r_raw = parsed.retail_no_tobacco.get(name, 0.0)
        r_m_add = _to_float(adj.get("retail_add", 0.0))
        r_m_sub = _to_float(adj.get("retail_sub", 0.0))
        r_adj = r_raw + r_m_add - r_m_sub

        gas_t = _to_float(st.get("gas_target", 0.0))
        diesel_t = _to_float(st.get("diesel_target", 0.0))
        if abs(gas_t) > 1e-9 or abs(diesel_t) > 1e-9:
            oil_m = gas_t * 0.85 + diesel_t * 0.15
        else:
            oil_m = _to_float(st.get("oil_monthly", 0.0))
        oil_d = oil_m / days_in_month
        oil_prog = oil_d * day_num
        ton_oil = (r_adj / oil_prog) if oil_prog > 1e-9 else 0.0

        station_rows.append(
            StationRowResult(
                seq=int(st.get("seq", len(station_rows) + 1)),
                name=name,
                short_name=short_name,
                std_code=str(st.get("std_code", "")),
                district=dist,
                sales_raw=s_raw,
                yck_auto_add=yck_add,
                sales_manual_add=s_m_add,
                sales_manual_sub=s_m_sub,
                sales_total_adj=s_adj,
                crm_coupon=crm_v,
                wash_coupon=wash_v,
                ecoupon=ec_v,
                coupon_total=coupon_tot,
                sales_after_coupon=s_after,
                profit_raw=p_raw,
                profit_auto_add=yck_add,
                profit_manual_add=p_m_add,
                profit_manual_sub=p_m_sub,
                profit_total_adj=p_adj,
                profit_after_coupon=p_after,
                retail_raw=r_raw,
                retail_manual_add=r_m_add,
                retail_manual_sub=r_m_sub,
                retail_adj=r_adj,
                oil_monthly=oil_m,
                oil_daily=oil_d,
                oil_progress=oil_prog,
                ton_oil_sales=ton_oil,
            )
        )

        # 单站分县区排名计算（仅三大县区站点参与排名）
        if dist in raw_station_ranks:
            bt = _to_float(st.get("base_target", 0.0))
            pt = _to_float(st.get("profit_target", 0.0))
            prev_ct = _to_float(st.get("prev_cum_target", 0.0))
            prev_ca = _to_float(st.get("prev_cum_actual", 0.0))

            b_incl_w = s_adj / 10000.0
            b_excl_w = s_after / 10000.0
            p_incl_w = p_adj / 10000.0
            p_excl_w = p_after / 10000.0
            r_w = r_adj / 10000.0

            b_rate = (b_excl_w / bt) if bt > 1e-9 else 0.0
            b_rate_cap = min(b_rate, 1.3)
            p_rate = (p_excl_w / pt) if pt > 1e-9 else 0.0
            gm = (p_excl_w / b_excl_w) if abs(b_excl_w) > 1e-9 else 0.0

            cum_t = prev_ct + bt
            cum_a = prev_ca + b_excl_w
            c_rate = (cum_a / cum_t) if cum_t > 1e-9 else 0.0
            c_rate_cap = min(c_rate, 1.3)

            comp = b_rate_cap * 0.4 + p_rate * 0.5 + c_rate_cap * 0.1

            raw_station_ranks[dist].append(
                StationRankRow(
                    rank=0,
                    district=dist,
                    name=name,
                    short_name=short_name,
                    ton_oil_sales=ton_oil,
                    retail_wan=r_w,
                    base_target_wan=bt,
                    base_incl_wan=b_incl_w,
                    base_excl_wan=b_excl_w,
                    base_rate=b_rate,
                    base_rate_capped=b_rate_cap,
                    base_capped=(b_rate > 1.3 + 1e-9),
                    profit_target_wan=pt,
                    profit_incl_wan=p_incl_w,
                    profit_excl_wan=p_excl_w,
                    profit_rate=p_rate,
                    gross_margin=gm,
                    prev_cum_target_wan=prev_ct,
                    prev_cum_actual_wan=prev_ca,
                    cum_target_wan=cum_t,
                    cum_actual_wan=cum_a,
                    cum_rate=c_rate,
                    cum_rate_capped=c_rate_cap,
                    cum_capped=(c_rate > 1.3 + 1e-9),
                    composite_rate=comp,
                )
            )

        da = dist_agg[dist]
        da["sales_incl"] += s_adj
        da["sales_excl"] += s_after
        da["profit_incl"] += p_adj
        da["profit_excl"] += p_after
        da["retail_adj"] += r_adj
        da["oil_monthly_sum"] += oil_m

    # 按综合完成率降序排定各片区到站名次
    district_station_rankings: Dict[str, List[StationRankRow]] = {}
    for d in ["城东片区", "西郊片区", "南湖片区"]:
        slist = sorted(raw_station_ranks.get(d, []), key=lambda x: x.composite_rate, reverse=True)
        for rk, item in enumerate(slist, 1):
            item.rank = rk
        district_station_rankings[d] = slist

    # 片区级汇总（6 行：合计 + 3核心片区 + 市本部 + 商客）
    use_override = bool(monthly_config.get("use_district_oil_override", True))
    d_cfgs = monthly_config.get("districts", {})

    core_rows: List[DistrictRowResult] = []
    extra_rows: List[DistrictRowResult] = []

    for idx, d in enumerate(DISTRICTS_CORE, 1):
        da = dist_agg[d]
        dc = d_cfgs.get(d, {})
        oil_m = _to_float(dc.get("district_oil_monthly", 0.0)) if (use_override and _to_float(dc.get("district_oil_monthly", 0.0)) > 0) else da["oil_monthly_sum"]
        oil_d = oil_m / days_in_month
        oil_prog = oil_d * day_num

        retail_wan = da["retail_adj"] / 10000.0
        ton_oil = (da["retail_adj"] / oil_prog) if oil_prog > 1e-9 else 0.0

        base_target = _to_float(dc.get("base_target", 0.0))
        base_incl = da["sales_incl"] / 10000.0
        base_excl = da["sales_excl"] / 10000.0
        base_rate = (base_excl / base_target) if base_target > 1e-9 else 0.0

        profit_target = _to_float(dc.get("profit_target", 0.0))
        profit_incl = da["profit_incl"] / 10000.0
        profit_excl = da["profit_excl"] / 10000.0
        profit_rate = (profit_excl / profit_target) if profit_target > 1e-9 else 0.0
        gross_margin = (profit_excl / base_excl) if abs(base_excl) > 1e-9 else 0.0

        prev_cum_t = _to_float(dc.get("prev_cum_target", 0.0))
        prev_cum_a = _to_float(dc.get("prev_cum_actual", 0.0))
        cum_target = prev_cum_t + base_target
        cum_actual = prev_cum_a + base_excl
        cum_rate = (cum_actual / cum_target) if cum_target > 1e-9 else 0.0

        composite = profit_rate * 0.5 + min(base_rate, 1.3) * 0.4 + min(cum_rate, 1.3) * 0.1

        core_rows.append(
            DistrictRowResult(
                row_type="district",
                seq_label=str(idx),
                unit=d,
                oil_monthly=oil_m,
                oil_daily=oil_d,
                oil_progress=oil_prog,
                ton_oil_sales=ton_oil,
                retail_wan=retail_wan,
                base_target_wan=base_target,
                base_incl_wan=base_incl,
                base_excl_wan=base_excl,
                base_rate=base_rate,
                profit_target_wan=profit_target,
                profit_incl_wan=profit_incl,
                profit_excl_wan=profit_excl,
                profit_rate=profit_rate,
                gross_margin=gross_margin,
                cum_target_wan=cum_target,
                cum_actual_wan=cum_actual,
                cum_rate=cum_rate,
                composite_rate=composite,
            )
        )

    for d, rtype, seq_lbl in [("市本部", "hq", ""), ("商客", "shangke", "4")]:
        da = dist_agg[d]
        dc = d_cfgs.get(d, {})
        retail_wan = da["retail_adj"] / 10000.0
        base_incl = da["sales_incl"] / 10000.0
        base_excl = da["sales_excl"] / 10000.0
        profit_incl = da["profit_incl"] / 10000.0
        profit_excl = da["profit_excl"] / 10000.0
        gross_margin = (profit_excl / base_excl) if abs(base_excl) > 1e-9 else None
        prev_cum_a = _to_float(dc.get("prev_cum_actual", 0.0))
        extra_rows.append(
            DistrictRowResult(
                row_type=rtype,
                seq_label=seq_lbl,
                unit=d,
                oil_monthly=0.0,
                oil_daily=0.0,
                oil_progress=0.0,
                ton_oil_sales=None,
                retail_wan=retail_wan,
                base_target_wan=None,
                base_incl_wan=base_incl,
                base_excl_wan=base_excl,
                base_rate=None,
                profit_target_wan=None,
                profit_incl_wan=profit_incl,
                profit_excl_wan=profit_excl,
                profit_rate=None,
                gross_margin=gross_margin,
                cum_target_wan=None,
                cum_actual_wan=prev_cum_a + base_excl,
                cum_rate=None,
                composite_rate=None,
            )
        )

    all_sub = core_rows + extra_rows
    tot_oil_m = sum(r.oil_monthly for r in core_rows)
    tot_oil_d = tot_oil_m / days_in_month
    tot_oil_prog = tot_oil_d * day_num
    tot_retail_wan = sum(r.retail_wan for r in all_sub)
    tot_ton_oil = (tot_retail_wan * 10000.0 / tot_oil_prog) if tot_oil_prog > 1e-9 else 0.0

    tot_base_t = sum(r.base_target_wan or 0.0 for r in core_rows)
    tot_base_incl = sum(r.base_incl_wan for r in all_sub)
    tot_base_excl = sum(r.base_excl_wan for r in all_sub)
    tot_base_rate = (tot_base_excl / tot_base_t) if tot_base_t > 1e-9 else 0.0

    tot_profit_t = sum(r.profit_target_wan or 0.0 for r in core_rows)
    tot_profit_incl = sum(r.profit_incl_wan for r in all_sub)
    tot_profit_excl = sum(r.profit_excl_wan for r in all_sub)
    tot_profit_rate = (tot_profit_excl / tot_profit_t) if tot_profit_t > 1e-9 else 0.0
    tot_margin = (tot_profit_excl / tot_base_excl) if abs(tot_base_excl) > 1e-9 else 0.0

    tot_cum_t = sum(r.cum_target_wan or 0.0 for r in core_rows)
    tot_cum_a = sum(r.cum_actual_wan for r in all_sub)
    tot_cum_rate = (tot_cum_a / tot_cum_t) if tot_cum_t > 1e-9 else 0.0
    tot_comp = tot_profit_rate * 0.5 + min(tot_base_rate, 1.3) * 0.4 + min(tot_cum_rate, 1.3) * 0.1

    total_row = DistrictRowResult(
        row_type="total",
        seq_label="合计",
        unit="合计",
        oil_monthly=tot_oil_m,
        oil_daily=tot_oil_d,
        oil_progress=tot_oil_prog,
        ton_oil_sales=tot_ton_oil,
        retail_wan=tot_retail_wan,
        base_target_wan=tot_base_t,
        base_incl_wan=tot_base_incl,
        base_excl_wan=tot_base_excl,
        base_rate=tot_base_rate,
        profit_target_wan=tot_profit_t,
        profit_incl_wan=tot_profit_incl,
        profit_excl_wan=tot_profit_excl,
        profit_rate=tot_profit_rate,
        gross_margin=tot_margin,
        cum_target_wan=tot_cum_t,
        cum_actual_wan=tot_cum_a,
        cum_rate=tot_cum_rate,
        composite_rate=tot_comp,
        rank_label="合计",
    )

    ranked = sorted(core_rows, key=lambda x: (x.composite_rate or -999.0), reverse=True)
    for rk, r in enumerate(ranked, 1):
        r.rank_label = str(rk)

    district_rows = [total_row] + core_rows + extra_rows

    return ReportResult(
        report_date=report_date,
        days_in_month=days_in_month,
        month_progress=month_progress,
        station_rows=station_rows,
        district_rows=district_rows,
        ranked_districts=ranked,
        district_station_rankings=district_station_rankings,
        warnings=list(parsed.warnings),
    )


def _brief_unit_name(unit: str) -> str:
    """文字通报中的单位简称：如“XX经营部”简写为“XX”。"""
    u = (unit or "").strip()
    if u.endswith("经营部") and len(u) > 3:
        return u[:-3]
    return u


def generate_daily_briefing_text(result: ReportResult, work_requirement: str = "") -> str:
    """
    根据《每日通报》汇总数据自动撰写文字进度通报：
    - 第 1 行：M月D日进度通报（扣除非非数据）：
    - 第 2 行：截止到M月D日，毛利(不含非非)完成X万元，完成率X%，毛利率X%；基础品类(不含非非)完成X万元，完成率X%。
    - 第 3 行：分单位看毛利完成（按毛利完成率）、基础品类完成（按基础品类完成率）、门零销售（按门零吨油销售额）的最高/最低单位。
    - 第 4 行：工作要求：（默认留空，支持用户补充）。
    """
    d = result.report_date
    tot = result.district_rows[0]
    core = [r for r in result.district_rows if r.row_type == "district"]

    p_excl = tot.profit_excl_wan
    p_rate = (tot.profit_rate or 0.0) * 100.0
    gm = (tot.gross_margin or 0.0) * 100.0
    b_excl = tot.base_excl_wan
    b_rate = (tot.base_rate or 0.0) * 100.0

    line1 = f"{d.month}月{d.day}日进度通报（扣除非非数据）："
    line2 = (
        f"      截止到{d.month}月{d.day}日，毛利(不含非非)完成{p_excl:.1f}万元，"
        f"完成率{p_rate:.1f}%，毛利率{gm:.1f}%；"
        f"基础品类(不含非非)完成{b_excl:.1f}万元，完成率{b_rate:.1f}%。"
    )

    if len(core) >= 2:
        p_sorted = sorted(core, key=lambda r: (r.profit_rate if r.profit_rate is not None else -1e9), reverse=True)
        b_sorted = sorted(core, key=lambda r: (r.base_rate if r.base_rate is not None else -1e9), reverse=True)
        t_sorted = sorted(core, key=lambda r: (r.ton_oil_sales if r.ton_oil_sales is not None else -1e9), reverse=True)

        p_hi, p_lo = _brief_unit_name(p_sorted[0].unit), _brief_unit_name(p_sorted[-1].unit)
        b_hi, b_lo = _brief_unit_name(b_sorted[0].unit), _brief_unit_name(b_sorted[-1].unit)
        t_hi, t_lo = _brief_unit_name(t_sorted[0].unit), _brief_unit_name(t_sorted[-1].unit)

        line3 = (
            f"      分单位看毛利完成，{p_hi}最高、{p_lo}最低；"
            f"分单位看基础品类完成，{b_hi}最高，{b_lo}最低。"
            f"分单位看门零销售，{t_hi}最高，{t_lo}最低。"
        )
    else:
        line3 = ""

    req = (work_requirement or "").strip()
    line4 = f"工作要求：{req}"
    parts = [line1, line2]
    if line3:
        parts.append(line3)
    parts.append(line4)
    return "\n".join(parts)


@dataclass
class TargetCompletionRow:
    """多周期目标完成情况单行（用于片区汇总与44站明细）。"""

    row_type: str  # "total" | "district" | "hq" | "shangke" | "station"
    seq_label: str
    unit: str
    district: str = ""
    short_name: str = ""
    base_target_wan: float = 0.0
    base_actual_wan: float = 0.0
    base_rate: Optional[float] = None
    base_diff_wan: Optional[float] = None
    base_prog_diff: Optional[float] = None
    profit_target_wan: float = 0.0
    profit_actual_wan: float = 0.0
    profit_rate: Optional[float] = None
    profit_diff_wan: Optional[float] = None
    profit_prog_diff: Optional[float] = None
    gross_margin: Optional[float] = None
    monthly_breakdown: Dict[int, Dict[str, float]] = field(default_factory=dict)


@dataclass
class TargetCompletionResult:
    """多周期目标完成情况汇总结果（支持当月 / 累月 / 年度 / 自定义选月）。"""

    mode: str  # "current_month" | "ytd" | "annual" | "custom"
    mode_title: str
    period_label: str
    file_tag: str
    year: int
    report_date: datetime.date
    selected_months: List[int]
    time_progress: float
    used_live_month: Optional[int]
    district_rows: List[TargetCompletionRow]
    station_rows: List[TargetCompletionRow]


def _format_months_cn(months: List[int]) -> str:
    ms = sorted(set(months))
    if not ms:
        return ""
    if len(ms) == 1:
        return f"{ms[0]}月"
    if ms == list(range(ms[0], ms[-1] + 1)):
        return f"{ms[0]}-{ms[-1]}月"
    return "、".join(f"{m}月" for m in ms)


def _calc_period_time_progress(year: int, report_date: datetime.date, months: List[int]) -> float:
    total_days = sum(calendar.monthrange(year, m)[1] for m in months)
    if total_days <= 0:
        return 0.0
    if report_date.year > year:
        return 1.0
    if report_date.year < year:
        return 0.0
    elapsed = 0
    for m in months:
        dm = calendar.monthrange(year, m)[1]
        if m < report_date.month:
            elapsed += dm
        elif m == report_date.month:
            elapsed += min(report_date.day, dm)
    return elapsed / total_days


def compute_target_completion(
    mode: str,
    report_date: datetime.date,
    monthly_ledger: Dict[str, Any],
    stations: List[Dict[str, Any]],
    live_result: Optional[ReportResult] = None,
    custom_months: Optional[List[int]] = None,
) -> TargetCompletionResult:
    """
    计算多周期目标完成情况（基础品类 + 毛利双指标，含片区汇总与分站明细）：
    - mode == "current_month": 当月目标完成
    - mode == "ytd": 累月目标完成（1月至报表当月）
    - mode == "annual": 年度目标完成（1-12月全年目标 vs 截至当前完成）
    - mode == "custom": 自定义选取月份目标完成
    若 live_result 已加载，报表当月数据自动实时联动当前已计算结果（含养车卡、扣券与手动调整）。
    """
    year = int(monthly_ledger.get("year", report_date.year))
    if mode == "current_month":
        selected_months = [report_date.month]
        mode_title = "当月目标完成情况"
        period_label = f"{report_date.year}年{report_date.month}月（1-{report_date.day}日）"
        file_tag = f"当月_{report_date.year}-{report_date.month:02d}{report_date.day:02d}"
    elif mode == "ytd":
        selected_months = list(range(1, report_date.month + 1))
        mode_title = "累月目标完成情况"
        period_label = f"{report_date.year}年1-{report_date.month}月累计（截至{report_date.month}月{report_date.day}日）"
        file_tag = f"累月_1-{report_date.month}月_{report_date.year}-{report_date.month:02d}{report_date.day:02d}"
    elif mode == "annual":
        selected_months = list(range(1, 13))
        mode_title = "年度目标完成情况"
        period_label = f"{year}年度（1-12月全年目标 · 截至{report_date.month}月{report_date.day}日）"
        file_tag = f"年度_{year}年_{report_date.month:02d}{report_date.day:02d}"
    else:
        ms = sorted({int(m) for m in (custom_months or []) if 1 <= int(m) <= 12})
        if not ms:
            ms = [report_date.month]
        selected_months = ms
        m_txt = _format_months_cn(ms)
        mode_title = "自定义月份目标完成情况"
        period_label = f"{year}年{m_txt}（自定义所选月份）"
        file_tag = f"自定义_{m_txt.replace('、', '_')}"

    time_progress = _calc_period_time_progress(year, report_date, selected_months)

    live_month: Optional[int] = None
    live_dist_map: Dict[str, Dict[str, float]] = {}
    live_st_map: Dict[str, Dict[str, float]] = {}
    if live_result is not None and live_result.report_date.month in selected_months:
        live_month = live_result.report_date.month
        for dr in live_result.district_rows:
            if dr.row_type == "total":
                continue
            live_dist_map[dr.unit] = {
                "base_target": float(dr.base_target_wan or 0.0),
                "base_actual": float(dr.base_excl_wan or 0.0),
                "profit_target": float(dr.profit_target_wan or 0.0),
                "profit_actual": float(dr.profit_excl_wan or 0.0),
            }
        st_meta = {s["name"]: s for s in stations}
        for sr in live_result.station_rows:
            meta = st_meta.get(sr.name, {})
            live_st_map[sr.name] = {
                "base_target": float(meta.get("base_target", 0.0)),
                "base_actual": float(sr.sales_after_coupon / 10000.0),
                "profit_target": float(meta.get("profit_target", 0.0)),
                "profit_actual": float(sr.profit_after_coupon / 10000.0),
            }

    def _build_row(
        row_type: str,
        seq_label: str,
        unit: str,
        monthly_src: Dict[str, Any],
        live_override: Optional[Dict[str, float]],
        district: str = "",
        short_name: str = "",
        has_target: bool = True,
    ) -> TargetCompletionRow:
        breakdown: Dict[int, Dict[str, float]] = {}
        bt_sum = ba_sum = pt_sum = pa_sum = 0.0
        for m in selected_months:
            if live_month is not None and m == live_month and live_override is not None:
                rec = live_override
            else:
                raw = monthly_src.get(str(m), {})
                rec = {
                    "base_target": _to_float(raw.get("base_target", 0.0)),
                    "base_actual": _to_float(raw.get("base_actual", 0.0)),
                    "profit_target": _to_float(raw.get("profit_target", 0.0)),
                    "profit_actual": _to_float(raw.get("profit_actual", 0.0)),
                }
            breakdown[m] = dict(rec)
            bt_sum += rec["base_target"]
            ba_sum += rec["base_actual"]
            pt_sum += rec["profit_target"]
            pa_sum += rec["profit_actual"]

        b_rate = (ba_sum / bt_sum) if (has_target and bt_sum > 1e-9) else None
        b_diff = (ba_sum - bt_sum) if (has_target and bt_sum > 1e-9) else None
        b_pdiff = (b_rate - time_progress) if b_rate is not None else None

        p_rate = (pa_sum / pt_sum) if (has_target and pt_sum > 1e-9) else None
        p_diff = (pa_sum - pt_sum) if (has_target and pt_sum > 1e-9) else None
        p_pdiff = (p_rate - time_progress) if p_rate is not None else None
        gm = (pa_sum / ba_sum) if abs(ba_sum) > 1e-9 else None

        return TargetCompletionRow(
            row_type=row_type,
            seq_label=seq_label,
            unit=unit,
            district=district,
            short_name=short_name,
            base_target_wan=bt_sum,
            base_actual_wan=ba_sum,
            base_rate=b_rate,
            base_diff_wan=b_diff,
            base_prog_diff=b_pdiff,
            profit_target_wan=pt_sum,
            profit_actual_wan=pa_sum,
            profit_rate=p_rate,
            profit_diff_wan=p_diff,
            profit_prog_diff=p_pdiff,
            gross_margin=gm,
            monthly_breakdown=breakdown,
        )

    ml_d = monthly_ledger.get("districts", {})
    sub_dist_rows: List[TargetCompletionRow] = []
    for idx, d in enumerate(DISTRICTS_CORE, 1):
        sub_dist_rows.append(
            _build_row("district", str(idx), d, ml_d.get(d, {}), live_dist_map.get(d), district=d, has_target=True)
        )
    for d in DISTRICTS_ALL:
        if d in DISTRICTS_CORE:
            continue
        is_sk = (d == "商客")
        sub_dist_rows.append(
            _build_row(
                "shangke" if is_sk else "hq",
                "4" if is_sk else "",
                d,
                ml_d.get(d, {}),
                live_dist_map.get(d),
                district=d,
                has_target=False,
            )
        )

    tot_breakdown: Dict[int, Dict[str, float]] = {}
    for m in selected_months:
        tot_breakdown[m] = {
            "base_target": sum(r.monthly_breakdown[m]["base_target"] for r in sub_dist_rows),
            "base_actual": sum(r.monthly_breakdown[m]["base_actual"] for r in sub_dist_rows),
            "profit_target": sum(r.monthly_breakdown[m]["profit_target"] for r in sub_dist_rows),
            "profit_actual": sum(r.monthly_breakdown[m]["profit_actual"] for r in sub_dist_rows),
        }
    t_bt = sum(r.base_target_wan for r in sub_dist_rows)
    t_ba = sum(r.base_actual_wan for r in sub_dist_rows)
    t_pt = sum(r.profit_target_wan for r in sub_dist_rows)
    t_pa = sum(r.profit_actual_wan for r in sub_dist_rows)
    t_br = (t_ba / t_bt) if t_bt > 1e-9 else None
    t_pr = (t_pa / t_pt) if t_pt > 1e-9 else None
    tot_row = TargetCompletionRow(
        row_type="total",
        seq_label="合计",
        unit="合计",
        base_target_wan=t_bt,
        base_actual_wan=t_ba,
        base_rate=t_br,
        base_diff_wan=(t_ba - t_bt) if t_bt > 1e-9 else None,
        base_prog_diff=(t_br - time_progress) if t_br is not None else None,
        profit_target_wan=t_pt,
        profit_actual_wan=t_pa,
        profit_rate=t_pr,
        profit_diff_wan=(t_pa - t_pt) if t_pt > 1e-9 else None,
        profit_prog_diff=(t_pr - time_progress) if t_pr is not None else None,
        gross_margin=(t_pa / t_ba) if abs(t_ba) > 1e-9 else None,
        monthly_breakdown=tot_breakdown,
    )
    district_rows = [tot_row] + sub_dist_rows

    ml_s = monthly_ledger.get("stations", {})
    station_rows: List[TargetCompletionRow] = []
    for idx, st in enumerate(stations, 1):
        sn = st["name"]
        dist = st.get("district", "")
        short = str(st.get("short_name", "") or "").strip() or sn
        has_t = dist in DISTRICTS_CORE
        station_rows.append(
            _build_row(
                "station",
                str(idx),
                sn,
                ml_s.get(sn, {}),
                live_st_map.get(sn),
                district=dist,
                short_name=short,
                has_target=has_t,
            )
        )

    return TargetCompletionResult(
        mode=mode,
        mode_title=mode_title,
        period_label=period_label,
        file_tag=file_tag,
        year=year,
        report_date=report_date,
        selected_months=selected_months,
        time_progress=time_progress,
        used_live_month=live_month,
        district_rows=district_rows,
        station_rows=station_rows,
    )


