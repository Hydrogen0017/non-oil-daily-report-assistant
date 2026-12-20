"""
本地持久化配置管理：
- 保存/读取站点字典、月初目标计划、各站轻油目标、累月营业额基数、券匹配缓存、当月手动调整记录。
- 严格遵循跨月清零规则：一旦报表月份切换到新月份（如下月1号），自动归档并清除上月手动调整金额。
- 支持 Excel 模板导出与导入（轻油目标、月度目标/累月数据、站点字典）。
"""

import copy
import datetime
import json
import os
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from default_data import DEFAULT_MONTHLY_CONFIG, DEFAULT_STATIONS, DISTRICTS_ALL, DISTRICTS_CORE


def get_app_base_dir() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent.parent


def get_data_path() -> Path:
    data_dir = get_app_base_dir() / "data"
    data_dir.mkdir(parents=True, exist_ok=True)
    return data_dir / "app_data.json"


class AppStorage:
    def __init__(self, data_path: Optional[Path] = None):
        self.data_path = data_path or get_data_path()
        self.data: Dict[str, Any] = {}
        self.load()

    def _default_state(self) -> Dict[str, Any]:
        return {
            "version": 1,
            "stations": copy.deepcopy(DEFAULT_STATIONS),
            "monthly_config": copy.deepcopy(DEFAULT_MONTHLY_CONFIG),
            # 手动调整：仅保留 active_month 当月；跨月自动归档到 adjustment_archive 并清空
            "active_adjustment_month": "2026-12",
            "manual_adjustments": {},  # station_name -> {sales_add, sales_sub, profit_add, profit_sub, retail_add, retail_sub, remark, updated_at}
            "adjustment_archive": {},  # "YYYY-MM" -> dict
            "last_folder": "",
            "last_export_dir": "",
            "coupon_rules_cache": {},  # rule_code -> [kaohe_ratio, weiqi_ratio]
            "coupon_rules_source": "",
        }

    def load(self) -> None:
        if self.data_path.exists():
            try:
                with open(self.data_path, "r", encoding="utf-8") as f:
                    loaded = json.load(f)
                base = self._default_state()
                base.update(loaded)
                # Ensure all districts exist
                for d in DISTRICTS_ALL:
                    if d not in base["monthly_config"].setdefault("districts", {}):
                        base["monthly_config"]["districts"][d] = copy.deepcopy(
                            DEFAULT_MONTHLY_CONFIG["districts"][d]
                        )
                # Ensure all stations have short_name and single-station monthly/cumulative target fields
                default_by_name = {s["name"]: s for s in DEFAULT_STATIONS}
                migrated = False
                for st in base.get("stations", []):
                    ref = default_by_name.get(st.get("name", ""), {})
                    for fld in ("short_name", "base_target", "profit_target", "prev_cum_target", "prev_cum_actual"):
                        if fld not in st:
                            st[fld] = ref.get(fld, "" if fld == "short_name" else 0.0)
                            migrated = True
                self.data = base
                if migrated:
                    self.save()
                return
            except Exception:
                pass
        self.data = self._default_state()
        self.save()

    def save(self) -> None:
        self.data_path.parent.mkdir(parents=True, exist_ok=True)
        with open(self.data_path, "w", encoding="utf-8") as f:
            json.dump(self.data, f, ensure_ascii=False, indent=2)

    # ---------- Stations ----------
    @property
    def stations(self) -> List[Dict[str, Any]]:
        return self.data["stations"]

    def set_stations(self, stations: List[Dict[str, Any]]) -> None:
        self.data["stations"] = stations
        self.save()

    def get_districts_with_stations(self) -> Dict[str, List[str]]:
        grouped: Dict[str, List[str]] = {d: [] for d in DISTRICTS_ALL}
        for st in self.stations:
            d = st.get("district", "其他")
            grouped.setdefault(d, []).append(st["name"])
        return {k: v for k, v in grouped.items() if v}

    # ---------- Monthly Config ----------
    @property
    def monthly_config(self) -> Dict[str, Any]:
        return self.data["monthly_config"]

    def update_monthly_config(self, cfg: Dict[str, Any]) -> None:
        self.data["monthly_config"] = cfg
        self.save()

    # ---------- Manual Adjustments (Month-Scoped) ----------
    def check_and_rollover_month(self, report_month: str) -> Tuple[bool, Optional[str]]:
        """
        检查报表月份是否进入新月份。
        若 report_month != active_adjustment_month：
        将旧月手动调整归档并清空当月手动调整，返回 (True, old_month)。
        注意：如果是重新回溯查看旧月（或者仅当月份变化时），均按规则重置当月手动调整，
        同时保留归档供追溯。
        """
        current = self.data.get("active_adjustment_month", "")
        if current and current != report_month:
            old_adjs = self.data.get("manual_adjustments", {})
            had_items = bool(old_adjs)
            if had_items:
                self.data.setdefault("adjustment_archive", {})[current] = copy.deepcopy(old_adjs)
            self.data["active_adjustment_month"] = report_month
            self.data["manual_adjustments"] = {}
            self.save()
            return had_items, current
        if not current:
            self.data["active_adjustment_month"] = report_month
            self.save()
        return False, None

    def get_manual_adjustments(self) -> Dict[str, Dict[str, Any]]:
        return self.data.setdefault("manual_adjustments", {})

    def set_station_adjustment(
        self,
        station_name: str,
        sales_add: float = 0.0,
        sales_sub: float = 0.0,
        profit_add: float = 0.0,
        profit_sub: float = 0.0,
        retail_add: float = 0.0,
        retail_sub: float = 0.0,
        remark: str = "",
    ) -> None:
        adjs = self.get_manual_adjustments()
        if all(abs(x) < 1e-9 for x in [sales_add, sales_sub, profit_add, profit_sub, retail_add, retail_sub]):
            adjs.pop(station_name, None)
        else:
            adjs[station_name] = {
                "sales_add": round(float(sales_add), 4),
                "sales_sub": round(float(sales_sub), 4),
                "profit_add": round(float(profit_add), 4),
                "profit_sub": round(float(profit_sub), 4),
                "retail_add": round(float(retail_add), 4),
                "retail_sub": round(float(retail_sub), 4),
                "remark": remark.strip(),
                "updated_at": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            }
        self.save()

    def delete_station_adjustment(self, station_name: str) -> None:
        self.get_manual_adjustments().pop(station_name, None)
        self.save()

    def apply_station_delta(
        self,
        station_name: str,
        target_field: str,
        direction: str,
        amount: float,
        remark: str = "",
    ) -> None:
        """
        极简增量调整：
        target_field: 'sales_and_profit' | 'sales' | 'profit' | 'retail'
        direction: 'add' | 'sub'
        """
        if amount <= 0:
            return
        cur = dict(self.get_manual_adjustments().get(station_name, {}))
        s_add = float(cur.get("sales_add", 0.0))
        s_sub = float(cur.get("sales_sub", 0.0))
        p_add = float(cur.get("profit_add", 0.0))
        p_sub = float(cur.get("profit_sub", 0.0))
        r_add = float(cur.get("retail_add", 0.0))
        r_sub = float(cur.get("retail_sub", 0.0))

        if target_field in ("sales", "sales_and_profit"):
            if direction == "add":
                s_add += amount
            else:
                s_sub += amount
        if target_field in ("profit", "sales_and_profit"):
            if direction == "add":
                p_add += amount
            else:
                p_sub += amount
        if target_field == "retail":
            if direction == "add":
                r_add += amount
            else:
                r_sub += amount

        old_remark = str(cur.get("remark", "")).strip()
        new_remark = remark.strip()
        merged_remark = f"{old_remark}；{new_remark}" if (old_remark and new_remark and new_remark not in old_remark) else (new_remark or old_remark)

        self.set_station_adjustment(
            station_name=station_name,
            sales_add=s_add,
            sales_sub=s_sub,
            profit_add=p_add,
            profit_sub=p_sub,
            retail_add=r_add,
            retail_sub=r_sub,
            remark=merged_remark,
        )

    def clear_manual_adjustments(self) -> None:
        self.data["manual_adjustments"] = {}
        self.save()

    # ---------- Coupon Rules Cache ----------
    def save_coupon_rules_cache(self, rules: Dict[str, Tuple[float, float]], source_name: str) -> None:
        self.data["coupon_rules_cache"] = {k: [float(v[0]), float(v[1])] for k, v in rules.items()}
        self.data["coupon_rules_source"] = source_name
        self.save()

    def get_coupon_rules_cache(self) -> Tuple[Dict[str, Tuple[float, float]], str]:
        raw = self.data.get("coupon_rules_cache", {})
        return {k: (float(v[0]), float(v[1])) for k, v in raw.items()}, self.data.get("coupon_rules_source", "")

    # ---------- Excel Templates for Monthly Config ----------
    def export_light_oil_template(self, output_path: str) -> None:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "各站轻油与月度目标模板"
        headers = [
            "序号", "所属县区", "标准编码", "站点名称", "简称",
            "汽油目标(吨)", "柴油目标(吨)", "当月预估轻油销量(吨)",
            "基础品类目标(万元)", "毛利目标(万元)",
            "年初至上月累计目标(万元)", "年初至上月累计实际(万元)",
        ]
        fill_hdr = PatternFill("solid", fgColor="BDD7EE")
        font_hdr = Font(name="思源黑体", size=11, bold=True)
        font_body = Font(name="思源黑体", size=10)
        thin = Side(style="thin", color="BFBFBF")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)

        ws.append(headers)
        for c in range(1, len(headers) + 1):
            cell = ws.cell(1, c)
            cell.fill = fill_hdr
            cell.font = font_hdr
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = border

        for idx, st in enumerate(self.stations, 2):
            ws.cell(idx, 1, st.get("seq", idx - 1))
            ws.cell(idx, 2, st.get("district", ""))
            ws.cell(idx, 3, st.get("std_code", ""))
            ws.cell(idx, 4, st.get("name", ""))
            ws.cell(idx, 5, st.get("short_name", ""))
            ws.cell(idx, 6, st.get("gas_target", 0.0))
            ws.cell(idx, 7, st.get("diesel_target", 0.0))
            ws.cell(idx, 8, st.get("oil_monthly", 0.0))
            ws.cell(idx, 9, st.get("base_target", 0.0))
            ws.cell(idx, 10, st.get("profit_target", 0.0))
            ws.cell(idx, 11, st.get("prev_cum_target", 0.0))
            ws.cell(idx, 12, st.get("prev_cum_actual", 0.0))
            for c in range(1, 13):
                cell = ws.cell(idx, c)
                cell.font = font_body
                cell.border = border
                if c >= 6:
                    cell.number_format = "0.0000"

        widths = [8, 14, 14, 32, 12, 14, 14, 20, 18, 16, 22, 22]
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
        ws.cell(
            len(self.stations) + 3, 1,
            "说明：填写“汽油目标”和“柴油目标”后，导入时将自动按 汽油×0.85 + 柴油×0.15 计算预估轻油销量；未填汽柴油目标则直接读取“当月预估轻油销量”列。右侧单站目标与累月数据用于生成《到站》分县区排名。",
        ).font = Font(name="思源黑体", size=9, color="555555")
        wb.save(output_path)

    def import_light_oil_excel(self, file_path: str) -> Tuple[int, List[str]]:
        """
        导入各站轻油目标及单站月度/累月目标 Excel（仅更新表中存在的列）。
        """
        from calculator import StationMatcher

        wb = openpyxl.load_workbook(file_path, data_only=True)
        ws = wb.active
        headers = [str(ws.cell(1, c).value or "").strip() for c in range(1, ws.max_column + 1)]

        def find_col(keywords: List[str]) -> Optional[int]:
            for kw in keywords:
                for i, h in enumerate(headers):
                    if kw in h:
                        return i
            return None

        col_code = find_col(["标准编码", "站点编码", "编码|组织", "编码"])
        col_name = find_col(["站点名称", "名称|组织", "站名", "门店", "单位", "名称"])
        col_gas = find_col(["汽油目标", "汽油计划", "汽油"])
        col_diesel = find_col(["柴油目标", "柴油计划", "柴油"])
        col_oil = find_col(["当月预估轻油", "轻油销量", "轻油目标", "预估销量"])
        col_bt = find_col(["基础品类目标", "营业额目标"])
        col_pt = find_col(["毛利目标"])
        col_ct = find_col(["累计目标", "累月目标"])
        col_ca = find_col(["累计实际", "累月实际", "累月营业额"])

        if col_code is None and col_name is None:
            wb.close()
            raise ValueError("未能识别站点编码或站点名称列，请使用模板或确保第一行为表头。")

        matcher = StationMatcher(self.stations)
        st_by_name = {s["name"]: s for s in self.stations}
        updated = 0
        unmatched: List[str] = []

        for row in ws.iter_rows(min_row=2, values_only=True):
            code = str(row[col_code] or "").strip() if col_code is not None else ""
            name = str(row[col_name] or "").strip() if col_name is not None else ""
            if not code and not name:
                continue
            if name in ("合计", "总计", "说明") or name.startswith("说明："):
                continue
            matched = matcher.match(std_code=code, name=name)
            if not matched:
                unmatched.append(name or code)
                continue
            st = st_by_name[matched]
            if col_gas is not None or col_diesel is not None or col_oil is not None:
                gas = _to_float(row[col_gas]) if col_gas is not None else 0.0
                diesel = _to_float(row[col_diesel]) if col_diesel is not None else 0.0
                direct_oil = _to_float(row[col_oil]) if col_oil is not None else 0.0
                if abs(gas) > 1e-9 or abs(diesel) > 1e-9:
                    st["gas_target"] = gas
                    st["diesel_target"] = diesel
                    st["oil_monthly"] = round(gas * 0.85 + diesel * 0.15, 6)
                elif col_oil is not None:
                    st["gas_target"] = 0.0
                    st["diesel_target"] = 0.0
                    st["oil_monthly"] = round(direct_oil, 6)
            if col_bt is not None and row[col_bt] is not None:
                st["base_target"] = round(_to_float(row[col_bt]), 6)
            if col_pt is not None and row[col_pt] is not None:
                st["profit_target"] = round(_to_float(row[col_pt]), 6)
            if col_ct is not None and row[col_ct] is not None:
                st["prev_cum_target"] = round(_to_float(row[col_ct]), 6)
            if col_ca is not None and row[col_ca] is not None:
                st["prev_cum_actual"] = round(_to_float(row[col_ca]), 6)
            updated += 1

        wb.close()
        self.save()
        return updated, unmatched

    def export_monthly_targets_template(self, output_path: str) -> None:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "月初目标与累月数据模板"
        headers = [
            "县区名称",
            "当月基础品类目标(万元)",
            "当月毛利目标(万元)",
            "年初至上月累计营业额目标(万元)",
            "年初至上月累计实际营业额(万元)",
            "县区月预估轻油销量(吨，可选)",
        ]
        fill_hdr = PatternFill("solid", fgColor="BDD7EE")
        font_hdr = Font(name="思源黑体", size=11, bold=True)
        font_body = Font(name="思源黑体", size=10)
        thin = Side(style="thin", color="BFBFBF")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)

        ws.append(headers)
        for c in range(1, len(headers) + 1):
            cell = ws.cell(1, c)
            cell.fill = fill_hdr
            cell.font = font_hdr
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = border

        districts_cfg = self.monthly_config.get("districts", {})
        for idx, d in enumerate(DISTRICTS_ALL, 2):
            dc = districts_cfg.get(d, {})
            ws.cell(idx, 1, d)
            ws.cell(idx, 2, dc.get("base_target", 0.0))
            ws.cell(idx, 3, dc.get("profit_target", 0.0))
            ws.cell(idx, 4, dc.get("prev_cum_target", 0.0))
            ws.cell(idx, 5, dc.get("prev_cum_actual", 0.0))
            ws.cell(idx, 6, dc.get("district_oil_monthly", 0.0))
            for c in range(1, 7):
                cell = ws.cell(idx, c)
                cell.font = font_body
                cell.border = border
                if c >= 2:
                    cell.number_format = "0.00"

        for i, w in enumerate([16, 24, 22, 30, 30, 28], 1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
        wb.save(output_path)

    def import_monthly_targets_excel(self, file_path: str) -> int:
        wb = openpyxl.load_workbook(file_path, data_only=True)
        ws = wb.active
        headers = [str(ws.cell(1, c).value or "").strip() for c in range(1, ws.max_column + 1)]

        def find_col(keywords: List[str]) -> Optional[int]:
            for kw in keywords:
                for i, h in enumerate(headers):
                    if kw in h:
                        return i
            return None

        col_d = find_col(["县区", "单位", "片区"])
        col_bt = find_col(["基础品类目标", "营业额目标", "当月目标"])
        col_pt = find_col(["毛利目标"])
        col_ct = find_col(["累计营业额目标", "累月目标"])
        col_ca = find_col(["累计实际", "累月营业额", "累月实际"])
        col_oil = find_col(["轻油"])

        if col_d is None:
            wb.close()
            raise ValueError("未能识别“县区名称/单位”列，请使用模板导入。")

        districts_cfg = self.monthly_config.setdefault("districts", {})
        updated = 0
        for row in ws.iter_rows(min_row=2, values_only=True):
            d = str(row[col_d] or "").strip().replace("\n", "")
            if d not in DISTRICTS_ALL:
                continue
            dc = districts_cfg.setdefault(d, {})
            if col_bt is not None and row[col_bt] is not None:
                dc["base_target"] = _to_float(row[col_bt])
            if col_pt is not None and row[col_pt] is not None:
                dc["profit_target"] = _to_float(row[col_pt])
            if col_ct is not None and row[col_ct] is not None:
                dc["prev_cum_target"] = _to_float(row[col_ct])
            if col_ca is not None and row[col_ca] is not None:
                dc["prev_cum_actual"] = _to_float(row[col_ca])
            if col_oil is not None and row[col_oil] is not None and _to_float(row[col_oil]) > 0:
                dc["district_oil_monthly"] = _to_float(row[col_oil])
            updated += 1
        wb.close()
        self.save()
        return updated


def _to_float(val: Any) -> float:
    if val is None or val == "":
        return 0.0
    try:
        return float(val)
    except Exception:
        s = str(val).strip().replace(",", "").replace("%", "")
        try:
            return float(s)
        except Exception:
            return 0.0
