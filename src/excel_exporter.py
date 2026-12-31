"""
Excel 日报导出模块：
- 严格遵循报表规范格式要求：
  思源黑体、浅蓝色表头加粗、更浅蓝色合计行加粗、所有数值保留1位小数（0.0）、涉及“率”为百分数保留1位小数（0.0%）。
- 包含五个工作表：
  1. 每日通报（6行片区级核心进度表：合计 + 3核心片区 + 市本部 + 商客，右侧综合排名）
  2. 到站（城东片区）（城东片区 21 站分站完成率及综合排名，含基础品类与累月营业额 130% 封顶公式）
  3. 到站（西郊、南湖）（上半区西郊片区 11 站排名 + 下半区南湖片区 10 站排名，上下双表布局）
  4. 附表（分站明细）（44 站全流程数据核算明细 + 合计行）
  5. 县区汇总与累月明细（含累月营业额底稿及当月手动调整台账）
- 写入 Excel 实时公式的同时，向 .xlsx XML 注入精确缓存值 <v>，确保微信/手机端预览与 Excel/WPS 打开均完美呈现。
"""

import os
import tempfile
import zipfile
import xml.etree.ElementTree as ET
from typing import Any, Dict, List, Optional

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from calculator import DistrictRowResult, ReportResult, StationRankRow, TargetCompletionResult, TargetCompletionRow

FONT_NAME = "思源黑体"

COLOR_HEADER_BLUE = "BDD7EE"   # 数据标签浅蓝色
COLOR_TOTAL_BLUE = "E8F1FA"    # 合计行再浅一点蓝色
COLOR_BORDER = "8EA9DB"
COLOR_DARK_TEXT = "1F2937"
COLOR_MUTED_TEXT = "4B5563"


def _make_border(color: str = COLOR_BORDER) -> Border:
    thin = Side(style="thin", color=color)
    return Border(left=thin, right=thin, top=thin, bottom=thin)


def _inject_cached_values(xlsx_path: str, cached_map: Dict[str, Dict[str, Any]]) -> None:
    """向工作表 XML 的公式单元格注入精确缓存值 <v>，同时保留实时公式 <f>。"""
    if not cached_map:
        return

    NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("", NS_MAIN)

    tmp_fd, tmp_path = tempfile.mkstemp(suffix=".xlsx")
    os.close(tmp_fd)

    try:
        with zipfile.ZipFile(xlsx_path, "r") as zin:
            wb_root = ET.fromstring(zin.read("xl/workbook.xml"))
            rels_root = ET.fromstring(zin.read("xl/_rels/workbook.xml.rels"))
            rel_map = {el.attrib["Id"]: el.attrib["Target"] for el in rels_root}

            target_to_sheet: Dict[str, str] = {}
            for sh in wb_root.findall(f".//{{{NS_MAIN}}}sheet"):
                sname = sh.attrib["name"]
                if sname in cached_map:
                    rid = sh.attrib[f"{{{NS_REL}}}id"]
                    tgt = ("xl/" + rel_map[rid].lstrip("/")).replace("xl/xl/", "xl/")
                    target_to_sheet[tgt] = sname

            with zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
                for item in zin.infolist():
                    data = zin.read(item.filename)
                    if item.filename in target_to_sheet:
                        sname = target_to_sheet[item.filename]
                        cmap = cached_map[sname]
                        root = ET.fromstring(data)
                        for c_el in root.findall(f".//{{{NS_MAIN}}}c"):
                            ref = c_el.attrib.get("r")
                            if ref in cmap and c_el.find(f"{{{NS_MAIN}}}f") is not None:
                                val = cmap[ref]
                                if val is None:
                                    continue
                                v_el = c_el.find(f"{{{NS_MAIN}}}v")
                                if v_el is None:
                                    v_el = ET.SubElement(c_el, f"{{{NS_MAIN}}}v")
                                if isinstance(val, str):
                                    c_el.attrib["t"] = "str"
                                    v_el.text = val
                                else:
                                    if "t" in c_el.attrib:
                                        del c_el.attrib["t"]
                                    v_el.text = repr(float(val))
                        data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
                    zout.writestr(item, data)

        os.replace(tmp_path, xlsx_path)
    finally:
        if os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except OSError:
                pass


def export_report_excel(
    result: ReportResult,
    manual_adjustments: Dict[str, Dict[str, Any]],
    monthly_config: Dict[str, Any],
    output_path: str,
) -> None:
    wb = openpyxl.Workbook()
    cached: Dict[str, Dict[str, Any]] = {
        "每日通报": {},
        "到站（城东片区）": {},
        "到站（西郊、南湖）": {},
        "附表（分站明细）": {},
        "县区汇总与累月明细": {},
    }

    ws_main = wb.active
    ws_main.title = "每日通报"
    ws_cd = wb.create_sheet("到站（城东片区）")
    ws_xjnh = wb.create_sheet("到站（西郊、南湖）")
    ws_fubiao = wb.create_sheet("附表（分站明细）")
    ws_cum = wb.create_sheet("县区汇总与累月明细")

    # 1. 构建附表与县区汇总底稿
    fubiao_last_row, station_row_map = _build_fubiao_sheet(ws_fubiao, result, cached["附表（分站明细）"])
    _build_cum_sheet(ws_cum, result, manual_adjustments, monthly_config, fubiao_last_row, cached["县区汇总与累月明细"])

    # 2. 构建每日通报主表
    unit_to_main_row = _build_main_sheet(ws_main, result, cached["每日通报"])

    # 3. 构建分片区到站排名表（含 130% 封顶公式）
    dist_by_name = {dr.unit: dr for dr in result.district_rows}
    _build_daozhan_sheet(
        ws=ws_cd,
        result=result,
        blocks=[("城东片区", dist_by_name["城东片区"], result.district_station_rankings.get("城东片区", []))],
        station_row_map=station_row_map,
        unit_to_main_row=unit_to_main_row,
        cache=cached["到站（城东片区）"],
    )
    _build_daozhan_sheet(
        ws=ws_xjnh,
        result=result,
        blocks=[
            ("西郊片区", dist_by_name["西郊片区"], result.district_station_rankings.get("西郊片区", [])),
            ("南湖片区", dist_by_name["南湖片区"], result.district_station_rankings.get("南湖片区", [])),
        ],
        station_row_map=station_row_map,
        unit_to_main_row=unit_to_main_row,
        cache=cached["到站（西郊、南湖）"],
    )

    wb.calculation.calcMode = "auto"
    wb.calculation.fullCalcOnLoad = True

    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
    wb.save(output_path)
    wb.close()

    _inject_cached_values(output_path, cached)


def _build_main_sheet(ws: Any, result: ReportResult, cache: Dict[str, Any]) -> Dict[str, int]:
    ws.views.sheetView[0].showGridLines = True
    d = result.report_date

    fill_hdr = PatternFill("solid", fgColor=COLOR_HEADER_BLUE)
    fill_tot = PatternFill("solid", fgColor=COLOR_TOTAL_BLUE)
    border = _make_border()

    align_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    align_left = Alignment(horizontal="left", vertical="center", wrap_text=True)
    align_right = Alignment(horizontal="right", vertical="center", wrap_text=True)

    # Row 1: 大标题
    ws.merge_cells("A1:P1")
    c_title = ws["A1"]
    c_title.value = f"{d.year}年{d.month}月非油品基础品类销售进度表"
    c_title.font = Font(name=FONT_NAME, size=22, bold=True, color="111827")
    c_title.alignment = align_center
    ws.row_dimensions[1].height = 46

    # Row 2: 报表日期（加大加粗更显眼） & 月时间进度 & 单位
    ws.merge_cells("A2:F2")
    ws["A2"] = f"报表日期：{d.year}年{d.month}月1-{d.day}日"
    ws["A2"].font = Font(name=FONT_NAME, size=14, bold=True, color="111827")
    ws["A2"].alignment = align_left

    ws.merge_cells("G2:M2")
    ws["G2"] = f"月时间进度：{result.month_progress * 100:.1f}%"
    ws["G2"].font = Font(name=FONT_NAME, size=12, bold=True, color="1B4F9C")
    ws["G2"].alignment = align_right

    ws.merge_cells("N2:P2")
    ws["N2"] = "单位：万元（吨油销售额：元）"
    ws["N2"].font = Font(name=FONT_NAME, size=11, bold=True, color=COLOR_MUTED_TEXT)
    ws["N2"].alignment = align_right
    ws.row_dimensions[2].height = 32

    # Row 3: 规则说明
    ws.merge_cells("A3:P3")
    ws["A3"] = "综合完成率＝毛利完成率×50%＋基础品类销售额完成率×40%＋累月营业额计划完成率×10%；基础品类及累月完成率均130%封顶"
    ws["A3"].font = Font(name=FONT_NAME, size=10.5, bold=True, color="374151")
    ws["A3"].alignment = align_left
    ws.row_dimensions[3].height = 26

    # Row 4-5: 表头
    ws.merge_cells("A4:A5")
    ws.merge_cells("B4:B5")
    ws.merge_cells("C4:C5")
    ws.merge_cells("D4:D5")
    ws.merge_cells("E4:H4")
    ws.merge_cells("I4:M4")
    ws.merge_cells("N4:P4")

    ws["A4"] = "序号"
    ws["B4"] = "单位"
    ws["C4"] = "门零吨油销售额\n（剔除烟草、洗车含非非）元"
    ws["D4"] = "门零销售\n（剔除烟草、洗车含非非）"
    ws["E4"] = "基础品类（权重40%）"
    ws["I4"] = "毛利（权重50%）"
    ws["N4"] = "综合排名"

    for ref, text in {
        "E5": "目标计划",
        "F5": "完成量\n（含非非互促赠券）",
        "G5": "完成量\n（剔除非非互促赠券）",
        "H5": "完成率",
        "I5": "目标计划",
        "J5": "毛利完成量\n（含非非互促赠券）",
        "K5": "毛利完成量\n（剔除非非互促赠券）",
        "L5": "毛利完成率",
        "M5": "毛利率",
        "N5": "名次",
        "O5": "单位",
        "P5": "综合完成率",
    }.items():
        ws[ref] = text

    for r in (4, 5):
        for c in range(1, 17):
            cell = ws.cell(r, c)
            cell.fill = fill_hdr
            cell.font = Font(name=FONT_NAME, size=11, bold=True, color="0F172A")
            cell.alignment = align_center
            cell.border = border
    ws.row_dimensions[4].height = 30
    ws.row_dimensions[5].height = 56

    unit_to_main_row = {dr.unit: 6 + idx for idx, dr in enumerate(result.district_rows)}
    cum_sh = "'县区汇总与累月明细'"

    for idx, dr in enumerate(result.district_rows):
        r = 6 + idx
        cum_r = 4 + idx
        is_total = (dr.row_type == "total")
        is_core = (dr.row_type == "district")
        ws.row_dimensions[r].height = 32

        if is_total:
            ws.merge_cells(f"A{r}:B{r}")
            ws[f"A{r}"] = "合计"
        else:
            ws[f"A{r}"] = dr.seq_label
            ws[f"B{r}"] = dr.unit

        if is_total or is_core:
            ws[f"C{r}"] = f"=IF({cum_sh}!D{cum_r}>0, D{r}*10000/{cum_sh}!D{cum_r}, 0)"
            cache[f"C{r}"] = dr.ton_oil_sales or 0.0
        else:
            ws[f"C{r}"] = None

        ws[f"D{r}"] = "=SUM(D7:D11)" if is_total else f"={cum_sh}!E{cum_r}"
        cache[f"D{r}"] = dr.retail_wan

        if is_total:
            ws[f"E{r}"] = "=SUM(E7:E9)"
            cache[f"E{r}"] = dr.base_target_wan
        elif is_core:
            ws[f"E{r}"] = f"={cum_sh}!F{cum_r}"
            cache[f"E{r}"] = dr.base_target_wan
        else:
            ws[f"E{r}"] = None

        ws[f"F{r}"] = "=SUM(F7:F11)" if is_total else f"={cum_sh}!G{cum_r}"
        cache[f"F{r}"] = dr.base_incl_wan

        ws[f"G{r}"] = "=SUM(G7:G11)" if is_total else f"={cum_sh}!H{cum_r}"
        cache[f"G{r}"] = dr.base_excl_wan

        if is_total or is_core:
            ws[f"H{r}"] = f"=IF(E{r}>0, G{r}/E{r}, 0)"
            cache[f"H{r}"] = dr.base_rate or 0.0
        else:
            ws[f"H{r}"] = None

        if is_total:
            ws[f"I{r}"] = "=SUM(I7:I9)"
            cache[f"I{r}"] = dr.profit_target_wan
        elif is_core:
            ws[f"I{r}"] = f"={cum_sh}!I{cum_r}"
            cache[f"I{r}"] = dr.profit_target_wan
        else:
            ws[f"I{r}"] = None

        ws[f"J{r}"] = "=SUM(J7:J11)" if is_total else f"={cum_sh}!J{cum_r}"
        cache[f"J{r}"] = dr.profit_incl_wan

        ws[f"K{r}"] = "=SUM(K7:K11)" if is_total else f"={cum_sh}!K{cum_r}"
        cache[f"K{r}"] = dr.profit_excl_wan

        if is_total or is_core:
            ws[f"L{r}"] = f"=IF(I{r}>0, K{r}/I{r}, 0)"
            cache[f"L{r}"] = dr.profit_rate or 0.0
        else:
            ws[f"L{r}"] = None

        if is_total or is_core or (dr.gross_margin is not None):
            ws[f"M{r}"] = f"=IF(G{r}<>0, K{r}/G{r}, 0)"
            cache[f"M{r}"] = dr.gross_margin or 0.0
        else:
            ws[f"M{r}"] = None

        if is_total:
            ws.merge_cells(f"N{r}:O{r}")
            ws[f"N{r}"] = "合计"
            ws[f"P{r}"] = f"=L{r}*0.5+MIN(H{r},1.3)*0.4+MIN({cum_sh}!N{cum_r},1.3)*0.1"
            cache[f"P{r}"] = dr.composite_rate or 0.0
        elif idx in (1, 2, 3):
            rk_dr = result.ranked_districts[idx - 1]
            src_r = unit_to_main_row[rk_dr.unit]
            src_cum_r = 4 + (src_r - 6)
            ws[f"N{r}"] = idx
            ws[f"O{r}"] = rk_dr.unit
            ws[f"P{r}"] = f"=L{src_r}*0.5+MIN(H{src_r},1.3)*0.4+MIN({cum_sh}!N{src_cum_r},1.3)*0.1"
            cache[f"P{r}"] = rk_dr.composite_rate or 0.0
        else:
            ws[f"N{r}"] = None
            ws[f"O{r}"] = dr.unit
            ws[f"P{r}"] = None

        row_font = Font(name=FONT_NAME, size=11, bold=is_total, color="111827")
        for c in range(1, 17):
            cell = ws.cell(r, c)
            cell.font = row_font
            cell.alignment = align_center
            cell.border = border
            if is_total:
                cell.fill = fill_tot
            col_l = get_column_letter(c)
            if col_l in ("C", "D", "E", "F", "G", "I", "J", "K") and cell.value is not None:
                cell.number_format = "0.0"
            elif col_l in ("H", "L", "M", "P") and cell.value is not None:
                cell.number_format = "0.0%"

    col_widths = {
        "A": 8.0, "B": 15.0, "C": 24.5, "D": 22.0,
        "E": 13.0, "F": 23.5, "G": 23.5, "H": 12.0,
        "I": 13.0, "J": 24.0, "K": 24.0, "L": 13.5, "M": 12.0,
        "N": 8.5, "O": 15.0, "P": 14.5,
    }
    for col, w in col_widths.items():
        ws.column_dimensions[col].width = w

    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    return unit_to_main_row


def _build_daozhan_sheet(
    ws: Any,
    result: ReportResult,
    blocks: List[tuple],
    station_row_map: Dict[str, int],
    unit_to_main_row: Dict[str, int],
    cache: Dict[str, Any],
) -> None:
    """
    构建分片区《到站》工作表，
    列结构、配色、字体、130% 封顶公式与原表完全一致。
    blocks: [(district_name, DistrictRowResult, List[StationRankRow]), ...]
    """
    ws.views.sheetView[0].showGridLines = True
    d = result.report_date

    fill_hdr = PatternFill("solid", fgColor=COLOR_HEADER_BLUE)
    fill_tot = PatternFill("solid", fgColor=COLOR_TOTAL_BLUE)
    fill_aux = PatternFill("solid", fgColor="F2F6FC")
    border = _make_border()
    align_c = Alignment(horizontal="center", vertical="center", wrap_text=True)
    align_l = Alignment(horizontal="left", vertical="center", wrap_text=True)
    align_r = Alignment(horizontal="right", vertical="center", wrap_text=True)

    fb = "'附表（分站明细）'"
    main_sh = "'每日通报'"
    cur_r = 1

    for b_idx, (dist_name, dist_dr, st_ranks) in enumerate(blocks):
        if b_idx > 0:
            cur_r += 1  # 上下双表之间空一行

        r_title = cur_r
        r_meta = cur_r + 1
        r_rule = cur_r + 2
        r_hdr1 = cur_r + 3
        r_hdr2 = cur_r + 4
        r_tot = cur_r + 5
        r_first = cur_r + 6
        r_last = r_first + len(st_ranks) - 1

        # 标题行
        ws.merge_cells(f"A{r_title}:P{r_title}")
        ws[f"A{r_title}"] = f"{d.year}年{d.month}月非油品基础品类销售进度表（{dist_name}）"
        ws[f"A{r_title}"].font = Font(name=FONT_NAME, size=20, bold=True, color="111827")
        ws[f"A{r_title}"].alignment = align_c
        ws.row_dimensions[r_title].height = 44

        # 报表日期（加大加粗显眼展示） + 月进度 + 单位
        ws.merge_cells(f"A{r_meta}:F{r_meta}")
        ws[f"A{r_meta}"] = f"报表日期：{d.year}年{d.month}月1-{d.day}日"
        ws[f"A{r_meta}"].font = Font(name=FONT_NAME, size=14, bold=True, color="111827")
        ws[f"A{r_meta}"].alignment = align_l

        ws.merge_cells(f"G{r_meta}:M{r_meta}")
        ws[f"G{r_meta}"] = f"月时间进度：{result.month_progress * 100:.1f}%"
        ws[f"G{r_meta}"].font = Font(name=FONT_NAME, size=12, bold=True, color="1B4F9C")
        ws[f"G{r_meta}"].alignment = align_r

        ws.merge_cells(f"N{r_meta}:P{r_meta}")
        ws[f"N{r_meta}"] = "单位：万元（吨油销售额：元）"
        ws[f"N{r_meta}"].font = Font(name=FONT_NAME, size=11, bold=True, color=COLOR_MUTED_TEXT)
        ws[f"N{r_meta}"].alignment = align_r
        ws.row_dimensions[r_meta].height = 32

        # 独立规则说明行（不与日期挤在同一行，确保零遮挡）
        ws.merge_cells(f"A{r_rule}:P{r_rule}")
        ws[f"A{r_rule}"] = "综合完成率＝基础品类完成率(130%封顶)×40%＋毛利完成率×50%＋累月营业额完成率(130%封顶)×10%"
        ws[f"A{r_rule}"].font = Font(name=FONT_NAME, size=10.5, bold=True, color="374151")
        ws[f"A{r_rule}"].alignment = align_l

        ws.merge_cells(f"R{r_rule}:T{r_rule}")
        ws[f"R{r_rule}"] = "累月营业额情况（辅助核算区，130%封顶）"
        ws[f"R{r_rule}"].font = Font(name=FONT_NAME, size=9.5, bold=True, color=COLOR_MUTED_TEXT)
        ws[f"R{r_rule}"].alignment = align_c
        ws.row_dimensions[r_rule].height = 26

        # 表头（浅蓝色加粗）
        for col_l in ("A", "B", "C", "D"):
            ws.merge_cells(f"{col_l}{r_hdr1}:{col_l}{r_hdr2}")
        ws.merge_cells(f"E{r_hdr1}:H{r_hdr1}")
        ws.merge_cells(f"I{r_hdr1}:M{r_hdr1}")
        ws.merge_cells(f"N{r_hdr1}:P{r_hdr1}")
        ws.merge_cells(f"R{r_hdr1}:T{r_hdr1}")

        ws[f"A{r_hdr1}"] = "序号"
        ws[f"B{r_hdr1}"] = "单位"
        ws[f"C{r_hdr1}"] = "门零吨油销售额\n（剔除烟草、洗车含非非）元"
        ws[f"D{r_hdr1}"] = "门零销售\n（剔除烟草、洗车含非非）"
        ws[f"E{r_hdr1}"] = "基础品类（权重40%）"
        ws[f"I{r_hdr1}"] = "毛利（权重50%）"
        ws[f"N{r_hdr1}"] = "综合排名"
        ws[f"R{r_hdr1}"] = "累月营业额（权重10%）"

        for col_l, txt in [
            ("E", "目标计划"), ("F", "完成量\n（含非非互促赠券）"), ("G", "完成量\n（剔除非非互促赠券）"), ("H", "完成率"),
            ("I", "目标计划"), ("J", "完成量\n（含非非互促赠券）"), ("K", "完成量\n（剔除非非互促赠券）"), ("L", "完成率"), ("M", "毛利率"),
            ("N", "排名"), ("O", "单位"), ("P", "完成率"),
            ("R", "累月目标"), ("S", "累月完成"), ("T", "累月完成率"),
        ]:
            ws[f"{col_l}{r_hdr2}"] = txt

        for rr in (r_hdr1, r_hdr2):
            for cc in range(1, 21):
                if cc == 17:
                    continue
                cell = ws.cell(rr, cc)
                cell.fill = fill_hdr if cc <= 16 else fill_aux
                cell.font = Font(name=FONT_NAME, size=10.5, bold=True, color="0F172A")
                cell.alignment = align_c
                cell.border = border
        ws.row_dimensions[r_hdr1].height = 30
        ws.row_dimensions[r_hdr2].height = 56

        # 合计行（更浅蓝色加粗，目标与吨油直接引用《每日通报》对应县区行，与原表一致）
        m_row = unit_to_main_row[dist_name]
        ws.row_dimensions[r_tot].height = 30
        ws[f"A{r_tot}"] = "-"
        ws[f"B{r_tot}"] = "合计"
        ws[f"C{r_tot}"] = f"={main_sh}!C{m_row}"
        cache[f"C{r_tot}"] = dist_dr.ton_oil_sales or 0.0
        ws[f"D{r_tot}"] = f"=SUM(D{r_first}:D{r_last})"
        cache[f"D{r_tot}"] = dist_dr.retail_wan
        ws[f"E{r_tot}"] = f"={main_sh}!E{m_row}"
        cache[f"E{r_tot}"] = dist_dr.base_target_wan or 0.0
        ws[f"F{r_tot}"] = f"=SUM(F{r_first}:F{r_last})"
        cache[f"F{r_tot}"] = dist_dr.base_incl_wan
        ws[f"G{r_tot}"] = f"=SUM(G{r_first}:G{r_last})"
        cache[f"G{r_tot}"] = dist_dr.base_excl_wan
        ws[f"H{r_tot}"] = f"=IF(E{r_tot}>0, G{r_tot}/E{r_tot}, 0)"
        cache[f"H{r_tot}"] = dist_dr.base_rate or 0.0
        ws[f"I{r_tot}"] = f"={main_sh}!I{m_row}"
        cache[f"I{r_tot}"] = dist_dr.profit_target_wan or 0.0
        ws[f"J{r_tot}"] = f"=SUM(J{r_first}:J{r_last})"
        cache[f"J{r_tot}"] = dist_dr.profit_incl_wan
        ws[f"K{r_tot}"] = f"=SUM(K{r_first}:K{r_last})"
        cache[f"K{r_tot}"] = dist_dr.profit_excl_wan
        ws[f"L{r_tot}"] = f"=IF(I{r_tot}>0, K{r_tot}/I{r_tot}, 0)"
        cache[f"L{r_tot}"] = dist_dr.profit_rate or 0.0
        ws[f"M{r_tot}"] = f"=IF(G{r_tot}<>0, K{r_tot}/G{r_tot}, 0)"
        cache[f"M{r_tot}"] = dist_dr.gross_margin or 0.0
        ws[f"N{r_tot}"] = "-"
        ws[f"O{r_tot}"] = "合计"
        ws[f"P{r_tot}"] = f"=MIN(H{r_tot},1.3)*0.4+L{r_tot}*0.5+MIN(T{r_tot},1.3)*0.1"
        cache[f"P{r_tot}"] = dist_dr.composite_rate or 0.0
        ws[f"R{r_tot}"] = dist_dr.cum_target_wan or 0.0
        ws[f"S{r_tot}"] = dist_dr.cum_actual_wan
        ws[f"T{r_tot}"] = f"=IF(R{r_tot}>0, S{r_tot}/R{r_tot}, 0)"
        cache[f"T{r_tot}"] = dist_dr.cum_rate or 0.0

        for cc in range(1, 21):
            if cc == 17:
                continue
            cell = ws.cell(r_tot, cc)
            cell.fill = fill_tot
            cell.font = Font(name=FONT_NAME, size=10.5, bold=True, color="0F172A")
            cell.alignment = align_c
            cell.border = border
            col_l = get_column_letter(cc)
            if col_l in ("C", "D", "E", "F", "G", "I", "J", "K", "R", "S"):
                cell.number_format = "0.0"
            elif col_l in ("H", "L", "M", "P", "T"):
                cell.number_format = "0.0%"

        # 各站点行（已按综合完成率降序排列，130% 封顶公式写入 P 列）
        for s_idx, sr in enumerate(st_ranks):
            r = r_first + s_idx
            fb_r = station_row_map[sr.name]
            ws.row_dimensions[r].height = 27

            ws[f"A{r}"] = sr.rank
            ws[f"B{r}"] = sr.short_name
            ws[f"C{r}"] = f"={fb}!AB{fb_r}"
            cache[f"C{r}"] = sr.ton_oil_sales
            ws[f"D{r}"] = f"={fb}!X{fb_r}/10000"
            cache[f"D{r}"] = sr.retail_wan

            ws[f"E{r}"] = sr.base_target_wan
            ws[f"F{r}"] = f"={fb}!I{fb_r}/10000"
            cache[f"F{r}"] = sr.base_incl_wan
            ws[f"G{r}"] = f"={fb}!N{fb_r}/10000"
            cache[f"G{r}"] = sr.base_excl_wan
            ws[f"H{r}"] = f"=IF(E{r}>0, G{r}/E{r}, 0)"
            cache[f"H{r}"] = sr.base_rate

            ws[f"I{r}"] = sr.profit_target_wan
            ws[f"J{r}"] = f"={fb}!S{fb_r}/10000"
            cache[f"J{r}"] = sr.profit_incl_wan
            ws[f"K{r}"] = f"={fb}!T{fb_r}/10000"
            cache[f"K{r}"] = sr.profit_excl_wan
            ws[f"L{r}"] = f"=IF(I{r}>0, K{r}/I{r}, 0)"
            cache[f"L{r}"] = sr.profit_rate
            ws[f"M{r}"] = f"=IF(G{r}<>0, K{r}/G{r}, 0)"
            cache[f"M{r}"] = sr.gross_margin

            ws[f"N{r}"] = sr.rank
            ws[f"O{r}"] = sr.short_name
            ws[f"P{r}"] = f"=MIN(H{r},1.3)*0.4+L{r}*0.5+MIN(T{r},1.3)*0.1"
            cache[f"P{r}"] = sr.composite_rate

            # 辅助累月核算区
            ws[f"R{r}"] = f"={sr.prev_cum_target_wan}+E{r}"
            cache[f"R{r}"] = sr.cum_target_wan
            ws[f"S{r}"] = f"={sr.prev_cum_actual_wan}+G{r}"
            cache[f"S{r}"] = sr.cum_actual_wan
            ws[f"T{r}"] = f"=IF(R{r}>0, S{r}/R{r}, 0)"
            cache[f"T{r}"] = sr.cum_rate

            for cc in range(1, 21):
                if cc == 17:
                    continue
                cell = ws.cell(r, cc)
                cell.font = Font(name=FONT_NAME, size=10.5, bold=(cc in (14, 16) and sr.rank <= 3), color="1B4F9C" if (cc in (14, 16) and sr.rank <= 3) else "111827")
                cell.alignment = align_c
                cell.border = border
                if cc >= 18:
                    cell.fill = fill_aux
                col_l = get_column_letter(cc)
                if col_l in ("C", "D", "E", "F", "G", "I", "J", "K", "R", "S"):
                    cell.number_format = "0.0"
                elif col_l in ("H", "L", "M", "P", "T"):
                    cell.number_format = "0.0%"

        cur_r = r_last + 1

    col_widths = {
        "A": 7.5, "B": 13.0, "C": 24.5, "D": 22.0,
        "E": 12.5, "F": 23.5, "G": 23.5, "H": 12.0,
        "I": 12.5, "J": 23.5, "K": 23.5, "L": 12.0, "M": 11.5,
        "N": 8.0, "O": 13.0, "P": 13.5,
        "Q": 3.0, "R": 13.5, "S": 13.5, "T": 13.5,
    }
    for col, w in col_widths.items():
        ws.column_dimensions[col].width = w

    ws.print_area = f"A1:P{cur_r - 1}"
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1


def _build_fubiao_sheet(ws: Any, result: ReportResult, cache: Dict[str, Any]):
    """构建《附表（分站明细）》工作表，返回 (最后一条站点数据行号, {站点名: 行号})。"""
    headers = [
        "序号", "名称|组织", "标准编码", "所属县区",
        "销售金额", "养车卡自动调整(销)", "手动调整增加(销)", "手动调整减少(销)", "调整后总销售",
        "CRM券", "洗车券", "新零售电子券", "扣券合计", "剔券后销售额",
        "毛利金额", "养车卡自动调整(毛)", "手动调整增加(毛)", "手动调整减少(毛)", "调整后毛利", "券后毛利",
        "剔除烟草后零售销售", "手动调整增加(零)", "手动调整减少(零)", "调整后零售",
        "当月轻油销量(吨)", "日均轻油(吨)", "进度销量(吨)", "门零吨油销售额(元)",
    ]
    fill_hdr = PatternFill("solid", fgColor=COLOR_HEADER_BLUE)
    fill_tot = PatternFill("solid", fgColor=COLOR_TOTAL_BLUE)
    border = _make_border()
    align_c = Alignment(horizontal="center", vertical="center", wrap_text=True)
    align_l = Alignment(horizontal="left", vertical="center")
    align_r = Alignment(horizontal="right", vertical="center")

    ws.append(headers)
    ws.row_dimensions[1].height = 34
    for c in range(1, len(headers) + 1):
        cell = ws.cell(1, c)
        cell.fill = fill_hdr
        cell.font = Font(name=FONT_NAME, size=10, bold=True)
        cell.alignment = align_c
        cell.border = border

    days_m = result.days_in_month
    day_n = result.report_date.day
    station_row_map: Dict[str, int] = {}

    for idx, sr in enumerate(result.station_rows):
        r = 2 + idx
        station_row_map[sr.name] = r
        ws.row_dimensions[r].height = 22
        ws.cell(r, 1, sr.seq)
        ws.cell(r, 2, sr.name)
        ws.cell(r, 3, sr.std_code)
        ws.cell(r, 4, sr.district)

        ws.cell(r, 5, sr.sales_raw)
        ws.cell(r, 6, sr.yck_auto_add)
        ws.cell(r, 7, sr.sales_manual_add)
        ws.cell(r, 8, sr.sales_manual_sub)
        ws.cell(r, 9, f"=E{r}+F{r}+G{r}-H{r}")
        cache[f"I{r}"] = sr.sales_total_adj

        ws.cell(r, 10, sr.crm_coupon)
        ws.cell(r, 11, sr.wash_coupon)
        ws.cell(r, 12, sr.ecoupon)
        ws.cell(r, 13, f"=SUM(J{r}:L{r})")
        cache[f"M{r}"] = sr.coupon_total
        ws.cell(r, 14, f"=I{r}-M{r}")
        cache[f"N{r}"] = sr.sales_after_coupon

        ws.cell(r, 15, sr.profit_raw)
        ws.cell(r, 16, sr.profit_auto_add)
        ws.cell(r, 17, sr.profit_manual_add)
        ws.cell(r, 18, sr.profit_manual_sub)
        ws.cell(r, 19, f"=O{r}+P{r}+Q{r}-R{r}")
        cache[f"S{r}"] = sr.profit_total_adj
        ws.cell(r, 20, f"=S{r}-M{r}")
        cache[f"T{r}"] = sr.profit_after_coupon

        ws.cell(r, 21, sr.retail_raw)
        ws.cell(r, 22, sr.retail_manual_add)
        ws.cell(r, 23, sr.retail_manual_sub)
        ws.cell(r, 24, f"=U{r}+V{r}-W{r}")
        cache[f"X{r}"] = sr.retail_adj

        ws.cell(r, 25, sr.oil_monthly)
        ws.cell(r, 26, f"=Y{r}/{days_m}")
        cache[f"Z{r}"] = sr.oil_daily
        ws.cell(r, 27, f"=Z{r}*{day_n}")
        cache[f"AA{r}"] = sr.oil_progress
        ws.cell(r, 28, f"=IF(AA{r}>0, X{r}/AA{r}, 0)")
        cache[f"AB{r}"] = sr.ton_oil_sales

        for c in range(1, len(headers) + 1):
            cell = ws.cell(r, c)
            cell.font = Font(name=FONT_NAME, size=10)
            cell.border = border
            if c == 2:
                cell.alignment = align_l
            elif c in (1, 3, 4):
                cell.alignment = align_c
            else:
                cell.alignment = align_r
                cell.number_format = "0.0"

    last_data_row = 1 + len(result.station_rows)
    tot_r = last_data_row + 1
    ws.row_dimensions[tot_r].height = 26
    ws.merge_cells(f"A{tot_r}:D{tot_r}")
    ws[f"A{tot_r}"] = "合计"

    sum_vals = {
        5: sum(x.sales_raw for x in result.station_rows),
        6: sum(x.yck_auto_add for x in result.station_rows),
        7: sum(x.sales_manual_add for x in result.station_rows),
        8: sum(x.sales_manual_sub for x in result.station_rows),
        9: sum(x.sales_total_adj for x in result.station_rows),
        10: sum(x.crm_coupon for x in result.station_rows),
        11: sum(x.wash_coupon for x in result.station_rows),
        12: sum(x.ecoupon for x in result.station_rows),
        13: sum(x.coupon_total for x in result.station_rows),
        14: sum(x.sales_after_coupon for x in result.station_rows),
        15: sum(x.profit_raw for x in result.station_rows),
        16: sum(x.profit_auto_add for x in result.station_rows),
        17: sum(x.profit_manual_add for x in result.station_rows),
        18: sum(x.profit_manual_sub for x in result.station_rows),
        19: sum(x.profit_total_adj for x in result.station_rows),
        20: sum(x.profit_after_coupon for x in result.station_rows),
        21: sum(x.retail_raw for x in result.station_rows),
        22: sum(x.retail_manual_add for x in result.station_rows),
        23: sum(x.retail_manual_sub for x in result.station_rows),
        24: sum(x.retail_adj for x in result.station_rows),
        25: sum(x.oil_monthly for x in result.station_rows),
        26: sum(x.oil_daily for x in result.station_rows),
        27: sum(x.oil_progress for x in result.station_rows),
    }
    for c in range(5, 28):
        col_l = get_column_letter(c)
        ws.cell(tot_r, c, f"=SUM({col_l}2:{col_l}{last_data_row})")
        cache[f"{col_l}{tot_r}"] = sum_vals[c]

    tot_prog = sum_vals[27]
    ws.cell(tot_r, 28, f"=IF(AA{tot_r}>0, X{tot_r}/AA{tot_r}, 0)")
    cache[f"AB{tot_r}"] = (sum_vals[24] / tot_prog) if tot_prog > 1e-9 else 0.0

    for c in range(1, len(headers) + 1):
        cell = ws.cell(tot_r, c)
        cell.fill = fill_tot
        cell.font = Font(name=FONT_NAME, size=10, bold=True)
        cell.border = border
        cell.alignment = align_c if c <= 4 else align_r
        if c >= 5:
            cell.number_format = "0.0"

    widths = [6, 30, 12, 12] + [13] * 24
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "E2"
    return last_data_row, station_row_map


def _build_cum_sheet(
    ws: Any,
    result: ReportResult,
    manual_adjustments: Dict[str, Dict[str, Any]],
    monthly_config: Dict[str, Any],
    fubiao_last_row: int,
    cache: Dict[str, Any],
) -> None:
    """构建《县区汇总与累月明细》工作表。"""
    fill_hdr = PatternFill("solid", fgColor=COLOR_HEADER_BLUE)
    fill_tot = PatternFill("solid", fgColor=COLOR_TOTAL_BLUE)
    border = _make_border()
    align_c = Alignment(horizontal="center", vertical="center", wrap_text=True)

    ws.merge_cells("A1:N1")
    ws["A1"] = f"{result.report_date.year}年{result.report_date.month}月县区汇总与累月营业额计算底稿（单位：万元 / 吨）"
    ws["A1"].font = Font(name=FONT_NAME, size=14, bold=True)
    ws["A1"].alignment = align_c
    ws.row_dimensions[1].height = 30

    headers = [
        "单位", "月轻油销量(吨)", "日均轻油(吨)", "进度轻油销量(吨)",
        "调整后零售(万元)", "基础品类目标(万元)", "基础品类含券(万元)", "基础品类剔券(万元)",
        "毛利目标(万元)", "毛利含券(万元)", "毛利剔券(万元)",
        "累月营业额目标(万元)", "累月营业额实际(万元)", "累月营业额完成率",
    ]
    for c, h in enumerate(headers, 1):
        cell = ws.cell(3, c, h)
        cell.fill = fill_hdr
        cell.font = Font(name=FONT_NAME, size=10, bold=True)
        cell.alignment = align_c
        cell.border = border
    ws.row_dimensions[3].height = 30

    fb = "'附表（分站明细）'"
    d_cfgs = monthly_config.get("districts", {})
    days_m = result.days_in_month
    day_n = result.report_date.day

    for idx, dr in enumerate(result.district_rows):
        r = 4 + idx
        is_tot = (dr.row_type == "total")
        is_core = (dr.row_type == "district")
        ws.row_dimensions[r].height = 24
        ws.cell(r, 1, dr.unit)

        if is_tot:
            ws.cell(r, 2, "=SUM(B5:B7)")
            cache[f"B{r}"] = dr.oil_monthly
        else:
            ws.cell(r, 2, dr.oil_monthly)

        ws.cell(r, 3, f"=B{r}/{days_m}")
        cache[f"C{r}"] = dr.oil_daily
        ws.cell(r, 4, f"=C{r}*{day_n}")
        cache[f"D{r}"] = dr.oil_progress

        if is_tot:
            ws.cell(r, 5, "=SUM(E5:E9)")
            ws.cell(r, 6, "=SUM(F5:F7)")
            ws.cell(r, 7, "=SUM(G5:G9)")
            ws.cell(r, 8, "=SUM(H5:H9)")
            ws.cell(r, 9, "=SUM(I5:I7)")
            ws.cell(r, 10, "=SUM(J5:J9)")
            ws.cell(r, 11, "=SUM(K5:K9)")
            ws.cell(r, 12, "=SUM(L5:L7)")
            ws.cell(r, 13, "=SUM(M5:M9)")
            ws.cell(r, 14, f"=IF(L{r}>0, M{r}/L{r}, 0)")
            cache[f"E{r}"] = dr.retail_wan
            cache[f"F{r}"] = dr.base_target_wan or 0.0
            cache[f"G{r}"] = dr.base_incl_wan
            cache[f"H{r}"] = dr.base_excl_wan
            cache[f"I{r}"] = dr.profit_target_wan or 0.0
            cache[f"J{r}"] = dr.profit_incl_wan
            cache[f"K{r}"] = dr.profit_excl_wan
            cache[f"L{r}"] = dr.cum_target_wan or 0.0
            cache[f"M{r}"] = dr.cum_actual_wan
            cache[f"N{r}"] = dr.cum_rate or 0.0
        else:
            ws.cell(r, 5, f'=SUMIF({fb}!$D$2:$D${fubiao_last_row}, A{r}, {fb}!$X$2:$X${fubiao_last_row})/10000')
            ws.cell(r, 6, dr.base_target_wan if is_core else 0.0)
            ws.cell(r, 7, f'=SUMIF({fb}!$D$2:$D${fubiao_last_row}, A{r}, {fb}!$I$2:$I${fubiao_last_row})/10000')
            ws.cell(r, 8, f'=SUMIF({fb}!$D$2:$D${fubiao_last_row}, A{r}, {fb}!$N$2:$N${fubiao_last_row})/10000')
            ws.cell(r, 9, dr.profit_target_wan if is_core else 0.0)
            ws.cell(r, 10, f'=SUMIF({fb}!$D$2:$D${fubiao_last_row}, A{r}, {fb}!$S$2:$S${fubiao_last_row})/10000')
            ws.cell(r, 11, f'=SUMIF({fb}!$D$2:$D${fubiao_last_row}, A{r}, {fb}!$T$2:$T${fubiao_last_row})/10000')

            prev_t = float(d_cfgs.get(dr.unit, {}).get("prev_cum_target", 0.0) or 0.0)
            prev_a = float(d_cfgs.get(dr.unit, {}).get("prev_cum_actual", 0.0) or 0.0)
            ws.cell(r, 12, f"={prev_t}+F{r}" if is_core else 0.0)
            ws.cell(r, 13, f"={prev_a}+H{r}")
            ws.cell(r, 14, f"=IF(L{r}>0, M{r}/L{r}, 0)" if is_core else None)

            cache[f"E{r}"] = dr.retail_wan
            cache[f"G{r}"] = dr.base_incl_wan
            cache[f"H{r}"] = dr.base_excl_wan
            cache[f"J{r}"] = dr.profit_incl_wan
            cache[f"K{r}"] = dr.profit_excl_wan
            if is_core:
                cache[f"L{r}"] = dr.cum_target_wan or 0.0
                cache[f"N{r}"] = dr.cum_rate or 0.0
            cache[f"M{r}"] = dr.cum_actual_wan

        for c in range(1, 15):
            cell = ws.cell(r, c)
            cell.font = Font(name=FONT_NAME, size=10, bold=is_tot)
            cell.alignment = align_c
            cell.border = border
            if is_tot:
                cell.fill = fill_tot
            if 2 <= c <= 13 and cell.value is not None:
                cell.number_format = "0.0"
            elif c == 14 and cell.value is not None:
                cell.number_format = "0.0%"

    start_r = 12
    ws.merge_cells(f"A{start_r}:I{start_r}")
    ws[f"A{start_r}"] = f"当月（{result.report_date.strftime('%Y-%m')}）手动调整台账（跨月1日自动清零）"
    ws[f"A{start_r}"].font = Font(name=FONT_NAME, size=11, bold=True)
    ws[f"A{start_r}"].alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[start_r].height = 24

    adj_headers = ["站点名称", "销售增加(元)", "销售减少(元)", "毛利增加(元)", "毛利减少(元)", "零售增加(元)", "零售减少(元)", "备注", "更新时间"]
    for c, h in enumerate(adj_headers, 1):
        cell = ws.cell(start_r + 1, c, h)
        cell.fill = fill_hdr
        cell.font = Font(name=FONT_NAME, size=10, bold=True)
        cell.alignment = align_c
        cell.border = border

    if not manual_adjustments:
        ws.merge_cells(f"A{start_r+2}:I{start_r+2}")
        ws[f"A{start_r+2}"] = "本月暂无手动调整记录"
        ws[f"A{start_r+2}"].font = Font(name=FONT_NAME, size=10, color=COLOR_MUTED_TEXT)
        ws[f"A{start_r+2}"].alignment = align_c
    else:
        for idx, (st_name, item) in enumerate(manual_adjustments.items(), start_r + 2):
            vals = [
                st_name,
                item.get("sales_add", 0.0), item.get("sales_sub", 0.0),
                item.get("profit_add", 0.0), item.get("profit_sub", 0.0),
                item.get("retail_add", 0.0), item.get("retail_sub", 0.0),
                item.get("remark", ""), item.get("updated_at", ""),
            ]
            for c, v in enumerate(vals, 1):
                cell = ws.cell(idx, c, v)
                cell.font = Font(name=FONT_NAME, size=10)
                cell.border = border
                cell.alignment = align_c if c != 1 else Alignment(horizontal="left", vertical="center")
                if 2 <= c <= 7:
                    cell.number_format = "0.0"

    for c in range(1, 15):
        ws.column_dimensions[get_column_letter(c)].width = 24 if c == 1 else 15.5


def export_target_completion_excel(tc: TargetCompletionResult, output_path: str) -> None:
    """
    导出多周期《目标完成情况》三表联动标准 Excel 工作簿：
    1. 县区目标完成情况（全公司合计 + 片区 + 辅助单位，含基础品类与毛利双指标及超欠进度）
    2. 分站目标完成情况（44 站目标、完成、完成率、超欠额、超欠进度、毛利率 + 合计行）
    3. 月度明细底稿（所选月份逐月基础品类与毛利目标/完成，供前两表公式实时联动与溯源核对）
    """
    wb = openpyxl.Workbook()
    cached: Dict[str, Dict[str, Any]] = {
        "县区目标完成情况": {},
        "分站目标完成情况": {},
        "月度明细底稿": {},
    }

    ws_dist = wb.active
    ws_dist.title = "县区目标完成情况"
    ws_st = wb.create_sheet("分站目标完成情况")
    ws_raw = wb.create_sheet("月度明细底稿")

    fill_hdr = PatternFill("solid", fgColor=COLOR_HEADER_BLUE)
    fill_tot = PatternFill("solid", fgColor=COLOR_TOTAL_BLUE)
    fill_sub = PatternFill("solid", fgColor="F2F6FC")
    border = _make_border()
    align_c = Alignment(horizontal="center", vertical="center", wrap_text=True)
    align_l = Alignment(horizontal="left", vertical="center", wrap_text=True)
    align_r = Alignment(horizontal="right", vertical="center", wrap_text=True)

    months = tc.selected_months
    m_cnt = len(months)
    tp = tc.time_progress
    live_note = f"（{tc.used_live_month}月已实时联动当前日报数据）" if tc.used_live_month else "（均取自月度历史台账）"

    ws_raw.views.sheetView[0].showGridLines = True
    raw_sh = "'月度明细底稿'"
    ws_raw["A1"] = f"{tc.year}年目标完成情况 — 所选月份逐月明细底稿（{tc.period_label}）{live_note}"
    ws_raw["A1"].font = Font(name=FONT_NAME, size=13, bold=True, color="111827")
    ws_raw.row_dimensions[1].height = 28

    col_bt_start = 2
    col_ba_start = col_bt_start + m_cnt
    col_pt_start = col_ba_start + m_cnt
    col_pa_start = col_pt_start + m_cnt
    total_raw_cols = col_pa_start + m_cnt - 1

    ws_raw.cell(3, 1, "单位/站点")
    for idx_m, m in enumerate(months):
        ws_raw.cell(3, col_bt_start + idx_m, f"{m}月\n基础目标")
        ws_raw.cell(3, col_ba_start + idx_m, f"{m}月\n基础完成")
        ws_raw.cell(3, col_pt_start + idx_m, f"{m}月\n毛利目标")
        ws_raw.cell(3, col_pa_start + idx_m, f"{m}月\n毛利完成")
    ws_raw.row_dimensions[3].height = 36
    for c in range(1, total_raw_cols + 1):
        cell = ws_raw.cell(3, c)
        cell.fill = fill_hdr
        cell.font = Font(name=FONT_NAME, size=10, bold=True)
        cell.alignment = align_c
        cell.border = border

    dist_raw_row_map: Dict[str, int] = {}
    cur_raw_r = 4
    for dr in tc.district_rows:
        if dr.row_type == "total":
            continue
        dist_raw_row_map[dr.unit] = cur_raw_r
        ws_raw.row_dimensions[cur_raw_r].height = 24
        ws_raw.cell(cur_raw_r, 1, dr.unit)
        for idx_m, m in enumerate(months):
            rec = dr.monthly_breakdown.get(m, {})
            ws_raw.cell(cur_raw_r, col_bt_start + idx_m, rec.get("base_target", 0.0))
            ws_raw.cell(cur_raw_r, col_ba_start + idx_m, rec.get("base_actual", 0.0))
            ws_raw.cell(cur_raw_r, col_pt_start + idx_m, rec.get("profit_target", 0.0))
            ws_raw.cell(cur_raw_r, col_pa_start + idx_m, rec.get("profit_actual", 0.0))
        for c in range(1, total_raw_cols + 1):
            cell = ws_raw.cell(cur_raw_r, c)
            cell.font = Font(name=FONT_NAME, size=10)
            cell.border = border
            cell.alignment = align_l if c == 1 else align_r
            if c >= 2:
                cell.number_format = "0.0"
        cur_raw_r += 1

    cur_raw_r += 1
    ws_raw.cell(cur_raw_r, 1, "分站逐月明细（万元）")
    ws_raw.cell(cur_raw_r, 1).font = Font(name=FONT_NAME, size=11, bold=True)
    ws_raw.row_dimensions[cur_raw_r].height = 24
    cur_raw_r += 1

    ws_raw.cell(cur_raw_r, 1, "站点名称")
    for idx_m, m in enumerate(months):
        ws_raw.cell(cur_raw_r, col_bt_start + idx_m, f"{m}月\n基础目标")
        ws_raw.cell(cur_raw_r, col_ba_start + idx_m, f"{m}月\n基础完成")
        ws_raw.cell(cur_raw_r, col_pt_start + idx_m, f"{m}月\n毛利目标")
        ws_raw.cell(cur_raw_r, col_pa_start + idx_m, f"{m}月\n毛利完成")
    ws_raw.row_dimensions[cur_raw_r].height = 36
    for c in range(1, total_raw_cols + 1):
        cell = ws_raw.cell(cur_raw_r, c)
        cell.fill = fill_sub
        cell.font = Font(name=FONT_NAME, size=10, bold=True)
        cell.alignment = align_c
        cell.border = border
    cur_raw_r += 1

    st_raw_row_map: Dict[str, int] = {}
    for sr in tc.station_rows:
        st_raw_row_map[sr.unit] = cur_raw_r
        ws_raw.row_dimensions[cur_raw_r].height = 22
        ws_raw.cell(cur_raw_r, 1, sr.unit)
        for idx_m, m in enumerate(months):
            rec = sr.monthly_breakdown.get(m, {})
            ws_raw.cell(cur_raw_r, col_bt_start + idx_m, rec.get("base_target", 0.0))
            ws_raw.cell(cur_raw_r, col_ba_start + idx_m, rec.get("base_actual", 0.0))
            ws_raw.cell(cur_raw_r, col_pt_start + idx_m, rec.get("profit_target", 0.0))
            ws_raw.cell(cur_raw_r, col_pa_start + idx_m, rec.get("profit_actual", 0.0))
        for c in range(1, total_raw_cols + 1):
            cell = ws_raw.cell(cur_raw_r, c)
            cell.font = Font(name=FONT_NAME, size=10)
            cell.border = border
            cell.alignment = align_l if c == 1 else align_r
            if c >= 2:
                cell.number_format = "0.0"
        cur_raw_r += 1

    ws_raw.column_dimensions["A"].width = 28.0
    for c in range(2, total_raw_cols + 1):
        ws_raw.column_dimensions[get_column_letter(c)].width = 13.0

    bt_c1, bt_c2 = get_column_letter(col_bt_start), get_column_letter(col_bt_start + m_cnt - 1)
    ba_c1, ba_c2 = get_column_letter(col_ba_start), get_column_letter(col_ba_start + m_cnt - 1)
    pt_c1, pt_c2 = get_column_letter(col_pt_start), get_column_letter(col_pt_start + m_cnt - 1)
    pa_c1, pa_c2 = get_column_letter(col_pa_start), get_column_letter(col_pa_start + m_cnt - 1)

    def _build_tc_table(
        ws: Any,
        sheet_title: str,
        rows: List[TargetCompletionRow],
        is_station_mode: bool,
        raw_row_map: Dict[str, int],
        cache_dict: Dict[str, Any],
    ) -> None:
        ws.views.sheetView[0].showGridLines = True
        off = 1 if is_station_mode else 0
        last_col = 13 + off
        last_col_l = get_column_letter(last_col)

        ws.merge_cells(f"A1:{last_col_l}1")
        ws["A1"] = f"非油品{tc.mode_title}（{sheet_title}）"
        ws["A1"].font = Font(name=FONT_NAME, size=20, bold=True, color="111827")
        ws["A1"].alignment = align_c
        ws.row_dimensions[1].height = 44

        ws.merge_cells("A2:G2")
        ws["A2"] = f"统计周期：{tc.period_label}"
        ws["A2"].font = Font(name=FONT_NAME, size=14, bold=True, color="111827")
        ws["A2"].alignment = align_l

        prog_c1 = get_column_letter(8)
        prog_c2 = get_column_letter(10 + off)
        ws.merge_cells(f"{prog_c1}2:{prog_c2}2")
        ws[f"{prog_c1}2"] = f"时间进度：{tp * 100:.1f}%"
        ws[f"{prog_c1}2"].font = Font(name=FONT_NAME, size=12, bold=True, color="1B4F9C")
        ws[f"{prog_c1}2"].alignment = align_r

        unit_c1 = get_column_letter(11 + off)
        ws.merge_cells(f"{unit_c1}2:{last_col_l}2")
        ws[f"{unit_c1}2"] = "单位：万元"
        ws[f"{unit_c1}2"].font = Font(name=FONT_NAME, size=11, bold=True, color=COLOR_MUTED_TEXT)
        ws[f"{unit_c1}2"].alignment = align_r
        ws.row_dimensions[2].height = 32

        ws.merge_cells(f"A3:{last_col_l}3")
        ws["A3"] = f"数据口径：剔除非非互促赠券后净额{live_note}   |   超欠额＝实际完成－目标计划；超欠进度＝完成率－时间进度({tp*100:.1f}%)"
        ws["A3"].font = Font(name=FONT_NAME, size=10.5, bold=True, color="374151")
        ws["A3"].alignment = align_l
        ws.row_dimensions[3].height = 26

        for c_fix in range(1, 3 + off):
            cl = get_column_letter(c_fix)
            ws.merge_cells(f"{cl}4:{cl}5")
        c_b1, c_b2 = get_column_letter(3 + off), get_column_letter(7 + off)
        c_p1, c_p2 = get_column_letter(8 + off), get_column_letter(13 + off)
        ws.merge_cells(f"{c_b1}4:{c_b2}4")
        ws.merge_cells(f"{c_p1}4:{c_p2}4")

        ws["A4"] = "序号"
        if is_station_mode:
            ws["B4"] = "片区"
            ws["C4"] = "站点名称"
        else:
            ws["B4"] = "单位"
        ws[f"{c_b1}4"] = "基础品类完成情况"
        ws[f"{c_p1}4"] = "毛利完成情况"

        sub_hdrs = [
            "目标计划\n(万元)", "实际完成\n(万元)", "完成率", "超欠额\n(万元)", "超欠进度",
            "目标计划\n(万元)", "实际完成\n(万元)", "完成率", "超欠额\n(万元)", "超欠进度", "毛利率",
        ]
        for idx_h, h_txt in enumerate(sub_hdrs):
            ws.cell(5, 3 + off + idx_h, h_txt)

        for rr in (4, 5):
            for cc in range(1, last_col + 1):
                cell = ws.cell(rr, cc)
                cell.fill = fill_hdr
                cell.font = Font(name=FONT_NAME, size=11, bold=True, color="0F172A")
                cell.alignment = align_c
                cell.border = border
        ws.row_dimensions[4].height = 30
        ws.row_dimensions[5].height = 46

        data_rows = rows
        if is_station_mode:
            t_bt = sum(x.base_target_wan for x in rows)
            t_ba = sum(x.base_actual_wan for x in rows)
            t_pt = sum(x.profit_target_wan for x in rows)
            t_pa = sum(x.profit_actual_wan for x in rows)
            t_br = (t_ba / t_bt) if t_bt > 1e-9 else None
            t_pr = (t_pa / t_pt) if t_pt > 1e-9 else None
            st_tot = TargetCompletionRow(
                row_type="total", seq_label="合计", unit="合计", district="合计", short_name="合计",
                base_target_wan=t_bt, base_actual_wan=t_ba, base_rate=t_br,
                base_diff_wan=(t_ba - t_bt) if t_bt > 1e-9 else None,
                base_prog_diff=(t_br - tp) if t_br is not None else None,
                profit_target_wan=t_pt, profit_actual_wan=t_pa, profit_rate=t_pr,
                profit_diff_wan=(t_pa - t_pt) if t_pt > 1e-9 else None,
                profit_prog_diff=(t_pr - tp) if t_pr is not None else None,
                gross_margin=(t_pa / t_ba) if abs(t_ba) > 1e-9 else None,
            )
            data_rows = [st_tot] + rows

        r_first = 7
        r_last = 6 + len(data_rows) - 1

        col_bt = get_column_letter(3 + off)
        col_ba = get_column_letter(4 + off)
        col_br = get_column_letter(5 + off)
        col_bd = get_column_letter(6 + off)
        col_bp = get_column_letter(7 + off)
        col_pt = get_column_letter(8 + off)
        col_pa = get_column_letter(9 + off)
        col_pr = get_column_letter(10 + off)
        col_pd = get_column_letter(11 + off)
        col_pp = get_column_letter(12 + off)
        col_gm = get_column_letter(13 + off)

        for idx_r, row_obj in enumerate(data_rows):
            r = 6 + idx_r
            is_tot = (row_obj.row_type == "total")
            ws.row_dimensions[r].height = 30 if is_tot else (28 if not is_station_mode else 25)

            if is_tot:
                ws.merge_cells(f"A{r}:{get_column_letter(2 + off)}{r}")
                ws[f"A{r}"] = "合计"
            elif is_station_mode:
                ws[f"A{r}"] = row_obj.seq_label
                ws[f"B{r}"] = row_obj.district
                ws[f"C{r}"] = row_obj.short_name or row_obj.unit
            else:
                ws[f"A{r}"] = row_obj.seq_label
                ws[f"B{r}"] = row_obj.unit

            if is_tot:
                ws[f"{col_bt}{r}"] = f"=SUM({col_bt}{r_first}:{col_bt}{r_last})"
                ws[f"{col_ba}{r}"] = f"=SUM({col_ba}{r_first}:{col_ba}{r_last})"
                ws[f"{col_pt}{r}"] = f"=SUM({col_pt}{r_first}:{col_pt}{r_last})"
                ws[f"{col_pa}{r}"] = f"=SUM({col_pa}{r_first}:{col_pa}{r_last})"
            else:
                rr_raw = raw_row_map.get(row_obj.unit)
                if rr_raw:
                    ws[f"{col_bt}{r}"] = f"=SUM({raw_sh}!{bt_c1}{rr_raw}:{bt_c2}{rr_raw})" if row_obj.base_target_wan > 0 else None
                    ws[f"{col_ba}{r}"] = f"=SUM({raw_sh}!{ba_c1}{rr_raw}:{ba_c2}{rr_raw})"
                    ws[f"{col_pt}{r}"] = f"=SUM({raw_sh}!{pt_c1}{rr_raw}:{pt_c2}{rr_raw})" if row_obj.profit_target_wan > 0 else None
                    ws[f"{col_pa}{r}"] = f"=SUM({raw_sh}!{pa_c1}{rr_raw}:{pa_c2}{rr_raw})"
                else:
                    ws[f"{col_bt}{r}"] = row_obj.base_target_wan if row_obj.base_target_wan > 0 else None
                    ws[f"{col_ba}{r}"] = row_obj.base_actual_wan
                    ws[f"{col_pt}{r}"] = row_obj.profit_target_wan if row_obj.profit_target_wan > 0 else None
                    ws[f"{col_pa}{r}"] = row_obj.profit_actual_wan

            if ws[f"{col_bt}{r}"].value is not None:
                cache_dict[f"{col_bt}{r}"] = row_obj.base_target_wan
            cache_dict[f"{col_ba}{r}"] = row_obj.base_actual_wan
            if ws[f"{col_pt}{r}"].value is not None:
                cache_dict[f"{col_pt}{r}"] = row_obj.profit_target_wan
            cache_dict[f"{col_pa}{r}"] = row_obj.profit_actual_wan

            if row_obj.base_rate is not None:
                ws[f"{col_br}{r}"] = f"=IF({col_bt}{r}>0, {col_ba}{r}/{col_bt}{r}, 0)"
                ws[f"{col_bd}{r}"] = f"={col_ba}{r}-{col_bt}{r}"
                ws[f"{col_bp}{r}"] = f"={col_br}{r}-{tp:.8f}"
                cache_dict[f"{col_br}{r}"] = row_obj.base_rate
                cache_dict[f"{col_bd}{r}"] = row_obj.base_diff_wan
                cache_dict[f"{col_bp}{r}"] = row_obj.base_prog_diff

            if row_obj.profit_rate is not None:
                ws[f"{col_pr}{r}"] = f"=IF({col_pt}{r}>0, {col_pa}{r}/{col_pt}{r}, 0)"
                ws[f"{col_pd}{r}"] = f"={col_pa}{r}-{col_pt}{r}"
                ws[f"{col_pp}{r}"] = f"={col_pr}{r}-{tp:.8f}"
                cache_dict[f"{col_pr}{r}"] = row_obj.profit_rate
                cache_dict[f"{col_pd}{r}"] = row_obj.profit_diff_wan
                cache_dict[f"{col_pp}{r}"] = row_obj.profit_prog_diff

            if row_obj.gross_margin is not None:
                ws[f"{col_gm}{r}"] = f"=IF({col_ba}{r}<>0, {col_pa}{r}/{col_ba}{r}, 0)"
                cache_dict[f"{col_gm}{r}"] = row_obj.gross_margin

            for cc in range(1, last_col + 1):
                cell = ws.cell(r, cc)
                col_l = get_column_letter(cc)
                is_neg = False
                if col_l in (col_bd, col_bp) and row_obj.base_diff_wan is not None and row_obj.base_prog_diff is not None:
                    is_neg = (row_obj.base_diff_wan < -1e-6) if col_l == col_bd else (row_obj.base_prog_diff < -1e-6)
                elif col_l in (col_pd, col_pp) and row_obj.profit_diff_wan is not None and row_obj.profit_prog_diff is not None:
                    is_neg = (row_obj.profit_diff_wan < -1e-6) if col_l == col_pd else (row_obj.profit_prog_diff < -1e-6)

                cell.font = Font(
                    name=FONT_NAME,
                    size=10.5,
                    bold=is_tot,
                    color="B91C1C" if (is_neg and not is_tot) else "111827",
                )
                cell.alignment = align_c
                cell.border = border
                if is_tot:
                    cell.fill = fill_tot
                if cell.value is not None:
                    if col_l in (col_bt, col_ba, col_pt, col_pa):
                        cell.number_format = "0.0"
                    elif col_l in (col_bd, col_pd):
                        cell.number_format = "+0.0;-0.0;0.0"
                    elif col_l in (col_br, col_pr, col_gm):
                        cell.number_format = "0.0%"
                    elif col_l in (col_bp, col_pp):
                        cell.number_format = "+0.0%;-0.0%;0.0%"

        if is_station_mode:
            widths = [7.5, 14.0, 14.5, 15.0, 15.0, 12.5, 14.0, 13.5, 15.0, 15.0, 12.5, 14.0, 13.5, 12.0]
        else:
            widths = [8.0, 16.0, 16.0, 16.0, 13.0, 15.0, 14.5, 16.0, 16.0, 13.0, 15.0, 14.5, 12.5]
        for ci, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(ci)].width = w

        ws.print_area = f"A1:{last_col_l}{r_last}"
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 1 if not is_station_mode else 0

    _build_tc_table(ws_dist, "片区汇总", tc.district_rows, False, dist_raw_row_map, cached["县区目标完成情况"])
    _build_tc_table(ws_st, "分站明细", tc.station_rows, True, st_raw_row_map, cached["分站目标完成情况"])

    wb.calculation.calcMode = "auto"
    wb.calculation.fullCalcOnLoad = True

    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
    wb.save(output_path)
    wb.close()
    _inject_cached_values(output_path, cached)

