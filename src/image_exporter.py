"""
高清通报长图/截图导出模块：
利用 Qt QPainter + 思源黑体 以 2x 高清分辨率直接绘制《每日通报》表格为 PNG 图片，
方便直接粘贴发送至微信群 / 钉钉群，排版与 Excel 完全一致。
"""

from typing import List, Optional, Tuple

from PySide6.QtCore import QRectF, Qt
from PySide6.QtGui import QColor, QFont, QImage, QPainter, QPen

from calculator import ReportResult, TargetCompletionResult

FONT_NAME = "思源黑体"


def _fmt_num(val: Optional[float]) -> str:
    if val is None:
        return ""
    return f"{val:.1f}"


def _fmt_pct(val: Optional[float]) -> str:
    if val is None:
        return ""
    return f"{val * 100:.1f}%"


def export_report_png(result: ReportResult, output_path: str) -> None:
    scale = 2  # 2x Retina 清晰度
    pad_x = 36
    pad_y = 28

    col_widths = [
        58, 114, 162, 148,
        96, 160, 160, 90,
        96, 160, 160, 98, 90,
        64, 114, 104,
    ]
    table_w = sum(col_widths)
    img_w = table_w + pad_x * 2

    title_h = 54
    meta_h = 36
    rule_h = 30
    hdr1_h = 38
    hdr2_h = 64
    row_h = 42
    total_rows = len(result.district_rows)
    table_h = hdr1_h + hdr2_h + row_h * total_rows
    img_h = pad_y * 2 + title_h + meta_h + rule_h + table_h + 12

    img = QImage(img_w * scale, img_h * scale, QImage.Format.Format_ARGB32)
    img.fill(QColor("#FFFFFF"))

    painter = QPainter(img)
    painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
    painter.setRenderHint(QPainter.RenderHint.TextAntialiasing, True)
    painter.scale(scale, scale)

    d = result.report_date
    y = pad_y

    # 1. 大标题
    f_title = QFont(FONT_NAME, 22)
    f_title.setBold(True)
    painter.setFont(f_title)
    painter.setPen(QColor("#111827"))
    painter.drawText(
        QRectF(pad_x, y, table_w, title_h),
        Qt.AlignmentFlag.AlignCenter,
        f"{d.year}年{d.month}月非油品基础品类销售进度表",
    )
    y += title_h

    # 2. 报表日期（加大加粗更显眼） & 月时间进度 + 单位（右）
    f_meta = QFont(FONT_NAME, 14)
    f_meta.setBold(True)
    painter.setFont(f_meta)
    painter.setPen(QColor("#0F172A"))
    painter.drawText(
        QRectF(pad_x, y, table_w * 0.45, meta_h),
        Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft,
        f"报表日期：{d.year}年{d.month}月1-{d.day}日",
    )
    f_prog = QFont(FONT_NAME, 12)
    f_prog.setBold(True)
    painter.setFont(f_prog)
    painter.setPen(QColor("#1B4F9C"))
    painter.drawText(
        QRectF(pad_x + table_w * 0.45, y, table_w * 0.55, meta_h),
        Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignRight,
        f"月时间进度：{result.month_progress * 100:.1f}%      单位：万元（吨油销售额：元）",
    )
    y += meta_h

    # 3. 综合完成率规则（左对齐）
    f_rule = QFont(FONT_NAME, 10.5)
    f_rule.setBold(True)
    painter.setFont(f_rule)
    painter.setPen(QColor("#374151"))
    painter.drawText(
        QRectF(pad_x, y, table_w, rule_h),
        Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft,
        "综合完成率＝毛利完成率×50%＋基础品类销售额完成率×40%＋累月营业额计划完成率×10%；基础品类完成率130%封顶",
    )
    y += rule_h + 4

    # 辅助：计算列起点
    col_x = [pad_x]
    for w in col_widths:
        col_x.append(col_x[-1] + w)

    pen_grid = QPen(QColor("#8EA9DB"), 1.0)
    fill_hdr = QColor("#BDD7EE")
    fill_tot = QColor("#E8F1FA")
    fill_white = QColor("#FFFFFF")

    def draw_cell(
        c1: int, c2: int, top: float, height: float, text: str,
        bg: QColor, bold: bool = False, font_pt: float = 11.0, text_color: str = "#111827"
    ) -> None:
        rect = QRectF(col_x[c1], top, col_x[c2] - col_x[c1], height)
        painter.fillRect(rect, bg)
        painter.setPen(pen_grid)
        painter.drawRect(rect)
        f = QFont(FONT_NAME)
        f.setPointSizeF(font_pt)
        f.setBold(bold)
        painter.setFont(f)
        painter.setPen(QColor(text_color))
        painter.drawText(rect.adjusted(4, 2, -4, -2), Qt.AlignmentFlag.AlignCenter | Qt.TextFlag.TextWordWrap, text)

    # 4. 表头（两行合并，浅蓝加粗）
    h_both = hdr1_h + hdr2_h
    draw_cell(0, 1, y, h_both, "序号", fill_hdr, bold=True)
    draw_cell(1, 2, y, h_both, "单位", fill_hdr, bold=True)
    draw_cell(2, 3, y, h_both, "门零吨油销售额\n（剔除烟草、洗车含非非）元", fill_hdr, bold=True, font_pt=9.5)
    draw_cell(3, 4, y, h_both, "门零销售\n（剔除烟草、洗车含非非）", fill_hdr, bold=True, font_pt=9.5)

    draw_cell(4, 8, y, hdr1_h, "基础品类（权重40%）", fill_hdr, bold=True)
    draw_cell(8, 13, y, hdr1_h, "毛利（权重50%）", fill_hdr, bold=True)
    draw_cell(13, 16, y, hdr1_h, "综合排名", fill_hdr, bold=True)

    y2 = y + hdr1_h
    sub_hdrs = [
        (4, "目标计划"),
        (5, "完成量\n（含非非互促赠券）"),
        (6, "完成量\n（剔除非非互促赠券）"),
        (7, "完成率"),
        (8, "目标计划"),
        (9, "毛利完成量\n（含非非互促赠券）"),
        (10, "毛利完成量\n（剔除非非互促赠券）"),
        (11, "毛利完成率"),
        (12, "毛利率"),
        (13, "名次"),
        (14, "单位"),
        (15, "综合完成率"),
    ]
    for ci, txt in sub_hdrs:
        draw_cell(ci, ci + 1, y2, hdr2_h, txt, fill_hdr, bold=True, font_pt=9.5)

    cur_y = y + h_both

    # 5. 数据行（6行）
    for idx, dr in enumerate(result.district_rows):
        is_tot = (dr.row_type == "total")
        bg = fill_tot if is_tot else fill_white
        if is_tot:
            draw_cell(0, 2, cur_y, row_h, "合计", bg, bold=True)
        else:
            draw_cell(0, 1, cur_y, row_h, dr.seq_label, bg, bold=False)
            draw_cell(1, 2, cur_y, row_h, dr.unit, bg, bold=False)

        draw_cell(2, 3, cur_y, row_h, _fmt_num(dr.ton_oil_sales), bg, bold=is_tot)
        draw_cell(3, 4, cur_y, row_h, _fmt_num(dr.retail_wan), bg, bold=is_tot)

        draw_cell(4, 5, cur_y, row_h, _fmt_num(dr.base_target_wan), bg, bold=is_tot)
        draw_cell(5, 6, cur_y, row_h, _fmt_num(dr.base_incl_wan), bg, bold=is_tot)
        draw_cell(6, 7, cur_y, row_h, _fmt_num(dr.base_excl_wan), bg, bold=is_tot)
        draw_cell(7, 8, cur_y, row_h, _fmt_pct(dr.base_rate), bg, bold=is_tot)

        draw_cell(8, 9, cur_y, row_h, _fmt_num(dr.profit_target_wan), bg, bold=is_tot)
        draw_cell(9, 10, cur_y, row_h, _fmt_num(dr.profit_incl_wan), bg, bold=is_tot)
        draw_cell(10, 11, cur_y, row_h, _fmt_num(dr.profit_excl_wan), bg, bold=is_tot)
        draw_cell(11, 12, cur_y, row_h, _fmt_pct(dr.profit_rate), bg, bold=is_tot)
        draw_cell(12, 13, cur_y, row_h, _fmt_pct(dr.gross_margin), bg, bold=is_tot)

        if is_tot:
            draw_cell(13, 15, cur_y, row_h, "合计", bg, bold=True)
            draw_cell(15, 16, cur_y, row_h, _fmt_pct(dr.composite_rate), bg, bold=True)
        elif idx in (1, 2, 3):
            rk_dr = result.ranked_districts[idx - 1]
            draw_cell(13, 14, cur_y, row_h, str(idx), bg, bold=True, text_color="#1B4F9C")
            draw_cell(14, 15, cur_y, row_h, rk_dr.unit, bg, bold=False)
            draw_cell(15, 16, cur_y, row_h, _fmt_pct(rk_dr.composite_rate), bg, bold=True, text_color="#1B4F9C")
        else:
            draw_cell(13, 14, cur_y, row_h, "", bg, bold=False)
            draw_cell(14, 15, cur_y, row_h, dr.unit, bg, bold=False)
            draw_cell(15, 16, cur_y, row_h, "", bg, bold=False)

        cur_y += row_h

    # 外边框加粗
    painter.setPen(QPen(QColor("#5B84B1"), 1.6))
    painter.drawRect(QRectF(pad_x, y, table_w, table_h))
    painter.end()

    img.save(output_path, "PNG")


def export_district_ranking_png(result: ReportResult, district_name: str, output_path: str) -> None:
    """导出指定片区（如城东片区 / 西郊片区 / 南湖片区）的《到站》分站完成率排名高清 PNG 图片。"""
    dist_dr = next((r for r in result.district_rows if r.unit == district_name), None)
    st_ranks = result.district_station_rankings.get(district_name, [])
    if dist_dr is None:
        return

    scale = 2
    pad_x = 34
    pad_y = 26

    col_widths = [
        58, 108, 160, 148,
        96, 158, 158, 88,
        96, 158, 158, 94, 88,
        62, 108, 100,
    ]
    table_w = sum(col_widths)
    img_w = table_w + pad_x * 2

    title_h = 52
    meta_h = 36
    rule_h = 28
    hdr1_h = 38
    hdr2_h = 62
    row_h = 36
    total_rows = 1 + len(st_ranks)
    table_h = hdr1_h + hdr2_h + row_h * total_rows
    img_h = pad_y * 2 + title_h + meta_h + rule_h + table_h + 12

    img = QImage(img_w * scale, img_h * scale, QImage.Format.Format_ARGB32)
    img.fill(QColor("#FFFFFF"))

    painter = QPainter(img)
    painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
    painter.setRenderHint(QPainter.RenderHint.TextAntialiasing, True)
    painter.scale(scale, scale)

    d = result.report_date
    y = pad_y

    f_title = QFont(FONT_NAME, 20)
    f_title.setBold(True)
    painter.setFont(f_title)
    painter.setPen(QColor("#111827"))
    painter.drawText(
        QRectF(pad_x, y, table_w, title_h),
        Qt.AlignmentFlag.AlignCenter,
        f"{d.year}年{d.month}月非油品基础品类销售进度表（{district_name}）",
    )
    y += title_h

    f_meta = QFont(FONT_NAME, 14.5)
    f_meta.setBold(True)
    painter.setFont(f_meta)
    painter.setPen(QColor("#0F172A"))
    painter.drawText(
        QRectF(pad_x, y, table_w * 0.45, meta_h),
        Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft,
        f"报表日期：{d.year}年{d.month}月1-{d.day}日",
    )
    f_prog = QFont(FONT_NAME, 12)
    f_prog.setBold(True)
    painter.setFont(f_prog)
    painter.setPen(QColor("#1B4F9C"))
    painter.drawText(
        QRectF(pad_x + table_w * 0.45, y, table_w * 0.55, meta_h),
        Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignRight,
        f"月时间进度：{result.month_progress * 100:.1f}%      单位：万元（吨油销售额：元）",
    )
    y += meta_h

    f_rule = QFont(FONT_NAME, 10)
    f_rule.setBold(True)
    painter.setFont(f_rule)
    painter.setPen(QColor("#374151"))
    painter.drawText(
        QRectF(pad_x, y, table_w, rule_h),
        Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft,
        "综合完成率＝基础品类完成率(130%封顶)×40%＋毛利完成率×50%＋累月营业额完成率(130%封顶)×10%",
    )
    y += rule_h + 4

    col_x = [pad_x]
    for w in col_widths:
        col_x.append(col_x[-1] + w)

    pen_grid = QPen(QColor("#8EA9DB"), 1.0)
    fill_hdr = QColor("#BDD7EE")
    fill_tot = QColor("#E8F1FA")
    fill_white = QColor("#FFFFFF")

    def draw_cell(c1: int, c2: int, top: float, height: float, text: str, bg: QColor, bold: bool = False, font_pt: float = 10.5, text_color: str = "#111827") -> None:
        rect = QRectF(col_x[c1], top, col_x[c2] - col_x[c1], height)
        painter.fillRect(rect, bg)
        painter.setPen(pen_grid)
        painter.drawRect(rect)
        f = QFont(FONT_NAME)
        f.setPointSizeF(font_pt)
        f.setBold(bold)
        painter.setFont(f)
        painter.setPen(QColor(text_color))
        painter.drawText(rect.adjusted(4, 2, -4, -2), Qt.AlignmentFlag.AlignCenter | Qt.TextFlag.TextWordWrap, text)

    h_both = hdr1_h + hdr2_h
    draw_cell(0, 1, y, h_both, "序号", fill_hdr, bold=True)
    draw_cell(1, 2, y, h_both, "单位", fill_hdr, bold=True)
    draw_cell(2, 3, y, h_both, "门零吨油销售额\n（剔除烟草、洗车含非非）元", fill_hdr, bold=True, font_pt=9.2)
    draw_cell(3, 4, y, h_both, "门零销售\n（剔除烟草、洗车含非非）", fill_hdr, bold=True, font_pt=9.2)
    draw_cell(4, 8, y, hdr1_h, "基础品类（权重40%）", fill_hdr, bold=True)
    draw_cell(8, 13, y, hdr1_h, "毛利（权重50%）", fill_hdr, bold=True)
    draw_cell(13, 16, y, hdr1_h, "综合排名", fill_hdr, bold=True)

    y2 = y + hdr1_h
    for ci, txt in [
        (4, "目标计划"), (5, "完成量\n（含非非互促赠券）"), (6, "完成量\n（剔除非非互促赠券）"), (7, "完成率"),
        (8, "目标计划"), (9, "完成量\n（含非非互促赠券）"), (10, "完成量\n（剔除非非互促赠券）"), (11, "完成率"), (12, "毛利率"),
        (13, "排名"), (14, "单位"), (15, "完成率"),
    ]:
        draw_cell(ci, ci + 1, y2, hdr2_h, txt, fill_hdr, bold=True, font_pt=9.2)

    cur_y = y + h_both
    # 合计行
    tot_vals = [
        "-", "合计", _fmt_num(dist_dr.ton_oil_sales), _fmt_num(dist_dr.retail_wan),
        _fmt_num(dist_dr.base_target_wan), _fmt_num(dist_dr.base_incl_wan), _fmt_num(dist_dr.base_excl_wan), _fmt_pct(dist_dr.base_rate),
        _fmt_num(dist_dr.profit_target_wan), _fmt_num(dist_dr.profit_incl_wan), _fmt_num(dist_dr.profit_excl_wan), _fmt_pct(dist_dr.profit_rate), _fmt_pct(dist_dr.gross_margin),
        "-", "合计", _fmt_pct(dist_dr.composite_rate),
    ]
    for ci, txt in enumerate(tot_vals):
        draw_cell(ci, ci + 1, cur_y, row_h, txt, fill_tot, bold=True)
    cur_y += row_h

    # 分站排名行
    for sr in st_ranks:
        vals = [
            str(sr.rank), sr.short_name, _fmt_num(sr.ton_oil_sales), _fmt_num(sr.retail_wan),
            _fmt_num(sr.base_target_wan), _fmt_num(sr.base_incl_wan), _fmt_num(sr.base_excl_wan), _fmt_pct(sr.base_rate),
            _fmt_num(sr.profit_target_wan), _fmt_num(sr.profit_incl_wan), _fmt_num(sr.profit_excl_wan), _fmt_pct(sr.profit_rate), _fmt_pct(sr.gross_margin),
            str(sr.rank), sr.short_name, _fmt_pct(sr.composite_rate),
        ]
        for ci, txt in enumerate(vals):
            is_top3 = sr.rank <= 3 and ci in (13, 15)
            draw_cell(ci, ci + 1, cur_y, row_h, txt, fill_white, bold=is_top3, text_color="#1B4F9C" if is_top3 else "#111827")
        cur_y += row_h

    painter.setPen(QPen(QColor("#5B84B1"), 1.6))
    painter.drawRect(QRectF(pad_x, y, table_w, table_h))
    painter.end()
    img.save(output_path, "PNG")


def export_target_completion_png(tc: TargetCompletionResult, output_path: str) -> None:
    """导出多周期《目标完成情况（片区汇总）》2× 高清 PNG 群发图片。"""
    scale = 2
    pad_x = 34
    pad_y = 26

    col_widths = [58, 120, 112, 112, 92, 102, 102, 112, 112, 92, 102, 102, 90]
    table_w = sum(col_widths)
    img_w = table_w + pad_x * 2

    title_h = 52
    meta_h = 36
    rule_h = 28
    hdr1_h = 36
    hdr2_h = 52
    row_h = 40
    table_h = hdr1_h + hdr2_h + row_h * len(tc.district_rows)
    img_h = pad_y * 2 + title_h + meta_h + rule_h + table_h + 12

    img = QImage(img_w * scale, img_h * scale, QImage.Format.Format_ARGB32)
    img.fill(QColor("#FFFFFF"))

    painter = QPainter(img)
    painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
    painter.setRenderHint(QPainter.RenderHint.TextAntialiasing, True)
    painter.scale(scale, scale)

    y = pad_y
    f_title = QFont(FONT_NAME, 20)
    f_title.setBold(True)
    painter.setFont(f_title)
    painter.setPen(QColor("#111827"))
    painter.drawText(
        QRectF(pad_x, y, table_w, title_h),
        Qt.AlignmentFlag.AlignCenter,
        f"非油品{tc.mode_title}",
    )
    y += title_h

    f_meta = QFont(FONT_NAME, 14)
    f_meta.setBold(True)
    painter.setFont(f_meta)
    painter.setPen(QColor("#0F172A"))
    painter.drawText(
        QRectF(pad_x, y, table_w * 0.60, meta_h),
        Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft,
        f"统计周期：{tc.period_label}",
    )
    f_prog = QFont(FONT_NAME, 12)
    f_prog.setBold(True)
    painter.setFont(f_prog)
    painter.setPen(QColor("#1B4F9C"))
    painter.drawText(
        QRectF(pad_x + table_w * 0.60, y, table_w * 0.40, meta_h),
        Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignRight,
        f"时间进度：{tc.time_progress * 100:.1f}%      单位：万元",
    )
    y += meta_h

    f_rule = QFont(FONT_NAME, 10)
    f_rule.setBold(True)
    painter.setFont(f_rule)
    painter.setPen(QColor("#374151"))
    live_note = f"（{tc.used_live_month}月已实时联动当前日报数据）" if tc.used_live_month else "（均取自月度历史台账）"
    painter.drawText(
        QRectF(pad_x, y, table_w, rule_h),
        Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft,
        f"口径：剔除非非互促赠券净额{live_note}   |   超欠额＝完成－目标；超欠进度＝完成率－时间进度",
    )
    y += rule_h + 4

    col_x = [pad_x]
    for w in col_widths:
        col_x.append(col_x[-1] + w)

    pen_grid = QPen(QColor("#8EA9DB"), 1.0)
    fill_hdr = QColor("#BDD7EE")
    fill_tot = QColor("#E8F1FA")
    fill_white = QColor("#FFFFFF")

    def draw_cell(c1: int, c2: int, top: float, height: float, text: str, bg: QColor, bold: bool = False, font_pt: float = 10.5, text_color: str = "#111827") -> None:
        rect = QRectF(col_x[c1], top, col_x[c2] - col_x[c1], height)
        painter.fillRect(rect, bg)
        painter.setPen(pen_grid)
        painter.drawRect(rect)
        f = QFont(FONT_NAME)
        f.setPointSizeF(font_pt)
        f.setBold(bold)
        painter.setFont(f)
        painter.setPen(QColor(text_color))
        painter.drawText(rect.adjusted(3, 2, -3, -2), Qt.AlignmentFlag.AlignCenter | Qt.TextFlag.TextWordWrap, text)

    h_both = hdr1_h + hdr2_h
    draw_cell(0, 1, y, h_both, "序号", fill_hdr, bold=True)
    draw_cell(1, 2, y, h_both, "单位", fill_hdr, bold=True)
    draw_cell(2, 7, y, hdr1_h, "基础品类完成情况", fill_hdr, bold=True)
    draw_cell(7, 13, y, hdr1_h, "毛利完成情况", fill_hdr, bold=True)

    y2 = y + hdr1_h
    sub_hdrs = [
        "目标计划\n(万元)", "实际完成\n(万元)", "完成率", "超欠额\n(万元)", "超欠进度",
        "目标计划\n(万元)", "实际完成\n(万元)", "完成率", "超欠额\n(万元)", "超欠进度", "毛利率",
    ]
    for ci, txt in enumerate(sub_hdrs, 2):
        draw_cell(ci, ci + 1, y2, hdr2_h, txt, fill_hdr, bold=True, font_pt=9.5)

    def _fmt_snum(v: Optional[float]) -> str:
        return "" if v is None else f"{v:+.1f}"

    def _fmt_spct(v: Optional[float]) -> str:
        return "" if v is None else f"{v * 100:+.1f}%"

    cur_y = y + h_both
    for r_obj in tc.district_rows:
        is_tot = (r_obj.row_type == "total")
        bg = fill_tot if is_tot else fill_white
        if is_tot:
            draw_cell(0, 2, cur_y, row_h, "合计", bg, bold=True)
        else:
            draw_cell(0, 1, cur_y, row_h, r_obj.seq_label, bg, bold=False)
            draw_cell(1, 2, cur_y, row_h, r_obj.unit, bg, bold=False)

        vals = [
            _fmt_num(r_obj.base_target_wan) if r_obj.base_target_wan > 0 else "",
            _fmt_num(r_obj.base_actual_wan),
            _fmt_pct(r_obj.base_rate),
            _fmt_snum(r_obj.base_diff_wan),
            _fmt_spct(r_obj.base_prog_diff),
            _fmt_num(r_obj.profit_target_wan) if r_obj.profit_target_wan > 0 else "",
            _fmt_num(r_obj.profit_actual_wan),
            _fmt_pct(r_obj.profit_rate),
            _fmt_snum(r_obj.profit_diff_wan),
            _fmt_spct(r_obj.profit_prog_diff),
            _fmt_pct(r_obj.gross_margin),
        ]
        for idx_v, txt in enumerate(vals):
            ci = 2 + idx_v
            is_neg = (not is_tot) and txt.startswith("-")
            draw_cell(ci, ci + 1, cur_y, row_h, txt, bg, bold=is_tot, text_color="#B91C1C" if is_neg else "#111827")
        cur_y += row_h

    painter.setPen(QPen(QColor("#5B84B1"), 1.6))
    painter.drawRect(QRectF(pad_x, y, table_w, table_h))
    painter.end()
    img.save(output_path, "PNG")
