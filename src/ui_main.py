"""
非油品日报助手 v4.0 — 极简商务白 × 丝滑微动效工作台（PySide6 / Qt6）
配色简洁大方（珍珠浅灰底 + 纯白卡片 + 商务深蓝单主色），后台多线程解析零卡顿，内置分县区到站排名（含130%封顶规则）。
"""

import calendar
import datetime
import os
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional

from PySide6.QtCore import QDate, QEasingCurve, QPropertyAnimation, Qt, QThread, QTimer, Signal
from PySide6.QtGui import QBrush, QColor, QFont, QIcon, QPixmap
from PySide6.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QCheckBox,
    QComboBox,
    QDateEdit,
    QDialog,
    QDoubleSpinBox,
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMessageBox,
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
    QTabWidget,
    QTextEdit,
    QVBoxLayout,
    QWidget,
)

from calculator import (
    ParsedSourceData,
    ReportResult,
    TargetCompletionResult,
    auto_discover_files,
    compute_report,
    compute_target_completion,
    generate_daily_briefing_text,
    infer_report_date_from_folder,
    parse_all_sources,
)
from default_data import DISTRICTS_ALL
from excel_exporter import export_report_excel, export_target_completion_excel
from image_exporter import export_district_ranking_png, export_report_png, export_target_completion_png
from storage import AppStorage
from ui_effects import (
    AnimatedDropZone,
    AnimatedKpiCard,
    AnimatedStackedWidget,
    FloatingToast,
    ShimmerButton,
    SlidingNavList,
    SpringBotAvatar,
    apply_soft_shadow,
)

FONT_FAMILY = "思源黑体"


def _resource_path(rel_path: str) -> str:
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        base = Path(sys._MEIPASS)
    else:
        base = Path(__file__).resolve().parent
    return str(base / rel_path)


CHECK_ICON_URL = _resource_path("assets/check_white.png").replace("\\", "/")
CHEVRON_DOWN_URL = _resource_path("assets/chevron_down.png").replace("\\", "/")
CHEVRON_DOWN_HOVER_URL = _resource_path("assets/chevron_down_hover.png").replace("\\", "/")
CHEVRON_UP_URL = _resource_path("assets/chevron_up.png").replace("\\", "/")
CHEVRON_UP_HOVER_URL = _resource_path("assets/chevron_up_hover.png").replace("\\", "/")

EXECUTIVE_LIGHT_QSS = f"""
* {{
    font-family: "{FONT_FAMILY}", "Microsoft YaHei", sans-serif;
    font-size: 13px;
    color: #18181B;
}}
QMainWindow, QDialog {{
    background-color: #FAFAFA;
}}
QWidget#MainArea {{
    background-color: #FAFAFA;
}}
QFrame#Sidebar {{
    background-color: #FFFFFF;
    border-right: 1px solid #E4E4E7;
}}
QLabel#BrandTitle {{
    color: #09090B;
    font-size: 15.5px;
    font-weight: bold;
}}
QLabel#BrandSub {{
    color: #71717A;
    font-size: 11.5px;
}}

/* Codex 极简纯白细描边卡片 */
QFrame.CleanCard {{
    background-color: #FFFFFF;
    border: 1px solid #E4E4E7;
    border-radius: 12px;
}}
QFrame.KpiCard {{
    background-color: #FFFFFF;
    border: 1px solid #E4E4E7;
    border-radius: 12px;
}}
QFrame.SubCard {{
    background-color: #FAFAFA;
    border: 1px solid #E4E4E7;
    border-radius: 10px;
}}

/* 顶部极简步骤胶囊（纯黑白灰） */
QLabel.StepActive {{
    background-color: #09090B;
    color: #FFFFFF;
    border-radius: 13px;
    padding: 4px 14px;
    font-size: 12px;
    font-weight: bold;
}}
QLabel.StepDone {{
    background-color: #F4F4F5;
    color: #18181B;
    border: 1px solid #D4D4D8;
    border-radius: 13px;
    padding: 4px 14px;
    font-size: 12px;
    font-weight: bold;
}}
QLabel.StepIdle {{
    background-color: #FFFFFF;
    color: #A1A1AA;
    border: 1px solid #E4E4E7;
    border-radius: 13px;
    padding: 4px 14px;
    font-size: 12px;
}}

/* 文件状态芯片（极克制点缀） */
QPushButton.FileChipOk {{
    background-color: #FFFFFF;
    color: #09090B;
    border: 1px solid #D4D4D8;
    border-radius: 14px;
    padding: 4px 12px;
    font-size: 12px;
    font-weight: 500;
}}
QPushButton.FileChipOk:hover {{
    background-color: #F4F4F5;
    border-color: #18181B;
}}
QPushButton.FileChipWarn {{
    background-color: #FFFBEB;
    color: #B45309;
    border: 1px solid #FDE68A;
    border-radius: 14px;
    padding: 4px 12px;
    font-size: 12px;
    font-weight: 500;
}}
QPushButton.FileChipWarn:hover {{
    background-color: #FEF3C7;
}}
QPushButton.FileChipOpt {{
    background-color: #FAFAFA;
    color: #71717A;
    border: 1px solid #E4E4E7;
    border-radius: 14px;
    padding: 4px 12px;
    font-size: 12px;
}}
QPushButton.FileChipOpt:hover {{
    background-color: #F4F4F5;
    border-color: #A1A1AA;
    color: #18181B;
}}

/* Codex 黑曜石单色按钮体系 */
QPushButton {{
    background-color: #FFFFFF;
    border: 1px solid #D4D4D8;
    border-radius: 8px;
    padding: 7px 15px;
    color: #18181B;
    font-weight: 500;
    outline: none;
}}
QPushButton:hover {{
    background-color: #F4F4F5;
    border-color: #A1A1AA;
    color: #09090B;
}}
QPushButton:pressed {{
    background-color: #E4E4E7;
}}
QPushButton:disabled {{
    background-color: #F4F4F5;
    border-color: #E4E4E7;
    color: #A1A1AA;
}}
QPushButton#HeroBtn {{
    background-color: #09090B;
    border: none;
    border-radius: 9px;
    color: #FFFFFF;
    font-size: 13.5px;
    font-weight: bold;
    padding: 9px 22px;
}}
QPushButton#HeroBtn:hover {{
    background-color: #27272A;
}}
QPushButton#HeroBtn:pressed {{
    background-color: #3F3F46;
}}
QPushButton#HeroBtn:disabled {{
    background-color: #D4D4D8;
    color: #FFFFFF;
}}
QPushButton#PrimaryBtn {{
    background-color: #09090B;
    border: none;
    border-radius: 8px;
    color: #FFFFFF;
    font-weight: bold;
    padding: 7px 16px;
}}
QPushButton#PrimaryBtn:hover {{
    background-color: #27272A;
}}
QPushButton#DangerBtn {{
    background-color: #FFFFFF;
    border: 1px solid #FECACA;
    color: #DC2626;
    border-radius: 8px;
}}
QPushButton#DangerBtn:hover {{
    background-color: #FEF2F2;
    border-color: #FCA5A5;
}}
QPushButton.DistSegBtn {{
    background-color: #FFFFFF;
    border: 1px solid #E4E4E7;
    border-radius: 15px;
    padding: 5px 15px;
    color: #52525B;
    font-size: 12.5px;
    font-weight: 500;
}}
QPushButton.DistSegBtn:hover {{
    background-color: #F4F4F5;
    border-color: #A1A1AA;
    color: #09090B;
}}
QPushButton.DistSegBtnActive {{
    background-color: #09090B;
    border: 1px solid #09090B;
    border-radius: 15px;
    padding: 5px 15px;
    color: #FFFFFF;
    font-size: 12.5px;
    font-weight: bold;
}}
QPushButton.MonthChip {{
    background-color: #FFFFFF;
    border: 1px solid #E4E4E7;
    border-radius: 13px;
    padding: 3px 10px;
    color: #52525B;
    font-size: 12px;
    font-weight: 500;
}}
QPushButton.MonthChip:hover {{
    background-color: #F4F4F5;
    border-color: #A1A1AA;
    color: #09090B;
}}
QPushButton.MonthChipActive {{
    background-color: #09090B;
    border: 1px solid #09090B;
    border-radius: 13px;
    padding: 3px 10px;
    color: #FFFFFF;
    font-size: 12px;
    font-weight: bold;
}}

/* 输入框与下拉框（Codex 极简无棱角细线箭头） */
QLineEdit, QComboBox, QDateEdit, QDoubleSpinBox {{
    background-color: #FFFFFF;
    border: 1px solid #D4D4D8;
    border-radius: 8px;
    padding: 5px 10px;
    color: #09090B;
    min-height: 22px;
    outline: none;
}}
QLineEdit:hover, QComboBox:hover, QDateEdit:hover, QDoubleSpinBox:hover {{
    border-color: #A1A1AA;
}}
QLineEdit:focus, QComboBox:focus, QDateEdit:focus, QDoubleSpinBox:focus {{
    border: 1.5px solid #09090B;
}}
QComboBox::drop-down, QDateEdit::drop-down {{
    subcontrol-origin: border;
    subcontrol-position: top right;
    width: 28px;
    border: none;
    background: transparent;
    border-top-right-radius: 8px;
    border-bottom-right-radius: 8px;
}}
QComboBox::drop-down:hover, QDateEdit::drop-down:hover {{
    background-color: #F4F4F5;
}}
QComboBox::down-arrow, QDateEdit::down-arrow {{
    image: url({CHEVRON_DOWN_URL});
    width: 12px;
    height: 12px;
}}
QComboBox::down-arrow:hover, QDateEdit::down-arrow:hover,
QComboBox::down-arrow:on, QDateEdit::down-arrow:on {{
    image: url({CHEVRON_DOWN_HOVER_URL});
}}
QDoubleSpinBox::up-button {{
    subcontrol-origin: border;
    subcontrol-position: top right;
    width: 24px;
    border: none;
    background: transparent;
    border-top-right-radius: 8px;
}}
QDoubleSpinBox::down-button {{
    subcontrol-origin: border;
    subcontrol-position: bottom right;
    width: 24px;
    border: none;
    background: transparent;
    border-bottom-right-radius: 8px;
}}
QDoubleSpinBox::up-button:hover, QDoubleSpinBox::down-button:hover {{
    background-color: #F4F4F5;
}}
QDoubleSpinBox::up-arrow {{
    image: url({CHEVRON_UP_URL});
    width: 10px;
    height: 10px;
}}
QDoubleSpinBox::up-arrow:hover {{
    image: url({CHEVRON_UP_HOVER_URL});
}}
QDoubleSpinBox::down-arrow {{
    image: url({CHEVRON_DOWN_URL});
    width: 10px;
    height: 10px;
}}
QDoubleSpinBox::down-arrow:hover {{
    image: url({CHEVRON_DOWN_HOVER_URL});
}}
QComboBox QAbstractItemView {{
    background-color: #FFFFFF;
    color: #09090B;
    border: 1px solid #D4D4D8;
    border-radius: 8px;
    padding: 4px;
    outline: none;
    selection-background-color: #F4F4F5;
    selection-color: #09090B;
}}
QCalendarWidget QWidget {{
    background-color: #FFFFFF;
    color: #09090B;
}}
QCalendarWidget QWidget#qt_calendar_navigationbar {{
    background-color: #FAFAFA;
    border-bottom: 1px solid #E4E4E7;
    padding: 4px;
}}
QCalendarWidget QToolButton {{
    color: #09090B;
    background-color: transparent;
    border: none;
    border-radius: 6px;
    padding: 4px 8px;
    font-weight: bold;
}}
QCalendarWidget QToolButton:hover {{
    background-color: #F4F4F5;
}}
QCalendarWidget QAbstractItemView:enabled {{
    background-color: #FFFFFF;
    color: #18181B;
    selection-background-color: #09090B;
    selection-color: #FFFFFF;
    outline: none;
}}
QCheckBox {{
    spacing: 8px;
    color: #27272A;
}}
QCheckBox::indicator {{
    width: 16px;
    height: 16px;
    border-radius: 4px;
    border: 1.5px solid #A1A1AA;
    background-color: #FFFFFF;
}}
QCheckBox::indicator:checked {{
    background-color: #09090B;
    border-color: #09090B;
    image: url({CHECK_ICON_URL});
}}

/* 简洁现代数据表 */
QTableWidget {{
    background-color: #FFFFFF;
    alternate-background-color: #FAFAFA;
    border: 1px solid #E4E4E7;
    border-radius: 8px;
    gridline-color: #F0F0F2;
    color: #18181B;
    selection-background-color: #F4F4F5;
    selection-color: #09090B;
}}
QTableWidget QHeaderView::section {{
    background-color: #F4F4F5;
    color: #27272A;
    font-weight: bold;
    padding: 7px 6px;
    border: 1px solid #E4E4E7;
}}
QTableCornerButton::section {{
    background-color: #F4F4F5;
    border: 1px solid #E4E4E7;
}}

/* 《每日通报》标准成表预览（忠实还原导出Excel色系） */
QTableWidget#PaperTable {{
    background-color: #FFFFFF;
    border: 1px solid #9DB6D8;
    border-radius: 6px;
    gridline-color: #C9D8EC;
    color: #09090B;
    selection-background-color: #F4F4F5;
    selection-color: #09090B;
}}
QTableWidget#PaperTable QHeaderView::section {{
    background-color: #BDD7EE;
    color: #09090B;
    font-size: 11.5px;
    font-weight: bold;
    padding: 5px 2px;
    border: 1px solid #9DB6D8;
}}

/* Codex 极简 Tab 栏 */
QTabWidget::pane {{
    border: 1px solid #E4E4E7;
    border-radius: 12px;
    background-color: #FFFFFF;
}}
QTabBar::tab {{
    background-color: transparent;
    color: #71717A;
    padding: 8px 18px;
    border-top-left-radius: 8px;
    border-top-right-radius: 8px;
    margin-right: 4px;
    font-weight: 500;
}}
QTabBar::tab:hover {{
    color: #09090B;
    background-color: #F4F4F5;
}}
QTabBar::tab:selected {{
    background-color: #FFFFFF;
    color: #09090B;
    font-weight: bold;
    border: 1px solid #E4E4E7;
    border-bottom: none;
}}
QTextEdit {{
    background-color: #FAFAFA;
    border: 1px solid #E4E4E7;
    border-radius: 8px;
    color: #18181B;
    padding: 10px;
}}
QScrollBar:vertical {{
    background: transparent;
    width: 7px;
}}
QScrollBar::handle:vertical {{
    background: #D4D4D8;
    border-radius: 3.5px;
    min-height: 24px;
}}
QScrollBar::handle:vertical:hover {{
    background: #A1A1AA;
}}
QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {{
    height: 0px;
}}
"""


def _fmt_num(val: Optional[float], dec: int = 1) -> str:
    return "" if val is None else f"{val:.{dec}f}"


def _fmt_pct(val: Optional[float]) -> str:
    return "" if val is None else f"{val * 100:.1f}%"


def _make_item(
    text: str,
    align=Qt.AlignmentFlag.AlignCenter,
    bold: bool = False,
    bg: Optional[str] = None,
    fg: Optional[str] = None,
) -> QTableWidgetItem:
    item = QTableWidgetItem(text)
    item.setTextAlignment(align)
    if bold:
        f = QFont(FONT_FAMILY, 10)
        f.setBold(True)
        item.setFont(f)
    if bg:
        item.setBackground(QBrush(QColor(bg)))
    if fg:
        item.setForeground(QBrush(QColor(fg)))
    return item


class SimpleAdjustBar(QFrame):
    """极简一行式手动调整录入条（县区 → 站点二级下拉菜单）。"""

    adjustment_added = Signal()

    FIELD_OPTIONS = [
        ("销售+毛利同步", "sales_and_profit"),
        ("仅销售额", "sales"),
        ("仅毛利", "profit"),
        ("仅零售销售", "retail"),
    ]

    def __init__(self, storage: AppStorage, parent=None):
        super().__init__(parent)
        self.storage = storage
        self.setProperty("class", "SubCard")
        self._build_ui()
        self.refresh_stations()

    def _build_ui(self) -> None:
        outer = QVBoxLayout(self)
        outer.setContentsMargins(14, 12, 14, 12)
        outer.setSpacing(8)

        row1 = QHBoxLayout()
        row1.setSpacing(8)

        self.cmb_dist = QComboBox()
        self.cmb_dist.setMinimumWidth(108)
        self.cmb_dist.currentTextChanged.connect(self._on_dist_changed)
        row1.addWidget(self.cmb_dist)

        self.cmb_station = QComboBox()
        self.cmb_station.setMinimumWidth(210)
        row1.addWidget(self.cmb_station, 1)

        self.cmb_field = QComboBox()
        for label, code in self.FIELD_OPTIONS:
            self.cmb_field.addItem(label, code)
        self.cmb_field.setMinimumWidth(136)
        row1.addWidget(self.cmb_field)

        self.cmb_dir = QComboBox()
        self.cmb_dir.addItem("+ 调增", "add")
        self.cmb_dir.addItem("- 调减", "sub")
        self.cmb_dir.setFixedWidth(98)
        row1.addWidget(self.cmb_dir)

        self.sp_amt = QDoubleSpinBox()
        self.sp_amt.setRange(0.0, 99999999.0)
        self.sp_amt.setDecimals(2)
        self.sp_amt.setSingleStep(100.0)
        self.sp_amt.setSuffix(" 元")
        self.sp_amt.setFixedWidth(126)
        row1.addWidget(self.sp_amt)

        btn_add = ShimmerButton("+ 添加")
        btn_add.setObjectName("PrimaryBtn")
        btn_add.setFixedWidth(76)
        btn_add.clicked.connect(self._on_add)
        row1.addWidget(btn_add)

        outer.addLayout(row1)

        self.ed_remark = QLineEdit()
        self.ed_remark.setPlaceholderText("备注（可选，如：团购补录 / 退货冲红）")
        outer.addWidget(self.ed_remark)

    def refresh_stations(self) -> None:
        cur_d = self.cmb_dist.currentText()
        self.cmb_dist.blockSignals(True)
        self.cmb_dist.clear()
        grouped = self.storage.get_districts_with_stations()
        for d in grouped.keys():
            self.cmb_dist.addItem(d)
        if cur_d in grouped:
            self.cmb_dist.setCurrentText(cur_d)
        self.cmb_dist.blockSignals(False)
        self._on_dist_changed(self.cmb_dist.currentText())

    def _on_dist_changed(self, district: str) -> None:
        grouped = self.storage.get_districts_with_stations()
        self.cmb_station.clear()
        for s in grouped.get(district, []):
            self.cmb_station.addItem(s)

    def _on_add(self) -> None:
        st_name = self.cmb_station.currentText().strip()
        amt = self.sp_amt.value()
        if not st_name or amt <= 0:
            QMessageBox.information(self, "提示", "请选择站点并输入大于 0 的调整金额。")
            return
        self.storage.apply_station_delta(
            station_name=st_name,
            target_field=self.cmb_field.currentData(),
            direction=self.cmb_dir.currentData(),
            amount=amt,
            remark=self.ed_remark.text(),
        )
        self.sp_amt.setValue(0.0)
        self.ed_remark.clear()
        self.adjustment_added.emit()


def _summarize_adj_item(item: Dict[str, Any]) -> str:
    parts = []
    s_net = float(item.get("sales_add", 0)) - float(item.get("sales_sub", 0))
    p_net = float(item.get("profit_add", 0)) - float(item.get("profit_sub", 0))
    r_net = float(item.get("retail_add", 0)) - float(item.get("retail_sub", 0))
    if abs(s_net) > 1e-6:
        parts.append(f"销售 {s_net:+.1f}")
    if abs(p_net) > 1e-6:
        parts.append(f"毛利 {p_net:+.1f}")
    if abs(r_net) > 1e-6:
        parts.append(f"零售 {r_net:+.1f}")
    txt = " · ".join(parts) if parts else "0"
    rem = str(item.get("remark", "")).strip()
    if rem:
        txt += f"（{rem}）"
    return txt


class ConfirmExportDialog(QDialog):
    """
    简洁清爽的「输出前确认」弹窗：
    - 默认仅占很小面积，重点突出核心指标摘要与「无需调整，立即导出」主按钮
    - 点击「添加/修改手动调整」以丝滑手风琴动效（240ms OutCubic）展开单行录入条
    """

    def __init__(self, storage: AppStorage, get_result_fn, on_changed_fn, parent=None):
        super().__init__(parent)
        self.storage = storage
        self.get_result_fn = get_result_fn
        self.on_changed_fn = on_changed_fn
        self.should_export = False
        self.export_png_also = True
        self._expanded = False

        self.setWindowTitle("导出前确认")
        self.setMinimumWidth(780)
        self._build_ui()
        self._refresh_summary()

    def _build_ui(self) -> None:
        lay = QVBoxLayout(self)
        lay.setContentsMargins(24, 22, 24, 22)
        lay.setSpacing(14)

        hdr = QHBoxLayout()
        lbl_t = QLabel("数据已就绪，导出前是否需要手动调整？")
        lbl_t.setStyleSheet("font-size: 16.5px; font-weight: bold; color: #0F172A;")
        hdr.addWidget(lbl_t)
        hdr.addStretch()
        m = self.storage.data.get("active_adjustment_month", "")
        lbl_m = QLabel(f"归属月份：{m} · 跨月自动清零")
        lbl_m.setStyleSheet(
            "color: #18181B; background-color: #F4F4F5; border: 1px solid #E4E4E7; border-radius: 10px;"
            "padding: 3px 10px; font-size: 11.5px; font-weight: bold;"
        )
        hdr.addWidget(lbl_m)
        lay.addLayout(hdr)

        # 一行核心指标摘要卡
        summary_card = QFrame()
        summary_card.setProperty("class", "CleanCard")
        sc_lay = QHBoxLayout(summary_card)
        sc_lay.setContentsMargins(16, 12, 16, 12)
        self.lbl_summary = QLabel()
        self.lbl_summary.setStyleSheet("font-size: 13px; color: #334155;")
        self.lbl_summary.setWordWrap(True)
        sc_lay.addWidget(self.lbl_summary)
        lay.addWidget(summary_card)

        # 本月已生效调整区
        adj_box = QFrame()
        adj_box.setProperty("class", "CleanCard")
        alb = QVBoxLayout(adj_box)
        alb.setContentsMargins(16, 12, 16, 12)
        alb.setSpacing(8)

        top_r = QHBoxLayout()
        self.lbl_adj_title = QLabel("本月已生效手动调整：0 站")
        self.lbl_adj_title.setStyleSheet("font-size: 13px; font-weight: bold; color: #334155;")
        top_r.addWidget(self.lbl_adj_title)
        top_r.addStretch()
        self.btn_toggle = QPushButton("＋ 添加 / 修改手动调整")
        self.btn_toggle.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_toggle.clicked.connect(self._toggle_adjust_panel)
        top_r.addWidget(self.btn_toggle)
        alb.addLayout(top_r)

        self.tbl_compact = QTableWidget()
        self.tbl_compact.setColumnCount(3)
        self.tbl_compact.setHorizontalHeaderLabels(["站点", "本月累计手动调整（元）", "操作"])
        self.tbl_compact.verticalHeader().setVisible(False)
        self.tbl_compact.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.tbl_compact.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        self.tbl_compact.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch)
        self.tbl_compact.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeMode.Fixed)
        self.tbl_compact.setColumnWidth(2, 68)
        self.tbl_compact.setMaximumHeight(128)
        alb.addWidget(self.tbl_compact)

        # 丝滑手风琴展开容器
        self.adjust_bar = SimpleAdjustBar(self.storage, parent=self)
        self.adjust_bar.adjustment_added.connect(self._on_adj_changed)
        self.adjust_bar.setMaximumHeight(0)
        alb.addWidget(self.adjust_bar)
        lay.addWidget(adj_box)

        self._acc_anim = QPropertyAnimation(self.adjust_bar, b"maximumHeight", self)
        self._acc_anim.setDuration(240)
        self._acc_anim.setEasingCurve(QEasingCurve.Type.OutCubic)
        self._acc_anim.finished.connect(self.adjustSize)

        # 底部操作条
        bottom = QHBoxLayout()
        self.chk_png = QCheckBox("同时导出高清群发图片 (.png)")
        self.chk_png.setChecked(True)
        bottom.addWidget(self.chk_png)
        bottom.addStretch()

        btn_cancel = QPushButton("暂不导出")
        btn_cancel.clicked.connect(self.reject)
        bottom.addWidget(btn_cancel)

        self.btn_export = ShimmerButton("无需调整，立即导出日报")
        self.btn_export.setObjectName("HeroBtn")
        self.btn_export.setMinimumHeight(38)
        self.btn_export.clicked.connect(self._do_export)
        bottom.addWidget(self.btn_export)
        lay.addLayout(bottom)

    def _toggle_adjust_panel(self) -> None:
        self._expanded = not self._expanded
        self.btn_toggle.setText("收起录入栏" if self._expanded else "＋ 添加 / 修改手动调整")
        target_h = 104 if self._expanded else 0
        self._acc_anim.stop()
        self._acc_anim.setStartValue(self.adjust_bar.maximumHeight())
        self._acc_anim.setEndValue(target_h)
        self._acc_anim.start()

    def _on_adj_changed(self) -> None:
        if self.on_changed_fn:
            self.on_changed_fn()
        self._refresh_summary()

    def _on_remove_station(self, st_name: str) -> None:
        self.storage.delete_station_adjustment(st_name)
        self._on_adj_changed()

    def _refresh_summary(self) -> None:
        res: Optional[ReportResult] = self.get_result_fn()
        if res:
            tot = res.district_rows[0]
            top1 = res.ranked_districts[0] if res.ranked_districts else None
            d = res.report_date
            top_txt = f"{top1.unit} ({_fmt_pct(top1.composite_rate)})" if top1 else "—"
            self.lbl_summary.setText(
                f"<b>{d.year}年{d.month}月1-{d.day}日</b>（进度 {res.month_progress*100:.1f}%） · "
                f"基础品类 <b style='color:#09090B'>{tot.base_excl_wan:.1f}万</b>（{_fmt_pct(tot.base_rate)}） · "
                f"券后毛利 <b style='color:#09090B'>{tot.profit_excl_wan:.1f}万</b>（{_fmt_pct(tot.profit_rate)}） · "
                f"综合第一 <b style='color:#09090B'>{top_txt}</b>"
            )

        adjs = self.storage.get_manual_adjustments()
        cnt = len(adjs)
        self.lbl_adj_title.setText(f"本月已生效手动调整：{cnt} 站" + ("（如需调整请点击右侧按钮）" if cnt == 0 else ""))
        self.btn_export.setText("确认调整并立即导出" if cnt > 0 else "无需调整，立即导出日报")

        self.tbl_compact.setVisible(cnt > 0)
        self.tbl_compact.setRowCount(cnt)
        for r, (st_name, item) in enumerate(adjs.items()):
            self.tbl_compact.setRowHeight(r, 32)
            self.tbl_compact.setItem(r, 0, _make_item(st_name, align=Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter))
            self.tbl_compact.setItem(r, 1, _make_item(_summarize_adj_item(item), align=Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter, fg="#09090B"))
            btn_del = QPushButton("移除")
            btn_del.setObjectName("DangerBtn")
            btn_del.setStyleSheet("padding: 2px 8px; font-size: 11.5px;")
            btn_del.clicked.connect(lambda checked=False, s=st_name: self._on_remove_station(s))
            self.tbl_compact.setCellWidget(r, 2, btn_del)
        self.adjustSize()

    def _do_export(self) -> None:
        self.should_export = True
        self.export_png_also = self.chk_png.isChecked()
        self.accept()


class ExportSuccessDialog(QDialog):
    """简洁大气的导出成功对话框（附带文字通报快捷复制区）。"""

    def __init__(self, xlsx_path: str, png_path: Optional[str], briefing_text: str = "", parent=None):
        super().__init__(parent)
        self.setWindowTitle("导出完成")
        self.setFixedWidth(560)

        lay = QVBoxLayout(self)
        lay.setContentsMargins(24, 22, 24, 22)
        lay.setSpacing(14)

        top = QHBoxLayout()
        badge = QLabel("✓")
        badge.setFixedSize(42, 42)
        badge.setAlignment(Qt.AlignmentFlag.AlignCenter)
        badge.setStyleSheet(
            "background-color: #ECFDF5; color: #059669; border: 1px solid #A7F3D0;"
            "border-radius: 21px; font-size: 20px; font-weight: bold;"
        )
        top.addWidget(badge)
        tbox = QVBoxLayout()
        t1 = QLabel("每日通报已生成完毕")
        t1.setStyleSheet("font-size: 16px; font-weight: bold; color: #0F172A;")
        t2 = QLabel("含《每日通报》《到站（城东片区）》《到站（西郊、南湖）》及附表，已双写实时公式与精确缓存值")
        t2.setStyleSheet("font-size: 12px; color: #64748B;")
        t2.setWordWrap(True)
        tbox.addWidget(t1)
        tbox.addWidget(t2)
        top.addLayout(tbox, 1)
        lay.addLayout(top)

        info = QFrame()
        info.setProperty("class", "CleanCard")
        il = QVBoxLayout(info)
        il.setContentsMargins(14, 12, 14, 12)
        il.setSpacing(5)
        lbl_x = QLabel(f"Excel 日报：{os.path.basename(xlsx_path)}")
        lbl_x.setStyleSheet("color: #0F172A; font-weight: bold;")
        il.addWidget(lbl_x)
        if png_path:
            lbl_p = QLabel(f"高清群发图：{os.path.basename(png_path)}")
            lbl_p.setStyleSheet("color: #27272A; font-weight: bold;")
            il.addWidget(lbl_p)
        lbl_dir = QLabel(f"保存路径：{os.path.dirname(xlsx_path)}")
        lbl_dir.setStyleSheet("color: #64748B; font-size: 11.5px;")
        lbl_dir.setWordWrap(True)
        il.addWidget(lbl_dir)
        lay.addWidget(info)

        if briefing_text:
            bcard = QFrame()
            bcard.setProperty("class", "CleanCard")
            bl = QVBoxLayout(bcard)
            bl.setContentsMargins(14, 10, 14, 10)
            bl.setSpacing(6)
            bh = QHBoxLayout()
            lbl_bt = QLabel("文字通报（可直接补充工作要求后一键复制群发）")
            lbl_bt.setStyleSheet("color: #334155; font-size: 12px; font-weight: bold;")
            bh.addWidget(lbl_bt)
            bh.addStretch()
            self.btn_copy_brief = QPushButton("复制文字通报")
            self.btn_copy_brief.setCursor(Qt.CursorShape.PointingHandCursor)
            self.btn_copy_brief.setStyleSheet("padding: 3px 12px; font-size: 12px;")
            self.btn_copy_brief.clicked.connect(self._on_copy_briefing)
            bh.addWidget(self.btn_copy_brief)
            bl.addLayout(bh)

            self.txt_export_brief = QTextEdit()
            self.txt_export_brief.setPlainText(briefing_text)
            self.txt_export_brief.setFixedHeight(156)
            self.txt_export_brief.setStyleSheet(
                "background-color: #FFFFFF; border: 1px solid #E2E8F0; border-radius: 6px;"
                "color: #0F172A; font-size: 12.5px; padding: 8px;"
            )
            bl.addWidget(self.txt_export_brief)
            lay.addWidget(bcard)

        btns = QHBoxLayout()
        btn_dir = QPushButton("打开目录")
        btn_dir.clicked.connect(lambda: os.startfile(os.path.dirname(xlsx_path)))
        btns.addWidget(btn_dir)

        if png_path:
            btn_png = QPushButton("查看图片")
            btn_png.clicked.connect(lambda: os.startfile(png_path))
            btns.addWidget(btn_png)

        btn_xls = ShimmerButton("打开 Excel")
        btn_xls.setObjectName("PrimaryBtn")
        btn_xls.clicked.connect(lambda: os.startfile(xlsx_path))
        btns.addWidget(btn_xls)

        btn_ok = QPushButton("完成")
        btn_ok.clicked.connect(self.accept)
        btns.addWidget(btn_ok)
        lay.addLayout(btns)

    def _on_copy_briefing(self) -> None:
        if hasattr(self, "txt_export_brief"):
            QApplication.clipboard().setText(self.txt_export_brief.toPlainText())
            self.btn_copy_brief.setText("✓ 已复制")
            QTimer.singleShot(1800, lambda: self.btn_copy_brief.setText("复制文字通报"))


class ParseWorker(QThread):
    """后台工作线程：负责扫描目录、推断日期、解析全部 Excel 数据源，实时回传进度，避免界面卡死。"""

    progress = Signal(int, str)
    finished_ok = Signal(dict, object, object, object, str, int)
    failed = Signal(str)

    def __init__(
        self,
        folder: Optional[str],
        files: Dict[str, str],
        stations: List[Dict[str, Any]],
        cached_coupon_rules: Dict[str, Any],
        parent=None,
    ):
        super().__init__(parent)
        self.folder = folder
        self.files = dict(files)
        self.stations = stations
        self.cached_coupon_rules = cached_coupon_rules

    def run(self) -> None:
        try:
            inferred = None
            if self.folder:
                self.progress.emit(6, "正在扫描文件夹并识别数据源...")
                found = auto_discover_files(self.folder)
                hit_cnt = sum(1 for v in found.values() if v)
                inferred = infer_report_date_from_folder(self.folder, found)
                if hit_cnt == 0 or not (found.get("dangqi_quan") and found.get("dangqi_ling")):
                    self.finished_ok.emit(found, inferred, None, None, self.folder, hit_cnt)
                    return
                files_to_parse = found
            else:
                files_to_parse = dict(self.files)
                hit_cnt = sum(1 for v in files_to_parse.values() if v)

            parsed, new_rules = parse_all_sources(
                files=files_to_parse,
                stations=self.stations,
                cached_coupon_rules=self.cached_coupon_rules,
                progress_cb=lambda pct, msg: self.progress.emit(pct, msg),
            )
            self.progress.emit(98, "正在核算全公司及分县区到站完成率排名...")
            self.finished_ok.emit(files_to_parse, inferred, parsed, new_rules, self.folder or "", hit_cnt)
        except Exception as exc:
            self.failed.emit(str(exc))


class MainWindow(QMainWindow):
    FILE_SPECS = [
        ("dangqi_quan", "当期全", True),
        ("dangqi_ling", "当期零", True),
        ("yangcheka", "养车卡", False),
        ("dianzi_quan", "电子券", False),
        ("sheng_jianbiao", "券匹配表", False),
        ("crm", "CRM券", False),
    ]

    def __init__(self):
        super().__init__()
        self.storage = AppStorage()
        self.files: Dict[str, str] = {k: "" for k, _, _ in self.FILE_SPECS}
        self.file_chips: Dict[str, QPushButton] = {}
        self.daozhan_btns: Dict[str, QPushButton] = {}
        self._active_daozhan_district: str = "城东片区"
        self.parsed_data: Optional[ParsedSourceData] = None
        self.current_result: Optional[ReportResult] = None
        self.current_tc_result: Optional[TargetCompletionResult] = None
        self._tc_mode: str = "ytd"
        self._tc_custom_months: set = {1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12}
        self._tc_mode_btns: Dict[str, QPushButton] = {}
        self._tc_month_btns: Dict[int, QPushButton] = {}
        self._worker: Optional[ParseWorker] = None
        self._load_ctx: Dict[str, Any] = {"silent": False, "animate": True}

        self.setWindowTitle("非油品日报助手")
        icon_p = _resource_path("assets/app_icon.png")
        if os.path.exists(icon_p):
            self.setWindowIcon(QIcon(icon_p))
        self.resize(1340, 840)
        self.setMinimumSize(1120, 700)
        self.setStyleSheet(EXECUTIVE_LIGHT_QSS)

        self._build_ui()
        self.toast = FloatingToast(self)
        self._load_monthly_config_to_ui()
        self._load_stations_to_ui()
        self._refresh_adjust_page()
        self._update_date_badge()
        self._refresh_target_completion_page(animate=False)

        # 若上次目录存在，待窗口渲染后异步加载恢复（零启动卡顿，展示进度条）
        last_folder = self.storage.data.get("last_folder", "")
        if last_folder and os.path.isdir(last_folder):
            QTimer.singleShot(
                120,
                lambda f=last_folder: self._load_folder_and_compute(f, silent=True, animate=True),
            )

    def closeEvent(self, event) -> None:
        if self._worker is not None and self._worker.isRunning():
            self._worker.wait(3000)
        super().closeEvent(event)

    def _build_ui(self) -> None:
        root = QWidget()
        root.setObjectName("MainArea")
        self.setCentralWidget(root)
        main_lay = QHBoxLayout(root)
        main_lay.setContentsMargins(0, 0, 0, 0)
        main_lay.setSpacing(0)

        # ---- 左侧洁净商务白导航栏（带滑动指示胶囊） ----
        sidebar = QFrame()
        sidebar.setObjectName("Sidebar")
        sidebar.setFixedWidth(218)
        sb = QVBoxLayout(sidebar)
        sb.setContentsMargins(0, 22, 0, 18)
        sb.setSpacing(12)

        brand = QWidget()
        bl = QHBoxLayout(brand)
        bl.setContentsMargins(18, 0, 14, 10)
        bl.setSpacing(11)
        self.sidebar_bot = SpringBotAvatar(size_px=40, pointer_follow=True, interactive=True, dark_body=True, parent=brand)
        self.sidebar_bot.setToolTip("点我互动 · 弹簧物理驱动状态角色")
        bl.addWidget(self.sidebar_bot)
        bt = QVBoxLayout()
        bt.setSpacing(1)
        lt = QLabel("非油品日报助手")
        lt.setObjectName("BrandTitle")
        ls = QLabel("零售非油 · 每日通报")
        ls.setObjectName("BrandSub")
        bt.addWidget(lt)
        bt.addWidget(ls)
        bl.addLayout(bt)
        sb.addWidget(brand)

        self.nav_list = SlidingNavList([
            ("◉", "日报工作台"),
            ("◎", "目标完成导出"),
            ("✎", "当月手动调整"),
            ("⚙", "月初参数与字典"),
        ])
        self.nav_list.current_changed.connect(self._on_nav_changed)
        sb.addWidget(self.nav_list, 1)

        # 底部精简状态卡
        foot_wrap = QWidget()
        fwl = QVBoxLayout(foot_wrap)
        fwl.setContentsMargins(14, 0, 14, 0)
        foot_card = QFrame()
        foot_card.setObjectName("FootCard")
        foot_card.setStyleSheet(
            "QFrame#FootCard { background-color: #FAFAFA; border: 1px solid #E4E4E7; border-radius: 10px; }"
        )
        fl = QVBoxLayout(foot_card)
        fl.setContentsMargins(12, 10, 12, 10)
        fl.setSpacing(3)
        self.lbl_side_month = QLabel("归属月份：2026-12")
        self.lbl_side_month.setStyleSheet("color: #0F172A; font-size: 12px; font-weight: bold; background: transparent;")
        self.lbl_side_adj = QLabel("当月手动调整：0 站")
        self.lbl_side_adj.setStyleSheet("color: #64748B; font-size: 11.5px; background: transparent;")
        fl.addWidget(self.lbl_side_month)
        fl.addWidget(self.lbl_side_adj)
        fwl.addWidget(foot_card)
        sb.addWidget(foot_wrap)

        main_lay.addWidget(sidebar)

        # ---- 右侧带淡入过渡动画的内容区 ----
        self.stack = AnimatedStackedWidget()
        self.stack.addWidget(self._build_page_workbench())
        self.stack.addWidget(self._build_page_target_completion())
        self.stack.addWidget(self._build_page_adjustments())
        self.stack.addWidget(self._build_page_settings())
        main_lay.addWidget(self.stack, 1)

    def _on_nav_changed(self, idx: int) -> None:
        self.stack.set_current_animated(idx)
        if idx == 1:
            self._refresh_target_completion_page(animate=True)
        elif idx == 2:
            self._refresh_adjust_page()
        elif idx == 3:
            self._load_monthly_config_to_ui()
            self._load_stations_to_ui()

    # ============================================================
    # Page 1: 日报工作台
    # ============================================================
    def _build_page_workbench(self) -> QWidget:
        page = QWidget()
        lay = QVBoxLayout(page)
        lay.setContentsMargins(24, 18, 24, 18)
        lay.setSpacing(14)

        # 顶部：三步胶囊 + 日期与时间进度
        top_bar = QHBoxLayout()
        top_bar.setSpacing(10)

        self.step1_pill = QLabel("1  导入目录")
        self.step1_pill.setProperty("class", "StepActive")
        arr1 = QLabel("›")
        arr1.setStyleSheet("color:#94A3B8; font-size:15px;")
        self.step2_pill = QLabel("2  自动计算")
        self.step2_pill.setProperty("class", "StepIdle")
        arr2 = QLabel("›")
        arr2.setStyleSheet("color:#94A3B8; font-size:15px;")
        self.step3_pill = QLabel("3  确认并导出")
        self.step3_pill.setProperty("class", "StepIdle")
        for w in (self.step1_pill, arr1, self.step2_pill, arr2, self.step3_pill):
            top_bar.addWidget(w)

        top_bar.addStretch()

        lbl_d = QLabel("报表日期")
        lbl_d.setStyleSheet("color:#64748B; font-size:12px;")
        top_bar.addWidget(lbl_d)
        self.date_edit = QDateEdit()
        self.date_edit.setFocusPolicy(Qt.FocusPolicy.ClickFocus)
        self.date_edit.setCalendarPopup(True)
        self.date_edit.setDisplayFormat("yyyy-MM-dd")
        self.date_edit.setDate(QDate(2026, 12, 13))
        self.date_edit.dateChanged.connect(self._on_date_changed)
        top_bar.addWidget(self.date_edit)

        self.lbl_prog_badge = QLabel("月进度 41.9%")
        self.lbl_prog_badge.setStyleSheet(
            "background-color: #F4F4F5; color: #09090B; border: 1px solid #E4E4E7;"
            "border-radius: 12px; padding: 4px 12px; font-weight: bold; font-size: 12px;"
        )
        top_bar.addWidget(self.lbl_prog_badge)
        lay.addLayout(top_bar)

        # 拖拽导入卡（柔和阴影 + 流动虚线 + 6枚状态芯片 + 流光主按钮）
        import_card = QFrame()
        import_card.setProperty("class", "CleanCard")
        apply_soft_shadow(import_card, blur=18, y_offset=4, alpha=14)
        ic_lay = QVBoxLayout(import_card)
        ic_lay.setContentsMargins(16, 14, 16, 14)
        ic_lay.setSpacing(11)

        self.drop_zone = AnimatedDropZone()
        self.drop_zone.clicked.connect(self._on_pick_folder)
        self.drop_zone.folder_dropped.connect(lambda f: self._load_folder_and_compute(f, silent=False, animate=True))
        self.drop_zone.files_dropped.connect(self._on_files_dropped)
        ic_lay.addWidget(self.drop_zone)

        chip_row = QHBoxLayout()
        chip_row.setSpacing(8)
        for key, title, req in self.FILE_SPECS:
            btn = QPushButton(f"○ {title}")
            btn.setCursor(Qt.CursorShape.PointingHandCursor)
            btn.setProperty("class", "FileChipWarn" if req else "FileChipOpt")
            btn.setToolTip(f"点击单独选择《{title}》Excel 文件（右键清除）")
            btn.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
            btn.clicked.connect(lambda checked=False, k=key: self._on_pick_single_file(k))
            btn.customContextMenuRequested.connect(lambda _pos, k=key: self._on_clear_single_file(k))
            chip_row.addWidget(btn)
            self.file_chips[key] = btn

        chip_row.addStretch()

        self.btn_hero_export = ShimmerButton("生成并导出日报  →")
        self.btn_hero_export.setObjectName("HeroBtn")
        self.btn_hero_export.setEnabled(False)
        self.btn_hero_export.setMinimumHeight(38)
        self.btn_hero_export.clicked.connect(self._on_confirm_and_export)
        apply_soft_shadow(self.btn_hero_export, blur=18, y_offset=4, alpha=35)
        chip_row.addWidget(self.btn_hero_export)

        ic_lay.addLayout(chip_row)
        lay.addWidget(import_card)

        # 4 张 Codex 极简纯白细描边 KPI 卡（黑曜石单色体系）
        kpi_row = QHBoxLayout()
        kpi_row.setSpacing(14)
        self.kpi_cards: Dict[str, AnimatedKpiCard] = {}
        kpi_defs = [
            ("base", "基础品类剔券完成", "#09090B"),
            ("profit", "券后毛利完成", "#27272A"),
            ("ton_oil", "全公司门零吨油销售额", "#3F3F46"),
            ("top1", "综合排名第一", "#18181B"),
        ]
        for key, title, color in kpi_defs:
            card = AnimatedKpiCard(title=title, accent_color=color)
            kpi_row.addWidget(card)
            self.kpi_cards[key] = card
        lay.addLayout(kpi_row)

        # 下部：实时成表预览 Tab
        self.preview_tabs = QTabWidget()

        tab_paper = QWidget()
        tp_lay = QVBoxLayout(tab_paper)
        tp_lay.setContentsMargins(18, 14, 18, 14)
        tp_lay.setSpacing(6)

        self.lbl_paper_title = QLabel("请拖入或选择日报文件夹，此处实时呈现最终《每日通报》成表效果")
        self.lbl_paper_title.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.lbl_paper_title.setStyleSheet("color:#0F172A; font-size:16px; font-weight:bold;")
        tp_lay.addWidget(self.lbl_paper_title)

        meta_row = QHBoxLayout()
        self.lbl_paper_date = QLabel("")
        self.lbl_paper_date.setStyleSheet("color:#475569; font-size:12px;")
        self.lbl_paper_prog = QLabel("")
        self.lbl_paper_prog.setStyleSheet("color:#09090B; font-size:12px; font-weight:bold;")
        meta_row.addWidget(self.lbl_paper_date)
        meta_row.addStretch()
        meta_row.addWidget(self.lbl_paper_prog)
        tp_lay.addLayout(meta_row)

        self.tbl_summary = QTableWidget()
        self.tbl_summary.setObjectName("PaperTable")
        self.tbl_summary.setColumnCount(16)
        self.tbl_summary.setHorizontalHeaderLabels([
            "序号", "单位", "门零吨油\n(元/吨)", "门零销售\n(万元)",
            "基础目标", "基础含券", "基础剔券", "完成率",
            "毛利目标", "毛利含券", "毛利剔券", "毛利\n完成率", "毛利率",
            "名次", "排名单位", "综合\n完成率",
        ])
        self.tbl_summary.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.tbl_summary.verticalHeader().setVisible(False)
        self.tbl_summary.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        for fc in (0, 1, 13, 14):
            self.tbl_summary.horizontalHeader().setSectionResizeMode(fc, QHeaderView.ResizeMode.ResizeToContents)
        tp_lay.addWidget(self.tbl_summary, 1)
        self.preview_tabs.addTab(tab_paper, "  每日通报成表预览  ")

        # Tab 2: 分片区到站排名（含 130% 封顶规则）
        tab_dz = QWidget()
        dz_lay = QVBoxLayout(tab_dz)
        dz_lay.setContentsMargins(18, 12, 18, 14)
        dz_lay.setSpacing(8)

        dz_bar = QHBoxLayout()
        dz_bar.setSpacing(8)
        for d_name, d_label in [("城东片区", "城东片区 (21站)"), ("西郊片区", "西郊片区 (11站)"), ("南湖片区", "南湖片区 (10站)")]:
            b = QPushButton(d_label)
            b.setCursor(Qt.CursorShape.PointingHandCursor)
            b.setProperty("class", "DistSegBtnActive" if d_name == self._active_daozhan_district else "DistSegBtn")
            b.clicked.connect(lambda checked=False, dn=d_name: self._on_select_daozhan_district(dn))
            dz_bar.addWidget(b)
            self.daozhan_btns[d_name] = b

        dz_bar.addSpacing(6)
        self.lbl_dz_cap_info = QLabel("基础/累月 130%封顶 · 毛利不封顶")
        self.lbl_dz_cap_info.setStyleSheet("color:#475569; font-size:12px;")
        self.lbl_dz_cap_info.setToolTip("综合完成率 = MIN(基础品类完成率, 130%)×40% + 毛利完成率×50% + MIN(累月完成率, 130%)×10%")
        dz_bar.addWidget(self.lbl_dz_cap_info)
        dz_bar.addStretch()

        self.btn_export_dz_png = QPushButton("导出本县区排名图 (.png)")
        self.btn_export_dz_png.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_export_dz_png.setEnabled(False)
        self.btn_export_dz_png.clicked.connect(self._on_export_daozhan_png)
        dz_bar.addWidget(self.btn_export_dz_png)
        dz_lay.addLayout(dz_bar)

        self.lbl_dz_title = QLabel("请导入日报数据后查看分县区到站完成率排名")
        self.lbl_dz_title.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.lbl_dz_title.setStyleSheet("color:#0F172A; font-size:15px; font-weight:bold;")
        dz_lay.addWidget(self.lbl_dz_title)

        self.tbl_daozhan = QTableWidget()
        self.tbl_daozhan.setObjectName("PaperTable")
        self.tbl_daozhan.setColumnCount(16)
        self.tbl_daozhan.setHorizontalHeaderLabels([
            "序号", "单位", "门零吨油\n(元/吨)", "门零销售\n(万元)",
            "基础目标", "基础含券", "基础剔券", "基础\n完成率",
            "毛利目标", "毛利含券", "毛利剔券", "毛利\n完成率", "毛利率",
            "名次", "单位", "综合\n完成率",
        ])
        self.tbl_daozhan.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.tbl_daozhan.verticalHeader().setVisible(False)
        self.tbl_daozhan.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        for fc in (0, 1, 13, 14):
            self.tbl_daozhan.horizontalHeader().setSectionResizeMode(fc, QHeaderView.ResizeMode.ResizeToContents)
        dz_lay.addWidget(self.tbl_daozhan, 1)
        self.preview_tabs.addTab(tab_dz, "  分县区到站排名  ")

        # Tab 3: 文字通报生成（自动依据报表数据生成，工作要求留空，支持一键复制）
        tab_brief = QWidget()
        bf_lay = QVBoxLayout(tab_brief)
        bf_lay.setContentsMargins(18, 14, 18, 14)
        bf_lay.setSpacing(10)

        bf_bar = QHBoxLayout()
        bf_bar.setSpacing(8)
        lbl_bf_tip = QLabel("已根据《每日通报》数据自动生成文字进度通报（“工作要求”默认留空，可直接补充后复制群发）")
        lbl_bf_tip.setStyleSheet("color:#475569; font-size:12.5px;")
        bf_bar.addWidget(lbl_bf_tip)
        bf_bar.addStretch()

        self.btn_regen_brief = QPushButton("按最新数据重置")
        self.btn_regen_brief.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_regen_brief.setEnabled(False)
        self.btn_regen_brief.clicked.connect(lambda: self._render_briefing(preserve_requirement=False))
        bf_bar.addWidget(self.btn_regen_brief)

        self.btn_copy_brief_tab = ShimmerButton("一键复制文字通报")
        self.btn_copy_brief_tab.setObjectName("PrimaryBtn")
        self.btn_copy_brief_tab.setEnabled(False)
        self.btn_copy_brief_tab.clicked.connect(self._on_copy_briefing_text)
        bf_bar.addWidget(self.btn_copy_brief_tab)
        bf_lay.addLayout(bf_bar)

        self.txt_briefing = QTextEdit()
        self.txt_briefing.setPlaceholderText("拖入或选择日报文件夹后，此处自动生成规范格式的进度文字通报...")
        self.txt_briefing.setStyleSheet(
            "QTextEdit { background-color: #FFFFFF; border: 1px solid #D4D4D8; border-radius: 10px;"
            "color: #09090B; font-size: 14px; padding: 16px; line-height: 1.75; }"
            "QTextEdit:focus { border: 1.5px solid #09090B; }"
        )
        bf_lay.addWidget(self.txt_briefing, 1)
        self.preview_tabs.addTab(tab_brief, "  文字通报生成  ")

        # Tab 4: 44 站明细
        tab_st = QWidget()
        tst = QVBoxLayout(tab_st)
        tst.setContentsMargins(14, 12, 14, 12)
        frow = QHBoxLayout()
        self.cmb_preview_dist = QComboBox()
        self.cmb_preview_dist.addItems(["全部县区"] + DISTRICTS_ALL)
        self.cmb_preview_dist.currentTextChanged.connect(self._render_station_preview)
        self.ed_preview_search = QLineEdit()
        self.ed_preview_search.setPlaceholderText("搜索站点名称或编码...")
        self.ed_preview_search.setMaximumWidth(240)
        self.ed_preview_search.textChanged.connect(self._render_station_preview)
        frow.addWidget(self.cmb_preview_dist)
        frow.addWidget(self.ed_preview_search)
        frow.addStretch()
        tst.addLayout(frow)

        self.tbl_station_preview = QTableWidget()
        self.tbl_station_preview.setColumnCount(18)
        self.tbl_station_preview.setHorizontalHeaderLabels([
            "序号", "站点名称", "标准编码", "县区",
            "原始销售", "养车卡增", "手动净调(销)", "调整后销售",
            "CRM券", "洗车券", "电子券", "剔券后销售",
            "调整后毛利", "券后毛利", "调整后零售",
            "月轻油(吨)", "进度销量", "吨油销售(元)",
        ])
        self.tbl_station_preview.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.tbl_station_preview.setAlternatingRowColors(True)
        self.tbl_station_preview.verticalHeader().setVisible(False)
        self.tbl_station_preview.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.ResizeToContents)
        tst.addWidget(self.tbl_station_preview, 1)
        self.preview_tabs.addTab(tab_st, "  附表 · 44站明细  ")

        # Tab 3: 核对日志
        tab_log = QWidget()
        tll = QVBoxLayout(tab_log)
        tll.setContentsMargins(14, 12, 14, 12)
        self.txt_log = QTextEdit()
        self.txt_log.setReadOnly(True)
        tll.addWidget(self.txt_log)
        self.preview_tabs.addTab(tab_log, "  数据核对日志  ")

        lay.addWidget(self.preview_tabs, 1)
        return page

    # ============================================================
    # Page 2: 目标完成情况导出（当月 / 累月 / 年度 / 自定义选月）
    # ============================================================
    def _build_page_target_completion(self) -> QWidget:
        page = QWidget()
        lay = QVBoxLayout(page)
        lay.setContentsMargins(24, 18, 24, 18)
        lay.setSpacing(12)

        hdr = QHBoxLayout()
        hdr.setSpacing(10)
        t = QLabel("目标完成情况导出")
        t.setStyleSheet("font-size: 18px; font-weight: bold; color: #09090B;")
        hdr.addWidget(t)

        self.lbl_tc_period_pill = QLabel("")
        self.lbl_tc_period_pill.setStyleSheet(
            "background-color: #F4F4F5; color: #09090B; border: 1px solid #E4E4E7;"
            "border-radius: 12px; padding: 3px 12px; font-size: 12px; font-weight: bold;"
        )
        hdr.addWidget(self.lbl_tc_period_pill)
        hdr.addStretch()

        self.btn_tc_archive = QPushButton("归档当前月数据")
        self.btn_tc_archive.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_tc_archive.setToolTip("将日报工作台当前已计算的当月数据写入本地月度台账，供跨月累计/年度统计永久保留")
        self.btn_tc_archive.setEnabled(False)
        self.btn_tc_archive.clicked.connect(self._on_tc_archive_current)
        hdr.addWidget(self.btn_tc_archive)

        self.btn_tc_png = QPushButton("导出高清图 (.png)")
        self.btn_tc_png.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_tc_png.clicked.connect(self._on_tc_export_png)
        hdr.addWidget(self.btn_tc_png)

        self.btn_tc_excel = ShimmerButton("导出目标完成 Excel  →")
        self.btn_tc_excel.setObjectName("HeroBtn")
        self.btn_tc_excel.setMinimumHeight(36)
        self.btn_tc_excel.clicked.connect(self._on_tc_export_excel)
        hdr.addWidget(self.btn_tc_excel)
        lay.addLayout(hdr)

        mode_card = QFrame()
        mode_card.setProperty("class", "CleanCard")
        mc_lay = QVBoxLayout(mode_card)
        mc_lay.setContentsMargins(16, 12, 16, 12)
        mc_lay.setSpacing(10)

        m_row = QHBoxLayout()
        m_row.setSpacing(8)
        for code, label in [
            ("current_month", "当月目标完成"),
            ("ytd", "累月目标完成"),
            ("annual", "年度目标完成"),
            ("custom", "自定义选月"),
        ]:
            b = QPushButton(label)
            b.setCursor(Qt.CursorShape.PointingHandCursor)
            b.setProperty("class", "DistSegBtnActive" if code == self._tc_mode else "DistSegBtn")
            b.clicked.connect(lambda checked=False, c=code: self._on_tc_mode_changed(c))
            m_row.addWidget(b)
            self._tc_mode_btns[code] = b

        m_row.addStretch()
        self.lbl_tc_live_hint = QLabel("")
        self.lbl_tc_live_hint.setStyleSheet("color: #71717A; font-size: 12px;")
        m_row.addWidget(self.lbl_tc_live_hint)
        mc_lay.addLayout(m_row)

        self.tc_custom_bar = QWidget()
        cb_lay = QHBoxLayout(self.tc_custom_bar)
        cb_lay.setContentsMargins(0, 2, 0, 0)
        cb_lay.setSpacing(6)

        lbl_cm = QLabel("勾选月份：")
        lbl_cm.setStyleSheet("color: #52525B; font-size: 12px; font-weight: bold;")
        cb_lay.addWidget(lbl_cm)

        for m in range(1, 13):
            mb = QPushButton(f"{m}月")
            mb.setCursor(Qt.CursorShape.PointingHandCursor)
            mb.setProperty("class", "MonthChipActive" if m in self._tc_custom_months else "MonthChip")
            mb.clicked.connect(lambda checked=False, mm=m: self._on_tc_toggle_month(mm))
            cb_lay.addWidget(mb)
            self._tc_month_btns[m] = mb

        cb_lay.addStretch()
        for p_lbl, p_ms in [
            ("一季度", [1, 2, 3]),
            ("二季度", [4, 5, 6]),
            ("三季度", [7, 8, 9]),
            ("四季度", [10, 11, 12]),
            ("上半年", [1, 2, 3, 4, 5, 6]),
            ("下半年", [7, 8, 9, 10, 11, 12]),
            ("全选", list(range(1, 13))),
        ]:
            pb = QPushButton(p_lbl)
            pb.setCursor(Qt.CursorShape.PointingHandCursor)
            pb.setStyleSheet("padding: 3px 8px; font-size: 11.5px; border-radius: 6px;")
            pb.clicked.connect(lambda checked=False, ms=p_ms: self._on_tc_preset_months(ms))
            cb_lay.addWidget(pb)

        self.tc_custom_bar.setVisible(self._tc_mode == "custom")
        mc_lay.addWidget(self.tc_custom_bar)
        lay.addWidget(mode_card)

        kpi_row = QHBoxLayout()
        kpi_row.setSpacing(12)
        self.tc_kpi_cards: Dict[str, AnimatedKpiCard] = {}
        for key, title, col in [
            ("base", "基础品类完成", "#09090B"),
            ("profit", "毛利完成", "#27272A"),
            ("base_diff", "基础超欠额 / 进度", "#3F3F46"),
            ("profit_diff", "毛利超欠额 / 进度", "#18181B"),
        ]:
            card = AnimatedKpiCard(title=title, accent_color=col)
            kpi_row.addWidget(card)
            self.tc_kpi_cards[key] = card
        lay.addLayout(kpi_row)

        self.tc_tabs = QTabWidget()

        tab_d = QWidget()
        td_lay = QVBoxLayout(tab_d)
        td_lay.setContentsMargins(16, 12, 16, 12)
        td_lay.setSpacing(6)
        self.lbl_tc_table_title = QLabel("")
        self.lbl_tc_table_title.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.lbl_tc_table_title.setStyleSheet("color:#09090B; font-size:15px; font-weight:bold;")
        td_lay.addWidget(self.lbl_tc_table_title)

        self.tbl_tc_dist = QTableWidget()
        self.tbl_tc_dist.setObjectName("PaperTable")
        self.tbl_tc_dist.setColumnCount(13)
        self.tbl_tc_dist.setHorizontalHeaderLabels([
            "序号", "单位",
            "基础目标\n(万)", "基础完成\n(万)", "基础\n完成率", "基础超欠\n(万)", "基础\n超欠进度",
            "毛利目标\n(万)", "毛利完成\n(万)", "毛利\n完成率", "毛利超欠\n(万)", "毛利\n超欠进度", "毛利率",
        ])
        self.tbl_tc_dist.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.tbl_tc_dist.verticalHeader().setVisible(False)
        self.tbl_tc_dist.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        for fc in (0, 1):
            self.tbl_tc_dist.horizontalHeader().setSectionResizeMode(fc, QHeaderView.ResizeMode.ResizeToContents)
        td_lay.addWidget(self.tbl_tc_dist, 1)
        self.tc_tabs.addTab(tab_d, "  片区目标完成  ")

        tab_s = QWidget()
        ts_lay = QVBoxLayout(tab_s)
        ts_lay.setContentsMargins(14, 10, 14, 12)
        ts_lay.setSpacing(8)
        sf_row = QHBoxLayout()
        self.cmb_tc_st_dist = QComboBox()
        self.cmb_tc_st_dist.addItems(["全部片区"] + DISTRICTS_ALL)
        self.cmb_tc_st_dist.currentTextChanged.connect(self._render_tc_station_table)
        self.ed_tc_st_search = QLineEdit()
        self.ed_tc_st_search.setPlaceholderText("搜索站点名称或简称...")
        self.ed_tc_st_search.setMaximumWidth(240)
        self.ed_tc_st_search.textChanged.connect(self._render_tc_station_table)
        sf_row.addWidget(self.cmb_tc_st_dist)
        sf_row.addWidget(self.ed_tc_st_search)
        sf_row.addStretch()
        ts_lay.addLayout(sf_row)

        self.tbl_tc_st = QTableWidget()
        self.tbl_tc_st.setObjectName("PaperTable")
        self.tbl_tc_st.setColumnCount(14)
        self.tbl_tc_st.setHorizontalHeaderLabels([
            "序号", "片区", "站点名称",
            "基础目标\n(万)", "基础完成\n(万)", "基础\n完成率", "基础超欠\n(万)", "基础\n超欠进度",
            "毛利目标\n(万)", "毛利完成\n(万)", "毛利\n完成率", "毛利超欠\n(万)", "毛利\n超欠进度", "毛利率",
        ])
        self.tbl_tc_st.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.tbl_tc_st.verticalHeader().setVisible(False)
        self.tbl_tc_st.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        for fc in (0, 1, 2):
            self.tbl_tc_st.horizontalHeader().setSectionResizeMode(fc, QHeaderView.ResizeMode.ResizeToContents)
        ts_lay.addWidget(self.tbl_tc_st, 1)
        self.tc_tabs.addTab(tab_s, "  分站目标完成(44站)  ")

        tab_l = QWidget()
        tl_lay = QVBoxLayout(tab_l)
        tl_lay.setContentsMargins(14, 10, 14, 12)
        tl_lay.setSpacing(8)
        lb_row = QHBoxLayout()
        lb_row.setSpacing(8)
        lb_row.addWidget(QLabel("维护月份："))
        self.cmb_ledger_month = QComboBox()
        for m in range(1, 13):
            self.cmb_ledger_month.addItem(f"{m}月", m)
        self.cmb_ledger_month.setCurrentIndex(11)
        self.cmb_ledger_month.currentIndexChanged.connect(self._load_ledger_editor_table)
        lb_row.addWidget(self.cmb_ledger_month)

        self.cmb_ledger_scope = QComboBox()
        self.cmb_ledger_scope.addItem("片区月度台账", "districts")
        self.cmb_ledger_scope.addItem("分站月度台账 (44站)", "stations")
        self.cmb_ledger_scope.currentIndexChanged.connect(self._load_ledger_editor_table)
        lb_row.addWidget(self.cmb_ledger_scope)

        btn_imp_ld = QPushButton("从 Excel 批量导入")
        btn_imp_ld.clicked.connect(self._on_import_monthly_ledger)
        btn_tpl_ld = QPushButton("下载 1-12月台账模板")
        btn_tpl_ld.clicked.connect(self._on_export_monthly_ledger_template)
        btn_save_ld = ShimmerButton("保存本页月度台账")
        btn_save_ld.setObjectName("PrimaryBtn")
        btn_save_ld.clicked.connect(self._on_save_ledger_editor)
        lb_row.addWidget(btn_imp_ld)
        lb_row.addWidget(btn_tpl_ld)
        lb_row.addStretch()
        lb_row.addWidget(btn_save_ld)
        tl_lay.addLayout(lb_row)

        self.tbl_ledger_edit = QTableWidget()
        self.tbl_ledger_edit.setColumnCount(6)
        self.tbl_ledger_edit.setHorizontalHeaderLabels([
            "归属", "单位 / 站点名称", "基础品类目标(万)", "基础品类完成(万)", "毛利目标(万)", "毛利完成(万)"
        ])
        self.tbl_ledger_edit.verticalHeader().setVisible(False)
        self.tbl_ledger_edit.setAlternatingRowColors(True)
        self.tbl_ledger_edit.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.ResizeToContents)
        self.tbl_ledger_edit.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch)
        tl_lay.addWidget(self.tbl_ledger_edit, 1)
        self.tc_tabs.addTab(tab_l, "  月度台账维护(1-12月)  ")

        lay.addWidget(self.tc_tabs, 1)
        self._load_ledger_editor_table()
        return page

    # ============================================================
    # Page 3: 当月手动调整
    # ============================================================
    def _build_page_adjustments(self) -> QWidget:
        page = QWidget()
        lay = QVBoxLayout(page)
        lay.setContentsMargins(24, 18, 24, 18)
        lay.setSpacing(14)

        hdr = QHBoxLayout()
        t = QLabel("当月手动调整台账")
        t.setStyleSheet("font-size: 18px; font-weight: bold; color: #0F172A;")
        hdr.addWidget(t)
        self.lbl_adj_month_pill = QLabel("")
        self.lbl_adj_month_pill.setStyleSheet(
            "background-color: #F4F4F5; color: #09090B; border: 1px solid #E4E4E7;"
            "border-radius: 12px; padding: 3px 12px; font-size: 12px; font-weight: bold;"
        )
        hdr.addWidget(self.lbl_adj_month_pill)
        hdr.addStretch()
        btn_clr = QPushButton("清空本月全部调整")
        btn_clr.setObjectName("DangerBtn")
        btn_clr.clicked.connect(self._on_clear_all_adjustments)
        hdr.addWidget(btn_clr)
        lay.addLayout(hdr)

        tip = QLabel("手动调整金额保留整月，进入下月 1 号报表时自动归档并清零；养车卡自动调整每次运行均覆盖原值。")
        tip.setStyleSheet("color: #64748B; font-size: 12.5px;")
        lay.addWidget(tip)

        self.page_adj_bar = SimpleAdjustBar(self.storage, parent=page)
        self.page_adj_bar.adjustment_added.connect(self._on_adjustments_changed)
        lay.addWidget(self.page_adj_bar)

        card = QFrame()
        card.setProperty("class", "CleanCard")
        apply_soft_shadow(card, blur=16, y_offset=3, alpha=12)
        cl = QVBoxLayout(card)
        cl.setContentsMargins(12, 12, 12, 12)
        self.tbl_adjs = QTableWidget()
        self.tbl_adjs.setColumnCount(10)
        self.tbl_adjs.setHorizontalHeaderLabels([
            "县区", "站点名称", "销售增", "销售减", "毛利增", "毛利减", "零售增", "零售减", "备注", "操作"
        ])
        self.tbl_adjs.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.tbl_adjs.setAlternatingRowColors(True)
        self.tbl_adjs.verticalHeader().setVisible(False)
        self.tbl_adjs.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.ResizeToContents)
        self.tbl_adjs.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch)
        self.tbl_adjs.horizontalHeader().setSectionResizeMode(8, QHeaderView.ResizeMode.Stretch)
        cl.addWidget(self.tbl_adjs)
        lay.addWidget(card, 1)
        return page

    # ============================================================
    # Page 3: 月初参数与字典
    # ============================================================
    def _build_page_settings(self) -> QWidget:
        page = QWidget()
        lay = QVBoxLayout(page)
        lay.setContentsMargins(24, 18, 24, 18)
        lay.setSpacing(12)

        t = QLabel("月初参数配置与站点字典")
        t.setStyleSheet("font-size: 18px; font-weight: bold; color: #0F172A;")
        lay.addWidget(t)

        tabs = QTabWidget()

        t1 = QWidget()
        t1_lay = QVBoxLayout(t1)
        t1_lay.setContentsMargins(16, 14, 16, 14)
        t1_lay.setSpacing(10)

        b1 = QHBoxLayout()
        btn_imp_t = QPushButton("从 Excel 导入")
        btn_imp_t.clicked.connect(self._on_import_monthly_targets)
        btn_tpl_t = QPushButton("下载模板")
        btn_tpl_t.clicked.connect(self._on_export_monthly_targets_template)
        btn_save_t = ShimmerButton("保存月度参数")
        btn_save_t.setObjectName("PrimaryBtn")
        btn_save_t.clicked.connect(self._on_save_monthly_targets)
        b1.addWidget(btn_imp_t)
        b1.addWidget(btn_tpl_t)
        b1.addStretch()
        b1.addWidget(btn_save_t)
        t1_lay.addLayout(b1)

        self.chk_dist_oil_override = QCheckBox("县区月轻油销量采用下方“县区预估轻油”列（取消勾选则按 44 站轻油自动汇总）")
        t1_lay.addWidget(self.chk_dist_oil_override)

        self.tbl_targets = QTableWidget()
        self.tbl_targets.setColumnCount(6)
        self.tbl_targets.setHorizontalHeaderLabels([
            "单位", "基础品类目标(万)", "毛利目标(万)", "年初至上月累计目标(万)", "年初至上月累计实际(万)", "县区预估轻油(吨)"
        ])
        self.tbl_targets.verticalHeader().setVisible(False)
        self.tbl_targets.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        t1_lay.addWidget(self.tbl_targets, 1)
        tabs.addTab(t1, "  月度目标与累月数据  ")

        t2 = QWidget()
        t2_lay = QVBoxLayout(t2)
        t2_lay.setContentsMargins(16, 14, 16, 14)
        t2_lay.setSpacing(10)

        b2 = QHBoxLayout()
        btn_imp_oil = QPushButton("导入各站目标 Excel")
        btn_imp_oil.clicked.connect(self._on_import_light_oil)
        btn_tpl_oil = QPushButton("下载各站目标模板")
        btn_tpl_oil.clicked.connect(self._on_export_light_oil_template)
        btn_recalc = QPushButton("按 汽×0.85+柴×0.15 重算")
        btn_recalc.clicked.connect(self._on_recalc_oil_from_gd)
        btn_save_oil = ShimmerButton("保存各站目标与轻油")
        btn_save_oil.setObjectName("PrimaryBtn")
        btn_save_oil.clicked.connect(self._on_save_light_oil)
        b2.addWidget(btn_imp_oil)
        b2.addWidget(btn_tpl_oil)
        b2.addWidget(btn_recalc)
        b2.addStretch()
        b2.addWidget(btn_save_oil)
        t2_lay.addLayout(b2)

        self.tbl_oil = QTableWidget()
        self.tbl_oil.setColumnCount(12)
        self.tbl_oil.setHorizontalHeaderLabels([
            "序号", "县区", "标准编码", "站点名称", "排名简称",
            "汽油目标(吨)", "柴油目标(吨)", "预估轻油(吨)",
            "基础目标(万)", "毛利目标(万)", "年初至上月累计目标(万)", "年初至上月累计实际(万)",
        ])
        self.tbl_oil.verticalHeader().setVisible(False)
        self.tbl_oil.setAlternatingRowColors(True)
        self.tbl_oil.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.ResizeToContents)
        self.tbl_oil.horizontalHeader().setSectionResizeMode(3, QHeaderView.ResizeMode.Stretch)
        t2_lay.addWidget(self.tbl_oil, 1)
        tabs.addTab(t2, "  各站目标与轻油(44站)  ")

        t3 = QWidget()
        t3_lay = QVBoxLayout(t3)
        t3_lay.setContentsMargins(16, 14, 16, 14)
        t3_lay.setSpacing(10)

        b3 = QHBoxLayout()
        btn_add_st = QPushButton("新增站点")
        btn_add_st.clicked.connect(self._on_add_station_row)
        btn_del_st = QPushButton("删除选中")
        btn_del_st.setObjectName("DangerBtn")
        btn_del_st.clicked.connect(self._on_del_station_row)
        btn_save_st = ShimmerButton("保存站点字典")
        btn_save_st.setObjectName("PrimaryBtn")
        btn_save_st.clicked.connect(self._on_save_stations)
        b3.addWidget(btn_add_st)
        b3.addWidget(btn_del_st)
        b3.addStretch()
        b3.addWidget(btn_save_st)
        t3_lay.addLayout(b3)

        self.tbl_dict = QTableWidget()
        self.tbl_dict.setColumnCount(6)
        self.tbl_dict.setHorizontalHeaderLabels(["序号", "县区", "标准编码", "组织编码", "便利店系统名称", "其他系统别名(逗号分隔)"])
        self.tbl_dict.verticalHeader().setVisible(False)
        self.tbl_dict.setAlternatingRowColors(True)
        self.tbl_dict.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.ResizeToContents)
        self.tbl_dict.horizontalHeader().setSectionResizeMode(4, QHeaderView.ResizeMode.Stretch)
        self.tbl_dict.horizontalHeader().setSectionResizeMode(5, QHeaderView.ResizeMode.Stretch)
        t3_lay.addWidget(self.tbl_dict, 1)
        tabs.addTab(t3, "  站点字典映射  ")

        lay.addWidget(tabs, 1)
        return page

    # ============================================================
    # 核心流程
    # ============================================================
    def _get_report_date(self) -> datetime.date:
        qd = self.date_edit.date()
        return datetime.date(qd.year(), qd.month(), qd.day())

    def _set_step_state(self, step: int) -> None:
        for idx, p in enumerate([self.step1_pill, self.step2_pill, self.step3_pill], 1):
            cls = "StepDone" if idx < step else ("StepActive" if idx == step else "StepIdle")
            p.setProperty("class", cls)
            p.style().unpolish(p)
            p.style().polish(p)

    def _update_date_badge(self) -> None:
        d = self._get_report_date()
        days_m = calendar.monthrange(d.year, d.month)[1]
        self.lbl_prog_badge.setText(f"月进度 {d.day}/{days_m}（{d.day/days_m*100:.1f}%）")
        m = self.storage.data.get("active_adjustment_month", d.strftime("%Y-%m"))
        cnt = len(self.storage.get_manual_adjustments())
        self.lbl_side_month.setText(f"归属月份：{m}")
        self.lbl_side_adj.setText(f"当月手动调整：{cnt} 站")

    def _refresh_file_chips(self) -> None:
        for key, title, req in self.FILE_SPECS:
            path = self.files.get(key, "")
            btn = self.file_chips[key]
            if path and os.path.exists(path):
                btn.setText(f"● {title}")
                btn.setProperty("class", "FileChipOk")
                btn.setToolTip(f"已加载：{os.path.basename(path)}（左键替换，右键清除）")
            else:
                suffix = "(默认0)" if key == "crm" else ""
                btn.setText(f"○ {title}{suffix}")
                btn.setProperty("class", "FileChipWarn" if req else "FileChipOpt")
                btn.setToolTip(f"未选择《{title}》，点击选择文件")
            btn.style().unpolish(btn)
            btn.style().polish(btn)

    def _on_date_changed(self) -> None:
        self._update_date_badge()
        if self.parsed_data is not None:
            self._recompute_and_render(animate=True)

    def _on_pick_folder(self) -> None:
        start_dir = self.storage.data.get("last_folder", "") or str(Path.home())
        folder = QFileDialog.getExistingDirectory(self, "选择当天日报数据文件夹", start_dir)
        if folder:
            self._load_folder_and_compute(folder, silent=False, animate=True)

    def _on_files_dropped(self, file_paths: List[str]) -> None:
        for fp in file_paths:
            n = os.path.basename(fp)
            if "当期全" in n:
                self.files["dangqi_quan"] = fp
            elif "当期零" in n:
                self.files["dangqi_ling"] = fp
            elif "养车卡" in n:
                self.files["yangcheka"] = fp
            elif "电子券" in n:
                self.files["dianzi_quan"] = fp
            elif "日通报简表" in n or "发地市" in n or "券匹配" in n:
                self.files["sheng_jianbiao"] = fp
            elif "crm" in n.lower():
                self.files["crm"] = fp
        self._refresh_file_chips()
        self._try_auto_compute(silent=False, animate=True)

    def _on_pick_single_file(self, key: str) -> None:
        start_dir = self.storage.data.get("last_folder", "") or str(Path.home())
        fp, _ = QFileDialog.getOpenFileName(self, "选择 Excel 数据文件", start_dir, "Excel 文件 (*.xlsx *.xlsm)")
        if fp:
            self.files[key] = fp
            self._refresh_file_chips()
            self._try_auto_compute(silent=False, animate=True)

    def _on_clear_single_file(self, key: str) -> None:
        self.files[key] = ""
        self._refresh_file_chips()
        if self.files["dangqi_quan"] and self.files["dangqi_ling"]:
            self._try_auto_compute(silent=True, animate=True)

    def _start_parse_worker(
        self,
        folder: Optional[str],
        files: Dict[str, str],
        silent: bool = False,
        animate: bool = True,
    ) -> None:
        if self._worker is not None and self._worker.isRunning():
            self.toast.show_message("正在解析中，请稍候片刻...")
            return

        self._load_ctx = {"silent": silent, "animate": animate, "folder": folder or ""}
        self._set_step_state(2)
        self.btn_hero_export.setEnabled(False)
        self.btn_export_dz_png.setEnabled(False)

        short_dir = os.path.basename(folder.rstrip("\\/")) if folder else ""
        title = (
            f"正在后台读取「{short_dir}」数据，界面保持流畅响应..."
            if short_dir
            else "正在后台重新解析已选数据源..."
        )
        self.drop_zone.start_loading(title)
        self.sidebar_bot.set_state("thinking")

        cached_rules, _ = self.storage.get_coupon_rules_cache()
        self._worker = ParseWorker(
            folder=folder,
            files=files,
            stations=list(self.storage.stations),
            cached_coupon_rules=cached_rules,
            parent=self,
        )
        self._worker.progress.connect(self._on_worker_progress)
        self._worker.finished_ok.connect(self._on_worker_finished)
        self._worker.failed.connect(self._on_worker_failed)
        self._worker.start()

    def _on_worker_progress(self, pct: int, msg: str) -> None:
        self.drop_zone.set_progress(pct, msg)

    def _on_worker_finished(
        self,
        found_files: dict,
        inferred: object,
        parsed: object,
        new_rules: object,
        folder_used: str,
        hit_cnt: int,
    ) -> None:
        silent = bool(self._load_ctx.get("silent", False))
        animate = bool(self._load_ctx.get("animate", True))
        self._worker = None

        self.files = found_files
        self._refresh_file_chips()

        if folder_used:
            self.storage.data["last_folder"] = folder_used
            self.storage.save()

        if isinstance(inferred, datetime.date):
            self.date_edit.blockSignals(True)
            self.date_edit.setDate(QDate(inferred.year, inferred.month, inferred.day))
            self.date_edit.blockSignals(False)
            self._update_date_badge()

        if parsed is None:
            self.drop_zone.stop_loading()
            self._set_step_state(1)
            self.btn_hero_export.setEnabled(False)
            self.btn_export_dz_png.setEnabled(False)
            if not silent:
                if hit_cnt == 0:
                    QMessageBox.warning(
                        self, "未识别到文件",
                        "该文件夹中未找到包含“当期全/当期零/养车卡/电子券”等字样的 Excel 文件。",
                    )
                else:
                    QMessageBox.warning(
                        self, "缺少必需文件",
                        "请确保同时包含《当期全》和《当期零》两张必需数据表（可点击上方芯片单独补充）。",
                    )
            return

        if new_rules:
            self.storage.save_coupon_rules_cache(
                new_rules, os.path.basename(self.files.get("sheng_jianbiao", ""))
            )

        report_date = self._get_report_date()
        cleared, old_m = self.storage.check_and_rollover_month(report_date.strftime("%Y-%m"))
        if cleared and not silent:
            QMessageBox.information(
                self, "跨月自动清零",
                f"检测到报表月份切换为 {report_date.strftime('%Y-%m')}，已自动归档并清零 {old_m} 月的手动调整记录。",
            )
            self._refresh_adjust_page()

        self.parsed_data = parsed
        self.drop_zone.set_progress(100, "核算完成，正在刷新报表预览...")
        self._recompute_and_render(animate=animate)

        target_folder = folder_used or self.storage.data.get("last_folder", "")
        if target_folder:
            self.drop_zone.set_loaded_folder(target_folder, hit_cnt, trigger_pulse=animate)
        else:
            self.drop_zone.stop_loading()

        self.btn_hero_export.setEnabled(True)
        self.btn_export_dz_png.setEnabled(True)
        self.btn_regen_brief.setEnabled(True)
        self.btn_copy_brief_tab.setEnabled(True)
        self._set_step_state(3)
        self.sidebar_bot.set_state("celebrate" if animate else "idle", duration_sec=2.0 if animate else 0.0)
        if not silent:
            self.toast.show_message(f"✓  已完成 {report_date.strftime('%Y年%m月%d日')} 全部 44 站与分县区排名核算")

    def _on_worker_failed(self, err_msg: str) -> None:
        silent = bool(self._load_ctx.get("silent", False))
        self._worker = None
        self.drop_zone.stop_loading(failed_msg=err_msg)
        self.sidebar_bot.set_state("error", duration_sec=2.8)
        self._set_step_state(1)
        self.btn_hero_export.setEnabled(False)
        self.btn_export_dz_png.setEnabled(False)
        if not silent:
            QMessageBox.critical(self, "数据读取失败", err_msg)

    def _load_folder_and_compute(self, folder: str, silent: bool = False, animate: bool = True) -> None:
        self._start_parse_worker(folder=folder, files=self.files, silent=silent, animate=animate)

    def _try_auto_compute(self, silent: bool = False, animate: bool = True) -> None:
        if not (self.files.get("dangqi_quan") and self.files.get("dangqi_ling")):
            self.btn_hero_export.setEnabled(False)
            self.btn_export_dz_png.setEnabled(False)
            self._set_step_state(1)
            return
        self._start_parse_worker(folder=None, files=self.files, silent=silent, animate=animate)

    def _on_adjustments_changed(self) -> None:
        self._refresh_adjust_page()
        self._update_date_badge()
        if self.parsed_data is not None:
            self._recompute_and_render(animate=True)
        self.toast.show_message("✓  手动调整已更新，报表已实时重算")

    def _recompute_and_render(self, animate: bool = True) -> None:
        if self.parsed_data is None:
            return
        self.current_result = compute_report(
            parsed=self.parsed_data,
            stations=self.storage.stations,
            monthly_config=self.storage.monthly_config,
            manual_adjustments=self.storage.get_manual_adjustments(),
            report_date=self._get_report_date(),
        )
        self._update_date_badge()
        self._render_kpis(animate=animate)
        self._render_summary_table()
        self._render_daozhan_table()
        self._render_briefing(preserve_requirement=True)
        self._render_station_preview()
        self._render_log()
        self._refresh_target_completion_page(animate=False)

    def _render_kpis(self, animate: bool = True) -> None:
        res = self.current_result
        if not res:
            return
        tot = res.district_rows[0]
        top1 = res.ranked_districts[0] if res.ranked_districts else None

        self.kpi_cards["base"].set_metric_number(
            target_value=tot.base_excl_wan,
            formatter=lambda v: f"{v:.1f} 万",
            badge_text=f"完成 {_fmt_pct(tot.base_rate)}",
            progress_ratio=tot.base_rate or 0.0,
            sub_text=f"目标 {_fmt_num(tot.base_target_wan)} 万 · 含券 {tot.base_incl_wan:.1f} 万",
            animate=animate,
        )
        self.kpi_cards["profit"].set_metric_number(
            target_value=tot.profit_excl_wan,
            formatter=lambda v: f"{v:.1f} 万",
            badge_text=f"完成 {_fmt_pct(tot.profit_rate)}",
            progress_ratio=tot.profit_rate or 0.0,
            sub_text=f"目标 {_fmt_num(tot.profit_target_wan)} 万 · 毛利率 {_fmt_pct(tot.gross_margin)}",
            animate=animate,
        )
        self.kpi_cards["ton_oil"].set_metric_number(
            target_value=tot.ton_oil_sales or 0.0,
            formatter=lambda v: f"{v:.1f} 元/吨",
            badge_text=f"门零 {tot.retail_wan:.1f} 万",
            progress_ratio=res.month_progress,
            sub_text=f"进度轻油 {tot.oil_progress:.1f} 吨 · 月进度 {res.month_progress*100:.1f}%",
            animate=animate,
        )
        self.kpi_cards["top1"].set_metric_text(
            text=top1.unit if top1 else "—",
            badge_text=f"综合 {_fmt_pct(top1.composite_rate)}" if top1 else "",
            progress_ratio=tot.composite_rate or 0.0,
            sub_text=f"全公司综合 {_fmt_pct(tot.composite_rate)} · 累月完成 {_fmt_pct(tot.cum_rate)}",
            animate=animate,
        )

    def _render_summary_table(self) -> None:
        res = self.current_result
        if not res:
            return
        d = res.report_date
        self.lbl_paper_title.setText(f"{d.year}年{d.month}月非油品基础品类销售进度表")
        self.lbl_paper_date.setText(
            f"报表日期：{d.year}年{d.month}月1-{d.day}日    |    综合完成率＝毛利×50%＋基础品类(130%封顶)×40%＋累月×10%"
        )
        self.lbl_paper_prog.setText(f"月时间进度：{res.month_progress*100:.1f}%    单位：万元")

        self.tbl_summary.setRowCount(len(res.district_rows))
        for idx, dr in enumerate(res.district_rows):
            is_tot = (dr.row_type == "total")
            bg = "#E8F1FA" if is_tot else "#FFFFFF"
            self.tbl_summary.setRowHeight(idx, 33)

            if is_tot:
                rk_n, rk_u, rk_r = "合计", "合计", _fmt_pct(dr.composite_rate)
            elif idx in (1, 2, 3):
                rk = res.ranked_districts[idx - 1]
                rk_n, rk_u, rk_r = str(idx), rk.unit, _fmt_pct(rk.composite_rate)
            else:
                rk_n, rk_u, rk_r = "", dr.unit, ""

            vals = [
                dr.seq_label, dr.unit,
                _fmt_num(dr.ton_oil_sales), _fmt_num(dr.retail_wan),
                _fmt_num(dr.base_target_wan), _fmt_num(dr.base_incl_wan), _fmt_num(dr.base_excl_wan), _fmt_pct(dr.base_rate),
                _fmt_num(dr.profit_target_wan), _fmt_num(dr.profit_incl_wan), _fmt_num(dr.profit_excl_wan),
                _fmt_pct(dr.profit_rate), _fmt_pct(dr.gross_margin),
                rk_n, rk_u, rk_r,
            ]
            for c, val in enumerate(vals):
                fg = "#09090B"
                bold = is_tot or (c in (13, 15) and idx in (1, 2, 3))
                self.tbl_summary.setItem(idx, c, _make_item(val, bold=bold, bg=bg, fg=fg))

    def _on_select_daozhan_district(self, dist_name: str) -> None:
        self._active_daozhan_district = dist_name
        for dn, btn in self.daozhan_btns.items():
            btn.setProperty("class", "DistSegBtnActive" if dn == dist_name else "DistSegBtn")
            btn.style().unpolish(btn)
            btn.style().polish(btn)
        self._render_daozhan_table()

    def _render_daozhan_table(self) -> None:
        res = self.current_result
        if not res:
            return
        dist = self._active_daozhan_district
        dist_dr = next((r for r in res.district_rows if r.unit == dist), None)
        st_ranks = res.district_station_rankings.get(dist, [])
        if dist_dr is None:
            return

        d = res.report_date
        base_cap_cnt = sum(1 for sr in st_ranks if sr.base_capped)
        cum_cap_cnt = sum(1 for sr in st_ranks if sr.cum_capped)
        self.lbl_dz_title.setText(
            f"{d.year}年{d.month}月1-{d.day}日  ·  {dist}非油品基础品类销售进度表（共 {len(st_ranks)} 站按综合完成率降序）"
        )
        self.lbl_dz_cap_info.setText(
            f"基础/累月 130%封顶 · 毛利不封顶  |  本县区触发：基础 {base_cap_cnt} 站 · 累月 {cum_cap_cnt} 站"
        )

        # 更新各县区按钮站点计数
        for dn, btn in self.daozhan_btns.items():
            cnt = len(res.district_station_rankings.get(dn, []))
            btn.setText(f"{dn} ({cnt}站)")

        self.tbl_daozhan.setRowCount(1 + len(st_ranks))

        # Row 0: 县区合计行（与原表《到站》合计行完全一致）
        self.tbl_daozhan.setRowHeight(0, 34)
        tot_retail = sum(sr.retail_wan for sr in st_ranks)
        tot_b_incl = sum(sr.base_incl_wan for sr in st_ranks)
        tot_b_excl = sum(sr.base_excl_wan for sr in st_ranks)
        tot_p_incl = sum(sr.profit_incl_wan for sr in st_ranks)
        tot_p_excl = sum(sr.profit_excl_wan for sr in st_ranks)
        tot_b_rate = (tot_b_excl / dist_dr.base_target_wan) if dist_dr.base_target_wan > 1e-9 else 0.0
        tot_p_rate = (tot_p_excl / dist_dr.profit_target_wan) if dist_dr.profit_target_wan > 1e-9 else 0.0
        tot_gm = (tot_p_excl / tot_b_excl) if abs(tot_b_excl) > 1e-9 else 0.0

        tot_vals = [
            "合计", "合计",
            _fmt_num(dist_dr.ton_oil_sales), _fmt_num(tot_retail),
            _fmt_num(dist_dr.base_target_wan), _fmt_num(tot_b_incl), _fmt_num(tot_b_excl), _fmt_pct(tot_b_rate),
            _fmt_num(dist_dr.profit_target_wan), _fmt_num(tot_p_incl), _fmt_num(tot_p_excl),
            _fmt_pct(tot_p_rate), _fmt_pct(tot_gm),
            "合计", "合计", _fmt_pct(dist_dr.composite_rate),
        ]
        for c, val in enumerate(tot_vals):
            it = _make_item(val, bold=True, bg="#E8F1FA", fg="#0F172A")
            if c == 15:
                it.setToolTip(
                    f"{dist}合计：基础 {_fmt_pct(tot_b_rate)}（封顶后 {_fmt_pct(min(tot_b_rate, 1.3))}）×40% + "
                    f"毛利 {_fmt_pct(tot_p_rate)}×50% + 累月 {_fmt_pct(dist_dr.cum_rate)}（封顶后 {_fmt_pct(min(dist_dr.cum_rate or 0.0, 1.3))}）×10%"
                )
            self.tbl_daozhan.setItem(0, c, it)

        # Rows 1..N: 分站降序排名
        for idx, sr in enumerate(st_ranks, 1):
            self.tbl_daozhan.setRowHeight(idx, 32)
            bg = "#FFFFFF" if idx % 2 == 1 else "#FAFCFF"
            is_top3 = idx <= 3
            vals = [
                str(sr.rank), sr.short_name,
                _fmt_num(sr.ton_oil_sales), _fmt_num(sr.retail_wan),
                _fmt_num(sr.base_target_wan), _fmt_num(sr.base_incl_wan), _fmt_num(sr.base_excl_wan), _fmt_pct(sr.base_rate),
                _fmt_num(sr.profit_target_wan), _fmt_num(sr.profit_incl_wan), _fmt_num(sr.profit_excl_wan),
                _fmt_pct(sr.profit_rate), _fmt_pct(sr.gross_margin),
                str(sr.rank), sr.short_name, _fmt_pct(sr.composite_rate),
            ]
            for c, val in enumerate(vals):
                fg = "#0F172A"
                bold = False
                cell_bg = bg
                if c in (13, 15) and is_top3:
                    fg = "#09090B"
                    bold = True
                elif c == 7 and sr.base_capped:
                    fg = "#B45309"
                    bold = True
                    cell_bg = "#FFFBEB"
                it = _make_item(val, bold=bold, bg=cell_bg, fg=fg)
                if c == 7 and sr.base_capped:
                    it.setToolTip(f"基础完成率实际 {_fmt_pct(sr.base_rate)}，计算综合完成率时按 130.0% 封顶")
                elif c == 15:
                    cap_tags = []
                    if sr.base_capped:
                        cap_tags.append("基础130%封顶")
                    if sr.cum_capped:
                        cap_tags.append("累月130%封顶")
                    tag_str = f"  [{' / '.join(cap_tags)}]" if cap_tags else ""
                    it.setToolTip(
                        f"{sr.name}{tag_str}\n"
                        f"• 基础完成率：{_fmt_pct(sr.base_rate)} → 计入 {_fmt_pct(sr.base_rate_capped)} × 40%\n"
                        f"• 毛利完成率：{_fmt_pct(sr.profit_rate)}（不封顶）× 50%\n"
                        f"• 累月完成率：{_fmt_pct(sr.cum_rate)} → 计入 {_fmt_pct(sr.cum_rate_capped)} × 10%\n"
                        f"• 综合完成率：{_fmt_pct(sr.composite_rate)}"
                    )
                self.tbl_daozhan.setItem(idx, c, it)

    def _on_export_daozhan_png(self) -> None:
        if not self.current_result:
            return
        d = self.current_result.report_date
        dist = self._active_daozhan_district
        default_dir = self.storage.data.get("last_export_dir") or self.storage.data.get("last_folder") or str(Path.home())
        default_name = f"到站排名_{dist}_{d.year}-{d.month:02d}{d.day:02d}.png"
        out_path, _ = QFileDialog.getSaveFileName(
            self, f"保存《{dist}》到站排名高清图", os.path.join(default_dir, default_name), "PNG 图片 (*.png)"
        )
        if not out_path:
            return
        try:
            export_district_ranking_png(self.current_result, dist, out_path)
            self.storage.data["last_export_dir"] = os.path.dirname(out_path)
            self.storage.save()
            self.toast.show_message(f"✓  已导出《{dist}》到站排名高清图片")
        except Exception as exc:
            QMessageBox.critical(self, "导出失败", str(exc))

    def _extract_work_requirement(self) -> str:
        cur = self.txt_briefing.toPlainText()
        marker = "工作要求："
        idx = cur.find(marker)
        if idx >= 0:
            return cur[idx + len(marker):].strip()
        return ""

    def _render_briefing(self, preserve_requirement: bool = True) -> None:
        if not self.current_result:
            return
        req = self._extract_work_requirement() if preserve_requirement else ""
        text = generate_daily_briefing_text(self.current_result, work_requirement=req)
        self.txt_briefing.setPlainText(text)

    def _on_copy_briefing_text(self) -> None:
        txt = self.txt_briefing.toPlainText().strip()
        if not txt:
            return
        QApplication.clipboard().setText(txt)
        self.sidebar_bot.set_state("celebrate", duration_sec=1.5)
        self.toast.show_message("✓  文字通报已复制到剪贴板，可直接粘贴群发")

    def _render_station_preview(self) -> None:
        res = self.current_result
        if not res:
            return
        df = self.cmb_preview_dist.currentText()
        kw = self.ed_preview_search.text().strip().lower()
        rows = [
            sr for sr in res.station_rows
            if (df == "全部县区" or sr.district == df)
            and (not kw or kw in sr.name.lower() or kw in sr.std_code.lower())
        ]
        self.tbl_station_preview.setRowCount(len(rows))
        for r, sr in enumerate(rows):
            net_ms = sr.sales_manual_add - sr.sales_manual_sub
            vals = [
                str(sr.seq), sr.name, sr.std_code, sr.district,
                f"{sr.sales_raw:.1f}", f"{sr.yck_auto_add:.1f}", f"{net_ms:.1f}", f"{sr.sales_total_adj:.1f}",
                f"{sr.crm_coupon:.1f}", f"{sr.wash_coupon:.1f}", f"{sr.ecoupon:.1f}", f"{sr.sales_after_coupon:.1f}",
                f"{sr.profit_total_adj:.1f}", f"{sr.profit_after_coupon:.1f}", f"{sr.retail_adj:.1f}",
                f"{sr.oil_monthly:.1f}", f"{sr.oil_progress:.1f}", f"{sr.ton_oil_sales:.1f}",
            ]
            for c, v in enumerate(vals):
                al = Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter if c == 1 else Qt.AlignmentFlag.AlignCenter
                self.tbl_station_preview.setItem(r, c, _make_item(v, align=al))

    def _render_log(self) -> None:
        if not self.parsed_data or not self.current_result:
            return
        st = self.parsed_data.stats
        res = self.current_result
        lines = [
            f"报表日期：{res.report_date.strftime('%Y年%m月%d日')}（进度 {res.month_progress*100:.1f}%）",
            f"当期全：{st.get('dangqi_quan_rows', 0)} 行  |  当期零(剔烟草)：{st.get('dangqi_ling_rows', 0)} 行",
            f"养车卡(未售后)：{st.get('yangcheka_orders', 0)} 笔，自动调增 {sum(self.parsed_data.yangcheka_auto.values()):.2f} 元",
            f"洗车券剔除(×0.4)：{sum(self.parsed_data.wash_coupon.values()):.2f} 元  |  新零售电子券：{sum(self.parsed_data.ecoupon.values()):.2f} 元  |  CRM券：{sum(self.parsed_data.crm_coupon.values()):.2f} 元",
            f"本月生效手动调整：{len(self.storage.get_manual_adjustments())} 个站点",
        ]
        if res.warnings:
            lines.append("\n提醒事项：")
            lines.extend(f"  • {w}" for w in res.warnings)
        else:
            lines.append("\n核对结论：全部站点与券规则匹配正常，无异常。")
        self.txt_log.setPlainText("\n".join(lines))

    def _on_confirm_and_export(self) -> None:
        if not self.current_result:
            return
        dlg = ConfirmExportDialog(
            storage=self.storage,
            get_result_fn=lambda: self.current_result,
            on_changed_fn=self._on_adjustments_changed,
            parent=self,
        )
        if dlg.exec() != QDialog.DialogCode.Accepted or not dlg.should_export:
            return

        d = self.current_result.report_date
        default_dir = self.storage.data.get("last_export_dir") or self.storage.data.get("last_folder") or str(Path.home())
        default_name = f"每日通报{d.year}-{d.month:02d}{d.day:02d}.xlsx"
        xlsx_path, _ = QFileDialog.getSaveFileName(
            self, "保存每日通报", os.path.join(default_dir, default_name), "Excel 工作簿 (*.xlsx)"
        )
        if not xlsx_path:
            return

        try:
            export_report_excel(
                result=self.current_result,
                manual_adjustments=self.storage.get_manual_adjustments(),
                monthly_config=self.storage.monthly_config,
                output_path=xlsx_path,
            )
            png_path = None
            if dlg.export_png_also:
                png_path = str(Path(xlsx_path).with_suffix(".png"))
                export_report_png(self.current_result, png_path)

            self.storage.data["last_export_dir"] = os.path.dirname(xlsx_path)
            self.storage.save()
            ExportSuccessDialog(
                xlsx_path,
                png_path,
                briefing_text=self.txt_briefing.toPlainText(),
                parent=self,
            ).exec()
        except Exception as exc:
            QMessageBox.critical(self, "导出失败", f"保存失败（请确认文件未被 Excel 占用）：\n{exc}")

    # ============================================================
    # 手动调整台账 & 月初参数逻辑
    # ============================================================
    def _refresh_adjust_page(self) -> None:
        m = self.storage.data.get("active_adjustment_month", "")
        adjs = self.storage.get_manual_adjustments()
        self.lbl_adj_month_pill.setText(f"归属月份：{m} · 共 {len(adjs)} 站")
        self.page_adj_bar.refresh_stations()

        st_dist = {s["name"]: s.get("district", "") for s in self.storage.stations}
        self.tbl_adjs.setRowCount(len(adjs))
        for r, (st_name, item) in enumerate(adjs.items()):
            self.tbl_adjs.setRowHeight(r, 34)
            vals = [
                st_dist.get(st_name, ""), st_name,
                f"{item.get('sales_add', 0):.1f}", f"{item.get('sales_sub', 0):.1f}",
                f"{item.get('profit_add', 0):.1f}", f"{item.get('profit_sub', 0):.1f}",
                f"{item.get('retail_add', 0):.1f}", f"{item.get('retail_sub', 0):.1f}",
                item.get("remark", ""),
            ]
            for c, v in enumerate(vals):
                al = Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter if c in (1, 8) else Qt.AlignmentFlag.AlignCenter
                self.tbl_adjs.setItem(r, c, _make_item(v, align=al))
            btn_del = QPushButton("删除")
            btn_del.setObjectName("DangerBtn")
            btn_del.setStyleSheet("padding: 2px 10px; font-size: 12px;")
            btn_del.clicked.connect(lambda checked=False, s=st_name: self._on_delete_adj_station(s))
            self.tbl_adjs.setCellWidget(r, 9, btn_del)

    def _on_delete_adj_station(self, st_name: str) -> None:
        self.storage.delete_station_adjustment(st_name)
        self._on_adjustments_changed()

    def _on_clear_all_adjustments(self) -> None:
        if not self.storage.get_manual_adjustments():
            return
        if QMessageBox.question(self, "确认清空", "确定清空当前月份所有站点的手动调整吗？") == QMessageBox.StandardButton.Yes:
            self.storage.clear_manual_adjustments()
            self._on_adjustments_changed()

    def _load_monthly_config_to_ui(self) -> None:
        cfg = self.storage.monthly_config
        self.chk_dist_oil_override.setChecked(bool(cfg.get("use_district_oil_override", True)))
        d_cfgs = cfg.get("districts", {})
        self.tbl_targets.setRowCount(len(DISTRICTS_ALL))
        for r, d in enumerate(DISTRICTS_ALL):
            dc = d_cfgs.get(d, {})
            it = _make_item(d, bold=True, bg="#F8FAFC", fg="#0F172A")
            it.setFlags(it.flags() & ~Qt.ItemFlag.ItemIsEditable)
            self.tbl_targets.setItem(r, 0, it)
            for c, key in enumerate(["base_target", "profit_target", "prev_cum_target", "prev_cum_actual", "district_oil_monthly"], 1):
                v = float(dc.get(key, 0.0))
                self.tbl_targets.setItem(r, c, _make_item(f"{v:.4f}".rstrip("0").rstrip(".") if v != 0 else "0"))

        sts = self.storage.stations
        self.tbl_oil.setRowCount(len(sts))
        for r, st in enumerate(sts):
            for c, txt in enumerate([str(st.get("seq", r + 1)), st.get("district", ""), st.get("std_code", ""), st.get("name", "")]):
                it = _make_item(txt, align=Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter if c == 3 else Qt.AlignmentFlag.AlignCenter, bg="#F8FAFC")
                it.setFlags(it.flags() & ~Qt.ItemFlag.ItemIsEditable)
                self.tbl_oil.setItem(r, c, it)
            self.tbl_oil.setItem(r, 4, _make_item(str(st.get("short_name", ""))))
            for c, key in [
                (5, "gas_target"),
                (6, "diesel_target"),
                (7, "oil_monthly"),
                (8, "base_target"),
                (9, "profit_target"),
                (10, "prev_cum_target"),
                (11, "prev_cum_actual"),
            ]:
                v = float(st.get(key, 0.0))
                self.tbl_oil.setItem(r, c, _make_item(f"{v:.4f}".rstrip("0").rstrip(".") if v != 0 else "0"))

    def _on_save_monthly_targets(self) -> None:
        cfg = self.storage.monthly_config
        cfg["use_district_oil_override"] = self.chk_dist_oil_override.isChecked()
        d_cfgs = cfg.setdefault("districts", {})
        try:
            for r, d in enumerate(DISTRICTS_ALL):
                dc = d_cfgs.setdefault(d, {})
                dc["base_target"] = float(self.tbl_targets.item(r, 1).text() or 0)
                dc["profit_target"] = float(self.tbl_targets.item(r, 2).text() or 0)
                dc["prev_cum_target"] = float(self.tbl_targets.item(r, 3).text() or 0)
                dc["prev_cum_actual"] = float(self.tbl_targets.item(r, 4).text() or 0)
                dc["district_oil_monthly"] = float(self.tbl_targets.item(r, 5).text() or 0)
        except ValueError:
            QMessageBox.warning(self, "格式错误", "请确保所有数值列填写的都是有效数字。")
            return
        self.storage.update_monthly_config(cfg)
        if self.parsed_data is not None:
            self._recompute_and_render(animate=True)
        self.toast.show_message("✓  月度目标与累月数据已保存生效")

    def _on_recalc_oil_from_gd(self) -> None:
        cnt = 0
        for r in range(self.tbl_oil.rowCount()):
            try:
                g = float(self.tbl_oil.item(r, 5).text() or 0)
                ds = float(self.tbl_oil.item(r, 6).text() or 0)
                if abs(g) > 1e-9 or abs(ds) > 1e-9:
                    self.tbl_oil.item(r, 7).setText(f"{g*0.85 + ds*0.15:.4f}".rstrip("0").rstrip("."))
                    cnt += 1
            except ValueError:
                pass
        self.toast.show_message(f"✓  已重算 {cnt} 个站点预估轻油销量，请点击保存")

    def _on_save_light_oil(self) -> None:
        sts = self.storage.stations
        try:
            for r in range(len(sts)):
                short_name = (self.tbl_oil.item(r, 4).text() if self.tbl_oil.item(r, 4) else "").strip()
                g = float(self.tbl_oil.item(r, 5).text() or 0)
                ds = float(self.tbl_oil.item(r, 6).text() or 0)
                oil = float(self.tbl_oil.item(r, 7).text() or 0)
                bt = float(self.tbl_oil.item(r, 8).text() or 0)
                pt = float(self.tbl_oil.item(r, 9).text() or 0)
                pct = float(self.tbl_oil.item(r, 10).text() or 0)
                pca = float(self.tbl_oil.item(r, 11).text() or 0)
                if short_name:
                    sts[r]["short_name"] = short_name
                sts[r]["gas_target"] = g
                sts[r]["diesel_target"] = ds
                sts[r]["oil_monthly"] = round(g * 0.85 + ds * 0.15, 6) if (abs(g) > 1e-9 or abs(ds) > 1e-9) else oil
                sts[r]["base_target"] = bt
                sts[r]["profit_target"] = pt
                sts[r]["prev_cum_target"] = pct
                sts[r]["prev_cum_actual"] = pca
        except ValueError:
            QMessageBox.warning(self, "格式错误", "请确保各站目标与轻油数值列均为有效数字。")
            return
        self.storage.set_stations(sts)
        if self.parsed_data is not None:
            self._recompute_and_render(animate=True)
        self.toast.show_message("✓  各站目标与轻油参数已保存并生效")

    def _on_export_monthly_targets_template(self) -> None:
        out, _ = QFileDialog.getSaveFileName(self, "保存模板", "月初目标与累月数据模板.xlsx", "Excel (*.xlsx)")
        if out:
            self.storage.export_monthly_targets_template(out)
            self.toast.show_message("✓  月度目标导入模板已保存")

    def _on_import_monthly_targets(self) -> None:
        fp, _ = QFileDialog.getOpenFileName(self, "选择月度目标 Excel", "", "Excel (*.xlsx *.xlsm)")
        if fp:
            try:
                n = self.storage.import_monthly_targets_excel(fp)
                self._load_monthly_config_to_ui()
                if self.parsed_data is not None:
                    self._recompute_and_render(animate=True)
                self.toast.show_message(f"✓  已导入更新 {n} 个单位月度目标")
            except Exception as exc:
                QMessageBox.critical(self, "导入失败", str(exc))

    def _on_export_light_oil_template(self) -> None:
        out, _ = QFileDialog.getSaveFileName(self, "保存模板", "各站轻油目标模板.xlsx", "Excel (*.xlsx)")
        if out:
            self.storage.export_light_oil_template(out)
            self.toast.show_message("✓  轻油目标导入模板已保存")

    def _on_import_light_oil(self) -> None:
        fp, _ = QFileDialog.getOpenFileName(self, "选择各站轻油目标 Excel", "", "Excel (*.xlsx *.xlsm)")
        if fp:
            try:
                n, unm = self.storage.import_light_oil_excel(fp)
                self._load_monthly_config_to_ui()
                if self.parsed_data is not None:
                    self._recompute_and_render(animate=True)
                self.toast.show_message(f"✓  已导入更新 {n} 个站点轻油目标")
                if unm:
                    QMessageBox.warning(self, "部分未匹配", f"有 {len(unm)} 条未匹配到站点：{', '.join(unm[:5])}")
            except Exception as exc:
                QMessageBox.critical(self, "导入失败", str(exc))

    def _load_stations_to_ui(self) -> None:
        sts = self.storage.stations
        self.tbl_dict.setRowCount(len(sts))
        for r, st in enumerate(sts):
            vals = [
                str(st.get("seq", r + 1)), st.get("district", ""),
                str(st.get("std_code", "")), str(st.get("org_code", "")),
                st.get("name", ""), ", ".join(st.get("aliases", [])),
            ]
            for c, v in enumerate(vals):
                al = Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter if c in (4, 5) else Qt.AlignmentFlag.AlignCenter
                self.tbl_dict.setItem(r, c, _make_item(v, align=al))

    def _on_add_station_row(self) -> None:
        r = self.tbl_dict.rowCount()
        self.tbl_dict.insertRow(r)
        for c, v in enumerate([str(r + 1), "城东片区", "", "", "", ""]):
            self.tbl_dict.setItem(r, c, _make_item(v))
        self.tbl_dict.scrollToBottom()

    def _on_del_station_row(self) -> None:
        for r in sorted({idx.row() for idx in self.tbl_dict.selectedIndexes()}, reverse=True):
            self.tbl_dict.removeRow(r)

    def _on_save_stations(self) -> None:
        old_by_name = {s["name"]: s for s in self.storage.stations}
        new_list = []
        for r in range(self.tbl_dict.rowCount()):
            name = (self.tbl_dict.item(r, 4).text() if self.tbl_dict.item(r, 4) else "").strip()
            if not name:
                continue
            seq_txt = (self.tbl_dict.item(r, 0).text() if self.tbl_dict.item(r, 0) else "").strip()
            dist = (self.tbl_dict.item(r, 1).text() if self.tbl_dict.item(r, 1) else "").strip() or "城东片区"
            std_code = (self.tbl_dict.item(r, 2).text() if self.tbl_dict.item(r, 2) else "").strip()
            org_code = (self.tbl_dict.item(r, 3).text() if self.tbl_dict.item(r, 3) else "").strip()
            alias_txt = (self.tbl_dict.item(r, 5).text() if self.tbl_dict.item(r, 5) else "").strip()
            aliases = [a.strip() for a in alias_txt.replace("，", ",").split(",") if a.strip()]
            prev = old_by_name.get(name, {})
            new_list.append({
                "seq": int(seq_txt) if seq_txt.isdigit() else r + 1,
                "name": name,
                "short_name": str(prev.get("short_name", "")),
                "std_code": std_code,
                "org_code": org_code,
                "district": dist,
                "aliases": aliases,
                "gas_target": float(prev.get("gas_target", 0.0)),
                "diesel_target": float(prev.get("diesel_target", 0.0)),
                "oil_monthly": float(prev.get("oil_monthly", 0.0)),
                "base_target": float(prev.get("base_target", 0.0)),
                "profit_target": float(prev.get("profit_target", 0.0)),
                "prev_cum_target": float(prev.get("prev_cum_target", 0.0)),
                "prev_cum_actual": float(prev.get("prev_cum_actual", 0.0)),
            })
        self.storage.set_stations(new_list)
        self._refresh_adjust_page()
        self._load_monthly_config_to_ui()
        self._refresh_target_completion_page(animate=False)
        self.toast.show_message(f"✓  站点字典已保存（共 {len(new_list)} 个站点）")

    # ============================================================
    # 多周期目标完成情况（当月 / 累月 / 年度 / 自定义选月）交互逻辑
    # ============================================================
    def _on_tc_mode_changed(self, mode: str) -> None:
        self._tc_mode = mode
        for code, btn in self._tc_mode_btns.items():
            btn.setProperty("class", "DistSegBtnActive" if code == mode else "DistSegBtn")
            btn.style().unpolish(btn)
            btn.style().polish(btn)
        self.tc_custom_bar.setVisible(mode == "custom")
        self._refresh_target_completion_page(animate=True)

    def _on_tc_toggle_month(self, month: int) -> None:
        if month in self._tc_custom_months:
            if len(self._tc_custom_months) <= 1:
                self.toast.show_message("至少需要保留 1 个月份")
                return
            self._tc_custom_months.remove(month)
        else:
            self._tc_custom_months.add(month)
        self._sync_tc_month_chips()
        self._refresh_target_completion_page(animate=True)

    def _on_tc_preset_months(self, months: List[int]) -> None:
        self._tc_custom_months = set(months)
        self._sync_tc_month_chips()
        self._refresh_target_completion_page(animate=True)

    def _sync_tc_month_chips(self) -> None:
        for m, btn in self._tc_month_btns.items():
            btn.setProperty("class", "MonthChipActive" if m in self._tc_custom_months else "MonthChip")
            btn.style().unpolish(btn)
            btn.style().polish(btn)

    def _refresh_target_completion_page(self, animate: bool = True) -> None:
        if not hasattr(self, "tbl_tc_dist"):
            return
        d = self._get_report_date()
        self.btn_tc_archive.setEnabled(self.current_result is not None)
        tc = compute_target_completion(
            mode=self._tc_mode,
            report_date=d,
            monthly_ledger=self.storage.monthly_ledger,
            stations=self.storage.stations,
            live_result=self.current_result,
            custom_months=sorted(self._tc_custom_months),
        )
        self.current_tc_result = tc
        self.lbl_tc_period_pill.setText(f"{tc.period_label} · 时间进度 {tc.time_progress*100:.1f}%")
        if tc.used_live_month:
            self.lbl_tc_live_hint.setText(f"● {tc.used_live_month}月已实时联动日报工作台数据")
        else:
            self.lbl_tc_live_hint.setText("○ 当前使用本地 1-12 月台账（加载日报目录后自动联动当月实时数据）")

        self.lbl_tc_table_title.setText(f"非油品{tc.mode_title} · {tc.period_label}")

        tot = tc.district_rows[0]
        self.tc_kpi_cards["base"].set_metric_number(
            target_value=tot.base_actual_wan,
            formatter=lambda v: f"{v:.1f} 万",
            badge_text=f"完成 {_fmt_pct(tot.base_rate)}" if tot.base_rate is not None else "",
            progress_ratio=tot.base_rate or 0.0,
            sub_text=f"目标 {tot.base_target_wan:.1f} 万 · 时间进度 {tc.time_progress*100:.1f}%",
            animate=animate,
        )
        self.tc_kpi_cards["profit"].set_metric_number(
            target_value=tot.profit_actual_wan,
            formatter=lambda v: f"{v:.1f} 万",
            badge_text=f"完成 {_fmt_pct(tot.profit_rate)}" if tot.profit_rate is not None else "",
            progress_ratio=tot.profit_rate or 0.0,
            sub_text=f"目标 {tot.profit_target_wan:.1f} 万 · 毛利率 {_fmt_pct(tot.gross_margin)}",
            animate=animate,
        )
        bd = tot.base_diff_wan or 0.0
        bp = (tot.base_prog_diff or 0.0) * 100.0
        self.tc_kpi_cards["base_diff"].set_metric_text(
            text=f"{bd:+.1f} 万",
            badge_text=f"超欠 {bp:+.1f}%",
            progress_ratio=min(1.0, max(0.0, tot.base_rate or 0.0)),
            sub_text="实际完成 − 区间目标计划",
            animate=animate,
        )
        pd = tot.profit_diff_wan or 0.0
        pp = (tot.profit_prog_diff or 0.0) * 100.0
        self.tc_kpi_cards["profit_diff"].set_metric_text(
            text=f"{pd:+.1f} 万",
            badge_text=f"超欠 {pp:+.1f}%",
            progress_ratio=min(1.0, max(0.0, tot.profit_rate or 0.0)),
            sub_text="毛利完成 − 区间毛利目标",
            animate=animate,
        )

        self.tbl_tc_dist.setRowCount(len(tc.district_rows))
        for idx, r_obj in enumerate(tc.district_rows):
            is_tot = (r_obj.row_type == "total")
            bg = "#E8F1FA" if is_tot else "#FFFFFF"
            self.tbl_tc_dist.setRowHeight(idx, 33)
            vals = [
                r_obj.seq_label, r_obj.unit,
                _fmt_num(r_obj.base_target_wan) if r_obj.base_target_wan > 0 else "",
                _fmt_num(r_obj.base_actual_wan),
                _fmt_pct(r_obj.base_rate),
                f"{r_obj.base_diff_wan:+.1f}" if r_obj.base_diff_wan is not None else "",
                f"{r_obj.base_prog_diff*100:+.1f}%" if r_obj.base_prog_diff is not None else "",
                _fmt_num(r_obj.profit_target_wan) if r_obj.profit_target_wan > 0 else "",
                _fmt_num(r_obj.profit_actual_wan),
                _fmt_pct(r_obj.profit_rate),
                f"{r_obj.profit_diff_wan:+.1f}" if r_obj.profit_diff_wan is not None else "",
                f"{r_obj.profit_prog_diff*100:+.1f}%" if r_obj.profit_prog_diff is not None else "",
                _fmt_pct(r_obj.gross_margin),
            ]
            for c, val in enumerate(vals):
                fg = "#B91C1C" if (not is_tot and c in (5, 6, 10, 11) and val.startswith("-")) else "#09090B"
                self.tbl_tc_dist.setItem(idx, c, _make_item(val, bold=is_tot, bg=bg, fg=fg))

        self._render_tc_station_table()

    def _render_tc_station_table(self) -> None:
        tc = self.current_tc_result
        if not tc:
            return
        df = self.cmb_tc_st_dist.currentText()
        kw = self.ed_tc_st_search.text().strip().lower()
        rows = [
            r for r in tc.station_rows
            if (df == "全部片区" or r.district == df)
            and (not kw or kw in r.unit.lower() or kw in r.short_name.lower())
        ]
        t_bt = sum(x.base_target_wan for x in rows)
        t_ba = sum(x.base_actual_wan for x in rows)
        t_pt = sum(x.profit_target_wan for x in rows)
        t_pa = sum(x.profit_actual_wan for x in rows)
        t_br = (t_ba / t_bt) if t_bt > 1e-9 else None
        t_pr = (t_pa / t_pt) if t_pt > 1e-9 else None
        t_gm = (t_pa / t_ba) if abs(t_ba) > 1e-9 else None

        self.tbl_tc_st.setRowCount(1 + len(rows))
        self.tbl_tc_st.setRowHeight(0, 33)
        tot_vals = [
            "合计", df if df != "全部片区" else "全公司", f"共 {len(rows)} 站",
            _fmt_num(t_bt) if t_bt > 0 else "", _fmt_num(t_ba), _fmt_pct(t_br),
            f"{t_ba - t_bt:+.1f}" if t_bt > 0 else "", f"{(t_br - tc.time_progress)*100:+.1f}%" if t_br is not None else "",
            _fmt_num(t_pt) if t_pt > 0 else "", _fmt_num(t_pa), _fmt_pct(t_pr),
            f"{t_pa - t_pt:+.1f}" if t_pt > 0 else "", f"{(t_pr - tc.time_progress)*100:+.1f}%" if t_pr is not None else "",
            _fmt_pct(t_gm),
        ]
        for c, val in enumerate(tot_vals):
            self.tbl_tc_st.setItem(0, c, _make_item(val, bold=True, bg="#E8F1FA", fg="#09090B"))

        for idx, r_obj in enumerate(rows, 1):
            self.tbl_tc_st.setRowHeight(idx, 30)
            bg = "#FFFFFF" if idx % 2 == 1 else "#FAFAFA"
            vals = [
                r_obj.seq_label, r_obj.district, r_obj.short_name or r_obj.unit,
                _fmt_num(r_obj.base_target_wan) if r_obj.base_target_wan > 0 else "",
                _fmt_num(r_obj.base_actual_wan),
                _fmt_pct(r_obj.base_rate),
                f"{r_obj.base_diff_wan:+.1f}" if r_obj.base_diff_wan is not None else "",
                f"{r_obj.base_prog_diff*100:+.1f}%" if r_obj.base_prog_diff is not None else "",
                _fmt_num(r_obj.profit_target_wan) if r_obj.profit_target_wan > 0 else "",
                _fmt_num(r_obj.profit_actual_wan),
                _fmt_pct(r_obj.profit_rate),
                f"{r_obj.profit_diff_wan:+.1f}" if r_obj.profit_diff_wan is not None else "",
                f"{r_obj.profit_prog_diff*100:+.1f}%" if r_obj.profit_prog_diff is not None else "",
                _fmt_pct(r_obj.gross_margin),
            ]
            for c, val in enumerate(vals):
                fg = "#B91C1C" if (c in (6, 7, 11, 12) and val.startswith("-")) else "#09090B"
                it = _make_item(val, bg=bg, fg=fg)
                if c == 2:
                    it.setToolTip(r_obj.unit)
                self.tbl_tc_st.setItem(idx, c, it)

    def _on_tc_archive_current(self) -> None:
        if not self.current_result:
            return
        d = self.current_result.report_date
        d_cnt, s_cnt = self.storage.archive_report_to_ledger(self.current_result)
        self._load_ledger_editor_table()
        self._refresh_target_completion_page(animate=False)
        self.sidebar_bot.set_state("celebrate", duration_sec=1.6)
        self.toast.show_message(f"✓  已将 {d.year}年{d.month}月 数据归档至月度台账（{d_cnt} 个单位 · {s_cnt} 座站点）")

    def _on_tc_export_excel(self) -> None:
        tc = self.current_tc_result
        if not tc:
            return
        default_dir = self.storage.data.get("last_export_dir") or self.storage.data.get("last_folder") or str(Path.home())
        default_name = f"目标完成情况_{tc.file_tag}.xlsx"
        out_path, _ = QFileDialog.getSaveFileName(
            self, "导出目标完成情况 Excel", os.path.join(default_dir, default_name), "Excel 工作簿 (*.xlsx)"
        )
        if not out_path:
            return
        try:
            export_target_completion_excel(tc, out_path)
            self.storage.data["last_export_dir"] = os.path.dirname(out_path)
            self.storage.save()
            self.sidebar_bot.set_state("celebrate", duration_sec=1.8)
            self.toast.show_message(f"✓  已导出《{os.path.basename(out_path)}》（含片区汇总、44站明细与月度底稿）")
            os.startfile(os.path.dirname(out_path))
        except Exception as exc:
            QMessageBox.critical(self, "导出失败", f"保存失败（请确认文件未被 Excel 占用）：\n{exc}")

    def _on_tc_export_png(self) -> None:
        tc = self.current_tc_result
        if not tc:
            return
        default_dir = self.storage.data.get("last_export_dir") or self.storage.data.get("last_folder") or str(Path.home())
        default_name = f"目标完成情况_{tc.file_tag}.png"
        out_path, _ = QFileDialog.getSaveFileName(
            self, "导出目标完成情况高清图", os.path.join(default_dir, default_name), "PNG 图片 (*.png)"
        )
        if not out_path:
            return
        try:
            export_target_completion_png(tc, out_path)
            self.storage.data["last_export_dir"] = os.path.dirname(out_path)
            self.storage.save()
            self.sidebar_bot.set_state("celebrate", duration_sec=1.6)
            self.toast.show_message(f"✓  已导出《{os.path.basename(out_path)}》高清群发图")
        except Exception as exc:
            QMessageBox.critical(self, "导出失败", str(exc))

    def _load_ledger_editor_table(self) -> None:
        if not hasattr(self, "tbl_ledger_edit"):
            return
        m_key = str(self.cmb_ledger_month.currentData() or 12)
        scope = self.cmb_ledger_scope.currentData() or "districts"
        ledger = self.storage.monthly_ledger

        if scope == "districts":
            ml_d = ledger.get("districts", {})
            self.tbl_ledger_edit.setRowCount(len(DISTRICTS_ALL))
            for r, u in enumerate(DISTRICTS_ALL):
                rec = ml_d.get(u, {}).get(m_key, {})
                it0 = _make_item("片区/单位", bg="#FAFAFA", fg="#71717A")
                it0.setFlags(it0.flags() & ~Qt.ItemFlag.ItemIsEditable)
                it1 = _make_item(u, bold=True, bg="#FAFAFA", fg="#09090B")
                it1.setFlags(it1.flags() & ~Qt.ItemFlag.ItemIsEditable)
                self.tbl_ledger_edit.setItem(r, 0, it0)
                self.tbl_ledger_edit.setItem(r, 1, it1)
                for c, k in [(2, "base_target"), (3, "base_actual"), (4, "profit_target"), (5, "profit_actual")]:
                    v = float(rec.get(k, 0.0))
                    self.tbl_ledger_edit.setItem(r, c, _make_item(f"{v:.4f}".rstrip("0").rstrip(".") if v != 0 else "0"))
        else:
            ml_s = ledger.get("stations", {})
            sts = self.storage.stations
            self.tbl_ledger_edit.setRowCount(len(sts))
            for r, st in enumerate(sts):
                sn = st["name"]
                rec = ml_s.get(sn, {}).get(m_key, {})
                it0 = _make_item(st.get("district", ""), bg="#FAFAFA", fg="#52525B")
                it0.setFlags(it0.flags() & ~Qt.ItemFlag.ItemIsEditable)
                it1 = _make_item(sn, align=Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter, bg="#FAFAFA", fg="#09090B")
                it1.setFlags(it1.flags() & ~Qt.ItemFlag.ItemIsEditable)
                self.tbl_ledger_edit.setItem(r, 0, it0)
                self.tbl_ledger_edit.setItem(r, 1, it1)
                for c, k in [(2, "base_target"), (3, "base_actual"), (4, "profit_target"), (5, "profit_actual")]:
                    v = float(rec.get(k, 0.0))
                    self.tbl_ledger_edit.setItem(r, c, _make_item(f"{v:.4f}".rstrip("0").rstrip(".") if v != 0 else "0"))

    def _on_save_ledger_editor(self) -> None:
        m_key = str(self.cmb_ledger_month.currentData() or 12)
        scope = self.cmb_ledger_scope.currentData() or "districts"
        ledger = self.storage.monthly_ledger
        target_dict = ledger.setdefault(scope, {})
        try:
            for r in range(self.tbl_ledger_edit.rowCount()):
                key_name = self.tbl_ledger_edit.item(r, 1).text().strip()
                bt = float(self.tbl_ledger_edit.item(r, 2).text() or 0)
                ba = float(self.tbl_ledger_edit.item(r, 3).text() or 0)
                pt = float(self.tbl_ledger_edit.item(r, 4).text() or 0)
                pa = float(self.tbl_ledger_edit.item(r, 5).text() or 0)
                target_dict.setdefault(key_name, {})[m_key] = {
                    "base_target": round(bt, 6),
                    "base_actual": round(ba, 6),
                    "profit_target": round(pt, 6),
                    "profit_actual": round(pa, 6),
                }
        except ValueError:
            QMessageBox.warning(self, "格式错误", "请确保台账数值列均为有效数字。")
            return
        self.storage.update_monthly_ledger(ledger)
        self._refresh_target_completion_page(animate=True)
        self.toast.show_message(f"✓  {m_key}月台账数据已保存并实时重算")

    def _on_export_monthly_ledger_template(self) -> None:
        out, _ = QFileDialog.getSaveFileName(self, "保存 1-12 月台账模板", "月度目标与完成台账模板.xlsx", "Excel (*.xlsx)")
        if out:
            self.storage.export_monthly_ledger_template(out)
            self.toast.show_message("✓  1-12 月台账模板已保存")

    def _on_import_monthly_ledger(self) -> None:
        fp, _ = QFileDialog.getOpenFileName(self, "选择月度台账 Excel", "", "Excel (*.xlsx *.xlsm)")
        if fp:
            try:
                dn, sn = self.storage.import_monthly_ledger_excel(fp)
                self._load_ledger_editor_table()
                self._refresh_target_completion_page(animate=True)
                self.toast.show_message(f"✓  已批量导入月度台账（片区 {dn} 条 · 分站 {sn} 条）")
            except Exception as exc:
                QMessageBox.critical(self, "导入失败", str(exc))
