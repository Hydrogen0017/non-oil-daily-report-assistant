"""
精致微动效组件库（PySide6 / Qt6）：
配色极简克制（纯白卡片 + 浅灰底 + 商务深蓝单主色），动效丝滑流畅（60fps QPropertyAnimation / QPainter）：
- ShimmerButton: 悬浮斜向高光扫光动效 + 轻盈阴影抬升
- AnimatedKpiCard: 数值平滑滚动递增 + 极细进度条丝滑展开 + 悬浮卡片轻浮
- AnimatedDropZone: 拖入时虚线边框流动动效 + 导入成功涟漪光环反馈
- SlidingNavRail: 左侧导航滑动指示条平滑跟随
- AnimatedStackedWidget: 页面切换淡入淡出过渡
- FloatingToast: 顶部悬浮胶囊轻提示（滑入 + 淡出）
"""

import os
from typing import Callable, List, Optional, Tuple

from PySide6.QtCore import (
    QEasingCurve,
    QPoint,
    QPointF,
    QPropertyAnimation,
    QRectF,
    Qt,
    QTimer,
    QVariantAnimation,
    Signal,
)
from PySide6.QtGui import (
    QColor,
    QDragEnterEvent,
    QDropEvent,
    QFont,
    QLinearGradient,
    QPainter,
    QPainterPath,
    QPen,
)
from PySide6.QtWidgets import (
    QFrame,
    QGraphicsDropShadowEffect,
    QGraphicsOpacityEffect,
    QHBoxLayout,
    QLabel,
    QPushButton,
    QStackedWidget,
    QVBoxLayout,
    QWidget,
)


def apply_soft_shadow(widget: QWidget, blur: int = 18, y_offset: int = 4, alpha: int = 18) -> QGraphicsDropShadowEffect:
    eff = QGraphicsDropShadowEffect(widget)
    eff.setBlurRadius(blur)
    eff.setOffset(0, y_offset)
    eff.setColor(QColor(15, 23, 42, alpha))
    widget.setGraphicsEffect(eff)
    return eff


class ShimmerButton(QPushButton):
    """商务深蓝主按钮：悬浮时触发一道丝滑的斜向玻璃流光扫过，克制而高级。"""

    def __init__(self, text: str = "", parent=None):
        super().__init__(text, parent)
        self._sheen_pos = -0.4
        self._sheen_active = False
        self.setCursor(Qt.CursorShape.PointingHandCursor)

        self._anim = QVariantAnimation(self)
        self._anim.setDuration(680)
        self._anim.setStartValue(-0.35)
        self._anim.setEndValue(1.35)
        self._anim.setEasingCurve(QEasingCurve.Type.OutCubic)
        self._anim.valueChanged.connect(self._on_sheen_step)
        self._anim.finished.connect(self._on_sheen_end)

    def _on_sheen_step(self, val: float) -> None:
        self._sheen_pos = float(val)
        self.update()

    def _on_sheen_end(self) -> None:
        self._sheen_active = False
        self.update()

    def enterEvent(self, event) -> None:
        if self.isEnabled():
            self._sheen_active = True
            self._anim.stop()
            self._anim.start()
        super().enterEvent(event)

    def paintEvent(self, event) -> None:
        super().paintEvent(event)
        if not self._sheen_active or not self.isEnabled():
            return
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        rect = QRectF(self.rect())
        clip = QPainterPath()
        clip.addRoundedRect(rect, 9, 9)
        p.setClipPath(clip)

        w, h = rect.width(), rect.height()
        cx = w * self._sheen_pos
        band = w * 0.32
        grad = QLinearGradient(cx - band, 0, cx + band, h * 0.65)
        grad.setColorAt(0.0, QColor(255, 255, 255, 0))
        grad.setColorAt(0.5, QColor(255, 255, 255, 68))
        grad.setColorAt(1.0, QColor(255, 255, 255, 0))
        p.fillRect(rect, grad)
        p.end()


class SmoothProgressBar(QWidget):
    """极细 4px 商务单色平滑进度条（支持 60fps 丝滑缓动展开）。"""

    def __init__(self, bar_color: str = "#1D4ED8", track_color: str = "#EBF0F7", parent=None):
        super().__init__(parent)
        self._value = 0.0
        self._bar_color = QColor(bar_color)
        self._track_color = QColor(track_color)
        self.setFixedHeight(5)

        self._anim = QVariantAnimation(self)
        self._anim.setDuration(680)
        self._anim.setEasingCurve(QEasingCurve.Type.OutExpo)
        self._anim.valueChanged.connect(self._on_step)

    def _on_step(self, v: float) -> None:
        self._value = float(v)
        self.update()

    def animate_to(self, target_0_to_1: float) -> None:
        clamped = max(0.0, min(1.0, float(target_0_to_1)))
        self._anim.stop()
        self._anim.setStartValue(self._value)
        self._anim.setEndValue(clamped)
        self._anim.start()

    def set_immediate(self, target_0_to_1: float) -> None:
        self._anim.stop()
        self._value = max(0.0, min(1.0, float(target_0_to_1)))
        self.update()

    def paintEvent(self, event) -> None:
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        r = QRectF(self.rect())
        rad = r.height() / 2.0

        track = QPainterPath()
        track.addRoundedRect(r, rad, rad)
        p.fillPath(track, self._track_color)

        if self._value > 0.002:
            fill_w = max(r.height(), r.width() * self._value)
            fill_path = QPainterPath()
            fill_path.addRoundedRect(QRectF(0, 0, fill_w, r.height()), rad, rad)
            grad = QLinearGradient(0, 0, fill_w, 0)
            grad.setColorAt(0.0, self._bar_color)
            lighter = QColor(self._bar_color)
            lighter = lighter.lighter(122)
            grad.setColorAt(1.0, lighter)
            p.fillPath(fill_path, grad)
        p.end()


class AnimatedKpiCard(QFrame):
    """简洁纯白 KPI 卡片：悬浮轻抬阴影 + 数值滚动动效 + 极细平滑进度条。"""

    def __init__(self, title: str, accent_color: str = "#1D4ED8", parent=None):
        super().__init__(parent)
        self.setProperty("class", "KpiCard")
        self._accent = accent_color
        self._num_val = 0.0
        self._formatter: Callable[[float], str] = lambda v: f"{v:.1f}"

        self._shadow = apply_soft_shadow(self, blur=16, y_offset=3, alpha=16)
        self._shadow_anim = QPropertyAnimation(self._shadow, b"blurRadius", self)
        self._shadow_anim.setDuration(180)
        self._shadow_anim.setEasingCurve(QEasingCurve.Type.OutCubic)

        self._num_anim = QVariantAnimation(self)
        self._num_anim.setDuration(640)
        self._num_anim.setEasingCurve(QEasingCurve.Type.OutExpo)
        self._num_anim.valueChanged.connect(self._on_num_step)

        lay = QVBoxLayout(self)
        lay.setContentsMargins(18, 14, 18, 14)
        lay.setSpacing(6)

        top = QHBoxLayout()
        self.lbl_title = QLabel(title)
        self.lbl_title.setStyleSheet("color: #64748B; font-size: 12px; font-weight: 500; background: transparent;")
        self.lbl_badge = QLabel("")
        self.lbl_badge.setStyleSheet(
            f"color: {accent_color}; background-color: #EFF4FF; border-radius: 9px;"
            "padding: 2px 8px; font-size: 11.5px; font-weight: bold;"
        )
        self.lbl_badge.setVisible(False)
        top.addWidget(self.lbl_title)
        top.addStretch()
        top.addWidget(self.lbl_badge)
        lay.addLayout(top)

        self.lbl_value = QLabel("—")
        self.lbl_value.setStyleSheet("color: #0F172A; font-size: 22px; font-weight: bold; background: transparent;")
        lay.addWidget(self.lbl_value)

        self.progress = SmoothProgressBar(bar_color=accent_color, track_color="#EEF2F7")
        lay.addWidget(self.progress)

        self.lbl_sub = QLabel("拖入日报文件夹即可自动计算")
        self.lbl_sub.setStyleSheet("color: #94A3B8; font-size: 11.5px; background: transparent;")
        lay.addWidget(self.lbl_sub)

    def _on_num_step(self, v: float) -> None:
        self._num_val = float(v)
        self.lbl_value.setText(self._formatter(self._num_val))

    def set_metric_number(
        self,
        target_value: float,
        formatter: Callable[[float], str],
        badge_text: str,
        progress_ratio: float,
        sub_text: str,
        animate: bool = True,
    ) -> None:
        self._formatter = formatter
        self.lbl_badge.setText(badge_text)
        self.lbl_badge.setVisible(bool(badge_text))
        self.lbl_sub.setText(sub_text)
        if animate:
            self._num_anim.stop()
            self._num_anim.setStartValue(0.0 if self.lbl_value.text() == "—" else self._num_val)
            self._num_anim.setEndValue(float(target_value))
            self._num_anim.start()
            self.progress.animate_to(progress_ratio)
        else:
            self._num_anim.stop()
            self._num_val = float(target_value)
            self.lbl_value.setText(formatter(self._num_val))
            self.progress.set_immediate(progress_ratio)

    def set_metric_text(
        self,
        text: str,
        badge_text: str,
        progress_ratio: float,
        sub_text: str,
        animate: bool = True,
    ) -> None:
        self._num_anim.stop()
        self.lbl_value.setText(text)
        self.lbl_badge.setText(badge_text)
        self.lbl_badge.setVisible(bool(badge_text))
        self.lbl_sub.setText(sub_text)
        if animate:
            self.progress.animate_to(progress_ratio)
        else:
            self.progress.set_immediate(progress_ratio)

    def enterEvent(self, event) -> None:
        self._shadow_anim.stop()
        self._shadow_anim.setStartValue(self._shadow.blurRadius())
        self._shadow_anim.setEndValue(28)
        self._shadow.setColor(QColor(29, 78, 216, 26))
        self._shadow_anim.start()
        super().enterEvent(event)

    def leaveEvent(self, event) -> None:
        self._shadow_anim.stop()
        self._shadow_anim.setStartValue(self._shadow.blurRadius())
        self._shadow_anim.setEndValue(16)
        self._shadow.setColor(QColor(15, 23, 42, 16))
        self._shadow_anim.start()
        super().leaveEvent(event)


class AnimatedDropZone(QFrame):
    """
    简洁白底拖拽导入卡片：
    - 悬浮或拖入文件时，自绘虚线边框平滑流动（Marching Ants 动效）
    - 加载成功时，触发柔和的浅蓝扩散涟漪反馈
    """

    folder_dropped = Signal(str)
    files_dropped = Signal(list)
    clicked = Signal()

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setAcceptDrops(True)
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setMinimumHeight(82)
        self.setStyleSheet("background: transparent; border: none;")

        self._hovered = False
        self._dragging = False
        self._loaded = False
        self._loading = False
        self._dash_offset = 0.0
        self._pulse_progress = 1.0  # < 1.0 时绘制成功扩散光环

        self._dash_timer = QTimer(self)
        self._dash_timer.setInterval(30)
        self._dash_timer.timeout.connect(self._tick_dash)

        self._pulse_anim = QVariantAnimation(self)
        self._pulse_anim.setDuration(650)
        self._pulse_anim.setStartValue(0.0)
        self._pulse_anim.setEndValue(1.0)
        self._pulse_anim.setEasingCurve(QEasingCurve.Type.OutCubic)
        self._pulse_anim.valueChanged.connect(self._on_pulse_step)

        outer = QVBoxLayout(self)
        outer.setContentsMargins(20, 13, 20, 13)
        outer.setSpacing(8)

        lay = QHBoxLayout()
        lay.setSpacing(14)

        self.icon_badge = QLabel("↑")
        self.icon_badge.setFixedSize(44, 44)
        self.icon_badge.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.icon_badge.setStyleSheet(
            "background-color: #EFF4FF; color: #1D4ED8; border-radius: 12px;"
            "font-size: 20px; font-weight: bold; border: 1px solid #DBEAFE;"
        )
        lay.addWidget(self.icon_badge)

        tbox = QVBoxLayout()
        tbox.setSpacing(2)
        self.lbl_main = QLabel("拖入当天日报文件夹，或点击一键选择")
        self.lbl_main.setStyleSheet("font-size: 14.5px; font-weight: bold; color: #0F172A; background: transparent;")
        self.lbl_sub = QLabel("自动识别：当期全 · 当期零 · 养车卡 · 电子券 · 省公司券匹配 · CRM（可选），松手即刻完成计算")
        self.lbl_sub.setStyleSheet("font-size: 12px; color: #64748B; background: transparent;")
        tbox.addWidget(self.lbl_main)
        tbox.addWidget(self.lbl_sub)
        lay.addLayout(tbox, 1)

        self.lbl_pct = QLabel("")
        self.lbl_pct.setStyleSheet(
            "color: #1D4ED8; background-color: #EFF4FF; border-radius: 10px;"
            "padding: 3px 10px; font-size: 12px; font-weight: bold;"
        )
        self.lbl_pct.setVisible(False)
        lay.addWidget(self.lbl_pct)

        self.btn_pick = QPushButton("选择文件夹")
        self.btn_pick.setFixedHeight(34)
        self.btn_pick.setStyleSheet(
            "QPushButton { background-color: #FFFFFF; color: #1D4ED8; border: 1px solid #BFDBFE; border-radius: 8px; padding: 0 14px; font-weight: bold; }"
            "QPushButton:hover { background-color: #EFF4FF; border-color: #1D4ED8; }"
            "QPushButton:disabled { background-color: #F1F5F9; color: #94A3B8; border-color: #E2E8F0; }"
        )
        self.btn_pick.clicked.connect(self.clicked.emit)
        lay.addWidget(self.btn_pick)
        outer.addLayout(lay)

        # 内嵌平滑进度条（后台读取表格时动态展示）
        self.progress_bar = SmoothProgressBar(bar_color="#1D4ED8", track_color="#E2E8F0")
        self.progress_bar.setFixedHeight(5)
        self.progress_bar.setVisible(False)
        outer.addWidget(self.progress_bar)

    def start_loading(self, title: str = "正在后台解析日报数据，界面保持流畅响应...") -> None:
        self._loading = True
        self.btn_pick.setEnabled(False)
        self.lbl_main.setText(title)
        self.lbl_sub.setText("正在初始化任务...")
        self.lbl_pct.setText("5%")
        self.lbl_pct.setVisible(True)
        self.icon_badge.setText("⋯")
        self.icon_badge.setStyleSheet(
            "background-color: #EFF4FF; color: #1D4ED8; border-radius: 12px;"
            "font-size: 20px; font-weight: bold; border: 1px solid #93C5FD;"
        )
        self.progress_bar.set_immediate(0.05)
        self.progress_bar.setVisible(True)
        self._dash_timer.start()
        self.update()

    def set_progress(self, pct: int, stage_text: str) -> None:
        pct_c = max(0, min(100, int(pct)))
        self.lbl_sub.setText(stage_text)
        self.lbl_pct.setText(f"{pct_c}%")
        self.progress_bar.animate_to(pct_c / 100.0)

    def stop_loading(self, failed_msg: Optional[str] = None) -> None:
        self._loading = False
        self.btn_pick.setEnabled(True)
        self.lbl_pct.setVisible(False)
        self.progress_bar.setVisible(False)
        if not self._hovered and not self._dragging:
            self._dash_timer.stop()
        if failed_msg:
            self.icon_badge.setText("!")
            self.icon_badge.setStyleSheet(
                "background-color: #FEF2F2; color: #DC2626; border-radius: 12px;"
                "font-size: 18px; font-weight: bold; border: 1px solid #FECACA;"
            )
            self.lbl_main.setText("读取失败，请检查文件后重试")
            self.lbl_sub.setText(failed_msg)
        self.update()

    def _tick_dash(self) -> None:
        self._dash_offset = (self._dash_offset + 0.7) % 16.0
        self.update()

    def _on_pulse_step(self, v: float) -> None:
        self._pulse_progress = float(v)
        self.update()

    def set_loaded_folder(self, folder: str, hit_cnt: int, trigger_pulse: bool = True) -> None:
        self.stop_loading()
        self._loaded = True
        short = os.path.basename(folder.rstrip("\\/")) or folder
        self.lbl_main.setText(f"已加载目录：{short}（自动识别 {hit_cnt} 个数据源并完成计算）")
        self.lbl_sub.setText(f"{folder}   ·   拖入新目录可替换，或点击下方标签单独更换文件")
        self.icon_badge.setText("✓")
        self.icon_badge.setStyleSheet(
            "background-color: #ECFDF5; color: #059669; border-radius: 12px;"
            "font-size: 20px; font-weight: bold; border: 1px solid #A7F3D0;"
        )
        if trigger_pulse:
            self._pulse_anim.stop()
            self._pulse_anim.start()
        self.update()

    def paintEvent(self, event) -> None:
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        rect = QRectF(self.rect()).adjusted(1.5, 1.5, -1.5, -1.5)
        path = QPainterPath()
        path.addRoundedRect(rect, 12, 12)

        if self._dragging or self._loading:
            bg = QColor("#EFF6FF")
            border_c = QColor("#1D4ED8")
            width = 1.8
        elif self._hovered:
            bg = QColor("#F8FAFF")
            border_c = QColor("#3B82F6")
            width = 1.6
        else:
            bg = QColor("#FAFBFD")
            border_c = QColor("#CBD5E1") if not self._loaded else QColor("#93C5FD")
            width = 1.3

        p.fillPath(path, bg)

        pen = QPen(border_c, width)
        pen.setStyle(Qt.PenStyle.CustomDashLine)
        pen.setDashPattern([5, 4])
        pen.setDashOffset(self._dash_offset)
        p.setPen(pen)
        p.drawPath(path)

        # 成功加载涟漪扫光反馈
        if self._pulse_progress < 0.99:
            alpha = int((1.0 - self._pulse_progress) * 90)
            p.setClipPath(path)
            cx = rect.width() * self._pulse_progress
            band = rect.width() * 0.25
            grad = QLinearGradient(cx - band, 0, cx + band, 0)
            grad.setColorAt(0.0, QColor(29, 78, 216, 0))
            grad.setColorAt(0.5, QColor(37, 99, 235, alpha))
            grad.setColorAt(1.0, QColor(29, 78, 216, 0))
            p.fillRect(rect, grad)
        p.end()

    def enterEvent(self, event) -> None:
        self._hovered = True
        self._dash_timer.start()
        self.update()
        super().enterEvent(event)

    def leaveEvent(self, event) -> None:
        self._hovered = False
        if not self._dragging and not self._loading:
            self._dash_timer.stop()
        self.update()
        super().leaveEvent(event)

    def mousePressEvent(self, event) -> None:
        if not self._loading and event.button() == Qt.MouseButton.LeftButton:
            self.clicked.emit()
        super().mousePressEvent(event)

    def dragEnterEvent(self, event: QDragEnterEvent) -> None:
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
            self._dragging = True
            self._dash_timer.start()
            self.update()

    def dragLeaveEvent(self, event) -> None:
        self._dragging = False
        if not self._hovered:
            self._dash_timer.stop()
        self.update()

    def dropEvent(self, event: QDropEvent) -> None:
        self._dragging = False
        if not self._hovered:
            self._dash_timer.stop()
        self.update()
        urls = [u.toLocalFile() for u in event.mimeData().urls() if u.isLocalFile()]
        if not urls:
            return
        dirs = [u for u in urls if os.path.isdir(u)]
        if dirs:
            self.folder_dropped.emit(dirs[0])
        else:
            self.files_dropped.emit(urls)


class SlidingNavList(QWidget):
    """带丝滑滑动指示胶囊的简洁侧边导航。"""

    current_changed = Signal(int)

    def __init__(self, items: List[Tuple[str, str]], parent=None):
        super().__init__(parent)
        self._buttons: List[QPushButton] = []
        self._current_idx = 0

        # 滑动浅蓝底块 + 左侧深蓝竖条指示器
        self._pill = QFrame(self)
        self._pill.setStyleSheet(
            "background-color: #EFF4FF; border-radius: 10px; border-left: 3.5px solid #1D4ED8;"
        )
        self._pill.lower()

        self._pill_anim = QPropertyAnimation(self._pill, b"geometry", self)
        self._pill_anim.setDuration(240)
        self._pill_anim.setEasingCurve(QEasingCurve.Type.OutCubic)

        lay = QVBoxLayout(self)
        lay.setContentsMargins(12, 4, 12, 4)
        lay.setSpacing(6)

        for idx, (icon_txt, label) in enumerate(items):
            btn = QPushButton(f"  {icon_txt}   {label}")
            btn.setCheckable(True)
            btn.setFixedHeight(42)
            btn.setCursor(Qt.CursorShape.PointingHandCursor)
            btn.setStyleSheet(self._btn_style(idx == 0))
            btn.clicked.connect(lambda checked=False, i=idx: self.set_current_index(i, animate=True))
            lay.addWidget(btn)
            self._buttons.append(btn)
        lay.addStretch()

    def _btn_style(self, active: bool) -> str:
        if active:
            return (
                "QPushButton { background: transparent; border: none; text-align: left; padding-left: 14px;"
                " color: #1D4ED8; font-size: 13.5px; font-weight: bold; }"
            )
        return (
            "QPushButton { background: transparent; border: none; border-radius: 10px; text-align: left; padding-left: 14px;"
            " color: #475569; font-size: 13.5px; font-weight: 500; }"
            "QPushButton:hover { background-color: #F1F5F9; color: #0F172A; }"
        )

    def showEvent(self, event) -> None:
        super().showEvent(event)
        QTimer.singleShot(0, lambda: self._sync_pill(animate=False))

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        self._sync_pill(animate=False)

    def set_current_index(self, idx: int, animate: bool = True) -> None:
        if idx < 0 or idx >= len(self._buttons):
            return
        self._current_idx = idx
        for i, b in enumerate(self._buttons):
            b.setStyleSheet(self._btn_style(i == idx))
        self._sync_pill(animate=animate)
        self.current_changed.emit(idx)

    def _sync_pill(self, animate: bool) -> None:
        if not self._buttons:
            return
        tgt = self._buttons[self._current_idx].geometry()
        if tgt.width() <= 0:
            return
        if animate and self._pill.width() > 0:
            self._pill_anim.stop()
            self._pill_anim.setStartValue(self._pill.geometry())
            self._pill_anim.setEndValue(tgt)
            self._pill_anim.start()
        else:
            self._pill.setGeometry(tgt)


class AnimatedStackedWidget(QStackedWidget):
    """切换页面时带平滑淡入动效的容器。"""

    def __init__(self, parent=None):
        super().__init__(parent)
        self._fade_anim: Optional[QPropertyAnimation] = None

    def set_current_animated(self, index: int) -> None:
        if index == self.currentIndex():
            return
        self.setCurrentIndex(index)
        w = self.widget(index)
        if w is None:
            return
        eff = QGraphicsOpacityEffect(w)
        w.setGraphicsEffect(eff)
        eff.setOpacity(0.0)
        anim = QPropertyAnimation(eff, b"opacity", self)
        anim.setDuration(220)
        anim.setStartValue(0.0)
        anim.setEndValue(1.0)
        anim.setEasingCurve(QEasingCurve.Type.OutCubic)
        anim.finished.connect(lambda: w.setGraphicsEffect(None))
        self._fade_anim = anim
        anim.start()


class FloatingToast(QFrame):
    """顶部居中悬浮轻提示胶囊（滑入 + 自动淡出，不打断操作）。"""

    def __init__(self, parent: QWidget):
        super().__init__(parent)
        self.setStyleSheet(
            "QFrame { background-color: #0F172A; border-radius: 20px; border: 1px solid #334155; }"
        )
        apply_soft_shadow(self, blur=24, y_offset=6, alpha=45)
        lay = QHBoxLayout(self)
        lay.setContentsMargins(18, 9, 18, 9)
        self.lbl = QLabel("")
        self.lbl.setStyleSheet("color: #FFFFFF; font-size: 13px; font-weight: 500; background: transparent;")
        lay.addWidget(self.lbl)
        self.hide()

        self._hide_timer = QTimer(self)
        self._hide_timer.setSingleShot(True)
        self._hide_timer.timeout.connect(self._fade_out)
        self._pos_anim: Optional[QPropertyAnimation] = None

    def show_message(self, text: str, duration_ms: int = 2300) -> None:
        self.lbl.setText(text)
        self.adjustSize()
        pw = self.parentWidget().width() if self.parentWidget() else 1200
        ph = self.parentWidget().height() if self.parentWidget() else 800
        # 居中于右侧内容区底部滑入，绝不遮挡顶部步骤栏
        x = max(230, 218 + (pw - 218 - self.width()) // 2)
        target_y = ph - self.height() - 24
        self.move(x, ph + 10)
        self.show()
        self.raise_()

        anim = QPropertyAnimation(self, b"pos", self)
        anim.setDuration(260)
        anim.setStartValue(QPoint(x, ph + 10))
        anim.setEndValue(QPoint(x, target_y))
        anim.setEasingCurve(QEasingCurve.Type.OutCubic)
        self._pos_anim = anim
        anim.start()
        self._hide_timer.start(duration_ms)

    def _fade_out(self) -> None:
        x = self.x()
        ph = self.parentWidget().height() if self.parentWidget() else 800
        anim = QPropertyAnimation(self, b"pos", self)
        anim.setDuration(220)
        anim.setStartValue(self.pos())
        anim.setEndValue(QPoint(x, ph + 16))
        anim.setEasingCurve(QEasingCurve.Type.InCubic)
        anim.finished.connect(self.hide)
        self._pos_anim = anim
        anim.start()
