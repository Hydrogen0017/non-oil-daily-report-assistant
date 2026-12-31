"""
ui_effects.py — Codex × Grok Bot 极简黑白高定动效引擎（PySide6 / Qt6）

核心亮点：
1. SpringBotAvatar：参考 120Hz 子步阻尼弹簧物理与表情状态机（idle / curious / thinking /
   celebrate / error / playful），支持鼠标视线追踪、自然眨眼、挤压拉伸（squash & stretch）、
   跳跃冲量与表情切换（完全原创极简几何造型）。
2. SmoothProgressBar：60fps 极细曜石黑丝滑进度条（含加载微光脉冲）。
3. ShimmerButton：Codex 风格曜石黑主按钮，悬浮时划过克制银白扫光。
4. AnimatedKpiCard：极简白底细描边指标卡，数字平滑滚动 + 极细黑曜石进度线。
5. AnimatedDropZone：Grok / Codex 风格指令卡式导入区，内置 SpringBotAvatar 实时状态联动、
   拖拽微动边框与平滑阶段进度条。
6. SlidingNavList：弹簧感极简侧边导航栏（软灰胶囊 + 左侧黑曜石细指示条）。
7. AnimatedStackedWidget：丝滑淡入页面切换。
8. FloatingToast：底部居中黑曜石微胶囊提示条。
"""

import math
import os
import random
import time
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
    QBrush,
    QColor,
    QCursor,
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

FONT_FAMILY = "思源黑体"


def apply_soft_shadow(widget: QWidget, blur: int = 16, y_offset: int = 3, alpha: int = 12) -> QGraphicsDropShadowEffect:
    """极克制的轻薄纸感阴影（Codex 扁平美学）。"""
    eff = QGraphicsDropShadowEffect(widget)
    eff.setBlurRadius(blur)
    eff.setOffset(0, y_offset)
    eff.setColor(QColor(9, 9, 11, alpha))
    widget.setGraphicsEffect(eff)
    return eff


# =====================================================================
# 1. 120Hz 子步阻尼弹簧物理引擎 + 原创极简几何 Bot 动效组件
# =====================================================================
class _Spring1D:
    __slots__ = ("x", "v", "t")

    def __init__(self, x: float = 0.0):
        self.x = float(x)
        self.v = 0.0
        self.t = float(x)


def _step_spring(s: _Spring1D, freq: float, damp: float, dt: float) -> None:
    acc = -2.0 * damp * freq * s.v - (freq * freq) * (s.x - s.t)
    s.v += acc * dt
    s.x += s.v * dt
    if not math.isfinite(s.x) or not math.isfinite(s.v):
        s.x = s.t
        s.v = 0.0


class SpringBotAvatar(QWidget):
    """
    原创极简黑曜石几何 Bot 角色组件：
    - 120Hz 子步阻尼弹簧驱动：位移 (tx, ty)、倾角 (rot)、体积守恒挤压拉伸 (squash)、
      视线焦点 (gx, gy)、眼睑开合 (lid)、眼睛缩放 (eye_scale)
    - 6 种实时联动状态：idle / curious / thinking / celebrate / error / playful
    - 支持鼠标指针视线跟随（pointer_follow）与点击互动跳跃彩蛋
    """

    clicked = Signal()

    def __init__(
        self,
        size_px: int = 44,
        pointer_follow: bool = True,
        interactive: bool = True,
        dark_body: bool = True,
        parent=None,
    ):
        super().__init__(parent)
        self._size_px = size_px
        self._pointer_follow = pointer_follow
        self._interactive = interactive
        self._dark_body = dark_body

        self.setFixedSize(size_px, size_px)
        self.setAttribute(Qt.WidgetAttribute.WA_TranslucentBackground, True)
        if interactive:
            self.setCursor(Qt.CursorShape.PointingHandCursor)

        self._state = "idle"
        self._state_since = time.perf_counter()
        self._last_ts = self._state_since
        self._t0 = self._state_since
        self._hovered = False

        # 弹簧状态量
        self._s_tx = _Spring1D(0.0)
        self._s_ty = _Spring1D(0.0)
        self._s_rot = _Spring1D(0.0)
        self._s_squash = _Spring1D(1.0)
        self._s_gx = _Spring1D(0.0)
        self._s_gy = _Spring1D(0.0)
        self._s_lid = _Spring1D(1.0)
        self._s_eye = _Spring1D(1.0)

        # 自然眨眼与随机视线调度
        self._next_blink = self._state_since + random.uniform(2.2, 4.8)
        self._blink_until = 0.0
        self._next_gaze = self._state_since + random.uniform(1.8, 3.8)
        self._auto_gx = 0.0
        self._auto_gy = 0.0
        self._temp_revert_at = 0.0

        # 庆祝微粒子 [(angle, speed, birth_t)]
        self._sparks: List[Tuple[float, float, float]] = []

        self._timer = QTimer(self)
        self._timer.setInterval(16)  # ~60fps 渲染，内部 120Hz 子步积分
        self._timer.timeout.connect(self._tick)
        self._timer.start()

    def set_state(self, state: str, duration_sec: float = 0.0) -> None:
        now = time.perf_counter()
        prev = self._state
        self._state = state
        self._state_since = now
        self._temp_revert_at = (now + duration_sec) if duration_sec > 0 else 0.0

        # 状态切换赋予灵动的弹簧冲量（kick）
        if state == "celebrate":
            self._s_ty.v -= 5.8
            self._s_squash.v += 2.2
            self._s_rot.v += random.choice([-1, 1]) * 45.0
            self._sparks = [
                (i * (math.tau / 6.0) + random.uniform(-0.2, 0.2), random.uniform(0.8, 1.15), now)
                for i in range(6)
            ]
        elif state == "thinking":
            self._s_squash.v -= 1.0
            self._s_rot.v += 22.0
        elif state == "curious":
            self._s_ty.v -= 2.4
            self._s_eye.v += 1.5
        elif state == "error":
            self._s_tx.v += 7.5
            self._s_rot.v -= 55.0
        elif state == "playful":
            self._s_ty.v -= 4.8
            self._s_squash.v += 1.8
            self._s_rot.v += random.choice([-1, 1]) * 60.0
        elif state == "idle" and prev != "idle":
            self._s_ty.v -= 1.2

    def trigger_blink(self) -> None:
        now = time.perf_counter()
        self._blink_until = now + 0.125
        self._next_blink = now + random.uniform(2.6, 5.4)

    def trigger_poke(self) -> None:
        if self._state == "thinking":
            self._s_ty.v -= 3.2
            return
        nxt = random.choice(["celebrate", "playful", "curious"])
        self.set_state(nxt, duration_sec=1.6)
        self.trigger_blink()

    def enterEvent(self, event) -> None:
        self._hovered = True
        if self._state == "idle":
            self._s_ty.v -= 1.8
            self._s_eye.v += 0.9
        super().enterEvent(event)

    def leaveEvent(self, event) -> None:
        self._hovered = False
        super().leaveEvent(event)

    def mousePressEvent(self, event) -> None:
        if self._interactive and event.button() == Qt.MouseButton.LeftButton:
            self.trigger_poke()
            self.clicked.emit()
        super().mousePressEvent(event)

    def _compute_pointer_gaze(self) -> Tuple[float, float]:
        if not self._pointer_follow or not self.isVisible():
            return (0.0, 0.0)
        global_pos = QCursor.pos()
        center = self.mapToGlobal(QPoint(self.width() // 2, self.height() // 2))
        dx = (global_pos.x() - center.x()) / 260.0
        dy = (global_pos.y() - center.y()) / 220.0
        dist = math.hypot(dx, dy)
        if dist > 1.0:
            dx /= dist
            dy /= dist
        return (dx, dy)

    def _tick(self) -> None:
        now = time.perf_counter()
        dt_total = min(0.05, max(0.001, now - self._last_ts))
        self._last_ts = now

        if self._temp_revert_at > 0 and now >= self._temp_revert_at:
            self._temp_revert_at = 0.0
            self._state = "idle"
            self._state_since = now

        mt = now - self._t0
        dt_state = now - self._state_since

        # 1. 自然眨眼调度
        if now >= self._next_blink:
            self._blink_until = now + 0.12
            self._next_blink = now + (random.uniform(1.4, 2.8) if self._state == "curious" else random.uniform(2.8, 5.8))

        # 2. 自主视线漂移（无指针跟随或 thinking 状态时）
        if now >= self._next_gaze:
            if self._state == "thinking":
                self._auto_gx = random.choice([-1.0, 1.0]) * random.uniform(0.55, 1.0)
                self._auto_gy = -random.uniform(0.25, 0.75)
                self._next_gaze = now + random.uniform(0.65, 1.25)
            elif self._state == "curious":
                self._auto_gx = random.uniform(-0.85, 0.85)
                self._auto_gy = random.uniform(-0.55, 0.45)
                self._next_gaze = now + random.uniform(0.9, 1.7)
            else:
                self._auto_gx = random.uniform(-0.45, 0.45)
                self._auto_gy = random.uniform(-0.25, 0.25)
                self._next_gaze = now + random.uniform(2.2, 4.8)

        # 3. 各状态目标姿态（参照弹簧状态机理念）
        tx_t = 0.0
        ty_t = 0.0
        rot_t = 0.0
        sq_t = 1.0
        lid_t = 1.0
        eye_t = 1.0

        px, py = self._compute_pointer_gaze()
        gx_t = px * 0.75 + self._auto_gx * 0.25
        gy_t = py * 0.65 + self._auto_gy * 0.25

        if self._state == "idle":
            ty_t = math.sin(mt * 2.1) * 0.045
            rot_t = math.sin(mt * 1.15) * 2.2 + (px * 4.5 if self._hovered else px * 2.0)
            sq_t = 1.0 + math.sin(mt * 2.1) * 0.014
            if self._hovered:
                eye_t = 1.08
                ty_t -= 0.03
        elif self._state == "curious":
            ty_t = -0.05 + math.sin(mt * 3.0) * 0.035
            rot_t = 8.5 * math.sin(mt * 2.2) + px * 6.0
            sq_t = 1.02
            eye_t = 1.12
            gx_t = px if abs(px) > 0.05 else self._auto_gx
            gy_t = py if abs(py) > 0.05 else self._auto_gy
        elif self._state == "thinking":
            tx_t = math.sin(mt * 3.4) * 0.05
            ty_t = -abs(math.sin(mt * 3.4)) * 0.06
            rot_t = math.sin(mt * 2.4) * 7.5
            sq_t = 1.0 + math.sin(mt * 6.8) * 0.032
            gx_t = math.cos(mt * 3.6) * 0.75
            gy_t = -0.35 + math.sin(mt * 3.6) * 0.28
            eye_t = 0.96
        elif self._state == "celebrate":
            ty_t = -abs(math.sin(dt_state * 6.0)) * 0.11
            rot_t = math.sin(dt_state * 6.0) * 7.0
            sq_t = 1.0 + math.sin(dt_state * 12.0) * 0.035
            gx_t = 0.0
            gy_t = -0.25
            eye_t = 1.10
        elif self._state == "playful":
            tx_t = math.sin(mt * 4.2) * 0.06
            ty_t = -abs(math.sin(mt * 5.0)) * 0.08
            rot_t = math.sin(mt * 4.2) * 11.0
            sq_t = 1.0 + math.sin(mt * 5.0) * 0.028
            eye_t = 1.08
        elif self._state == "error":
            decay = math.exp(-dt_state * 3.2)
            tx_t = math.sin(dt_state * 28.0) * 0.12 * decay
            rot_t = math.sin(dt_state * 22.0) * 10.0 * decay
            sq_t = 0.96
            gx_t = 0.0
            gy_t = 0.25
            eye_t = 0.95

        # 眨眼覆盖 lid
        if now < self._blink_until and self._state not in ("celebrate", "error"):
            lid_t = 0.06

        self._s_tx.t = tx_t
        self._s_ty.t = ty_t
        self._s_rot.t = rot_t
        self._s_squash.t = sq_t
        self._s_gx.t = gx_t
        self._s_gy.t = gy_t
        self._s_lid.t = lid_t
        self._s_eye.t = eye_t

        # 4. 120Hz 子步阻尼弹簧积分
        sub_dt = 1.0 / 120.0
        steps = max(1, math.ceil(dt_total / sub_dt))
        h = dt_total / steps
        for _ in range(steps):
            _step_spring(self._s_tx, 14.0, 0.72, h)
            _step_spring(self._s_ty, 14.0, 0.65, h)
            _step_spring(self._s_rot, 12.5, 0.68, h)
            _step_spring(self._s_squash, 18.0, 0.58, h)
            _step_spring(self._s_gx, 16.0, 0.78, h)
            _step_spring(self._s_gy, 16.0, 0.78, h)
            _step_spring(self._s_lid, 36.0, 0.85, h)
            _step_spring(self._s_eye, 18.0, 0.72, h)

        # 清理过期庆祝粒子
        if self._sparks:
            self._sparks = [sp for sp in self._sparks if (now - sp[2]) < 0.75]

        self.update()

    def paintEvent(self, event) -> None:
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        now = time.perf_counter()

        w = float(self.width())
        h = float(self.height())
        cx = w * 0.5
        cy = h * 0.5
        unit = min(w, h)

        # 1. thinking 状态的极简轨道微弧（Codex / Grok 质感）
        if self._state == "thinking":
            ring_r = unit * 0.455
            angle_deg = (now * 210.0) % 360.0
            pen_bg = QPen(QColor("#E4E4E7"), max(1.4, unit * 0.032))
            p.setPen(pen_bg)
            p.setBrush(Qt.BrushStyle.NoBrush)
            p.drawEllipse(QPointF(cx, cy), ring_r, ring_r)

            pen_arc = QPen(QColor("#09090B"), max(1.8, unit * 0.042), Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap)
            p.setPen(pen_arc)
            arc_rect = QRectF(cx - ring_r, cy - ring_r, ring_r * 2.0, ring_r * 2.0)
            p.drawArc(arc_rect, int(-angle_deg * 16), int(-95 * 16))

        # 2. celebrate 状态的极简黑曜石星点扩散
        if self._sparks:
            for ang, spd, born in self._sparks:
                age = (now - born) / 0.75
                if 0.0 <= age <= 1.0:
                    ease = 1.0 - (1.0 - age) ** 3
                    dist = unit * (0.34 + 0.16 * ease * spd)
                    sx_p = cx + math.cos(ang) * dist
                    sy_p = cy + math.sin(ang) * dist
                    alpha = int((1.0 - age) * 210)
                    dot_r = max(1.1, unit * 0.036 * (1.0 - age * 0.5))
                    p.setPen(Qt.PenStyle.NoPen)
                    p.setBrush(QColor(9, 9, 11, alpha))
                    p.drawEllipse(QPointF(sx_p, sy_p), dot_r, dot_r)

        # 3. 角色主体变换（平移 + 旋转 + 体积守恒挤压拉伸）
        p.save()
        p.translate(cx + self._s_tx.x * unit, cy + self._s_ty.x * unit)
        p.rotate(self._s_rot.x)
        sq = max(0.84, min(1.18, self._s_squash.x))
        p.scale(sq, 1.0 / sq)

        # 4. 原创极简“微呼吸几何超椭圆”身体（纯粹黑曜石 / 纸白，零外部素材）
        body_r = unit * (0.365 if self._state == "thinking" else 0.40)
        body_rect = QRectF(-body_r, -body_r * 0.94, body_r * 2.0, body_r * 1.88)
        corner = body_r * 0.76
        body_path = QPainterPath()
        body_path.addRoundedRect(body_rect, corner, corner)

        if self._dark_body:
            # 极微弱顶部自然反光，保持纯粹黑曜石高级感
            grad = QLinearGradient(0, -body_r, 0, body_r)
            grad.setColorAt(0.0, QColor("#27272A"))
            grad.setColorAt(0.45, QColor("#111113"))
            grad.setColorAt(1.0, QColor("#09090B"))
            p.fillPath(body_path, QBrush(grad))
            p.setPen(QPen(QColor(255, 255, 255, 28), 1.0))
            p.drawPath(body_path)
            eye_color = QColor("#FAFAFA")
        else:
            p.fillPath(body_path, QColor("#FFFFFF"))
            p.setPen(QPen(QColor("#18181B"), 1.6))
            p.drawPath(body_path)
            eye_color = QColor("#09090B")

        # 5. 表情眼睛（受弹簧视线 gx/gy、lid、eye_scale 共同驱动）
        gaze_x = self._s_gx.x * body_r * 0.24
        gaze_y = self._s_gy.x * body_r * 0.18
        eye_sep = body_r * 0.36
        eye_w = body_r * 0.205 * self._s_eye.x
        eye_h = body_r * 0.30 * self._s_eye.x * max(0.08, self._s_lid.x)

        p.translate(gaze_x, gaze_y)

        if self._state == "celebrate":
            # 开心弯月笑眼 ^ ^
            pen_smile = QPen(eye_color, max(1.9, body_r * 0.13), Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap, Qt.PenJoinStyle.RoundJoin)
            p.setPen(pen_smile)
            p.setBrush(Qt.BrushStyle.NoBrush)
            for side in (-1.0, 1.0):
                ex = side * eye_sep
                arc_path = QPainterPath()
                arc_path.moveTo(ex - eye_w * 0.85, body_r * 0.05)
                arc_path.quadTo(ex, -body_r * 0.20, ex + eye_w * 0.85, body_r * 0.05)
                p.drawPath(arc_path)
        elif self._state == "error":
            # 轻微困惑 / 警示眼（一高一低略微斜视）
            p.setPen(Qt.PenStyle.NoPen)
            p.setBrush(eye_color)
            r_left = QRectF(-eye_sep - eye_w * 0.55, -eye_h * 0.45, eye_w * 1.1, eye_h * 0.75)
            r_right = QRectF(eye_sep - eye_w * 0.55, -eye_h * 0.62, eye_w * 1.1, eye_h * 1.15)
            p.drawRoundedRect(r_left, eye_w * 0.45, eye_w * 0.45)
            p.drawRoundedRect(r_right, eye_w * 0.45, eye_w * 0.45)
        elif self._state == "playful":
            # 俏皮眨一只眼（左眼圆润、右眼弯月）
            p.setPen(Qt.PenStyle.NoPen)
            p.setBrush(eye_color)
            r_left = QRectF(-eye_sep - eye_w * 0.55, -eye_h * 0.55, eye_w * 1.1, eye_h * 1.1)
            p.drawRoundedRect(r_left, eye_w * 0.55, eye_w * 0.55)
            pen_wink = QPen(eye_color, max(1.8, body_r * 0.125), Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap)
            p.setPen(pen_wink)
            p.setBrush(Qt.BrushStyle.NoBrush)
            wk = QPainterPath()
            wk.moveTo(eye_sep - eye_w * 0.8, body_r * 0.04)
            wk.quadTo(eye_sep, -body_r * 0.16, eye_sep + eye_w * 0.8, body_r * 0.04)
            p.drawPath(wk)
        else:
            # 标准极简胶囊眼（idle / curious / thinking）
            p.setPen(Qt.PenStyle.NoPen)
            p.setBrush(eye_color)
            for side in (-1.0, 1.0):
                ex = side * eye_sep
                # curious 状态微不对称增添生命感
                local_h = eye_h * (1.08 if (self._state == "curious" and side > 0) else 1.0)
                er = QRectF(ex - eye_w * 0.52, -local_h * 0.52, eye_w * 1.04, local_h * 1.04)
                rad = min(er.width(), er.height()) * 0.48
                p.drawRoundedRect(er, rad, rad)

        p.restore()
        p.end()


# =====================================================================
# 2. 极细曜石黑丝滑进度条（Codex / Grok 质感）
# =====================================================================
class SmoothProgressBar(QWidget):
    """60fps 丝滑缓动极细进度条（默认曜石黑，可选微光扫描）。"""

    def __init__(self, bar_color: str = "#18181B", track_color: str = "#E4E4E7", parent=None):
        super().__init__(parent)
        self._bar_color = QColor(bar_color)
        self._track_color = QColor(track_color)
        self._ratio = 0.0
        self._shimmer_pos = -0.3
        self._pulse_active = False
        self.setFixedHeight(4)

        self._anim = QVariantAnimation(self)
        self._anim.setDuration(420)
        self._anim.setEasingCurve(QEasingCurve.Type.OutCubic)
        self._anim.valueChanged.connect(self._on_val)

        self._pulse_timer = QTimer(self)
        self._pulse_timer.setInterval(24)
        self._pulse_timer.timeout.connect(self._tick_pulse)

    def _on_val(self, val: float) -> None:
        self._ratio = max(0.0, min(1.0, float(val)))
        self.update()

    def _tick_pulse(self) -> None:
        self._shimmer_pos += 0.032
        if self._shimmer_pos > 1.35:
            self._shimmer_pos = -0.35
        self.update()

    def set_pulsing(self, active: bool) -> None:
        self._pulse_active = active
        if active:
            self._pulse_timer.start()
        else:
            self._pulse_timer.stop()
            self.update()

    def set_bar_color(self, color: str) -> None:
        self._bar_color = QColor(color)
        self.update()

    def animate_to(self, ratio: float) -> None:
        target = max(0.0, min(1.0, float(ratio)))
        self._anim.stop()
        self._anim.setStartValue(self._ratio)
        self._anim.setEndValue(target)
        self._anim.start()

    def set_immediate(self, ratio: float) -> None:
        self._anim.stop()
        self._ratio = max(0.0, min(1.0, float(ratio)))
        self.update()

    def paintEvent(self, event) -> None:
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        r = QRectF(self.rect())
        radius = r.height() / 2.0

        p.setPen(Qt.PenStyle.NoPen)
        p.setBrush(self._track_color)
        p.drawRoundedRect(r, radius, radius)

        if self._ratio > 0.004:
            fw = max(r.height(), r.width() * self._ratio)
            fill_r = QRectF(0, 0, fw, r.height())
            path = QPainterPath()
            path.addRoundedRect(fill_r, radius, radius)
            p.fillPath(path, self._bar_color)

            if self._pulse_active:
                p.setClipPath(path)
                cx = fw * self._shimmer_pos
                band = max(24.0, fw * 0.28)
                grad = QLinearGradient(cx - band, 0, cx + band, 0)
                grad.setColorAt(0.0, QColor(255, 255, 255, 0))
                grad.setColorAt(0.5, QColor(255, 255, 255, 95))
                grad.setColorAt(1.0, QColor(255, 255, 255, 0))
                p.fillRect(fill_r, grad)
        p.end()


# =====================================================================
# 3. Codex 曜石黑微光按钮
# =====================================================================
class ShimmerButton(QPushButton):
    """克制优雅的 Codex 黑曜石按钮：悬浮时掠过一道极柔和银白高光。"""

    def __init__(self, text: str = "", parent=None):
        super().__init__(text, parent)
        self._sheen = -0.35
        self.setCursor(Qt.CursorShape.PointingHandCursor)

        self._anim = QVariantAnimation(self)
        self._anim.setDuration(520)
        self._anim.setStartValue(-0.35)
        self._anim.setEndValue(1.35)
        self._anim.setEasingCurve(QEasingCurve.Type.InOutSine)
        self._anim.valueChanged.connect(self._on_sheen)

    def _on_sheen(self, v: float) -> None:
        self._sheen = float(v)
        self.update()

    def enterEvent(self, event) -> None:
        if self.isEnabled():
            self._anim.stop()
            self._anim.start()
        super().enterEvent(event)

    def paintEvent(self, event) -> None:
        super().paintEvent(event)
        if not self.isEnabled() or not (-0.30 < self._sheen < 1.30):
            return
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        rect = QRectF(self.rect())
        path = QPainterPath()
        path.addRoundedRect(rect, 9, 9)
        p.setClipPath(path)

        cx = rect.width() * self._sheen
        band = rect.width() * 0.30
        grad = QLinearGradient(cx - band, 0, cx + band, rect.height())
        grad.setColorAt(0.0, QColor(255, 255, 255, 0))
        grad.setColorAt(0.5, QColor(255, 255, 255, 42))
        grad.setColorAt(1.0, QColor(255, 255, 255, 0))
        p.fillRect(rect, grad)
        p.end()


# =====================================================================
# 4. 极简黑白细框 KPI 指标卡（数字滚动 + 极细黑曜石进度线）
# =====================================================================
class AnimatedKpiCard(QFrame):
    """Codex 极简白纸卡片：扁平细框、悬浮描边微亮、平滑数字滚动。"""

    def __init__(self, title: str, accent_color: str = "#18181B", parent=None):
        super().__init__(parent)
        self._accent = accent_color
        self._current_num = 0.0
        self._formatter: Callable[[float], str] = lambda v: f"{v:.1f}"
        self._hovered = False

        self.setProperty("class", "KpiCard")
        self.setMinimumHeight(106)

        lay = QVBoxLayout(self)
        lay.setContentsMargins(18, 14, 18, 14)
        lay.setSpacing(6)

        top = QHBoxLayout()
        top.setSpacing(6)
        self.lbl_title = QLabel(title)
        self.lbl_title.setStyleSheet("color: #71717A; font-size: 12px; font-weight: 500; background: transparent;")
        top.addWidget(self.lbl_title)
        top.addStretch()

        self.lbl_badge = QLabel("")
        self.lbl_badge.setStyleSheet(
            "color: #18181B; background-color: #F4F4F5; border: 1px solid #E4E4E7;"
            "border-radius: 9px; padding: 1px 8px; font-size: 11px; font-weight: bold;"
        )
        self.lbl_badge.setVisible(False)
        top.addWidget(self.lbl_badge)
        lay.addLayout(top)

        self.lbl_value = QLabel("—")
        self.lbl_value.setStyleSheet("color: #09090B; font-size: 24px; font-weight: bold; background: transparent;")
        lay.addWidget(self.lbl_value)

        self.progress = SmoothProgressBar(bar_color=accent_color, track_color="#F0F0F2")
        self.progress.setFixedHeight(3)
        lay.addWidget(self.progress)

        self.lbl_sub = QLabel("拖入日报文件夹即可自动计算")
        self.lbl_sub.setStyleSheet("color: #71717A; font-size: 11.5px; background: transparent;")
        lay.addWidget(self.lbl_sub)

        self._num_anim = QVariantAnimation(self)
        self._num_anim.setDuration(540)
        self._num_anim.setEasingCurve(QEasingCurve.Type.OutCubic)
        self._num_anim.valueChanged.connect(self._on_num_step)

    def _on_num_step(self, val: float) -> None:
        self._current_num = float(val)
        self.lbl_value.setText(self._formatter(self._current_num))

    def set_metric_number(
        self,
        target_value: float,
        formatter: Callable[[float], str],
        badge_text: str = "",
        progress_ratio: float = 0.0,
        sub_text: str = "",
        animate: bool = True,
    ) -> None:
        self._formatter = formatter
        self.lbl_badge.setText(badge_text)
        self.lbl_badge.setVisible(bool(badge_text))
        self.lbl_sub.setText(sub_text)

        if animate:
            self._num_anim.stop()
            self._num_anim.setStartValue(self._current_num)
            self._num_anim.setEndValue(float(target_value))
            self._num_anim.start()
            self.progress.animate_to(progress_ratio)
        else:
            self._num_anim.stop()
            self._current_num = float(target_value)
            self.lbl_value.setText(formatter(self._current_num))
            self.progress.set_immediate(progress_ratio)

    def set_metric_text(
        self,
        text: str,
        badge_text: str = "",
        progress_ratio: float = 0.0,
        sub_text: str = "",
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
        self._hovered = True
        self.setStyleSheet("QFrame.KpiCard { background-color: #FFFFFF; border: 1px solid #A1A1AA; border-radius: 12px; }")
        super().enterEvent(event)

    def leaveEvent(self, event) -> None:
        self._hovered = False
        self.setStyleSheet("")
        super().leaveEvent(event)


# =====================================================================
# 5. Grok / Codex 指令卡式拖拽导入区（内置 SpringBotAvatar + 平滑进度条）
# =====================================================================
class AnimatedDropZone(QFrame):
    """
    Codex × Grok Bot 极简拖拽指令卡：
    - 左侧内嵌弹簧物理驱动的 SpringBotAvatar，随拖拽/解析/完成/失败实时变换灵动表情
    - 拖拽或后台加载时，自绘极细流动虚线边框 + 内嵌丝滑曜石黑进度条
    - 加载完成时，角色欢呼跳跃 + 极柔和灰银光带掠过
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
        self._pulse_progress = 1.0

        self._dash_timer = QTimer(self)
        self._dash_timer.setInterval(30)
        self._dash_timer.timeout.connect(self._tick_dash)

        self._pulse_anim = QVariantAnimation(self)
        self._pulse_anim.setDuration(620)
        self._pulse_anim.setStartValue(0.0)
        self._pulse_anim.setEndValue(1.0)
        self._pulse_anim.setEasingCurve(QEasingCurve.Type.OutCubic)
        self._pulse_anim.valueChanged.connect(self._on_pulse_step)

        outer = QVBoxLayout(self)
        outer.setContentsMargins(18, 12, 18, 12)
        outer.setSpacing(8)

        lay = QHBoxLayout()
        lay.setSpacing(14)

        self.bot_avatar = SpringBotAvatar(size_px=46, pointer_follow=True, interactive=False, dark_body=True, parent=self)
        lay.addWidget(self.bot_avatar)

        tbox = QVBoxLayout()
        tbox.setSpacing(2)
        self.lbl_main = QLabel("拖入当天日报文件夹，或点击一键选择")
        self.lbl_main.setStyleSheet("font-size: 14.5px; font-weight: bold; color: #09090B; background: transparent;")
        self.lbl_sub = QLabel("自动识别：当期全 · 当期零 · 养车卡 · 电子券 · 券匹配表 · CRM（可选），松手即刻后台核算")
        self.lbl_sub.setStyleSheet("font-size: 12px; color: #71717A; background: transparent;")
        tbox.addWidget(self.lbl_main)
        tbox.addWidget(self.lbl_sub)
        lay.addLayout(tbox, 1)

        self.lbl_pct = QLabel("")
        self.lbl_pct.setStyleSheet(
            "color: #09090B; background-color: #F4F4F5; border: 1px solid #E4E4E7;"
            "border-radius: 10px; padding: 3px 10px; font-size: 12px; font-weight: bold;"
        )
        self.lbl_pct.setVisible(False)
        lay.addWidget(self.lbl_pct)

        self.btn_pick = QPushButton("选择文件夹")
        self.btn_pick.setFixedHeight(34)
        self.btn_pick.setStyleSheet(
            "QPushButton { background-color: #FFFFFF; color: #09090B; border: 1px solid #D4D4D8; border-radius: 8px; padding: 0 14px; font-weight: bold; }"
            "QPushButton:hover { background-color: #F4F4F5; border-color: #18181B; }"
            "QPushButton:disabled { background-color: #F4F4F5; color: #A1A1AA; border-color: #E4E4E7; }"
        )
        self.btn_pick.clicked.connect(self.clicked.emit)
        lay.addWidget(self.btn_pick)
        outer.addLayout(lay)

        self.progress_bar = SmoothProgressBar(bar_color="#09090B", track_color="#E4E4E7")
        self.progress_bar.setFixedHeight(4)
        self.progress_bar.setVisible(False)
        outer.addWidget(self.progress_bar)

    def start_loading(self, title: str = "正在后台解析日报数据，界面保持流畅响应...") -> None:
        self._loading = True
        self.btn_pick.setEnabled(False)
        self.lbl_main.setText(title)
        self.lbl_sub.setText("正在初始化后台任务...")
        self.lbl_pct.setText("5%")
        self.lbl_pct.setVisible(True)
        self.bot_avatar.set_state("thinking")
        self.progress_bar.set_immediate(0.05)
        self.progress_bar.set_pulsing(True)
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
        self.progress_bar.set_pulsing(False)
        self.progress_bar.setVisible(False)
        if not self._hovered and not self._dragging:
            self._dash_timer.stop()
        if failed_msg:
            self.bot_avatar.set_state("error", duration_sec=3.0)
            self.lbl_main.setText("读取失败，请检查文件后重试")
            self.lbl_sub.setText(failed_msg)
        else:
            self.bot_avatar.set_state("idle")
        self.update()

    def _tick_dash(self) -> None:
        self._dash_offset = (self._dash_offset + 0.65) % 16.0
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
        if trigger_pulse:
            self.bot_avatar.set_state("celebrate", duration_sec=1.9)
            self._pulse_anim.stop()
            self._pulse_anim.start()
        else:
            self.bot_avatar.set_state("idle")
        self.update()

    def paintEvent(self, event) -> None:
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        rect = QRectF(self.rect()).adjusted(1.5, 1.5, -1.5, -1.5)
        path = QPainterPath()
        path.addRoundedRect(rect, 11, 11)

        if self._dragging or self._loading:
            bg = QColor("#F4F4F5")
            border_c = QColor("#18181B")
            width = 1.6
        elif self._hovered:
            bg = QColor("#FAFAFA")
            border_c = QColor("#71717A")
            width = 1.4
        else:
            bg = QColor("#FAFAFA")
            border_c = QColor("#D4D4D8") if not self._loaded else QColor("#A1A1AA")
            width = 1.2

        p.fillPath(path, bg)

        pen = QPen(border_c, width)
        pen.setStyle(Qt.PenStyle.CustomDashLine)
        pen.setDashPattern([5, 4])
        pen.setDashOffset(self._dash_offset)
        p.setPen(pen)
        p.drawPath(path)

        if self._pulse_progress < 0.99:
            alpha = int((1.0 - self._pulse_progress) * 48)
            p.setClipPath(path)
            cx = rect.width() * self._pulse_progress
            band = rect.width() * 0.25
            grad = QLinearGradient(cx - band, 0, cx + band, 0)
            grad.setColorAt(0.0, QColor(9, 9, 11, 0))
            grad.setColorAt(0.5, QColor(9, 9, 11, alpha))
            grad.setColorAt(1.0, QColor(9, 9, 11, 0))
            p.fillRect(rect, grad)
        p.end()

    def enterEvent(self, event) -> None:
        self._hovered = True
        if not self._loading:
            self.bot_avatar.set_state("curious")
        self._dash_timer.start()
        self.update()
        super().enterEvent(event)

    def leaveEvent(self, event) -> None:
        self._hovered = False
        if not self._dragging and not self._loading:
            self._dash_timer.stop()
            if self.bot_avatar._state == "curious":
                self.bot_avatar.set_state("idle")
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
            self.bot_avatar.set_state("curious")
            self._dash_timer.start()
            self.update()

    def dragLeaveEvent(self, event) -> None:
        self._dragging = False
        if not self._hovered and not self._loading:
            self._dash_timer.stop()
            self.bot_avatar.set_state("idle")
        self.update()

    def dropEvent(self, event: QDropEvent) -> None:
        self._dragging = False
        if not self._hovered and not self._loading:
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


# =====================================================================
# 6. Codex 极简侧边导航（弹簧滑动软灰胶囊 + 黑曜石左指示条）
# =====================================================================
class SlidingNavList(QWidget):
    """Codex 风格极简黑白灰侧边导航，支持弹簧感滑动指示胶囊。"""

    current_changed = Signal(int)

    def __init__(self, items: List[Tuple[str, str]], parent=None):
        super().__init__(parent)
        self._items = items
        self._current = 0
        self._hover_idx = -1
        self._item_h = 42
        self._gap = 4
        self._pad_x = 12
        self._pill_y = 0.0

        self.setMouseTracking(True)
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        total_h = len(items) * self._item_h + max(0, len(items) - 1) * self._gap + 8
        self.setMinimumHeight(total_h)

        self._anim = QVariantAnimation(self)
        self._anim.setDuration(260)
        self._anim.setEasingCurve(QEasingCurve.Type.OutBack)
        self._anim.valueChanged.connect(self._on_pill_y)

    def _target_y(self, idx: int) -> float:
        return float(idx * (self._item_h + self._gap))

    def _on_pill_y(self, v: float) -> None:
        self._pill_y = float(v)
        self.update()

    def set_current(self, idx: int, emit_sig: bool = True) -> None:
        if idx < 0 or idx >= len(self._items):
            return
        self._current = idx
        self._anim.stop()
        self._anim.setStartValue(self._pill_y)
        self._anim.setEndValue(self._target_y(idx))
        self._anim.start()
        if emit_sig:
            self.current_changed.emit(idx)

    def _index_at(self, y: float) -> int:
        step = self._item_h + self._gap
        idx = int(y // step)
        if 0 <= idx < len(self._items) and (y - idx * step) <= self._item_h:
            return idx
        return -1

    def mouseMoveEvent(self, event) -> None:
        idx = self._index_at(event.position().y())
        if idx != self._hover_idx:
            self._hover_idx = idx
            self.update()
        super().mouseMoveEvent(event)

    def leaveEvent(self, event) -> None:
        self._hover_idx = -1
        self.update()
        super().leaveEvent(event)

    def mousePressEvent(self, event) -> None:
        if event.button() == Qt.MouseButton.LeftButton:
            idx = self._index_at(event.position().y())
            if idx != -1 and idx != self._current:
                self.set_current(idx, emit_sig=True)
        super().mousePressEvent(event)

    def paintEvent(self, event) -> None:
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        w = self.width()

        if self._hover_idx != -1 and self._hover_idx != self._current:
            hy = self._target_y(self._hover_idx)
            p.setPen(Qt.PenStyle.NoPen)
            p.setBrush(QColor("#F4F4F5"))
            p.drawRoundedRect(QRectF(self._pad_x, hy, w - self._pad_x * 2, self._item_h), 9, 9)

        # 选中项极简软灰胶囊 + 左侧 2.5px 黑曜石指示条
        pill_r = QRectF(self._pad_x, self._pill_y, w - self._pad_x * 2, self._item_h)
        p.setPen(QPen(QColor("#E4E4E7"), 1.0))
        p.setBrush(QColor("#F4F4F5"))
        p.drawRoundedRect(pill_r, 9, 9)

        bar_r = QRectF(self._pad_x, self._pill_y + 10, 3.0, self._item_h - 20)
        p.setPen(Qt.PenStyle.NoPen)
        p.setBrush(QColor("#09090B"))
        p.drawRoundedRect(bar_r, 1.5, 1.5)

        for idx, (icon_txt, label_txt) in enumerate(self._items):
            y = self._target_y(idx)
            is_sel = (idx == self._current)
            fg = QColor("#09090B") if is_sel else (QColor("#18181B") if idx == self._hover_idx else QColor("#52525B"))
            f = QFont(FONT_FAMILY, 10)
            f.setBold(is_sel)
            p.setFont(f)
            p.setPen(fg)
            p.drawText(
                QRectF(self._pad_x + 15, y, 22, self._item_h),
                Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignCenter,
                icon_txt,
            )
            p.drawText(
                QRectF(self._pad_x + 41, y, w - self._pad_x * 2 - 46, self._item_h),
                Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft,
                label_txt,
            )
        p.end()


# =====================================================================
# 7. 丝滑淡入页面切换容器 & 底部黑曜石 Toast
# =====================================================================
class AnimatedStackedWidget(QStackedWidget):
    """切换主页面时平滑淡入（180ms OutCubic）。"""

    def __init__(self, parent=None):
        super().__init__(parent)
        self._fade_anim: Optional[QPropertyAnimation] = None

    def set_current_animated(self, idx: int) -> None:
        if idx == self.currentIndex() or idx < 0 or idx >= self.count():
            return
        self.setCurrentIndex(idx)
        w = self.currentWidget()
        if w is None:
            return
        eff = QGraphicsOpacityEffect(w)
        w.setGraphicsEffect(eff)
        eff.setOpacity(0.18)

        anim = QPropertyAnimation(eff, b"opacity", self)
        anim.setDuration(180)
        anim.setStartValue(0.18)
        anim.setEndValue(1.0)
        anim.setEasingCurve(QEasingCurve.Type.OutCubic)
        anim.finished.connect(lambda: w.setGraphicsEffect(None))
        self._fade_anim = anim
        anim.start()


class FloatingToast(QFrame):
    """极简黑曜石微胶囊浮层提示（底部居中滑入淡出）。"""

    def __init__(self, parent: QWidget):
        super().__init__(parent)
        self.setStyleSheet(
            "QFrame { background-color: #09090B; border: 1px solid #27272A; border-radius: 20px; }"
            "QLabel { color: #FAFAFA; font-size: 12.5px; font-weight: bold; background: transparent; }"
        )
        lay = QHBoxLayout(self)
        lay.setContentsMargins(20, 9, 20, 9)
        self.lbl = QLabel("")
        lay.addWidget(self.lbl)

        self._opacity = QGraphicsOpacityEffect(self)
        self.setGraphicsEffect(self._opacity)
        self._opacity.setOpacity(0.0)
        self.hide()

        self._fade = QPropertyAnimation(self._opacity, b"opacity", self)
        self._fade.setDuration(220)
        self._fade.setEasingCurve(QEasingCurve.Type.OutCubic)
        self._hiding = False
        self._fade.finished.connect(self._on_fade_finished)

        self._hide_timer = QTimer(self)
        self._hide_timer.setSingleShot(True)
        self._hide_timer.timeout.connect(self._fade_out)

    def _on_fade_finished(self) -> None:
        if self._hiding:
            self.hide()

    def show_message(self, text: str, duration_ms: int = 2400) -> None:
        self.lbl.setText(text)
        self.adjustSize()
        p = self.parentWidget()
        if p:
            x = (p.width() - self.width()) // 2
            y = p.height() - self.height() - 26
            self.move(max(20, x), max(20, y))
        self.raise_()
        self.show()

        self._hiding = False
        self._fade.stop()
        self._fade.setStartValue(self._opacity.opacity())
        self._fade.setEndValue(1.0)
        self._fade.start()
        self._hide_timer.start(duration_ms)

    def _fade_out(self) -> None:
        self._hiding = True
        self._fade.stop()
        self._fade.setStartValue(self._opacity.opacity())
        self._fade.setEndValue(0.0)
        self._fade.start()
