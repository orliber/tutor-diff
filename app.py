#!/usr/bin/env python3
"""
Tutor Diff — Desktop GUI
PyQt6 wrapper around build_excel.py.
"""

import sys
import os
import re
import shutil
import tempfile
import subprocess
from datetime import datetime
from pathlib import Path

from collections import Counter

from PyQt6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QPushButton, QLabel, QFrame, QDialog, QScrollArea, QStackedWidget,
    QLineEdit, QSizePolicy, QProgressBar, QGraphicsDropShadowEffect,
    QGraphicsOpacityEffect, QAbstractButton, QCalendarWidget,
    QLayout, QStyle,
)
from PyQt6.QtCore import (
    Qt, QDate, QThread, pyqtSignal, QSettings, QSize, QStandardPaths,
    QVariantAnimation, QPropertyAnimation, QEasingCurve, QLocale, QTimer,
    QPoint, QEvent, QRect,
)
from PyQt6.QtGui import (
    QFont, QDragEnterEvent, QDropEvent, QColor, QPainter, QShortcut, QKeySequence,
    QLinearGradient, QPainterPath,
)

from openpyxl import load_workbook
from build_excel import (
    compare, build_report, fix_xlsx, warning_text, warning_kind, folded_away, date_range_from_filename,
    input_problem,
    BRANCH_COLORS, BRANCHES_ORDER, MATH_TUTORS, ENG_TUTORS,
    GAP_ADD, GAP_REMOVE, GAP_MARK_RED, GAP_MARK_GREEN, GAP_UNMARKED, GAP_NOT_IN_SYS,
)

# ── Palette (warm + pastel green) ───────────────────────────────────────────
BG        = '#e7e0d5'   # רקע מחוץ אזור התוכן
CARD      = '#ffffff'
PRIMARY   = '#c8674a'   # טרקוטה — פעולה ראשית
PRIMARY_H = '#b3543a'   # טרקוטה hover
ACCENT    = '#c8674a'   # מקביל = טרקוטה (מוקד ראשי)
SUCCESS   = '#7cc598'   # ירוק פסטל
SUCCESS_H = '#63b183'
MUTED     = '#8a8076'
BORDER    = '#ece3d6'
TEXT      = '#2b2620'

# ── Extended tokens ──────────────────────────────────────────────────────────
CONTENT_BG   = '#f7f2eb'   # רקע אזור תוכן
NAV_BG       = '#f3ece1'   # רקע ניווט
FAINT        = '#a99c8a'   # טקסט עמום
PRIMARY_SOFT = '#f7e9e3'   # טרקוטה רך (רקע active/כפתורים משניים)
GREEN_BG     = '#eef7f0'   # רקע כרטיס ירוק
GREEN_BD     = '#a9dcbb'   # מסגרת ירוק
GREEN_TX     = '#3d8a5d'   # טקסט ירוק
AMBER_BG, AMBER_SOFT, AMBER_BD, AMBER_TX, AMBER_TX2 = \
    '#fdf3e0', '#fdf6ea', '#f3dca8', '#9a6c1d', '#b07d2f'
RED_BG, RED_BD, RED_TX = '#fbeeea', '#f3d3c8', '#c0573f'
MATH_BG, MATH_TX, MATH_BAR = '#eceafa', '#5257c4', '#7257c4'
ENG_BG,  ENG_TX,  ENG_BAR  = '#e1f3ef', '#3a9181', '#3a9181'

# UI display colors per branch — visual only, derived from build_excel.py's own
# BRANCHES_ORDER/BRANCH_COLORS where possible so the app never invents branch
# identities of its own; falls back to a fixed pastel cycle for any branch that
# doesn't have a curated UI color below.
_BRANCH_UI_CYCLE = ['#BCD9F2', '#C8E6C0', '#FBE0B0', '#DDD0F0', '#F8CFC6', '#C5E8DF',
                    '#E6D2C3', '#CDE3D8', '#F0D9E6', '#D6E0F0']
_BRANCH_UI_CURATED = {
    'ירקון': '#BCD9F2', 'צורן': '#C8E6C0', 'אלתרמן': '#FBE0B0',
    'תל מונד': '#DDD0F0', 'בית יצחק': '#F8CFC6', 'גאולים': '#C5E8DF',
}
BRANCH_COLORS_UI = {
    loc: _BRANCH_UI_CURATED.get(loc, _BRANCH_UI_CYCLE[i % len(_BRANCH_UI_CYCLE)])
    for i, loc in enumerate(BRANCHES_ORDER)
}


# ── File-type detection ───────────────────────────────────────────────────────

def _detect_file_type(path: str) -> 'str | None':
    """Return 'darush', 'yitzua', or None by inspecting row 1 of the workbook."""
    wb = None
    try:
        wb = load_workbook(path, read_only=True, data_only=True)
        for sn in wb.sheetnames:
            ws = wb[sn]
            first_row = next(ws.iter_rows(min_row=1, max_row=1, values_only=True), ())
            vals = [str(v or '') for v in first_row[:60]]
            if any('יום' in v for v in vals):
                return 'yitzua'
            if any(re.search(r'\d{1,2}[./]\d{1,2}', v) for v in vals):
                return 'darush'
    except Exception:
        pass
    finally:
        if wb is not None:
            wb.close()
    return None


# ── Styled calendar popup ─────────────────────────────────────────────────────

class StyledCalendar(QCalendarWidget):
    """Beautiful calendar widget — used via QDateEdit.setCalendarWidget()."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setGridVisible(False)
        self.setVerticalHeaderFormat(QCalendarWidget.VerticalHeaderFormat.NoVerticalHeader)
        self.setHorizontalHeaderFormat(QCalendarWidget.HorizontalHeaderFormat.SingleLetterDayNames)
        self.setFirstDayOfWeek(Qt.DayOfWeek.Sunday)
        self.setLocale(QLocale(QLocale.Language.Hebrew, QLocale.Country.Israel))
        self.setMinimumWidth(290)
        self.setMinimumHeight(270)
        self._hovered:    QDate | None = None
        self._cell_rects: dict        = {}
        self._apply_style()
        QTimer.singleShot(0, self._style_nav_buttons)
        QTimer.singleShot(0, self._setup_hover)

    def _setup_hover(self):
        from PyQt6.QtWidgets import QAbstractItemView
        view = self.findChild(QAbstractItemView)
        if view:
            view.setMouseTracking(True)
            view.installEventFilter(self)

    def eventFilter(self, obj, event):
        from PyQt6.QtWidgets import QAbstractItemView
        if isinstance(obj, QAbstractItemView):
            t = event.type()
            if t == QEvent.Type.MouseMove:
                new_h = self._date_at(event.pos())
                if new_h != self._hovered:
                    self._hovered = new_h
                    self.updateCells()
            elif t == QEvent.Type.Leave:
                if self._hovered is not None:
                    self._hovered = None
                    self.updateCells()
        return super().eventFilter(obj, event)

    def _date_at(self, pos) -> 'QDate | None':
        for date, rect in self._cell_rects.items():
            if rect.contains(pos):
                return date
        return None

    def _apply_style(self):
        self.setStyleSheet(f"""
            QCalendarWidget QWidget#qt_calendar_navigationbar {{
                background: qlineargradient(x1:0, y1:0, x2:1, y2:0,
                    stop:0 {PRIMARY}, stop:1 {PRIMARY_H});
                min-height: 50px;
                padding: 0 8px;
            }}
            QCalendarWidget QToolButton {{
                color: white; background: transparent;
                border: none; font-size: 14px; font-weight: bold;
                padding: 4px 10px; border-radius: 7px;
            }}
            QCalendarWidget QToolButton:hover {{
                background: rgba(255,255,255,0.18);
            }}
            QCalendarWidget QToolButton:pressed {{
                background: rgba(255,255,255,0.08);
            }}
            QCalendarWidget QToolButton::menu-indicator {{
                image: none; width: 0;
            }}
            QCalendarWidget QSpinBox {{
                color: white;
                background: rgba(255,255,255,0.15);
                border: 1px solid rgba(255,255,255,0.25);
                border-radius: 5px; padding: 2px 6px;
                font-size: 13px; font-weight: bold;
            }}
            QCalendarWidget QSpinBox::up-button,
            QCalendarWidget QSpinBox::down-button {{ width: 0; height: 0; }}
            QCalendarWidget QAbstractItemView:enabled {{
                color: {TEXT}; background: white;
                selection-background-color: transparent;
                selection-color: white;
                outline: none; font-size: 13px;
            }}
            QCalendarWidget QAbstractItemView:disabled {{ color: #d8cdbd; }}
            QCalendarWidget QWidget {{ alternate-background-color: white; }}
        """)

    def _style_nav_buttons(self):
        for name, arrow in (('qt_calendar_prevmonth', '‹'),
                             ('qt_calendar_nextmonth', '›')):
            btn = self.findChild(QPushButton, name)
            if btn:
                btn.setText(arrow)
                btn.setStyleSheet("""
                    QPushButton {
                        color: white;
                        background: rgba(255,255,255,0.15);
                        border: none; border-radius: 7px;
                        font-size: 20px; font-weight: 300;
                        min-width: 32px; max-width: 32px;
                        min-height: 32px; max-height: 32px;
                    }
                    QPushButton:hover  { background: rgba(255,255,255,0.28); }
                    QPushButton:pressed { background: rgba(255,255,255,0.08); }
                """)

    def updateCells(self):
        self._cell_rects.clear()  # stale rects from previous months would cause wrong hover
        super().updateCells()

    def paintCell(self, painter, rect, date):
        if not date.isValid():
            return

        # Store rect for hover hit-testing (cleared on each updateCells cycle)
        self._cell_rects[date] = QRect(
            int(rect.x()), int(rect.y()),
            int(rect.width()), int(rect.height())
        )

        painter.save()
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        painter.setPen(Qt.PenStyle.NoPen)

        today    = QDate.currentDate()
        selected = self.selectedDate()
        other_mo = date.month() != self.monthShown()
        hovered  = date == self._hovered and not other_mo

        d = min(rect.width(), rect.height()) - 8
        x = rect.center().x() - d / 2
        y = rect.center().y() - d / 2

        if date == selected:
            painter.setBrush(QColor(ACCENT))
            painter.drawEllipse(x, y, d, d)
            painter.setPen(QColor('#ffffff'))
            f = QFont(); f.setPointSize(12); f.setBold(True)
        elif date == today:
            painter.setBrush(QColor(PRIMARY_SOFT))
            painter.drawEllipse(x, y, d, d)
            painter.setPen(QColor(ACCENT))
            f = QFont(); f.setPointSize(12); f.setBold(True)
        elif hovered:
            painter.setBrush(QColor('#efe7db'))
            painter.drawEllipse(x, y, d, d)
            painter.setPen(QColor(TEXT))
            f = QFont(); f.setPointSize(12)
        else:
            color = '#ded2c0' if other_mo else (MUTED if date.dayOfWeek() == 7 else TEXT)
            painter.setPen(QColor(color))
            f = QFont(); f.setPointSize(12)

        painter.setFont(f)
        painter.drawText(rect, Qt.AlignmentFlag.AlignCenter, str(date.day()))
        painter.restore()


# ── Date picker button ────────────────────────────────────────────────────────

class DatePickerButton(QPushButton):
    """Button that shows the selected date and opens StyledCalendar on click."""
    dateChanged = pyqtSignal(QDate)

    def __init__(self, initial: QDate, parent=None):
        super().__init__(parent)
        self._date = initial
        self._cal  = StyledCalendar()
        self._cal.setWindowFlags(
            Qt.WindowType.Popup | Qt.WindowType.FramelessWindowHint
        )
        self._cal.setSelectedDate(initial)
        self._cal.clicked.connect(self._pick)
        self.clicked.connect(self._open)
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setFixedHeight(36)
        self.setMinimumWidth(140)
        self.setStyleSheet(f"""
            QPushButton {{
                border: 1.5px solid {BORDER}; border-radius: 8px;
                padding: 5px 14px; background: {CONTENT_BG};
                color: {TEXT}; font-size: 13px; text-align: center;
            }}
            QPushButton:hover {{
                background: white; border-color: {ACCENT};
            }}
            QPushButton:pressed {{
                background: {PRIMARY_SOFT}; border-color: {ACCENT};
            }}
        """)
        self._refresh()

    def _refresh(self):
        self.setText('📅  ' + self._date.toString('dd.MM.yyyy'))

    def _open(self):
        self._cal.setSelectedDate(self._date)
        # Position below the button
        pos = self.mapToGlobal(QPoint(0, self.height() + 4))
        self._cal.move(pos)
        self._cal.show()
        self._cal.raise_()

    def _pick(self, date: QDate):
        self._date = date
        self._refresh()
        self._cal.hide()
        self.dateChanged.emit(date)

    def date(self) -> QDate:
        return self._date


def _shadow(blur=20, y=5, alpha=30, color=(60, 40, 20)):
    """Warm (brown-black, not pure black) drop shadow — matches the warm palette."""
    e = QGraphicsDropShadowEffect()
    e.setBlurRadius(blur)
    e.setXOffset(0)
    e.setYOffset(y)
    e.setColor(QColor(*color, alpha))
    return e


def _rgba(hex_color: str, alpha: float) -> str:
    """'#3b82f6', 0.1 → 'rgba(59, 130, 246, 0.1)' — for tinted QSS backgrounds
    derived from the existing palette instead of inventing new hex values."""
    h = hex_color.lstrip('#')
    r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
    return f'rgba({r}, {g}, {b}, {alpha})'


def _scrollbar_qss(extra: str = '') -> str:
    """Thin, rounded warm-toned scrollbar QSS — replaces the plain native OS
    scrollbar (grey, out of place against the cream/terracotta design) with one
    styled from the app's own tokens (FAINT/MUTED), no arrow buttons, on a
    transparent track. `extra` lets a caller fold in its own QScrollArea rule
    (e.g. border:none) into the same stylesheet string."""
    handle   = _rgba(FAINT, 0.55)
    handle_h = _rgba(MUTED, 0.75)
    return f"""
        {extra}
        QScrollBar:vertical {{
            background: transparent;
            width: 9px;
            margin: 4px 1px 4px 1px;
        }}
        QScrollBar::handle:vertical {{
            background: {handle};
            border-radius: 4px;
            min-height: 28px;
        }}
        QScrollBar::handle:vertical:hover {{
            background: {handle_h};
        }}
        QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {{
            height: 0px; border: none; background: none;
        }}
        QScrollBar::add-page:vertical, QScrollBar::sub-page:vertical {{
            background: none;
        }}
        QScrollBar:horizontal {{
            background: transparent;
            height: 9px;
            margin: 1px 4px 1px 4px;
        }}
        QScrollBar::handle:horizontal {{
            background: {handle};
            border-radius: 4px;
            min-width: 28px;
        }}
        QScrollBar::handle:horizontal:hover {{
            background: {handle_h};
        }}
        QScrollBar::add-line:horizontal, QScrollBar::sub-line:horizontal {{
            width: 0px; border: none; background: none;
        }}
        QScrollBar::add-page:horizontal, QScrollBar::sub-page:horizontal {{
            background: none;
        }}
    """


# ── Shared motion helpers ───────────────────────────────────────────────────
# Same QVariantAnimation/QEasingCurve idiom as ToggleSwitch, reused everywhere
# a widget needs to ease between two states instead of snapping.

def _fade(widget, visible: bool, duration: int = 220, on_finished=None):
    """Cross-fade a widget in/out via QGraphicsOpacityEffect, then show/hide it
    so hidden widgets still collapse out of their layout."""
    effect = widget.graphicsEffect()
    if not isinstance(effect, QGraphicsOpacityEffect):
        effect = QGraphicsOpacityEffect(widget)
        widget.setGraphicsEffect(effect)
        effect.setOpacity(0.0 if not widget.isVisible() else 1.0)

    anim = QPropertyAnimation(effect, b'opacity', widget)
    anim.setDuration(duration)
    anim.setEasingCurve(QEasingCurve.Type.OutCubic if visible else QEasingCurve.Type.InCubic)
    anim.setStartValue(effect.opacity())
    anim.setEndValue(1.0 if visible else 0.0)

    if visible and not widget.isVisible():
        widget.setVisible(True)

    def _done():
        if not visible:
            widget.setVisible(False)
        if on_finished:
            on_finished()

    anim.finished.connect(_done)
    widget._fade_anim = anim  # keep a reference alive for the duration of the animation
    anim.start()
    return anim


# ── Flow layout ──────────────────────────────────────────────────────────────
# Qt has no built-in flex-wrap for QHBoxLayout — this is Qt's own well-known
# "Flow Layout" example (reused all over the Qt ecosystem for exactly this
# problem), adapted for PyQt6. Lays children left-to-right and wraps to a new
# row when the next child wouldn't fit at the current width, instead of
# squeezing them or overflowing the container. Used for rows whose content is
# data-driven and can grow arbitrarily wide (e.g. one chip per branch).
#
# RTL note: the app runs right-to-left (MainWindow sets LayoutDirection
# RightToLeft), and every stock QHBoxLayout in this file mirrors automatically
# because QBoxLayout's own geometry algorithm checks direction(). A custom
# QLayout does not get that for free — doLayout() below computes each item's
# rect in a plain left-to-right coordinate space and then runs it through
# QStyle.visualRect(direction, ...), the standard Qt idiom for mirroring
# manually-positioned geometry, so chip order and wrap direction still read
# right-to-left like the rest of the UI instead of flipping to LTR.
class FlowLayout(QLayout):
    def __init__(self, parent=None, margin=0, h_spacing=8, v_spacing=8):
        super().__init__(parent)
        if parent is not None:
            self.setContentsMargins(margin, margin, margin, margin)
        self._h_space = h_spacing
        self._v_space = v_spacing
        self._items = []

    def __del__(self):
        item = self.takeAt(0)
        while item is not None:
            item = self.takeAt(0)

    def addItem(self, item):
        self._items.append(item)

    def count(self):
        return len(self._items)

    def itemAt(self, index):
        if 0 <= index < len(self._items):
            return self._items[index]
        return None

    def takeAt(self, index):
        if 0 <= index < len(self._items):
            return self._items.pop(index)
        return None

    def expandingDirections(self):
        return Qt.Orientation(0)

    def hasHeightForWidth(self):
        return True

    def heightForWidth(self, width):
        return self._do_layout(QRect(0, 0, width, 0), test_only=True)

    def setGeometry(self, rect):
        super().setGeometry(rect)
        self._do_layout(rect, test_only=False)

    def sizeHint(self):
        return self.minimumSize()

    def minimumSize(self):
        size = QSize()
        for item in self._items:
            size = size.expandedTo(item.minimumSize())
        left, top, right, bottom = self.getContentsMargins()
        size += QSize(left + right, top + bottom)
        return size

    def _do_layout(self, rect, test_only):
        left, top, right, bottom = self.getContentsMargins()
        effective = rect.adjusted(left, top, -right, -bottom)
        x, y = effective.x(), effective.y()
        line_height = 0
        direction = self.parentWidget().layoutDirection() if self.parentWidget() \
            else Qt.LayoutDirection.LeftToRight

        for item in self._items:
            # NOTE: deliberately does NOT skip items whose widget().isVisible()
            # is False — that reads as "not currently visible", which is also
            # true for every child of a QStackedWidget page that simply isn't
            # the current page yet (nothing was ever explicitly hidden). Rows
            # built while their screen is not yet shown (e.g. _populate_preview
            # running before _go(1) switches to it, or the page being resized
            # while a different screen is current) would then get skipped
            # entirely on that first layout pass — every item stuck at (0,0)
            # and the row's computed height stuck at 0 — which can then get
            # cached by the parent layout and never self-correct even once the
            # page is later shown. Always lay out every item that was added;
            # this matches Qt's own stock FlowLayout example, which has no
            # such check either.
            hint = item.sizeHint()
            next_x = x + hint.width() + self._h_space
            if next_x - self._h_space > effective.right() + 1 and line_height > 0:
                x = effective.x()
                y = y + line_height + self._v_space
                next_x = x + hint.width() + self._h_space
                line_height = 0

            if not test_only:
                item_rect = QRect(QPoint(x, y), hint)
                item.setGeometry(QStyle.visualRect(direction, effective, item_rect))

            x = next_x
            line_height = max(line_height, hint.height())

        return y + line_height - rect.y() + bottom


class _ShimmerProgressBar(QProgressBar):
    """QProgressBar with a soft diagonal light sweep animated across the
    filled portion — pure custom-painted overlay (QPainter only, drawn on top
    of the normal QSS-styled chunk in paintEvent), NOT a QGraphicsEffect, so
    it's safe to nest under progress_panel's own _fade() QGraphicsOpacityEffect
    (a widget can only carry one QGraphicsEffect at a time — see the note
    above _go()). start_shimmer()/stop_shimmer() gate the animation so it
    only runs while a comparison is actually in flight."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self._shimmer_pos = -0.35
        self._anim = QVariantAnimation(self)
        self._anim.setStartValue(-0.35)
        self._anim.setEndValue(1.35)
        self._anim.setDuration(1300)
        self._anim.setLoopCount(-1)
        self._anim.valueChanged.connect(self._on_shimmer_tick)

    def start_shimmer(self):
        self._shimmer_pos = -0.35
        self._anim.start()

    def stop_shimmer(self):
        self._anim.stop()
        self.update()

    def _on_shimmer_tick(self, v):
        self._shimmer_pos = v
        self.update()

    def paintEvent(self, event):
        super().paintEvent(event)
        if self._anim.state() != QVariantAnimation.State.Running:
            return
        frac = self.value() / max(1, self.maximum())
        filled_w = self.width() * frac
        if filled_w < 4:
            return
        band = max(24, filled_w * 0.3)
        center = self._shimmer_pos * (filled_w + band)
        left = center - band / 2

        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        clip = QPainterPath()
        radius = self.height() / 2
        clip.addRoundedRect(0, 0, filled_w, self.height(), radius, radius)
        painter.setClipPath(clip)
        grad = QLinearGradient(left, 0, left + band, 0)
        grad.setColorAt(0.0, QColor(255, 255, 255, 0))
        grad.setColorAt(0.5, QColor(255, 255, 255, 110))
        grad.setColorAt(1.0, QColor(255, 255, 255, 0))
        painter.fillRect(0, 0, int(filled_w), self.height(), grad)
        painter.end()


class _HoverLiftFrame(QFrame):
    """QFrame that gently grows its own drop shadow on hover — the same
    QGraphicsDropShadowEffect idiom used by _shadow(), just animated."""

    def __init__(self, base=(20, 5, 30), hover=(30, 9, 48), duration=160, parent=None):
        super().__init__(parent)
        self._base_shadow  = base
        self._hover_shadow = hover
        self.setGraphicsEffect(_shadow(*base))
        eff = self.graphicsEffect()
        self._anim_blur = QPropertyAnimation(eff, b'blurRadius', self)
        self._anim_y    = QPropertyAnimation(eff, b'yOffset', self)
        for a in (self._anim_blur, self._anim_y):
            a.setDuration(duration)
            a.setEasingCurve(QEasingCurve.Type.OutCubic)

    def _lift_to(self, blur, y):
        eff = self.graphicsEffect()
        if not isinstance(eff, QGraphicsDropShadowEffect):
            return
        self._anim_blur.stop(); self._anim_y.stop()
        self._anim_blur.setStartValue(eff.blurRadius()); self._anim_blur.setEndValue(blur)
        self._anim_y.setStartValue(eff.yOffset());       self._anim_y.setEndValue(y)
        self._anim_blur.start(); self._anim_y.start()

    def enterEvent(self, event):
        self._lift_to(self._hover_shadow[0], self._hover_shadow[1])
        super().enterEvent(event)

    def leaveEvent(self, event):
        self._lift_to(self._base_shadow[0], self._base_shadow[1])
        super().leaveEvent(event)


def _alert(parent, title: str, msg: str, kind: str = 'warning'):
    """Styled alert — replaces QMessageBox to avoid the white-text-on-dark-theme bug."""
    dlg = QDialog(parent)
    dlg.setWindowTitle(title)
    dlg.setLayoutDirection(Qt.LayoutDirection.RightToLeft)
    dlg.setStyleSheet(f'background: {CARD};')
    dlg.setMinimumWidth(360)
    dlg.setMaximumWidth(520)

    lay = QVBoxLayout(dlg)
    lay.setContentsMargins(24, 20, 24, 20)
    lay.setSpacing(16)

    lbl = QLabel(msg)
    lbl.setWordWrap(True)
    lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
    if kind == 'error':
        lbl.setAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignTop)
        lbl.setStyleSheet(f'color: {TEXT}; font-size: 11px; font-family: monospace; background: transparent;')
    else:
        lbl.setStyleSheet(f'color: {TEXT}; font-size: 13px; background: transparent;')
    lay.addWidget(lbl)

    btn_color  = '#d97706' if kind == 'warning' else '#dc2626'
    btn_hcolor = '#b45309' if kind == 'warning' else '#b91c1c'
    btn_pcolor = '#92400e' if kind == 'warning' else '#991b1b'
    ok_btn = QPushButton('אישור')
    ok_btn.setCursor(Qt.CursorShape.PointingHandCursor)
    ok_btn.setStyleSheet(f"""
        QPushButton {{
            background: {btn_color}; color: white; border-radius: 8px;
            padding: 8px 28px; font-size: 13px; font-weight: bold; border: none;
        }}
        QPushButton:hover   {{ background: {btn_hcolor}; }}
        QPushButton:pressed {{ background: {btn_pcolor}; }}
    """)
    ok_btn.clicked.connect(dlg.accept)
    lay.addWidget(ok_btn, 0, Qt.AlignmentFlag.AlignCenter)
    dlg.exec()


# ── Animated iOS-style toggle ─────────────────────────────────────────────────

class ToggleSwitch(QAbstractButton):
    """Smooth animated toggle — uses QAbstractButton for reliable click handling."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setCheckable(True)
        self.setFixedSize(48, 27)
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self._pos = 3.0
        self._anim = QVariantAnimation(self)
        self._anim.setDuration(150)
        self._anim.setEasingCurve(QEasingCurve.Type.OutCubic)
        self._anim.valueChanged.connect(self._update)
        self.toggled.connect(self._kick)

    def _update(self, v):
        self._pos = float(v)
        self.update()

    def _kick(self, checked: bool):
        self._anim.setStartValue(float(self._pos))
        self._anim.setEndValue(24.0 if checked else 3.0)
        self._anim.start()

    def paintEvent(self, _event):
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        p.setPen(Qt.PenStyle.NoPen)
        p.setBrush(QColor(SUCCESS if self.isChecked() else '#d8cdbd'))
        p.drawRoundedRect(0, 0, 48, 27, 13, 13)
        p.setBrush(QColor('#ffffff'))
        p.drawEllipse(int(self._pos), 3, 21, 21)
        p.end()

    def sizeHint(self):
        return QSize(48, 27)


# ── Drop zone ─────────────────────────────────────────────────────────────────

class DropZone(_HoverLiftFrame):
    file_changed = pyqtSignal(str)
    cleared      = pyqtSignal()

    def __init__(self, title: str, subtitle: str, parent=None):
        super().__init__(base=(20, 5, 30), hover=(30, 10, 48), parent=parent)
        self.file_path: str | None = None
        self.setAcceptDrops(True)
        self.setMinimumHeight(150)
        self.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Preferred)
        self._build(title, subtitle)
        self._apply_style('empty')

    def _build(self, title, subtitle):
        lay = QVBoxLayout(self)
        lay.setAlignment(Qt.AlignmentFlag.AlignCenter)
        lay.setSpacing(5)
        lay.setContentsMargins(16, 16, 16, 14)

        self._icon = QLabel('📂')
        self._icon.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self._icon.setFont(QFont('', 32))
        self._icon.setStyleSheet('background: transparent;')

        self._title = QLabel(title)
        self._title.setAlignment(Qt.AlignmentFlag.AlignCenter)
        f = QFont(); f.setBold(True); f.setPointSize(14)
        self._title.setFont(f)
        self._title.setStyleSheet(f'color: {TEXT}; background: transparent;')

        self._sub = QLabel(subtitle)
        self._sub.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self._sub.setStyleSheet(f'color: {MUTED}; font-size: 11px; background: transparent;')

        self._file = QLabel('')
        self._file.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self._file.setStyleSheet(f'color: {GREEN_TX}; font-size: 13px; font-weight: 600; background: transparent;')
        self._file.setWordWrap(True)
        self._file.setLayoutDirection(Qt.LayoutDirection.LeftToRight)

        self._meta = QLabel('')
        self._meta.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self._meta.setStyleSheet(f'color: {FAINT}; font-size: 11px; background: transparent;')

        btn_row = QHBoxLayout()
        btn_row.setSpacing(6)
        btn_row.addStretch()

        self._choose_btn = QPushButton('בחר קובץ')
        self._choose_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self._choose_btn.setStyleSheet(f"""
            QPushButton {{
                background: {CONTENT_BG}; border: 1px solid {BORDER};
                border-radius: 7px; padding: 5px 16px; font-size: 12px; color: {TEXT};
            }}
            QPushButton:hover   {{ background: white; border-color: {PRIMARY}; }}
            QPushButton:pressed {{ background: {PRIMARY_SOFT}; }}
        """)
        self._choose_btn.clicked.connect(self._choose)

        self._clear_btn = QPushButton('✕')
        self._clear_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self._clear_btn.setFixedSize(28, 28)
        self._clear_btn.setToolTip('נקה קובץ')
        self._clear_btn.setStyleSheet(f"""
            QPushButton {{
                background: {RED_BG}; border: 1px solid {RED_BD};
                border-radius: 7px; font-size: 11px; color: {RED_TX};
            }}
            QPushButton:hover   {{ background: #f3d3c8; }}
            QPushButton:pressed {{ background: #eabba9; }}
        """)
        self._clear_btn.clicked.connect(self._clear)
        self._clear_btn.setVisible(False)

        btn_row.addWidget(self._choose_btn)
        btn_row.addWidget(self._clear_btn)
        btn_row.addStretch()

        for w in (self._icon, self._title, self._sub, self._file, self._meta):
            lay.addWidget(w)
        lay.addLayout(btn_row)

    def _apply_style(self, state: str):
        styles = {
            'empty':  f'background:{GREEN_BG}; border:2px dashed #bfe0cb; border-radius:16px;',
            'filled': f'background:{GREEN_BG}; border:2px solid {GREEN_BD}; border-radius:16px;',
            'hover':  f'background:#e3f3e8; border:2px dashed {SUCCESS}; border-radius:16px;',
            'reject': f'background:{RED_BG}; border:2px dashed {RED_BD}; border-radius:16px;',
        }
        self.setStyleSheet(f'DropZone {{ {styles[state]} }}')
        icons = {'filled': '✅', 'reject': '🚫'}
        self._icon.setText(icons.get(state, '📂'))

    def set_file(self, path: str):
        self.file_path = path
        name = Path(path).name
        self._file.setText(name if len(name) <= 36 else name[:33] + '…')
        self._file.setToolTip(path)
        try:
            kb   = os.path.getsize(path) // 1024
            date = datetime.fromtimestamp(os.path.getmtime(path)).strftime('%d.%m.%Y')
            self._meta.setText(f'{kb:,} KB  ·  {date}')
        except Exception:
            self._meta.setText('')
        self._clear_btn.setVisible(True)
        self._apply_style('filled')
        self.file_changed.emit(path)

    def _clear(self):
        self.file_path = None
        self._file.setText('')
        self._file.setToolTip('')
        self._meta.setText('')
        self._clear_btn.setVisible(False)
        self._apply_style('empty')
        self.cleared.emit()

    def _choose(self):
        from PyQt6.QtWidgets import QFileDialog
        start = str(Path(self.file_path).parent) if self.file_path else os.path.expanduser('~')
        path, _ = QFileDialog.getOpenFileName(self, 'בחר קובץ Excel', start, 'Excel (*.xlsx *.xls)')
        if path:
            self.set_file(path)

    def dragEnterEvent(self, event: QDragEnterEvent):
        if event.mimeData().hasUrls():
            url = event.mimeData().urls()[0].toLocalFile().lower()
            self._lift_to(self._hover_shadow[0], self._hover_shadow[1])
            if url.endswith(('.xlsx', '.xls')):
                event.acceptProposedAction()
                self._apply_style('hover')
            else:
                self._apply_style('reject')

    def dragLeaveEvent(self, event):
        self._lift_to(self._base_shadow[0], self._base_shadow[1])
        self._apply_style('filled' if self.file_path else 'empty')

    def dropEvent(self, event: QDropEvent):
        self._lift_to(self._base_shadow[0], self._base_shadow[1])
        urls = event.mimeData().urls()
        if urls:
            self.set_file(urls[0].toLocalFile())


# ── Date range card ───────────────────────────────────────────────────────────

class DateRangeCard(_HoverLiftFrame):
    """Clean card with toggle + inline date pickers. No QGroupBox."""

    def __init__(self, parent=None):
        super().__init__(base=(14, 3, 20), hover=(22, 7, 34), parent=parent)
        self.setStyleSheet(f"""
            DateRangeCard {{
                background: {CARD};
                border: 1px solid {BORDER};
                border-radius: 14px;
            }}
        """)
        self._build()

    def _build(self):
        root = QVBoxLayout(self)
        root.setContentsMargins(18, 14, 18, 14)
        root.setSpacing(12)

        # ── Header row ────────────────────────────────────────────────
        header = QHBoxLayout()
        header.setSpacing(10)

        icon_lbl = QLabel('📅')
        icon_lbl.setStyleSheet('font-size: 16px; background: transparent;')

        text_lbl = QLabel('סינון לפי טווח תאריכים')
        text_lbl.setStyleSheet(f'color: {TEXT}; font-size: 13px; font-weight: 600; background: transparent;')

        hint_lbl = QLabel('(לא חובה)')
        hint_lbl.setStyleSheet(f'color: {MUTED}; font-size: 11px; background: transparent;')

        self.toggle = ToggleSwitch()
        self.toggle.toggled.connect(self._on_toggle)

        header.addWidget(icon_lbl)
        header.addWidget(text_lbl)
        header.addWidget(hint_lbl)
        header.addStretch()
        header.addWidget(self.toggle)
        root.addLayout(header)

        # ── Date pickers row (hidden by default) ───────────────────────
        self._pickers = QWidget()
        self._pickers.setStyleSheet('background: transparent;')
        prow = QHBoxLayout(self._pickers)
        prow.setContentsMargins(0, 0, 0, 0)
        prow.setSpacing(10)

        from_lbl = QLabel('מ:')
        from_lbl.setStyleSheet(f'color:{MUTED}; font-size:12px; background:transparent;')
        self.date_from = DatePickerButton(QDate.currentDate().addDays(-30))

        sep = QLabel('—')
        sep.setAlignment(Qt.AlignmentFlag.AlignCenter)
        sep.setStyleSheet(f'color:{MUTED}; font-size:14px; background:transparent;')

        to_lbl = QLabel('עד:')
        to_lbl.setStyleSheet(f'color:{MUTED}; font-size:12px; background:transparent;')
        self.date_to = DatePickerButton(QDate.currentDate())

        prow.addWidget(from_lbl)
        prow.addWidget(self.date_from)
        prow.addWidget(sep)
        prow.addWidget(to_lbl)
        prow.addWidget(self.date_to)
        prow.addStretch()

        self._pickers.setVisible(False)
        root.addWidget(self._pickers)

    def _on_toggle(self, checked: bool):
        self._pickers.setVisible(checked)

    def is_active(self):
        return self.toggle.isChecked()

    def get_start(self):
        d = self.date_from.date()
        return datetime(d.year(), d.month(), d.day())

    def get_end(self):
        d = self.date_to.date()
        return datetime(d.year(), d.month(), d.day())


# ── Results card ──────────────────────────────────────────────────────────────

class ResultsCard(QFrame):
    """Gradient/shadow shell (kept exactly as before, on an inner _shell frame
    so the outer widget is free to carry its own fade-in/out opacity effect)
    with a status-colored stat-tile row replacing the old plain-text summary."""

    # (label, palette color, icon) per gap category — colors reused verbatim
    # from the app's existing palette / alert scheme, never invented ad-hoc:
    #   total → PRIMARY (brand identity)   · להוסיף → SUCCESS (positive)
    #   להסיר → ACCENT (neutral/informational)
    #   לסמן באדום → the same red already used for errors/delete actions
    #   אזהרות → the same amber already used for the warning-kind alert
    _TILE_SPEC = [
        ('total',   'סה"כ פערים',  PRIMARY,   '✓'),
        ('add',     'להוסיף',       SUCCESS,   '➕'),
        ('remove',  'להסיר',        ACCENT,    '➖'),
        ('mark',    'לסמן באדום',   '#dc2626', '🔴'),
        ('warn',    'אזהרות',       '#d97706', '⚠️'),
    ]

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setVisible(False)
        self.setStyleSheet('background: transparent;')
        self._output_path: str | None = None

        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)

        self._shell = QFrame()
        self._shell.setObjectName('resultsShell')
        self._shell.setStyleSheet("""
            QFrame#resultsShell {
                background: qlineargradient(x1:0, y1:0, x2:1, y2:1,
                    stop:0 #ecfdf5, stop:1 #f0fdf4);
                border: 1.5px solid #6ee7b7;
                border-radius: 14px;
            }
        """)
        self._shell.setGraphicsEffect(_shadow(16, 4, 25))
        outer.addWidget(self._shell)

        lay = QVBoxLayout(self._shell)
        lay.setContentsMargins(20, 16, 20, 16)
        lay.setSpacing(14)

        self._tiles_row = QHBoxLayout()
        self._tiles_row.setSpacing(8)
        lay.addLayout(self._tiles_row)

        self._open_btn = QPushButton('  פתח את הדוח  📂')
        self._open_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self._open_btn.setMinimumHeight(40)
        self._open_btn.setStyleSheet(f"""
            QPushButton {{
                background: qlineargradient(x1:0, y1:0, x2:1, y2:0,
                    stop:0 {SUCCESS}, stop:1 #10b981);
                color: white; border-radius: 9px;
                padding: 6px 28px; font-size: 14px; font-weight: bold;
            }}
            QPushButton:hover   {{ background: {SUCCESS_H}; }}
            QPushButton:pressed {{ background: #065f46; }}
        """)
        self._open_btn.clicked.connect(self._open)

        lay.addWidget(self._open_btn, 0, Qt.AlignmentFlag.AlignCenter)

    @staticmethod
    def _make_tile(value: int, label: str, color: str, icon: str) -> QFrame:
        tile = QFrame()
        tile.setObjectName('statTile')
        tile.setStyleSheet(f"""
            QFrame#statTile {{
                background: {_rgba(color, 0.10)};
                border: 1px solid {_rgba(color, 0.30)};
                border-radius: 10px;
            }}
        """)
        tlay = QVBoxLayout(tile)
        tlay.setContentsMargins(12, 9, 12, 8)
        tlay.setSpacing(2)

        val_lbl = QLabel(f'{icon}  {value}')
        val_lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
        vf = QFont(); vf.setPointSize(15); vf.setBold(True)
        val_lbl.setFont(vf)
        val_lbl.setStyleSheet(f'color: {color}; background: transparent;')

        cap_lbl = QLabel(label)
        cap_lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
        cap_lbl.setStyleSheet(f'color: {color}; font-size: 10px; font-weight: 600; background: transparent;')

        tlay.addWidget(val_lbl)
        tlay.addWidget(cap_lbl)
        return tile

    def show_results(self, path: str, math_count: int, eng_count: int,
                     mark_count: int = 0, warnings_count: int = 0,
                     add_count: int = 0, remove_count: int = 0):
        self._output_path = path
        total = math_count + eng_count
        counts = {'total': total, 'add': add_count, 'remove': remove_count,
                  'mark': mark_count, 'warn': warnings_count}

        while self._tiles_row.count():
            item = self._tiles_row.takeAt(0)
            w = item.widget()
            if w:
                w.deleteLater()

        for key, label, color, icon in self._TILE_SPEC:
            value = counts[key]
            if value <= 0:
                continue
            self._tiles_row.addWidget(self._make_tile(value, label, color, icon))

        _fade(self, True)

    def hide_results(self):
        _fade(self, False)
        self._output_path = None

    def _open(self):
        if self._output_path:
            subprocess.run(['open', self._output_path], check=False)


# ── Worker ────────────────────────────────────────────────────────────────────

class Worker(QThread):
    finished = pyqtSignal(object)   # dict — see the emit() call at the end of run()
    error    = pyqtSignal(str)
    status   = pyqtSignal(str)
    progress = pyqtSignal(int)

    def __init__(self, darush, yitzua, use_filter, date_start, date_end, output):
        super().__init__()
        self.darush     = darush
        self.yitzua     = yitzua
        self.use_filter = use_filter
        self.date_start = date_start
        self.date_end   = date_end
        self.output     = output
        # Cooperative cancellation: a plain bool is fine here (no lock needed) —
        # CPython's GIL makes a single attribute read/write atomic, and the only
        # consumer is this same object's run() polling it between stages. See
        # request_cancel()/_check_cancel() and MainWindow._cancel() for why this
        # replaced a QThread.terminate() call that could deadlock.
        self._cancel_requested = False

    def request_cancel(self):
        """Ask the worker to stop at its next safe checkpoint. Never call
        QThread.terminate() on this worker instead — an unconditional kill can
        land while the thread holds the GIL mid-bytecode, which reproducibly
        hangs QThread.wait() forever (confirmed against this exact codebase).
        A cooperative flag checked between stages is slightly less immediate
        but can never deadlock the UI thread."""
        self._cancel_requested = True

    def _check_cancel(self) -> bool:
        return self._cancel_requested

    def run(self):
        tmp     = tempfile.mkdtemp()
        d_fixed = os.path.join(tmp, 'd.xlsx')
        y_fixed = os.path.join(tmp, 'y.xlsx')
        try:
            self.status.emit('מתקן קבצים…');   self.progress.emit(10)
            # fix_xlsx/load_workbook fail on anything that isn't a real xlsx
            # package (corrupted download, wrong file picked, a genuine legacy
            # .xls binary file) by raising zipfile/openpyxl-internal exceptions.
            # Catch per-file so we can name which of the two is the problem,
            # instead of letting the generic handler below dump a raw Python
            # traceback (with local file paths) into the user-facing dialog.
            for label, src, dst in (('דרוש תיקון', self.darush, d_fixed),
                                     ('ייצוא שיטס', self.yitzua, y_fixed)):
                try:
                    fix_xlsx(src, dst)
                except Exception:
                    self.error.emit(
                        f'קובץ "{label}" פגום או שאינו קובץ Excel תקין (xlsx).\n'
                        'ודא שהקובץ לא נפגם בהעברה ושייצאת אותו כ-xlsx, ונסה שוב.'
                    )
                    return
            if self._check_cancel(): return

            self.status.emit('טוען קבצים…');   self.progress.emit(25)
            try:
                wb1 = load_workbook(d_fixed)
            except Exception:
                self.error.emit(
                    'קובץ "דרוש תיקון" פגום או שאינו קובץ Excel תקין (xlsx).\n'
                    'ודא שהקובץ לא נפגם בהעברה ושייצאת אותו כ-xlsx, ונסה שוב.'
                )
                return
            try:
                wb2 = load_workbook(y_fixed)
            except Exception:
                self.error.emit(
                    'קובץ "ייצוא שיטס" פגום או שאינו קובץ Excel תקין (xlsx).\n'
                    'ודא שהקובץ לא נפגם בהעברה ושייצאת אותו כ-xlsx, ונסה שוב.'
                )
                return
            if self._check_cancel(): return

            # ── בדיקות מבנה בסיסיות ────────────────────────────────────
            # The wrong kind of file in one of the two places (an old gap report, two
            # schedule files, …) — the same check, with the same wording, as the
            # browser version. It comes first so the message names the real mistake.
            problem = input_problem(wb1, wb2)
            if problem:
                self.error.emit(problem)
                return
            ws1 = wb1.active
            if ws1 is None or ws1.max_row < 3:
                self.error.emit('קובץ "דרוש תיקון" נראה ריק.\nוודא שבחרת את הקובץ הנכון.')
                return

            has_dates = any(
                ws1.cell(1, c).value and
                re.search(r'\d{1,2}[./]\d{1,2}', str(ws1.cell(1, c).value))
                for c in range(1, min(ws1.max_column + 1, 30))
            )
            if not has_dates:
                self.error.emit(
                    'קובץ "דרוש תיקון" לא נראה כתוכנית שיעורים.\n'
                    'שורה 1 צריכה להכיל תאריכים (למשל 01.05.2026).'
                )
                return

            has_yom = any(
                'יום' in str(wb2[sn].cell(1, c).value or '')
                for sn in wb2.sheetnames
                for c in range(1, min(wb2[sn].max_column + 1, 60))
            )
            if not has_yom:
                self.error.emit(
                    'קובץ "ייצוא שיטס" לא נראה כייצוא תקין.\n'
                    'שורה 1 צריכה להכיל "יום ראשון", "יום שני" וכו\'.'
                )
                return
            # ────────────────────────────────────────────────────────────
            if self._check_cancel(): return

            self.status.emit('משווה…');         self.progress.emit(50)
            # The period being checked: the user's date filter when there is one,
            # otherwise the range the system writes into the דרוש תיקון file name
            # ("…-2026-05-01-to-2026-05-31…"). It tells compare() that a lesson in
            # ייצוא שיטס on a day with no column at all in דרוש תיקון is still inside
            # the checked month — instead of being ignored as "some other week".
            window = ((self.date_start, self.date_end) if self.use_filter
                      else date_range_from_filename(os.path.basename(self.darush)))
            result = compare(wb1, wb2, window)
            # Nothing was read from one of the files → there is nothing to report, and
            # "no gaps" would be the most dangerous answer this tool can give.
            problem = input_problem(wb1, wb2, result)
            if problem:
                self.error.emit(problem)
                return
            diffs, tfm, drange, empty_sessions, missing_darush = result.as_tuple()
            notices = result.notices
            if self._check_cancel(): return

            if self.use_filter:
                diffs  = [d for d in diffs if self.date_start <= d['date'] <= self.date_end]
                empty_sessions  = [es  for es  in empty_sessions
                                   if self.date_start <= es['date']  <= self.date_end]
                missing_darush  = [mds for mds in missing_darush
                                   if self.date_start <= mds['date'] <= self.date_end]
                drange = (f"{self.date_start.strftime('%d.%m.%Y')} — "
                          f"{self.date_end.strftime('%d.%m.%Y')}")

            # Notices that need a human (a former/unknown tutor in the files, an
            # unreadable header, …) are a reason to produce the report on their own;
            # purely informational ones are not, but are still shown with the message.
            blocking_notices = [n for n in notices if n.get('level') != 'info']
            if not diffs and not empty_sessions and not missing_darush and not blocking_notices:
                extra = ''.join(f"\n\nℹ️ {n['text']}" for n in notices)
                if self.use_filter:
                    self.error.emit(
                        f'לא נמצאו פערים בין '
                        f'{self.date_start.strftime("%d.%m.%Y")} ל-{self.date_end.strftime("%d.%m.%Y")}.\n'
                        'נסה להרחיב את טווח התאריכים או לבטל את הסינון.' + extra
                    )
                else:
                    self.error.emit('לא נמצאו פערים — הקבצים נראים תואמים לחלוטין.' + extra)
                return
            if self._check_cancel(): return

            self.status.emit('בונה דוח…');     self.progress.emit(80)
            build_report(diffs, tfm, drange, self.output, empty_sessions, missing_darush, notices)
            if self._check_cancel(): return

            math_count     = len([d for d in diffs if d['subject'] == 'מתמטיקה'])
            eng_count      = len([d for d in diffs if d['subject'] == 'אנגלית'])
            mark_count     = len([d for d in diffs if d['type'] in (GAP_MARK_RED, GAP_MARK_GREEN)])
            unmarked_count = len([d for d in diffs if d['type'] == GAP_UNMARKED])
            warnings_count = (len([e for e in empty_sessions if not folded_away(e)])
                              + len(missing_darush) + len(blocking_notices))
            add_count      = len([d for d in diffs if d['type'] == GAP_ADD])
            remove_count   = len([d for d in diffs if d['type'] in (GAP_REMOVE, GAP_NOT_IN_SYS)])
            self.progress.emit(100)
            self.finished.emit({
                'output': self.output, 'drange': drange,
                'diffs': diffs, 'empty_sessions': empty_sessions, 'missing_darush': missing_darush,
                'notices': notices,
                'math': math_count, 'eng': eng_count, 'mark': mark_count,
                'unmarked': unmarked_count,
                'warnings': warnings_count, 'add': add_count, 'remove': remove_count,
            })

        except Exception as exc:
            # A cancel can race a file operation (e.g. _cancel() deleting the
            # output dir while build_report() is still writing to it) — that's
            # an expected side effect of stopping early, not a real failure,
            # so stay silent rather than surface a spurious error dialog.
            if not self._check_cancel():
                import traceback
                self.error.emit(f'שגיאה בעיבוד הקבצים:\n{exc}\n\n{traceback.format_exc()}')
        finally:
            shutil.rmtree(tmp, ignore_errors=True)


# ── Main window ───────────────────────────────────────────────────────────────

class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle('מתכנן הפערים')
        self.setMinimumWidth(1000)
        self.resize(1100, 720)
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft)
        self._settings       = QSettings('TutorDiff', 'TutorDiff')
        self._auto_assigning = False
        # Cancelled workers whose background QThread may not have actually
        # stopped yet — request_cancel() is deliberately non-blocking (see
        # Worker.request_cancel()'s docstring), so a rapid cancel-then-run
        # would otherwise drop the only Python reference to a QThread that's
        # still alive when _run() reassigns self._worker to a new one.
        # Deleting a running QThread is undefined behavior in Qt; see _run()
        # and _cancel() for how this list keeps that reference alive until
        # isFinished() confirms the thread has actually wound down.
        self._retiring_workers = []

        # Preview/Dashboard state — populated after a run completes (see
        # Worker.finished → _on_worker_finished). All UI-only, never written
        # back to the Excel files.
        self._last           = None    # last Worker result dict
        self._handled         = set()  # gap-session ids marked "handled" (UI only)
        self._filter_subject  = 'all'
        self._filter_branch   = 'all'
        self._filter_search   = ''

        # Warnings banner (empty-session / missing-darush) expand-collapse state
        self._warn_group_widgets   = []     # per-tutor group QFrames, current banner
        self._warn_expanded        = False
        self._warn_collapse_threshold = 3
        self._warn_toggle_btn      = None

        self.setAcceptDrops(True)
        self._build_ui()
        self._restore_last_files()
        try:
            saved_screen = int(self._settings.value('screen', 0) or 0)
        except (TypeError, ValueError):
            saved_screen = 0
        self._go(saved_screen if 0 <= saved_screen <= 4 else 0)

    # ── Shell: sidebar + stacked screens ────────────────────────────────────

    def _build_ui(self):
        root_widget = QWidget()
        root_widget.setStyleSheet(f'background: {BG};')
        self.setCentralWidget(root_widget)

        outer = QHBoxLayout(root_widget)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.setSpacing(0)

        self.stack = QStackedWidget()
        self.stack.setStyleSheet(f'background: {CONTENT_BG};')

        self.home_screen      = self._build_home_screen()
        self.preview_screen   = self._build_preview_screen()
        self.dashboard_screen = self._build_dashboard_screen()
        self.history_screen   = self._build_history_screen()
        self.config_screen    = self._build_config_screen()
        for w in (self.home_screen, self.preview_screen, self.dashboard_screen,
                  self.history_screen, self.config_screen):
            self.stack.addWidget(w)

        self.sidebar = self._build_sidebar()

        # Under Qt.LayoutDirection.RightToLeft, QHBoxLayout places the first-added
        # widget at the right edge — sidebar must be added before stack to land on the right.
        outer.addWidget(self.sidebar, 0)
        outer.addWidget(self.stack, 1)

        QShortcut(QKeySequence('Ctrl+Return'), self).activated.connect(self._run)

    def _build_sidebar(self) -> QWidget:
        bar = QWidget()
        bar.setFixedWidth(218)
        bar.setStyleSheet(f'background: {NAV_BG}; border-left: 1px solid #e7ddcf;')
        lay = QVBoxLayout(bar)
        lay.setContentsMargins(14, 22, 14, 18)
        lay.setSpacing(4)

        top = QHBoxLayout()
        top.setSpacing(11)
        top.setContentsMargins(8, 0, 8, 12)
        logo = QLabel('📊')
        logo.setFixedSize(40, 40)
        logo.setAlignment(Qt.AlignmentFlag.AlignCenter)
        logo.setStyleSheet(f'background:{PRIMARY}; border-radius:12px; font-size:20px;')
        logo.setGraphicsEffect(_shadow(14, 5, 60, (200, 103, 74)))
        tt = QVBoxLayout()
        tt.setSpacing(0)
        n1 = QLabel('מתכנן הפערים')
        n1.setStyleSheet(f'color:{TEXT}; background:transparent;')
        n1.setFont(QFont('Rubik', 13, QFont.Weight.Bold))
        n2 = QLabel('השוואת קבצים')
        n2.setStyleSheet(f'color:{FAINT}; font-size:11px; background:transparent;')
        tt.addWidget(n1)
        tt.addWidget(n2)
        top.addWidget(logo)
        top.addLayout(tt)
        top.addStretch()
        lay.addLayout(top)

        self._nav_btns = []
        self._preview_badge = None
        items = [('🏠', 'בית'), ('📋', 'פערים'), ('📊', 'סיכום'), ('🕐', 'היסטוריה'), ('⚙️', 'הגדרות')]
        for i, (icon, label) in enumerate(items):
            row_w = QWidget()
            row_w.setStyleSheet('background:transparent;')
            row = QHBoxLayout(row_w)
            row.setContentsMargins(0, 0, 0, 0)
            row.setSpacing(6)

            b = QPushButton(f'  {icon}   {label}')
            b.setCheckable(True)
            b.setCursor(Qt.CursorShape.PointingHandCursor)
            b.setLayoutDirection(Qt.LayoutDirection.RightToLeft)
            b.setStyleSheet(f"""
                QPushButton {{ text-align:right; border:none; border-radius:11px;
                    padding:12px 13px; font-size:15px; font-weight:600;
                    color:{MUTED}; background:transparent; }}
                QPushButton:hover:!checked {{ background:#ece2d4; }}
                QPushButton:checked {{ background:{PRIMARY_SOFT}; color:{PRIMARY_H}; }}
                QPushButton:pressed {{ background:{_rgba(PRIMARY, 0.22)}; color:{PRIMARY_H}; }}
            """)
            b.clicked.connect(lambda _, idx=i: self._go(idx))
            row.addWidget(b, 1)

            if i == 1:
                badge = QLabel('')
                badge.setFixedSize(20, 20)
                badge.setAlignment(Qt.AlignmentFlag.AlignCenter)
                badge.setStyleSheet(
                    f'background:{AMBER_TX2}; color:white; border-radius:10px; '
                    f'font-size:11px; font-weight:700;')
                badge.setVisible(False)
                row.addWidget(badge)
                self._preview_badge = badge

            self._nav_btns.append(b)
            lay.addWidget(row_w)

        lay.addStretch()
        foot = QLabel('גרסה 2.0 · עיצוב ממשק\nהשוואת קבצים לוח שיעורים')
        foot.setStyleSheet(f'color:{FAINT}; font-size:11px; background:transparent; '
                           f'border-top:1px solid #e7ddcf; padding-top:12px;')
        lay.addWidget(foot)
        return bar

    def _go(self, idx: int):
        if idx == 3:
            self._populate_history()

        # Instant switch — no cross-fade. Each screen's page widget (the
        # QScrollArea from _screen_scaffold) contains descendants with their own
        # persistent QGraphicsDropShadowEffect (DropZone via _HoverLiftFrame,
        # build_btn's _shadow(), stat/gap cards). Putting a QGraphicsOpacityEffect
        # on the page itself to animate it nests one live QGraphicsEffect over
        # widgets that already carry another — Qt's offscreen effect rendering
        # doesn't handle that combination reliably, especially while a child's
        # own effect is mid-animation (hover lift), and it was reproducibly
        # corrupting the paint state of those children (they'd stop rendering
        # entirely, permanently, after navigating away and back) with
        # "QPainter::begin: A paint device can only be painted by one painter"
        # spamming the console. Not worth chasing a workaround for a
        # transition animation — plain instant switching is correct and safe.
        self.stack.setCurrentIndex(idx)
        for i, b in enumerate(self._nav_btns):
            b.setChecked(i == idx)
        self._settings.setValue('screen', idx)
        self._update_nav_badge()

    def _update_nav_badge(self):
        if not self._preview_badge:
            return
        warn_n = 0
        if self._last:
            warn_n = (len([e for e in self._last['empty_sessions'] if not folded_away(e)])
                      + len(self._last['missing_darush'])
                      + len([n for n in self._last.get('notices', []) if n.get('level') != 'info']))
        self._preview_badge.setText(str(warn_n))
        self._preview_badge.setVisible(warn_n > 0 and self.stack.currentIndex() != 1)

    # ── Shared screen helpers ───────────────────────────────────────────────

    @staticmethod
    def _screen_scaffold():
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setStyleSheet(_scrollbar_qss('QScrollArea{border:none;background:transparent;}'))
        inner = QWidget()
        inner.setStyleSheet('background:transparent;')
        lay = QVBoxLayout(inner)
        lay.setContentsMargins(34, 30, 34, 30)
        lay.setSpacing(14)
        scroll.setWidget(inner)
        return scroll, lay

    @staticmethod
    def _clear_layout(layout):
        while layout.count():
            item = layout.takeAt(0)
            w = item.widget()
            if w is not None:
                w.deleteLater()
            else:
                sub = item.layout()
                if sub is not None:
                    MainWindow._clear_layout(sub)

    @staticmethod
    def _section_card(title: str, content: QWidget) -> QFrame:
        """A full bordered content card with a borderless title inside it —
        never a boxed/bordered header on its own (see FIXES.md #1)."""
        # NOTE: a bare `QFrame{...}` selector cascades to every QLabel child too
        # (QLabel subclasses QFrame in Qt) — always scope container borders to
        # an objectName so they don't leak onto the labels/content inside.
        card = QFrame()
        card.setObjectName('sectionCard')
        card.setStyleSheet(f"QFrame#sectionCard{{background:#fff; border:1.5px solid {BORDER}; border-radius:14px;}}")
        card.setGraphicsEffect(_shadow(14, 3, 20))
        lay = QVBoxLayout(card)
        lay.setContentsMargins(18, 16, 18, 16)
        lay.setSpacing(12)
        t = QLabel(title)
        t.setFont(QFont('Rubik', 16, QFont.Weight.Bold))
        t.setStyleSheet(f'color:{TEXT}; background:transparent;')
        lay.addWidget(t)
        lay.addWidget(content)
        return card

    @staticmethod
    def _animate_count(label: QLabel, target: int, duration: int = 550):
        """Quick count-up from 0 → target the first time a stat card populates —
        same QVariantAnimation + OutCubic idiom ToggleSwitch already uses for its
        slide, just driving a label's text instead of a paintEvent position."""
        if target <= 0:
            label.setText('0')
            return
        anim = QVariantAnimation(label)
        anim.setDuration(duration)
        anim.setEasingCurve(QEasingCurve.Type.OutCubic)
        anim.setStartValue(0)
        anim.setEndValue(target)
        anim.valueChanged.connect(lambda v: label.setText(str(int(v))))
        label._count_anim = anim  # keep a reference alive for the duration
        anim.start()

    @staticmethod
    def _stat_card(value: int, label: str, bg: str, bd: str, tx: str, big: int = 24) -> QFrame:
        card = QFrame()
        card.setObjectName('statCard')
        card.setStyleSheet(f"QFrame#statCard{{background:{bg}; border:1.5px solid {bd}; border-radius:14px;}}")
        card.setGraphicsEffect(_shadow(14, 3, 20))
        lay = QVBoxLayout(card)
        lay.setContentsMargins(16, 14, 16, 14)
        lay.setSpacing(4)
        top = QLabel(label)
        top.setAlignment(Qt.AlignmentFlag.AlignCenter)
        top.setStyleSheet(f'color:{MUTED}; font-size:13px; font-weight:600; background:transparent;')
        num = QLabel('0')
        num.setAlignment(Qt.AlignmentFlag.AlignCenter)
        num.setFont(QFont('Rubik', big, QFont.Weight.Bold))
        num.setStyleSheet(f'color:{tx}; background:transparent;')
        MainWindow._animate_count(num, value)
        lay.addWidget(top)
        lay.addWidget(num)
        return card

    @staticmethod
    def _make_chip(text: str, active_bg: str, active_tx: str, on_click) -> QPushButton:
        btn = QPushButton(text)
        btn.setCheckable(True)
        btn.setCursor(Qt.CursorShape.PointingHandCursor)
        btn.setStyleSheet(f"""
            QPushButton {{ background:{CONTENT_BG}; color:{MUTED}; border:1px solid {BORDER};
                border-radius:9px; padding:6px 14px; font-size:12px; font-weight:600; }}
            QPushButton:hover:!checked {{ background:white; }}
            QPushButton:checked {{ background:{active_bg}; color:{active_tx}; border-color:{active_bg}; }}
            QPushButton:pressed {{ background:{PRIMARY_SOFT}; border-color:{PRIMARY}; }}
        """)
        btn.clicked.connect(on_click)
        return btn

    @staticmethod
    def _icon_badge(emoji: str, bg: str, size: int = 28, font_size: int = 14) -> QLabel:
        """A small circular icon badge — an emoji glyph on a soft colored
        circle, instead of a bare inline glyph — used for the leading icon on
        banner-style elements (warnings banner, config lock notice) so they
        read as designed rather than default-styled."""
        badge = QLabel(emoji)
        badge.setFixedSize(size, size)
        badge.setAlignment(Qt.AlignmentFlag.AlignCenter)
        badge.setStyleSheet(f'background:{bg}; border-radius:{size // 2}px; font-size:{font_size}px;')
        return badge

    # ── Home screen ──────────────────────────────────────────────────────────

    def _build_home_screen(self) -> QWidget:
        scroll, lay = self._screen_scaffold()
        wrap = QWidget()
        wrap.setMaximumWidth(660)
        wrap.setStyleSheet('background:transparent;')
        v = QVBoxLayout(wrap)
        v.setSpacing(18)
        v.setContentsMargins(0, 0, 0, 0)

        h1 = QLabel('בואו נתחיל')
        h1.setAlignment(Qt.AlignmentFlag.AlignCenter)
        h1.setFont(QFont('Rubik', 24, QFont.Weight.Bold))
        h1.setStyleSheet(f'color:{TEXT}; background:transparent;')
        h2 = QLabel('העלו את שני הקבצים — ונכין לכם דוח מסודר של מה לתקן')
        h2.setAlignment(Qt.AlignmentFlag.AlignCenter)
        h2.setStyleSheet(f'color:{MUTED}; font-size:15px; background:transparent;')
        v.addWidget(h1)
        v.addWidget(h2)

        v.addWidget(self._build_stepper())

        zones = QHBoxLayout()
        zones.setSpacing(10)
        self.darush_zone = DropZone('דרוש תיקון', 'גרור לכאן את קובץ התיקון')
        self.yitzua_zone = DropZone('ייצוא שיטס', 'גרור לכאן את קובץ שיטס')
        self.darush_zone.file_changed.connect(self._on_darush_file)
        self.yitzua_zone.file_changed.connect(self._on_yitzua_file)
        self.darush_zone.cleared.connect(lambda: self._settings.setValue('darush_path', ''))
        self.yitzua_zone.cleared.connect(lambda: self._settings.setValue('yitzua_path', ''))

        swap_btn = QPushButton('⇄')
        swap_btn.setToolTip('החלף בין הקבצים')
        swap_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        swap_btn.setFixedSize(40, 40)
        swap_btn.setStyleSheet(f"""
            QPushButton {{
                background: #fff; border: 1.5px solid #e7ddcf;
                border-radius: 12px; font-size: 19px; color: {MUTED};
            }}
            QPushButton:hover   {{ border-color: {PRIMARY}; color: {PRIMARY}; }}
            QPushButton:pressed {{ background: {PRIMARY_SOFT}; }}
        """)
        swap_btn.clicked.connect(self._swap_files)

        zones.addWidget(self.darush_zone)
        zones.addWidget(swap_btn, 0, Qt.AlignmentFlag.AlignVCenter)
        zones.addWidget(self.yitzua_zone)
        v.addLayout(zones)

        self.date_card = DateRangeCard()
        v.addWidget(self.date_card)

        # ── Progress / "comparing…" card — replaces the button's spot while a
        #    run is in flight; cross-fades in/out via the shared _fade() idiom.
        self.progress_panel = QFrame()
        self.progress_panel.setObjectName('progressPanel')
        self.progress_panel.setStyleSheet(
            f"QFrame#progressPanel{{background:#fff; border:1.5px solid {BORDER}; border-radius:16px;}}")
        pp_lay = QVBoxLayout(self.progress_panel)
        pp_lay.setContentsMargins(20, 18, 20, 18)
        pp_lay.setSpacing(10)

        # _ShimmerProgressBar (see class above): same value/easing behavior as
        # a plain QProgressBar, plus a soft animated light sweep across the
        # filled portion — started/stopped alongside the run itself (_run /
        # _on_worker_finished / _on_error / _cancel), not tied to a
        # QGraphicsEffect so it can't conflict with progress_panel's own fade.
        self.progress_bar = _ShimmerProgressBar()
        self.progress_bar.setRange(0, 100)
        self.progress_bar.setTextVisible(False)
        self.progress_bar.setFixedHeight(10)
        self.progress_bar.setStyleSheet(f"""
            QProgressBar {{
                background: #efe7db; border-radius: 5px; border: none;
            }}
            QProgressBar::chunk {{
                background: qlineargradient(x1:0, y1:0, x2:1, y2:0,
                    stop:0 {PRIMARY}, stop:0.55 #d97e5c, stop:1 #e09076);
                border-radius: 5px;
            }}
        """)
        pp_lay.addWidget(self.progress_bar)
        # Worker.progress emits discrete jumps (10/25/50/80/100) — this animation
        # eases the bar's displayed value between them instead of snapping.
        self._progress_anim = QPropertyAnimation(self.progress_bar, b'value', self)
        self._progress_anim.setDuration(320)
        self._progress_anim.setEasingCurve(QEasingCurve.Type.OutCubic)

        # Status text as a small centered pill (not a bare full-width line) —
        # gives it more visual weight as it steps through stages, and pairs
        # with a per-stage icon prefixed in _on_worker_status().
        self.status_lbl = QLabel('')
        self.status_lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.status_lbl.setStyleSheet(f"""
            QLabel {{ color:{TEXT}; background:{PRIMARY_SOFT}; font-size:13px; font-weight:700;
                border-radius:9px; padding:5px 14px; min-height:18px; }}
        """)
        self.status_lbl.setSizePolicy(QSizePolicy.Policy.Maximum, QSizePolicy.Policy.Preferred)
        pp_lay.addWidget(self.status_lbl, 0, Qt.AlignmentFlag.AlignCenter)

        self.cancel_btn = QPushButton('✕   ביטול')
        self.cancel_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.cancel_btn.setFixedHeight(30)
        self.cancel_btn.setStyleSheet(f"""
            QPushButton {{
                background: {RED_BG}; border: 1px solid {RED_BD};
                border-radius: 7px; padding: 3px 20px;
                font-size: 12px; color: {RED_TX};
            }}
            QPushButton:hover   {{ background: #f3d3c8; }}
            QPushButton:pressed {{ background: #eabba9; }}
        """)
        self.cancel_btn.clicked.connect(self._cancel)
        pp_lay.addWidget(self.cancel_btn, 0, Qt.AlignmentFlag.AlignCenter)

        self.progress_panel.setVisible(False)
        v.addWidget(self.progress_panel)

        self.build_btn = QPushButton('✦   צור דוח פערים')
        self.build_btn.setMinimumHeight(56)
        self.build_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.build_btn.setFont(QFont('Rubik', 18, QFont.Weight.Bold))
        self.build_btn.setStyleSheet(f"""
            QPushButton {{ background:{PRIMARY}; color:white; border:none; border-radius:15px; }}
            QPushButton:hover   {{ background:{PRIMARY_H}; }}
            QPushButton:pressed {{ background:#963f2a; }}
            QPushButton:disabled {{ background:#cbb8ac; color:#f0e7df; }}
        """)
        self.build_btn.setGraphicsEffect(_shadow(24, 9, 82, (200, 103, 74)))
        self.build_btn.setToolTip('⌘↩')
        self.build_btn.clicked.connect(self._run)
        v.addWidget(self.build_btn)

        reassure = QLabel('מומלץ לא לשנות את הקבצים שלכם — רק ליצור דוח חדש')
        reassure.setAlignment(Qt.AlignmentFlag.AlignCenter)
        reassure.setStyleSheet(f'color:{FAINT}; font-size:12px; background:transparent;')
        v.addWidget(reassure)

        # Center the content block both horizontally and vertically within the
        # available screen area, regardless of window size.
        row = QHBoxLayout()
        row.addStretch()
        row.addWidget(wrap)
        row.addStretch()
        lay.addStretch()
        lay.addLayout(row)
        lay.addStretch()
        return scroll

    def _build_stepper(self) -> QWidget:
        w = QWidget()
        w.setStyleSheet('background:transparent;')
        row = QHBoxLayout(w)
        row.setSpacing(8)
        row.setAlignment(Qt.AlignmentFlag.AlignCenter)
        steps = [('1', 'העלאת קבצים'), ('2', 'יצירת דוח'), ('3', 'תוצאות')]
        self._stepper_chips = {}   # step number -> (chip, dot, label) — restyled by _set_step()
        for i, (num, label) in enumerate(steps):
            chip = QWidget()
            ch = QHBoxLayout(chip)
            ch.setSpacing(9)
            ch.setContentsMargins(8, 7, 15, 7)
            dot = QLabel(num)
            dot.setFixedSize(24, 24)
            dot.setAlignment(Qt.AlignmentFlag.AlignCenter)
            dot.setFont(QFont('Rubik', 12, QFont.Weight.Bold))
            t = QLabel(label)
            ch.addWidget(dot)
            ch.addWidget(t)
            row.addWidget(chip)
            self._stepper_chips[i + 1] = (chip, dot, t)
            if i < 2:
                line = QLabel()
                line.setFixedSize(24, 2)
                line.setStyleSheet('background:#e0d4c4;')
                row.addWidget(line)
        self._set_step(1)   # idle state — matches the pre-existing hardcoded default
        return w

    def _set_step(self, step: int):
        """Restyle the Home-screen stepper chips so `step` (1, 2 or 3) reads as
        the current stage. Reuses the exact active/inactive style rules
        _build_stepper always applied to step 1 — just re-appliable to whichever
        chip is current now. Safe to call before the stepper exists."""
        if not hasattr(self, '_stepper_chips'):
            return
        for n, (chip, dot, label) in self._stepper_chips.items():
            if n == step:
                dot.setStyleSheet(f'background:{PRIMARY}; color:white; border-radius:12px;')
                chip.setStyleSheet('background:#fff; border:1.5px solid #ecc9bb; border-radius:999px;')
                txt_c = TEXT
            else:
                dot.setStyleSheet(f'background:#e7ddcf; color:{FAINT}; border-radius:12px;')
                chip.setStyleSheet('background:transparent;')
                txt_c = FAINT
            label.setStyleSheet(f'color:{txt_c}; font-size:14px; font-weight:600; background:transparent;')

    # ── helpers ───────────────────────────────────────────────────────────────

    def _restore_last_files(self):
        self._auto_assigning = True   # don't re-detect files from previous session
        try:
            for key, zone in [('darush_path', self.darush_zone),
                               ('yitzua_path', self.yitzua_zone)]:
                path = self._settings.value(key, '')
                if path and os.path.exists(path):
                    zone.set_file(path)
        finally:
            self._auto_assigning = False

    def _swap_files(self):
        d_path = self.darush_zone.file_path
        y_path = self.yitzua_zone.file_path
        self._auto_assigning = True   # user explicitly swapped — don't re-detect
        try:
            if y_path:
                self.darush_zone.set_file(y_path)
            else:
                self.darush_zone._clear()
            if d_path:
                self.yitzua_zone.set_file(d_path)
            else:
                self.yitzua_zone._clear()
        finally:
            self._auto_assigning = False

    # ── File-type auto-detection ──────────────────────────────────────────────

    def _on_darush_file(self, path: str):
        self._settings.setValue('darush_path', path)
        if not self._auto_assigning:
            self._auto_assign(path, self.darush_zone)

    def _on_yitzua_file(self, path: str):
        self._settings.setValue('yitzua_path', path)
        if not self._auto_assigning:
            self._auto_assign(path, self.yitzua_zone)

    def _auto_assign(self, path: str, dropped_on: DropZone):
        detected = _detect_file_type(path)
        if detected is None:
            return
        correct = self.darush_zone if detected == 'darush' else self.yitzua_zone
        if dropped_on is correct:
            return
        self._auto_assigning = True
        try:
            dropped_on._clear()
            correct.set_file(path)
            self.status_lbl.setText('✓ זוהה אוטומטית — סודר לאזור הנכון')
            QTimer.singleShot(3000, lambda: self.status_lbl.setText(''))
        finally:
            self._auto_assigning = False

    # ── Run history (data layer — shared by _notify_and_record & HistoryScreen) ─

    def _load_run_history(self) -> list:
        import json
        try:
            return json.loads(self._settings.value('run_history', '[]'))
        except Exception:
            return []

    def _save_run_history(self, entry: dict):
        import json, shutil
        base = QStandardPaths.writableLocation(
            QStandardPaths.StandardLocation.AppDataLocation)
        run_dir = os.path.join(base, 'runs',
                               datetime.now().strftime('%Y%m%d_%H%M%S'))
        try:
            os.makedirs(run_dir, exist_ok=True)
            for priv_key, pub_key, dest_name in [
                ('_report_path', 'report_path', 'דוח_פערים.xlsx'),
                ('_darush_path', 'darush_path', 'דרוש_תיקון.xlsx'),
                ('_yitzua_path', 'yitzua_path', 'ייצוא_שיטס.xlsx'),
            ]:
                src = entry.pop(priv_key, None)
                if src and os.path.exists(src):
                    dest = os.path.join(run_dir, dest_name)
                    shutil.copy2(src, dest)
                    entry[pub_key] = dest
            entry['run_dir'] = run_dir
        except Exception:
            pass

        history = self._load_run_history()
        history.insert(0, entry)
        for old in history[20:]:
            old_dir = old.get('run_dir', '')
            if old_dir and os.path.isdir(old_dir):
                try: shutil.rmtree(old_dir)
                except Exception: pass
        self._settings.setValue('run_history', json.dumps(history[:20]))

    # ── run ───────────────────────────────────────────────────────────────────

    def _run(self):
        darush = self.darush_zone.file_path
        yitzua = self.yitzua_zone.file_path

        if not darush:
            _alert(self, 'חסר קובץ', 'יש לבחור קובץ "דרוש תיקון".')
            return
        if not yitzua:
            _alert(self, 'חסר קובץ', 'יש לבחור קובץ "ייצוא שיטס".')
            return
        if not os.path.exists(darush):
            _alert(self, 'קובץ לא נמצא', f'הקובץ "דרוש תיקון" לא נמצא בנתיב:\n{darush}')
            self.darush_zone._clear()
            return
        if not os.path.exists(yitzua):
            _alert(self, 'קובץ לא נמצא', f'הקובץ "ייצוא שיטס" לא נמצא בנתיב:\n{yitzua}')
            self.yitzua_zone._clear()
            return
        if os.path.abspath(darush) == os.path.abspath(yitzua):
            _alert(self, 'קבצים זהים', 'שני הקבצים הם אותו קובץ.\nיש לבחור שני קבצים שונים.')
            return
        if self.date_card.is_active():
            if self.date_card.get_start() > self.date_card.get_end():
                _alert(self, 'טווח תאריכים שגוי', 'תאריך ההתחלה חייב להיות לפני תאריך הסיום.')
                return

        # Prune cancelled workers from earlier rounds whose thread has since
        # actually finished (non-blocking check — see _retiring_workers'
        # definition in __init__). This is the only place a new Worker gets
        # created, so it's the only place the old one's reference would
        # otherwise be silently dropped.
        self._retiring_workers = [w for w in self._retiring_workers if not w.isFinished()]

        # Build to a temp file first — we learn the date range only after processing
        tmp_output = os.path.join(tempfile.mkdtemp(), 'report.xlsx')

        self.build_btn.setEnabled(False)
        self._progress_anim.stop()
        self.progress_bar.setValue(0)
        self._on_worker_status('מתקן קבצים…')
        _fade(self.progress_panel, True)
        self.progress_bar.start_shimmer()
        self._set_step(2)

        self._worker = Worker(
            self.darush_zone.file_path,
            self.yitzua_zone.file_path,
            self.date_card.is_active(),
            date_start=self.date_card.get_start(),
            date_end=self.date_card.get_end(),
            output=tmp_output,
        )
        self._worker.finished.connect(self._on_worker_finished)
        self._worker.error.connect(self._on_error)
        self._worker.status.connect(self._on_worker_status)
        self._worker.progress.connect(self._animate_progress)
        self._worker.start()

    # Small stage-appropriate icon prefixed onto Worker's status text (see
    # Worker.run()'s status.emit() calls for the exact stage strings) — purely
    # a display-layer touch, connected in place of a raw setText so the
    # underlying stage strings Worker emits don't need to change.
    _STAGE_ICONS = {
        'מתקן קבצים…': '🛠️',
        'טוען קבצים…': '📂',
        'משווה…':      '🔍',
        'בונה דוח…':   '📊',
    }

    def _on_worker_status(self, msg: str):
        icon = self._STAGE_ICONS.get(msg, '')
        self.status_lbl.setText(f'{icon}  {msg}' if icon else msg)

    def _animate_progress(self, value: int):
        """Ease the progress bar's displayed value to Worker's next staged
        target instead of snapping — the Worker's own emissions stay discrete."""
        self._progress_anim.stop()
        self._progress_anim.setStartValue(self.progress_bar.value())
        self._progress_anim.setEndValue(value)
        self._progress_anim.start()

    @staticmethod
    def _smart_filename(drange: str) -> str:
        """'01.05.2026 — 31.05.2026'  →  'דוח_פערים_01.05-31.05.xlsx'"""
        parts = [p.strip() for p in drange.split('—')]
        if len(parts) == 2:
            d1 = '.'.join(parts[0].split('.')[:2])   # "01.05"
            d2 = '.'.join(parts[1].split('.')[:2])   # "31.05"
            return f'דוח_פערים_{d1}-{d2}.xlsx'
        return 'דוח_פערים.xlsx'

    def _on_worker_finished(self, res: dict):
        """res = {'output','drange','diffs','empty_sessions','missing_darush',
                   'math','eng','mark','warnings','add','remove'} — see Worker.run()."""
        self.build_btn.setEnabled(True)
        _fade(self.progress_panel, False)
        self.progress_bar.stop_shimmer()
        self.status_lbl.setText('')
        self._set_step(3)   # results are in — set before the (blocking) save dialog opens

        # Ask where to save, with smart filename derived from the actual date range
        from PyQt6.QtWidgets import QFileDialog
        filename = self._smart_filename(res['drange'])
        default  = os.path.join(os.path.expanduser('~'), 'Downloads', filename)
        output, _ = QFileDialog.getSaveFileName(self, 'שמור דוח', default, 'Excel (*.xlsx)')
        tmp_dir = os.path.dirname(res['output'])
        if not output:
            shutil.rmtree(tmp_dir, ignore_errors=True)
            return
        if not output.endswith('.xlsx'):
            output += '.xlsx'

        try:
            shutil.move(res['output'], output)
        except OSError as exc:
            # A real failure mode, not hypothetical: full disk, a read-only or
            # since-ejected destination volume, or a permission error on the
            # chosen folder. Left uncaught, this would raise inside a Qt slot
            # invoked from the event loop — PyQt6 can abort the whole process
            # for that instead of just failing the one operation.
            _alert(self, 'שגיאה בשמירה',
                   f'לא ניתן היה לשמור את הדוח ביעד שנבחר:\n{exc}\n\n'
                   'בדוק הרשאות כתיבה ומקום פנוי ביעד, ונסה שוב.', 'error')
            self.build_btn.setEnabled(True)
            self._set_step(1)
            return
        finally:
            shutil.rmtree(tmp_dir, ignore_errors=True)
        res['output'] = output

        self._last     = res
        self._handled  = set()
        self._populate_preview(res)
        self._populate_dashboard(res)
        self._go(1)   # jump to the Preview ("פערים") screen with the fresh results

        # Deferred one tick so the screen switch/fade gets to render its first
        # frames before the blocking osascript/file-copy calls below run.
        QTimer.singleShot(0, lambda: self._notify_and_record(res, output))

    def _notify_and_record(self, res: dict, output: str):
        self._mac_notify(res['math'] + res['eng'])
        self._save_run_history({
            'timestamp':      datetime.now().strftime('%d.%m.%Y %H:%M'),
            'drange':         res['drange'],
            'math_count':     res['math'],
            'eng_count':      res['eng'],
            'mark_count':     res['mark'],
            'warnings_count': res['warnings'],
            'add_count':      res['add'],
            'remove_count':   res['remove'],
            'darush_file':    Path(self.darush_zone.file_path or '').name,
            'yitzua_file':    Path(self.yitzua_zone.file_path or '').name,
            '_report_path':   output,
            '_darush_path':   self.darush_zone.file_path,
            '_yitzua_path':   self.yitzua_zone.file_path,
        })

    def _on_error(self, msg: str):
        self.build_btn.setEnabled(True)
        _fade(self.progress_panel, False)
        self.progress_bar.stop_shimmer()
        self.status_lbl.setText('')
        self._set_step(1)
        if hasattr(self, '_worker'):
            try: shutil.rmtree(os.path.dirname(self._worker.output), ignore_errors=True)
            except Exception: pass
        _alert(self, 'שגיאה', msg, 'error')

    def _cancel(self):
        if hasattr(self, '_worker') and self._worker.isRunning():
            # Disconnect signals first, so if the worker is already past its
            # next cancel checkpoint and finishes normally in the background,
            # its late finished/error emission is a no-op instead of reopening
            # a save dialog or an error alert on top of a UI we've already reset.
            for sig in (self._worker.finished, self._worker.error,
                        self._worker.status, self._worker.progress):
                try: sig.disconnect()
                except Exception: pass
            # Cooperative stop, not QThread.terminate(): an unconditional kill
            # can land while the thread holds the GIL mid-bytecode, which
            # reproducibly hung QThread.wait() forever — a real deadlock this
            # replaces. The worker checks this flag between stages and returns
            # on its own; we don't block waiting for it since the UI below
            # already reflects "cancelled" and the disconnected signals make
            # whatever the thread does afterward harmless.
            self._worker.request_cancel()
            try: shutil.rmtree(os.path.dirname(self._worker.output), ignore_errors=True)
            except Exception: pass
            # Keep a reference until the thread actually stops (see
            # _retiring_workers in __init__/_run()) — request_cancel() is
            # intentionally non-blocking, so the underlying QThread can still
            # be alive after this method returns, and _run() overwriting
            # self._worker on the very next click must not be the only thing
            # standing between it and garbage collection.
            self._retiring_workers.append(self._worker)
        self.build_btn.setEnabled(True)
        _fade(self.progress_panel, False)
        self.progress_bar.stop_shimmer()
        self.status_lbl.setText('')
        self._set_step(1)

    def _open_last_report(self):
        if self._last and self._last.get('output'):
            subprocess.run(['open', self._last['output']], check=False)

    # ── Preview ("פערים") screen ─────────────────────────────────────────────

    def _build_preview_screen(self) -> QWidget:
        scroll, lay = self._screen_scaffold()

        head_row = QHBoxLayout()
        head_row.setSpacing(8)
        title_col = QVBoxLayout()
        title_col.setSpacing(2)
        h1 = QLabel('הפערים שצריך לתקן')
        h1.setFont(QFont('Rubik', 24, QFont.Weight.Bold))
        h1.setStyleSheet(f'color:{TEXT}; background:transparent;')
        self._preview_sub = QLabel('עדיין לא הרצתם השוואה')
        self._preview_sub.setStyleSheet(f'color:{MUTED}; font-size:14px; background:transparent;')
        title_col.addWidget(h1)
        title_col.addWidget(self._preview_sub)
        head_row.addLayout(title_col)
        head_row.addStretch()

        # Padding/gap trimmed slightly from the original (8px 16-18px, 3-space
        # icon gap) — this row packs a fixed title plus 3 buttons and was
        # measured to overflow the 1000px minimum window width by ~30px;
        # fixed short content like this doesn't need a FlowLayout, just a
        # tighter fit (see responsive-audit notes).
        share_btn = QPushButton('📤 שיתוף')
        pdf_btn   = QPushButton('📄 ייצוא PDF')
        for b, msg in ((share_btn, 'שיתוף הדוח יתווסף בעדכון הבא.'),
                       (pdf_btn, 'ייצוא ל-PDF יתווסף בעדכון הבא.')):
            b.setCursor(Qt.CursorShape.PointingHandCursor)
            b.setStyleSheet(f"""
                QPushButton {{ background:#fff; border:1px solid {BORDER}; border-radius:10px;
                    padding:7px 11px; font-size:13px; color:{MUTED}; font-weight:600; }}
                QPushButton:hover   {{ background:{CONTENT_BG}; }}
                QPushButton:pressed {{ background:#ece2d4; }}
            """)
            b.clicked.connect(lambda _, m=msg: _alert(self, 'בקרוב', m, 'warning'))
            head_row.addWidget(b)

        open_btn = QPushButton('📂 פתח ב-Excel')
        open_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        open_btn.setStyleSheet(f"""
            QPushButton {{ background:{SUCCESS}; color:#1f5b39; border:none; border-radius:10px;
                padding:7px 13px; font-size:13px; font-weight:700; }}
            QPushButton:hover   {{ background:{SUCCESS_H}; }}
            QPushButton:pressed {{ background:#4f9e6f; }}
        """)
        open_btn.clicked.connect(self._open_last_report)
        head_row.addWidget(open_btn)
        lay.addLayout(head_row)

        self._preview_summary_lay = QHBoxLayout()
        self._preview_summary_lay.setSpacing(11)
        lay.addLayout(self._preview_summary_lay)

        self._warn_banner = QFrame()
        self._warn_banner.setObjectName('warnBanner')
        self._warn_banner.setStyleSheet(
            f"QFrame#warnBanner{{background:{AMBER_BG}; border:1px solid {AMBER_BD}; border-radius:14px;}}")
        self._warn_lay = QVBoxLayout(self._warn_banner)
        self._warn_lay.setContentsMargins(16, 12, 16, 12)
        self._warn_lay.setSpacing(6)
        self._warn_banner.setVisible(False)
        lay.addWidget(self._warn_banner)

        # ── Filter bar (a real content card — chips + search, not a bare header) ──
        filter_card = QFrame()
        filter_card.setObjectName('filterCard')
        filter_card.setStyleSheet(f"QFrame#filterCard{{background:#fff; border:1.5px solid {BORDER}; border-radius:14px;}}")
        filter_card.setGraphicsEffect(_shadow(14, 3, 20))
        flay = QVBoxLayout(filter_card)
        flay.setContentsMargins(16, 14, 16, 14)
        flay.setSpacing(10)

        subj_row = QHBoxLayout()
        subj_row.setSpacing(8)
        self._subject_chips = {}
        for val, label in [('all', 'הכל'), ('מתמטיקה', 'מתמטיקה'), ('אנגלית', 'אנגלית')]:
            btn = self._make_chip(label, PRIMARY, 'white', lambda _, v=val: self._set_subject_filter(v))
            btn.setChecked(val == 'all')
            subj_row.addWidget(btn)
            self._subject_chips[val] = btn
        subj_row.addStretch()
        flay.addLayout(subj_row)

        # FlowLayout, not QHBoxLayout: rebuilt per-comparison from whatever
        # branches are actually present in the data (BRANCHES_ORDER currently
        # has 13) — a plain QHBoxLayout would force the whole page wider than
        # the window instead of wrapping to a second row.
        self._branch_chip_row = FlowLayout(h_spacing=8, v_spacing=8)
        self._branch_chips = {}
        flay.addLayout(self._branch_chip_row)

        self._search_edit = QLineEdit()
        self._search_edit.setPlaceholderText('חיפוש תלמיד / מתרגל…')
        self._search_edit.setStyleSheet(f"""
            QLineEdit {{ background:{CONTENT_BG}; border:1px solid {BORDER}; border-radius:9px;
                padding:8px 12px; font-size:13px; color:{TEXT}; }}
            QLineEdit:focus {{ border-color:{PRIMARY}; background:white; }}
        """)
        self._search_edit.textChanged.connect(self._on_search_changed)
        flay.addWidget(self._search_edit)

        lay.addWidget(filter_card)

        self._gaps_container = QWidget()
        self._gaps_container.setStyleSheet('background:transparent;')
        self._gaps_lay = QVBoxLayout(self._gaps_container)
        self._gaps_lay.setSpacing(10)
        self._gaps_lay.setContentsMargins(0, 0, 0, 0)
        lay.addWidget(self._gaps_container)

        self._gaps_empty = QLabel('')
        self._gaps_empty.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self._gaps_empty.setStyleSheet(f'color:{FAINT}; font-size:14px; padding:40px; background:transparent;')
        lay.addWidget(self._gaps_empty)
        lay.addStretch()

        self._render_gap_cards()
        return scroll

    def _set_subject_filter(self, val):
        self._filter_subject = val
        for v, btn in self._subject_chips.items():
            btn.setChecked(v == val)
        self._render_gap_cards()

    def _set_branch_filter(self, val):
        self._filter_branch = val
        for v, btn in self._branch_chips.items():
            btn.setChecked(v == val)
        self._render_gap_cards()

    def _on_search_changed(self, text):
        self._filter_search = text.strip()
        self._render_gap_cards()

    def _rebuild_branch_chips(self, branches):
        self._clear_layout(self._branch_chip_row)
        self._branch_chips = {}
        all_btn = self._make_chip('הכל', TEXT, 'white', lambda: self._set_branch_filter('all'))
        all_btn.setChecked(self._filter_branch == 'all')
        self._branch_chip_row.addWidget(all_btn)
        self._branch_chips['all'] = all_btn
        for b in branches:
            btn = self._make_chip(f'●  {b}', TEXT, 'white', lambda _, v=b: self._set_branch_filter(v))
            btn.setChecked(self._filter_branch == b)
            self._branch_chip_row.addWidget(btn)
            self._branch_chips[b] = btn

    @staticmethod
    def _grouped_sessions(diffs):
        """Group flat per-student diffs back into one entry per (date, tutor,
        time) session — each becomes a single gap card, mirroring the grouping
        build_report() already does for the Excel note column."""
        groups = {}
        for d in diffs:
            gid = (d['date'], d['tutor'], d['time'])
            groups.setdefault(gid, []).append(d)
        return sorted(groups.items(), key=lambda kv: (kv[0][0], kv[0][2]))

    def _render_gap_cards(self):
        self._clear_layout(self._gaps_lay)
        if not self._last:
            self._gaps_empty.setText('🏠\nעדיין לא הרצתם השוואה — עברו למסך הבית כדי להתחיל')
            self._gaps_empty.setVisible(True)
            return

        shown = 0
        for gid, glist in self._grouped_sessions(self._last['diffs']):
            subj = glist[0]['subject']
            loc  = next((d.get('location') for d in glist if d.get('location')), None)
            if self._filter_subject != 'all' and subj != self._filter_subject:
                continue
            if self._filter_branch != 'all' and (loc or '') != self._filter_branch:
                continue
            if self._filter_search:
                hay = (gid[1] + ' ' + ' '.join(d['student'] for d in glist)).lower()
                if self._filter_search.lower() not in hay:
                    continue
            self._gaps_lay.addWidget(self._gap_card(gid, glist))
            shown += 1

        self._gaps_empty.setText('🔍\nלא נמצאו פערים שתואמים לסינון הזה')
        self._gaps_empty.setVisible(shown == 0)

    def _gap_card(self, gid, glist) -> QFrame:
        date, tutor, time_ = gid
        handled = gid in self._handled
        subj = glist[0]['subject']
        loc  = next((d.get('location') for d in glist if d.get('location')), None)

        # Same _HoverLiftFrame idiom as history/drop-zone cards for depth
        # consistency — but only for active cards: a "handled" card gets a
        # QGraphicsOpacityEffect below instead (a widget can only carry one
        # graphicsEffect at a time), and receding/dimmed fits a card that's
        # done with better than a lifted shadow would.
        card = _HoverLiftFrame(base=(8, 2, 12), hover=(16, 5, 26)) if not handled else QFrame()
        card.setObjectName('gapCard')
        card.setStyleSheet(f"QFrame#gapCard{{background:#fff; border:1.5px solid {BORDER}; border-radius:14px;}}")
        outer = QVBoxLayout(card)
        outer.setContentsMargins(18, 16, 18, 16)
        outer.setSpacing(12)

        # FlowLayout, not QHBoxLayout: date/time + tutor name + branch tag +
        # subject tag + the "סמן כטופל" button is the most tag-dense single
        # row in the app, and tutor/branch text length is data-driven — a
        # long tutor name or branch alias must wrap to a second line instead
        # of forcing the whole card (and page) wider than the window.
        top = FlowLayout(h_spacing=10, v_spacing=8)
        dt = QLabel(f"{date.strftime('%d.%m.%Y')} · {time_}")
        dt.setFont(QFont('Rubik', 13, QFont.Weight.Bold))
        dt.setStyleSheet(f'color:{TEXT}; background:transparent;')
        tutor_lbl = QLabel(tutor)
        tutor_lbl.setStyleSheet(f'color:{MUTED}; font-size:14px; font-weight:600; background:transparent;')
        top.addWidget(dt)
        top.addWidget(tutor_lbl)
        if loc:
            bc = BRANCH_COLORS_UI.get(loc, '#e7ddcf')
            branch = QLabel(f'●  {loc}')
            branch.setStyleSheet(
                f'background:{_rgba(bc, 0.35)}; color:{TEXT}; border-radius:7px; '
                f'padding:3px 10px; font-size:12px; font-weight:600;')
            top.addWidget(branch)
        is_math = subj == 'מתמטיקה'
        subj_lbl = QLabel(subj)
        subj_lbl.setStyleSheet(
            f"background:{MATH_BG if is_math else ENG_BG}; color:{MATH_TX if is_math else ENG_TX};"
            f"border-radius:7px; padding:3px 10px; font-size:12px; font-weight:700;")
        top.addWidget(subj_lbl)

        handled_btn = QPushButton('✓ טופל' if handled else 'סמן כטופל')
        handled_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        if handled:
            handled_btn.setStyleSheet(
                f"QPushButton{{background:#dcefe2; color:{GREEN_TX}; border:1.5px solid {GREEN_BD};"
                f"border-radius:9px; padding:7px 14px; font-size:13px; font-weight:700;}}"
                f"QPushButton:hover{{background:{_rgba(GREEN_TX, 0.14)};}}"
                f"QPushButton:pressed{{background:{_rgba(GREEN_TX, 0.24)};}}")
        else:
            handled_btn.setStyleSheet(
                f"QPushButton{{background:#fff; color:#8a6a4f; border:1.5px solid {BORDER};"
                f"border-radius:9px; padding:7px 14px; font-size:13px; font-weight:700;}}"
                f"QPushButton:hover{{background:{CONTENT_BG}; border-color:{PRIMARY};}}"
                f"QPushButton:pressed{{background:{PRIMARY_SOFT}; border-color:{PRIMARY};}}")
        handled_btn.clicked.connect(lambda _, g=gid: self._toggle_handled(g))
        top.addWidget(handled_btn)
        outer.addLayout(top)

        outer.addLayout(self._student_pills(glist))

        if handled:
            eff = QGraphicsOpacityEffect(card)
            eff.setOpacity(0.55)
            card.setGraphicsEffect(eff)
        return card

    @staticmethod
    def _student_pills(glist) -> QVBoxLayout:
        lay = QVBoxLayout()
        lay.setSpacing(8)
        adds     = [d for d in glist if d['type'] == GAP_ADD]
        removes  = [d for d in glist if d['type'] in (GAP_REMOVE, GAP_NOT_IN_SYS)]
        marks    = [d for d in glist if d['type'] == GAP_MARK_RED]
        greens   = [d for d in glist if d['type'] == GAP_MARK_GREEN]
        unmarked = [d for d in glist if d['type'] == GAP_UNMARKED]
        known    = (GAP_ADD, GAP_REMOVE, GAP_NOT_IN_SYS, GAP_MARK_RED, GAP_MARK_GREEN, GAP_UNMARKED)
        others   = [d for d in glist if d['type'] not in known]

        att_style = {
            'הגיע':    ('🟢', '#e9f6ee', GREEN_TX),
            'לא הגיע': ('🔴', RED_BG, RED_TX),
            'לא סומן': ('⬜', AMBER_SOFT, AMBER_TX2),
        }

        def _row(prefix, items, style=None, strike=False):
            # FlowLayout: a session with many students to add/remove/mark is
            # exactly the "many chips, data-driven length" case — must wrap
            # instead of forcing the card (and page) wider than the window.
            row = FlowLayout(h_spacing=6, v_spacing=6)
            lbl = QLabel(prefix)
            lbl.setStyleSheet(f'color:{MUTED}; font-size:12px; font-weight:600; background:transparent;')
            row.addWidget(lbl)
            for d in items:
                icon, bg, tx = style or att_style.get(d.get('attendance'), ('', CONTENT_BG, MUTED))
                text = f'{icon} {d["student"]}' if icon else d['student']
                pill = QLabel(text)
                deco = 'text-decoration: line-through;' if strike else ''
                pill.setStyleSheet(
                    f'background:{bg}; color:{tx}; border-radius:9px; padding:4px 10px; '
                    f'font-size:12px; font-weight:600; {deco}')
                row.addWidget(pill)
            return row

        if adds:
            lay.addLayout(_row('להוסיף:', adds))
        if removes:
            lay.addLayout(_row('להסיר:', removes, style=('', RED_BG, RED_TX), strike=True))
        if marks:
            lay.addLayout(_row('לסמן באדום:', marks, style=('🔴', RED_BG, RED_TX)))
        if greens:
            lay.addLayout(_row('לסמן בירוק:', greens, style=('🟢', '#e9f6ee', GREEN_TX)))
        if unmarked:
            lay.addLayout(_row('לא סומנה נוכחות:', unmarked, style=('⬜', AMBER_SOFT, AMBER_TX2)))
        if others:   # a gap type this screen doesn't know yet must still be visible
            lay.addLayout(_row('לבדיקה:', others, style=('⚠️', AMBER_SOFT, AMBER_TX2)))
        return lay

    def _toggle_handled(self, gid):
        self._handled ^= {gid}
        self._render_gap_cards()

    def _populate_preview(self, res: dict):
        diffs = res['diffs']
        total = len(diffs)
        pending_n = sum(1 for d in diffs if d.get('attendance') == 'לא סומן')
        self._preview_sub.setText(f"{res['drange']}   ·   נמצאו {total} פערים")

        self._clear_layout(self._preview_summary_lay)
        self._preview_summary_lay.addWidget(
            self._stat_card(res['add'], 'תלמידים להוסיף', GREEN_BG, GREEN_BD, GREEN_TX))
        self._preview_summary_lay.addWidget(
            self._stat_card(res['remove'], 'תלמידים להסיר', RED_BG, RED_BD, RED_TX))
        self._preview_summary_lay.addWidget(
            self._stat_card(pending_n, 'ממתינים לסימון נוכחות', AMBER_SOFT, AMBER_BD, AMBER_TX2))

        # Lessons after the last filled day are one line (the 'after_schedule' notice),
        # like in the browser app — not one warning each.
        warn_items = [e for e in res['empty_sessions'] if not folded_away(e)] + res['missing_darush']
        notice_items = res.get('notices', [])
        self._clear_layout(self._warn_lay)
        if warn_items or notice_items:
            hdr_row = QHBoxLayout()
            hdr_row.setSpacing(10)
            hdr_row.addWidget(self._icon_badge('⚠️', _rgba(AMBER_TX, 0.16)))
            hdr = QLabel(f'שימו לב — {len(warn_items) + len(notice_items)} דברים לבדוק')
            hdr.setStyleSheet(f'color:{AMBER_TX}; font-size:14px; font-weight:700; background:transparent;')
            hdr_row.addWidget(hdr)
            hdr_row.addStretch()
            self._warn_lay.addLayout(hdr_row)

            # Group by tutor instead of one flat date-sorted list — real runs
            # repeat the same tutor name across several rows (up to 5+ in the
            # data that prompted this), so bucketing under a per-tutor
            # sub-header turns a wall of near-identical text into scannable
            # structure. Groups themselves are ordered by each tutor's
            # earliest warning date, mirroring the old chronological feel.
            groups = {}
            for item in warn_items:
                groups.setdefault(item['tutor'], []).append(item)
            tutors_ordered = sorted(groups, key=lambda t: min(i['date'] for i in groups[t]))

            self._warn_group_widgets = []
            threshold = self._warn_collapse_threshold
            if notice_items:
                # Always visible, above the per-tutor groups and outside the
                # collapse threshold — these are the "something about the files
                # themselves needs a look" messages (a tutor who left but still
                # has lessons, an unreadable header, …).
                self._warn_lay.addWidget(self._build_warn_group('התראות כלליות', notice_items))
            for gi, tutor in enumerate(tutors_ordered):
                items = sorted(groups[tutor], key=lambda x: x['date'])
                group_w = self._build_warn_group(tutor, items)
                if gi >= threshold:
                    group_w.setVisible(False)
                self._warn_lay.addWidget(group_w)
                self._warn_group_widgets.append(group_w)

            self._warn_expanded = False
            if len(tutors_ordered) > threshold:
                self._warn_toggle_btn = QPushButton()
                self._warn_toggle_btn.setCursor(Qt.CursorShape.PointingHandCursor)
                self._warn_toggle_btn.setStyleSheet(f"""
                    QPushButton {{ background:transparent; border:1px solid {AMBER_BD}; border-radius:8px;
                        padding:6px 16px; font-size:12px; font-weight:700; color:{AMBER_TX}; }}
                    QPushButton:hover   {{ background:{_rgba(AMBER_BD, 0.35)}; }}
                    QPushButton:pressed {{ background:{_rgba(AMBER_BD, 0.55)}; }}
                """)
                self._warn_toggle_btn.clicked.connect(self._toggle_warn_expanded)
                self._update_warn_toggle_btn()
                btn_row = QHBoxLayout()
                btn_row.addStretch()
                btn_row.addWidget(self._warn_toggle_btn)
                btn_row.addStretch()
                self._warn_lay.addLayout(btn_row)
            else:
                self._warn_toggle_btn = None

            self._warn_banner.setVisible(True)
        else:
            self._warn_banner.setVisible(False)

        branches = sorted({d.get('location') for d in diffs if d.get('location')})
        self._filter_branch = 'all'
        self._rebuild_branch_chips(branches)
        self._filter_subject = 'all'
        for v, btn in self._subject_chips.items():
            btn.setChecked(v == 'all')
        self._search_edit.blockSignals(True)
        self._search_edit.clear()
        self._search_edit.blockSignals(False)
        self._filter_search = ''

        self._render_gap_cards()

    def _build_warn_group(self, tutor: str, items: list) -> QFrame:
        """One tutor's warnings as a small nested block: name + count badge,
        then each item on its own icon-led line. Replaces the old bare
        `border-top` divider repeated between every single row across the
        whole banner — this is scoped per tutor instead, and stays a soft
        tint rather than a hard-bordered card so ~10 of these still read as
        one cohesive banner, not a stack of separate boxes.

        Icon per message type (see icon vocabulary already used elsewhere in
        this file — 🟢/🔴/⬜ for attendance, 📁/📄 for files):
          ⬜ empty-session warning — the ייצוא שיטס column is literally blank,
             matching ⬜'s existing "empty / not filled in" meaning (used for
             'לא סומן' elsewhere).
          🔴 missing-darush warning — reuses the existing "flag this" red dot
             (used for 'לא הגיע' / 'לסמן באדום'), and matches the dark-red
             MISS_FILL this exact warning type gets in the generated Excel
             report itself (build_excel.py's make_sheet), so the color
             language is consistent between the GUI preview and the report.
        """
        group = QFrame()
        group.setObjectName('warnGroup')
        group.setStyleSheet(
            f"QFrame#warnGroup {{ background:{_rgba('#ffffff', 0.5)}; "
            f"border:1px solid {_rgba(AMBER_BD, 0.8)}; border-radius:10px; }}")
        glay = QVBoxLayout(group)
        glay.setContentsMargins(12, 10, 12, 10)
        glay.setSpacing(5)

        head = QHBoxLayout()
        head.setSpacing(8)
        name_lbl = QLabel(tutor)
        name_lbl.setStyleSheet(f'color:{AMBER_TX}; font-size:13px; font-weight:700; background:transparent;')
        head.addWidget(name_lbl)
        n = len(items)
        badge = QLabel(f'{n} התראה' if n == 1 else f'{n} התראות')
        badge.setStyleSheet(
            f'background:{_rgba(AMBER_TX, 0.15)}; color:{AMBER_TX}; border-radius:8px; '
            f'padding:2px 9px; font-size:11px; font-weight:700;')
        head.addWidget(badge)
        head.addStretch()
        glay.addLayout(head)

        for item in items:
            if 'date' not in item:      # a notice (see build_excel.compare)
                icon = 'ℹ️' if item.get('level') == 'info' else '⚠️'
                row = QLabel(f"{icon}  {item['text']}")
                row.setWordWrap(True)
                row.setStyleSheet(f'color:{AMBER_TX2}; font-size:12px; background:transparent;')
                glay.addWidget(row)
                continue
            # Text comes from build_excel.warning_text — the same line the Excel
            # report prints, so the preview and the report can never disagree.
            icon = '🔴' if warning_kind(item) == 'missing_darush' else '⬜'
            text = warning_text(item)
            row = QLabel(f"{icon}  {item['date'].strftime('%d.%m.%Y')} — {text}")
            row.setWordWrap(True)
            row.setStyleSheet(f'color:{AMBER_TX2}; font-size:12px; background:transparent;')
            glay.addWidget(row)

        return group

    def _toggle_warn_expanded(self):
        # Plain instant setVisible() toggle — deliberately no animation here.
        # A QPropertyAnimation on maximumHeight was considered, but these
        # groups contain word-wrapped QLabels whose sizeHint changes with
        # the container width, which makes a height-driven reveal fragile.
        # QGraphicsEffect-based fades are off the table entirely per the
        # cross-fade bug fixed earlier in this file's history (see _go()).
        # An instant toggle is explicitly fine for a disclosure control like
        # this one.
        self._warn_expanded = not self._warn_expanded
        for i, w in enumerate(self._warn_group_widgets):
            if i >= self._warn_collapse_threshold:
                w.setVisible(self._warn_expanded)
        self._update_warn_toggle_btn()

    def _update_warn_toggle_btn(self):
        total = len(self._warn_group_widgets)
        if self._warn_expanded:
            self._warn_toggle_btn.setText('הצג פחות  ▴')
        else:
            self._warn_toggle_btn.setText(f'הצג את כל ה-{total} מתרגלים  ▾')

    # ── Dashboard ("סיכום") screen ───────────────────────────────────────────

    def _build_dashboard_screen(self) -> QWidget:
        scroll, lay = self._screen_scaffold()
        self._dash_lay = lay
        self._dash_placeholder = QLabel('הריצו השוואה כדי לראות כאן סיכום.')
        self._dash_placeholder.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self._dash_placeholder.setStyleSheet(f'color:{FAINT}; font-size:14px; padding:60px; background:transparent;')
        lay.addWidget(self._dash_placeholder)
        return scroll

    def _populate_dashboard(self, res: dict):
        self._clear_layout(self._dash_lay)
        diffs = res['diffs']

        h1 = QLabel('סיכום מהיר')
        h1.setFont(QFont('Rubik', 24, QFont.Weight.Bold))
        h1.setStyleSheet(f'color:{TEXT}; background:transparent;')
        h2 = QLabel(res['drange'])
        h2.setStyleSheet(f'color:{MUTED}; font-size:14px; background:transparent;')
        self._dash_lay.addWidget(h1)
        self._dash_lay.addWidget(h2)

        stat_row = QHBoxLayout()
        stat_row.setSpacing(11)
        stat_row.addWidget(self._stat_card(len(diffs), 'סך פערים', CARD, BORDER, TEXT, big=32))
        stat_row.addWidget(self._stat_card(res['add'], 'להוסיף', GREEN_BG, GREEN_BD, GREEN_TX, big=32))
        stat_row.addWidget(self._stat_card(res['remove'], 'להסיר', RED_BG, RED_BD, RED_TX, big=32))
        stat_row.addWidget(self._stat_card(res['warnings'], 'אזהרות', AMBER_SOFT, AMBER_BD, AMBER_TX2, big=32))
        self._dash_lay.addLayout(stat_row)

        branch_counts = Counter(d.get('location') for d in diffs if d.get('location'))
        if branch_counts:
            self._dash_lay.addWidget(self._section_card('פערים לפי סניף', self._branch_bars(branch_counts)))

        subj_counts = Counter(d['subject'] for d in diffs)
        if subj_counts:
            self._dash_lay.addWidget(self._section_card('מפל מקצוע', self._subject_split_bar(subj_counts)))

        att_counts = Counter(d.get('attendance') for d in diffs if d.get('attendance'))
        if att_counts:
            self._dash_lay.addWidget(self._section_card('נוכחות (במוספים)', self._attendance_rows(att_counts)))

        tutor_counts = Counter(d['tutor'] for d in diffs)
        if tutor_counts:
            self._dash_lay.addWidget(self._section_card('פערים לפי מתרגל', self._tutor_tiles(tutor_counts)))

        self._dash_lay.addStretch()

    @staticmethod
    def _branch_bars(counts: Counter) -> QWidget:
        w = QWidget()
        w.setStyleSheet('background:transparent;')
        lay = QVBoxLayout(w)
        lay.setSpacing(8)
        lay.setContentsMargins(0, 0, 0, 0)
        mx = max(counts.values()) if counts else 1
        for branch, cnt in sorted(counts.items(), key=lambda kv: -kv[1]):
            row = QHBoxLayout()
            row.setSpacing(10)
            name = QLabel(branch)
            name.setFixedWidth(74)
            name.setStyleSheet(f'color:{MUTED}; font-size:12px; font-weight:600; background:transparent;')
            track = QFrame()
            track.setFixedHeight(16)
            track.setStyleSheet('background:#f3ece1; border-radius:7px;')
            track_lay = QHBoxLayout(track)
            track_lay.setContentsMargins(0, 0, 0, 0)
            track_lay.setSpacing(0)
            fill = QFrame()
            fill.setStyleSheet(f"background:{BRANCH_COLORS_UI.get(branch, '#cbb8ac')}; border-radius:7px;")
            frac = max(0.06, cnt / mx)
            track_lay.addWidget(fill, int(frac * 1000))
            track_lay.addStretch(int((1 - frac) * 1000) or 1)
            num = QLabel(str(cnt))
            num.setFixedWidth(26)
            num.setStyleSheet(f'color:{TEXT}; font-size:12px; font-weight:700; background:transparent;')
            row.addWidget(name)
            row.addWidget(track, 1)
            row.addWidget(num)
            lay.addLayout(row)
        return w

    @staticmethod
    def _subject_split_bar(counts: Counter) -> QWidget:
        w = QWidget()
        w.setStyleSheet('background:transparent;')
        lay = QVBoxLayout(w)
        lay.setSpacing(8)
        lay.setContentsMargins(0, 0, 0, 0)
        math_n = counts.get('מתמטיקה', 0)
        eng_n  = counts.get('אנגלית', 0)

        bar = QFrame()
        bar.setFixedHeight(16)
        bar.setStyleSheet('background:#f3ece1; border-radius:8px;')
        blay = QHBoxLayout(bar)
        blay.setContentsMargins(0, 0, 0, 0)
        blay.setSpacing(2)
        if math_n:
            seg = QFrame()
            seg.setStyleSheet(f'background:{MATH_BAR}; border-radius:8px;')
            blay.addWidget(seg, math_n)
        if eng_n:
            seg = QFrame()
            seg.setStyleSheet(f'background:{ENG_BAR}; border-radius:8px;')
            blay.addWidget(seg, eng_n)
        if not math_n and not eng_n:
            blay.addStretch()
        lay.addWidget(bar)

        legend = QHBoxLayout()
        legend.setSpacing(16)
        for dot_c, label, n in ((MATH_BAR, 'מתמטיקה', math_n), (ENG_BAR, 'אנגלית', eng_n)):
            item = QHBoxLayout()
            item.setSpacing(6)
            dot = QLabel('●')
            dot.setStyleSheet(f'color:{dot_c}; background:transparent;')
            txt = QLabel(f'{label}: {n}')
            txt.setStyleSheet(f'color:{MUTED}; font-size:12px; background:transparent;')
            item.addWidget(dot)
            item.addWidget(txt)
            legend.addLayout(item)
        legend.addStretch()
        lay.addLayout(legend)
        return w

    @staticmethod
    def _attendance_rows(counts: Counter) -> QWidget:
        w = QWidget()
        w.setStyleSheet('background:transparent;')
        lay = QVBoxLayout(w)
        lay.setSpacing(8)
        lay.setContentsMargins(0, 0, 0, 0)
        spec = [('הגיעו', 'הגיע', '🟢', '#7cc598'),
                ('לא הגיעו', 'לא הגיע', '🔴', '#e09a86'),
                ('לא סומנו', 'לא סומן', '⬜', '#e6c486')]
        mx = max(counts.values()) if counts else 1
        for label, key, icon, color in spec:
            n = counts.get(key, 0)
            row = QHBoxLayout()
            row.setSpacing(10)
            lbl = QLabel(f'{icon} {label}')
            lbl.setFixedWidth(90)
            lbl.setStyleSheet(f'color:{MUTED}; font-size:12px; font-weight:600; background:transparent;')
            track = QFrame()
            track.setFixedHeight(14)
            track.setStyleSheet('background:#f3ece1; border-radius:7px;')
            tlay = QHBoxLayout(track)
            tlay.setContentsMargins(0, 0, 0, 0)
            tlay.setSpacing(0)
            frac = max(0.04, n / mx) if mx and n else 0
            if frac:
                fill = QFrame()
                fill.setStyleSheet(f'background:{color}; border-radius:7px;')
                tlay.addWidget(fill, int(frac * 1000))
            tlay.addStretch(int((1 - frac) * 1000) or 1)
            num = QLabel(str(n))
            num.setFixedWidth(26)
            num.setStyleSheet(f'color:{TEXT}; font-size:12px; font-weight:700; background:transparent;')
            row.addWidget(lbl)
            row.addWidget(track, 1)
            row.addWidget(num)
            lay.addLayout(row)
        return w

    @staticmethod
    def _tutor_tiles(counts: Counter) -> QWidget:
        w = QWidget()
        w.setStyleSheet('background:transparent;')
        grid = QVBoxLayout(w)
        grid.setSpacing(8)
        grid.setContentsMargins(0, 0, 0, 0)
        items = sorted(counts.items(), key=lambda kv: -kv[1])
        row = None
        for i, (tutor, n) in enumerate(items):
            if i % 4 == 0:
                row = QHBoxLayout()
                row.setSpacing(8)
                grid.addLayout(row)
            tile = QFrame()
            tile.setObjectName('tutorTile')
            tile.setStyleSheet(f"QFrame#tutorTile{{background:{CONTENT_BG}; border:1px solid {BORDER}; border-radius:11px;}}")
            tlay = QVBoxLayout(tile)
            tlay.setContentsMargins(12, 10, 12, 10)
            tlay.setSpacing(2)
            name = QLabel(tutor)
            name.setStyleSheet(f'color:{MUTED}; font-size:12px; font-weight:600; background:transparent;')
            num = QLabel(str(n))
            num.setFont(QFont('Rubik', 22, QFont.Weight.Bold))
            num.setStyleSheet(f'color:{PRIMARY}; background:transparent;')
            tlay.addWidget(name)
            tlay.addWidget(num)
            row.addWidget(tile)
        if row is not None and len(items) % 4:
            row.addStretch()
        return w

    # ── History screen ───────────────────────────────────────────────────────

    def _build_history_screen(self) -> QWidget:
        scroll, lay = self._screen_scaffold()
        self._hist_lay = lay
        return scroll

    def _populate_history(self):
        self._clear_layout(self._hist_lay)

        head = QHBoxLayout()
        title_col = QVBoxLayout()
        title_col.setSpacing(2)
        h1 = QLabel('היסטוריית ריצות')
        h1.setFont(QFont('Rubik', 24, QFont.Weight.Bold))
        h1.setStyleSheet(f'color:{TEXT}; background:transparent;')
        h2 = QLabel('כל הדוחות שיצרת נשמרים כאן.')
        h2.setStyleSheet(f'color:{MUTED}; font-size:14px; background:transparent;')
        title_col.addWidget(h1)
        title_col.addWidget(h2)
        head.addLayout(title_col)
        head.addStretch()

        history = self._load_run_history()
        if history:
            clear_btn = QPushButton('🗑   מחק הכל')
            clear_btn.setCursor(Qt.CursorShape.PointingHandCursor)
            clear_btn.setStyleSheet(f"""
                QPushButton {{ background:transparent; border:1px solid {RED_BD};
                    border-radius:9px; padding:8px 16px; font-size:13px; color:{RED_TX}; }}
                QPushButton:hover   {{ background:{RED_BG}; }}
                QPushButton:pressed {{ background:#f3d3c8; }}
            """)
            clear_btn.clicked.connect(self._delete_all_history)
            head.addWidget(clear_btn)
        self._hist_lay.addLayout(head)

        if not history:
            empty = QLabel('אין ריצות קודמות עדיין.')
            empty.setAlignment(Qt.AlignmentFlag.AlignCenter)
            empty.setStyleSheet(f'color:{FAINT}; font-size:13px; padding:40px; background:transparent;')
            self._hist_lay.addWidget(empty)
            self._hist_lay.addStretch()
            return

        for entry in history:
            self._hist_lay.addWidget(self._history_card(entry))
        self._hist_lay.addStretch()

    def _history_card(self, entry: dict) -> QFrame:
        card = _HoverLiftFrame(base=(10, 2, 14), hover=(18, 6, 28))
        card.setObjectName('histCard')
        card.setStyleSheet(f"QFrame#histCard{{background:#fff; border:1.5px solid {BORDER}; border-radius:14px;}}")
        outer = QVBoxLayout(card)
        outer.setContentsMargins(16, 14, 16, 12)
        outer.setSpacing(4)

        row = QHBoxLayout()
        row.setSpacing(10)
        icon = QLabel('📁')
        icon.setFixedSize(44, 44)
        icon.setAlignment(Qt.AlignmentFlag.AlignCenter)
        icon.setStyleSheet(f'background:{PRIMARY_SOFT}; border-radius:12px; font-size:20px;')
        row.addWidget(icon)

        total = entry.get('math_count', 0) + entry.get('eng_count', 0)
        mid = QVBoxLayout()
        mid.setSpacing(2)
        title = QLabel(f'{total} פערים')
        title.setFont(QFont('Rubik', 16, QFont.Weight.Bold))
        title.setStyleSheet(f'color:{TEXT}; background:transparent;')
        drange = QLabel(entry.get('drange', ''))
        drange.setStyleSheet(f'color:{MUTED}; font-size:12px; background:transparent;')
        mid.addWidget(title)
        mid.addWidget(drange)
        row.addLayout(mid, 1)

        if entry.get('mark_count'):
            tag = QLabel(f"לסמן: {entry['mark_count']}")
            tag.setStyleSheet(
                f'background:{AMBER_SOFT}; color:{AMBER_TX2}; border-radius:7px; '
                f'padding:3px 9px; font-size:11px; font-weight:700;')
            row.addWidget(tag)
        if entry.get('warnings_count'):
            tag = QLabel(f"⚠️ {entry['warnings_count']}")
            tag.setStyleSheet(
                f'background:{AMBER_BG}; color:{AMBER_TX}; border-radius:7px; '
                f'padding:3px 9px; font-size:11px; font-weight:700;')
            row.addWidget(tag)

        for icon_ch, tip, path_key, is_dir in [
            ('📄', 'פתח דוח פערים', 'report_path', False),
            ('📁', 'פתח תיקיית הריצה', 'run_dir', True),
        ]:
            p = entry.get(path_key, '')
            exists = os.path.isdir(p) if is_dir else os.path.exists(p)
            if p and exists:
                b = QPushButton(icon_ch)
                b.setToolTip(tip)
                b.setCursor(Qt.CursorShape.PointingHandCursor)
                b.setFixedSize(38, 38)
                b.setStyleSheet(f"""
                    QPushButton {{ background:{CONTENT_BG}; border:1px solid {BORDER};
                        border-radius:10px; font-size:15px; }}
                    QPushButton:hover   {{ background:white; border-color:{PRIMARY}; }}
                    QPushButton:pressed {{ background:{PRIMARY_SOFT}; }}
                """)
                b.clicked.connect(lambda _, path=p: subprocess.run(['open', path], check=False))
                row.addWidget(b)

        ts = QLabel(entry.get('timestamp', ''))
        ts.setStyleSheet(f'color:{FAINT}; font-size:11px; background:transparent;')
        row.addWidget(ts)

        del_btn = QPushButton('✕')
        del_btn.setToolTip('הסר מההיסטוריה')
        del_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        del_btn.setFixedSize(24, 24)
        del_btn.setStyleSheet(f"""
            QPushButton {{ background:transparent; border:none; border-radius:8px;
                color:{FAINT}; font-size:13px; font-weight:bold; }}
            QPushButton:hover   {{ background:{RED_BG}; color:{RED_TX}; }}
            QPushButton:pressed {{ background:#f3d3c8; }}
        """)
        del_btn.clicked.connect(lambda _, e=entry: self._delete_history_entry(e))
        row.addWidget(del_btn)

        outer.addLayout(row)
        return card

    def _delete_history_entry(self, entry: dict):
        import json
        run_dir = entry.get('run_dir', '')
        if run_dir and os.path.isdir(run_dir):
            try: shutil.rmtree(run_dir)
            except Exception: pass
        history = [e for e in self._load_run_history() if e != entry]
        self._settings.setValue('run_history', json.dumps(history))
        self._populate_history()

    def _delete_all_history(self):
        import json

        dlg = QDialog(self)
        dlg.setWindowTitle('אישור מחיקה')
        dlg.setLayoutDirection(Qt.LayoutDirection.RightToLeft)
        dlg.setStyleSheet(f'background: {CARD};')
        dlg.setFixedWidth(340)

        dlay = QVBoxLayout(dlg)
        dlay.setContentsMargins(26, 22, 26, 22)
        dlay.setSpacing(20)

        msg = QLabel('למחוק את כל ההיסטוריה והקבצים השמורים?')
        msg.setWordWrap(True)
        msg.setAlignment(Qt.AlignmentFlag.AlignCenter)
        msg.setStyleSheet(f'color: {TEXT}; font-size: 14px; background: transparent;')
        dlay.addWidget(msg)

        row = QHBoxLayout()
        row.setSpacing(10)

        yes_btn = QPushButton('כן, מחק הכל')
        yes_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        yes_btn.setStyleSheet(f"""
            QPushButton {{
                background: {RED_TX}; color: white; border-radius: 8px;
                padding: 8px 20px; font-size: 13px; font-weight: bold; border: none;
            }}
            QPushButton:hover   {{ background: #a3452f; }}
            QPushButton:pressed {{ background: #8a3a28; }}
        """)
        yes_btn.clicked.connect(dlg.accept)

        no_btn = QPushButton('ביטול')
        no_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        no_btn.setStyleSheet(f"""
            QPushButton {{
                background: {CONTENT_BG}; border: 1px solid {BORDER};
                border-radius: 8px; padding: 8px 20px;
                font-size: 13px; color: {TEXT};
            }}
            QPushButton:hover   {{ background: white; }}
            QPushButton:pressed {{ background: #ece2d4; }}
        """)
        no_btn.clicked.connect(dlg.reject)

        row.addWidget(yes_btn)
        row.addWidget(no_btn)
        dlay.addLayout(row)

        if dlg.exec() != QDialog.DialogCode.Accepted:
            return

        for entry in self._load_run_history():
            run_dir = entry.get('run_dir', '')
            if run_dir and os.path.isdir(run_dir):
                try: shutil.rmtree(run_dir)
                except Exception: pass
        self._settings.setValue('run_history', '[]')
        self._populate_history()

    # ── Config ("הגדרות") screen ─────────────────────────────────────────────

    def _build_config_screen(self) -> QWidget:
        scroll, lay = self._screen_scaffold()

        h1 = QLabel('הגדרות התצוגה')
        h1.setFont(QFont('Rubik', 24, QFont.Weight.Bold))
        h1.setStyleSheet(f'color:{TEXT}; background:transparent;')
        h2 = QLabel('תצוגה של הגדרות הסקיל הקיימות — לקריאה בלבד')
        h2.setStyleSheet(f'color:{MUTED}; font-size:14px; background:transparent;')
        lay.addWidget(h1)
        lay.addWidget(h2)

        lock = QFrame()
        lock.setObjectName('lockBanner')
        lock.setStyleSheet(f"QFrame#lockBanner{{background:{GREEN_BG}; border:1px solid {GREEN_BD}; border-radius:14px;}}")
        llay = QHBoxLayout(lock)
        llay.setContentsMargins(16, 12, 16, 12)
        llay.setSpacing(10)
        li = self._icon_badge('🔒', _rgba(GREEN_TX, 0.16))
        lt = QLabel('השינויים כאן משפיעים רק על <b>המראה</b> של הדוח — לוגיקת ההשוואה נשארת מדויקת כמו שהיא.')
        lt.setWordWrap(True)
        lt.setStyleSheet(f'color:{GREEN_TX}; font-size:13px; background:transparent;')
        llay.addWidget(li)
        llay.addWidget(lt, 1)
        lay.addWidget(lock)

        branch_content = QWidget()
        branch_content.setStyleSheet('background:transparent;')
        bc_lay = QVBoxLayout(branch_content)
        bc_lay.setSpacing(8)
        bc_lay.setContentsMargins(0, 0, 0, 0)
        for loc in BRANCHES_ORDER:
            hexval = BRANCH_COLORS_UI.get(loc, '#e7ddcf')
            row = QHBoxLayout()
            row.setSpacing(10)
            sw = QLabel()
            sw.setFixedSize(30, 30)
            sw.setStyleSheet(f'background:{hexval}; border-radius:9px;')
            name = QLabel(loc)
            name.setStyleSheet(f'color:{TEXT}; font-size:13px; font-weight:600; background:transparent;')
            code = QLabel(hexval)
            code.setLayoutDirection(Qt.LayoutDirection.LeftToRight)
            code.setStyleSheet(f'color:{FAINT}; font-size:11px; background:transparent;')
            edit = QLabel('✏')
            edit.setStyleSheet(f'color:{FAINT}; font-size:13px; background:transparent;')
            row.addWidget(sw)
            row.addWidget(name)
            row.addStretch()
            row.addWidget(code)
            row.addWidget(edit)
            bc_lay.addLayout(row)
        add_branch_btn = QPushButton('+ הוסף סניף')
        add_branch_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        add_branch_btn.setStyleSheet(f"""
            QPushButton {{ background:{PRIMARY_SOFT}; color:{PRIMARY_H}; border:none;
                border-radius:9px; padding:7px 16px; font-size:12px; font-weight:700; }}
            QPushButton:hover   {{ background:#f0d9cd; }}
            QPushButton:pressed {{ background:#e8c8b8; }}
        """)
        add_branch_btn.clicked.connect(lambda: _alert(
            self, 'בקרוב',
            'ניהול סניפים יתווסף בעדכון הבא.\nהערכים מוצגים כרגע לקריאה בלבד מתוך build_excel.py.',
            'warning'))
        bc_lay.addWidget(add_branch_btn, 0, Qt.AlignmentFlag.AlignRight)
        lay.addWidget(self._section_card('סניפים וצבעים', branch_content))

        tutors_row = QHBoxLayout()
        tutors_row.setSpacing(11)
        tutors_row.addWidget(self._tutor_tag_card('מתרגלי מתמטיקה', sorted(MATH_TUTORS), MATH_BG, MATH_TX))
        tutors_row.addWidget(self._tutor_tag_card('מתרגלי אנגלית', sorted(ENG_TUTORS), ENG_BG, ENG_TX))
        lay.addLayout(tutors_row)

        lay.addStretch()
        return scroll

    def _tutor_tag_card(self, title: str, tutors: list, bg: str, tx: str) -> QFrame:
        card = QFrame()
        card.setObjectName('tutorTagCard')
        card.setStyleSheet(f"QFrame#tutorTagCard{{background:#fff; border:1.5px solid {BORDER}; border-radius:14px;}}")
        lay = QVBoxLayout(card)
        lay.setContentsMargins(18, 16, 18, 16)
        lay.setSpacing(12)
        t = QLabel(title)
        t.setFont(QFont('Rubik', 16, QFont.Weight.Bold))
        t.setStyleSheet(f'color:{TEXT}; background:transparent;')
        lay.addWidget(t)

        flow = QWidget()
        flow.setStyleSheet('background:transparent;')
        grid = QVBoxLayout(flow)
        grid.setSpacing(6)
        grid.setContentsMargins(0, 0, 0, 0)
        row = None
        for i, name in enumerate(tutors):
            if i % 3 == 0:
                row = QHBoxLayout()
                row.setSpacing(6)
                grid.addLayout(row)
            # A real (clickable) button, not a static label — matches the
            # "coming soon" alert pattern already used by add_branch_btn/
            # share_btn/pdf_btn elsewhere, so the × actually gives feedback
            # instead of being an inert lookalike.
            tag = QPushButton(f'{name}   ×')
            tag.setCursor(Qt.CursorShape.PointingHandCursor)
            tag.setStyleSheet(f"""
                QPushButton {{ background:{bg}; color:{tx}; border:none; border-radius:8px;
                    padding:5px 10px; font-size:12px; font-weight:600; }}
                QPushButton:hover   {{ background:{_rgba(tx, 0.22)}; }}
                QPushButton:pressed {{ background:{_rgba(tx, 0.34)}; }}
            """)
            tag.clicked.connect(lambda _, n=name: _alert(
                self, 'בקרוב',
                f'הסרת מתרגלים תתווסף בעדכון הבא.\n"{n}" מוצג כרגע לקריאה בלבד מתוך build_excel.py.',
                'warning'))
            row.addWidget(tag)
        if row is not None:
            row.addStretch()

        add_tag = QPushButton('+ הוסף')
        add_tag.setCursor(Qt.CursorShape.PointingHandCursor)
        add_tag.setStyleSheet(f"""
            QPushButton {{ color:{FAINT}; border:1.5px dashed {BORDER}; border-radius:8px;
                padding:5px 12px; font-size:12px; background:transparent; }}
            QPushButton:hover   {{ background:{CONTENT_BG}; border-color:{PRIMARY}; color:{PRIMARY}; }}
            QPushButton:pressed {{ background:{PRIMARY_SOFT}; border-color:{PRIMARY}; }}
        """)
        add_tag.clicked.connect(lambda: _alert(
            self, 'בקרוב',
            'הוספת מתרגלים תתווסף בעדכון הבא.\nהרשימה מוצגת כרגע לקריאה בלבד מתוך build_excel.py.',
            'warning'))

        lay.addWidget(flow)
        lay.addWidget(add_tag)
        card.setGraphicsEffect(_shadow(14, 3, 20))
        return card

    # ── Window-wide drag-and-drop ─────────────────────────────────────────────

    def _fallback_drop_zone(self) -> DropZone:
        """Same routing rule dropEvent falls back to when the file type can't be
        auto-detected — used to hint which zone a window-level drop will land on."""
        if not self.darush_zone.file_path:
            return self.darush_zone
        if not self.yitzua_zone.file_path:
            return self.yitzua_zone
        return self.darush_zone

    def dragEnterEvent(self, event: QDragEnterEvent):
        # Only fires when the cursor is over the window but outside both drop
        # zones (each zone handles its own drag events when hovered directly).
        if event.mimeData().hasUrls():
            url = event.mimeData().urls()[0].toLocalFile().lower()
            if url.endswith(('.xlsx', '.xls')):
                event.acceptProposedAction()
                zone = self._fallback_drop_zone()
                zone._lift_to(zone._hover_shadow[0], zone._hover_shadow[1])
                zone._apply_style('hover')
                self._drag_hint_zone = zone

    def dragLeaveEvent(self, event):
        self._reset_drag_hint()

    def _reset_drag_hint(self):
        zone = getattr(self, '_drag_hint_zone', None)
        if zone:
            zone._lift_to(zone._base_shadow[0], zone._base_shadow[1])
            zone._apply_style('filled' if zone.file_path else 'empty')
            self._drag_hint_zone = None

    def dropEvent(self, event: QDropEvent):
        self._reset_drag_hint()
        urls = event.mimeData().urls()
        if not urls:
            return
        path = urls[0].toLocalFile()
        if not path.lower().endswith(('.xlsx', '.xls')):
            return
        detected = _detect_file_type(path)
        if detected == 'darush':
            self.darush_zone.set_file(path)
        elif detected == 'yitzua':
            self.yitzua_zone.set_file(path)
        elif not self.darush_zone.file_path:
            self.darush_zone.set_file(path)
        elif not self.yitzua_zone.file_path:
            self.yitzua_zone.set_file(path)
        else:
            self.darush_zone.set_file(path)
        self._go(0)   # surface the drop on the Home screen so it's visible

    def _mac_notify(self, total: int):
        try:
            subprocess.run([
                'osascript', '-e',
                f'display notification "נמצאו {total} פערים — הדוח מוכן" '
                f'with title "מתכנן הפערים" sound name "Glass"'
            ], check=False)
        except Exception:
            pass

# ─────────────────────────────────────────────────────────────────────────────

def _install_crash_guard():
    """PyQt6 routes any exception that escapes a slot invoked from the event
    loop (a button click, a drag/drop handler, a timer callback) through
    sys.excepthook — and without a custom hook, PyQt6 can abort the whole
    process for that instead of just failing the one action, since letting a
    Python exception unwind through the C++ call stack is unsafe. This turns
    that into a visible dialog (plus a full traceback on stderr for
    debugging) instead of the app silently disappearing."""
    import traceback as _tb

    def _hook(exc_type, exc_value, exc_tb):
        _tb.print_exception(exc_type, exc_value, exc_tb, file=sys.stderr)
        try:
            _alert(None, 'שגיאה בלתי צפויה',
                   f'אירעה שגיאה בלתי צפויה:\n{exc_value}\n\n'
                   'מומלץ לשמור את העבודה ולהפעיל את התוכנה מחדש.', 'error')
        except Exception:
            pass

    sys.excepthook = _hook


def main():
    _install_crash_guard()
    app = QApplication(sys.argv)
    app.setLayoutDirection(Qt.LayoutDirection.RightToLeft)
    app.setStyle('Fusion')
    # Rubik/Heebo per the design system; PyQt falls back to the system font
    # automatically wherever a family isn't installed, so this never blocks.
    app.setFont(QFont('Heebo', 10))
    win = MainWindow()
    win.show()
    sys.exit(app.exec())


if __name__ == '__main__':
    main()
