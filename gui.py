# -*- coding: utf-8 -*-
"""批量打印 · 原生桌面窗口（PySide6 + 本机 WPS 表格 COM）

打印全程静默，不弹任何窗口，进度只在主界面显示。
"""
import csv
import io
import json
import os
import shutil
import sys
import tempfile
import threading
import time

from PySide6.QtCore import Qt, QThread, Signal, QSize, QTimer, QRect, QPoint, QByteArray
from PySide6.QtGui import (QColor, QFont, QIcon, QPixmap, QPainter, QLinearGradient,
                           QBrush, QFontMetrics, QPainterPath, QRadialGradient, QPen,
                           QKeySequence, QShortcut)
from PySide6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout, QLabel,
    QPushButton, QComboBox, QSpinBox, QTableWidget, QTableWidgetItem, QHeaderView,
    QFileDialog, QListWidget, QListWidgetItem, QAbstractItemView, QTextEdit,
    QFrame, QSizePolicy, QCheckBox, QSplitter, QStyledItemDelegate, QStyle,
    QGraphicsDropShadowEffect, QSizeGrip, QDialog, QScrollArea, QGridLayout,
)

import doc_print
import wps_print

APP_NAME = "批量打印"
APP_VERSION = "1.2.0"
APP_AUTHOR = "Ima"
APP_LICENSE = "免费使用 · 禁止商用"
APP_REPO = "https://github.com/dute734/batch-print"

DISCLAIMER = (
    "1. 本软件按“现状”提供，不附带任何明示或暗示的担保，包括但不限于适销性、特定用途适用性。\n"
    "2. 软件通过本机已安装的 WPS 与打印机驱动发送打印任务，打印结果（份数、方向、页数、纸张、耗材）"
    "受 WPS 版本、打印机驱动与硬件状态影响，请以实际出纸为准；重要文件打印前请先试打一份。\n"
    "3. 因使用本软件造成的纸张、耗材浪费、打印错误或数据损失，作者不承担任何直接或间接责任。\n"
    "4. 本软件与金山办公（WPS）、惠普或其他打印机厂商无任何关联，未获其官方认可或授权；"
    "相关商标归各自持有人所有。\n"
    "5. 本软件免费提供，允许自由使用和转发；禁止将本软件或其修改版用于售卖、付费分发，"
    "禁止去除作者署名后二次发布。"
)


def _appdata_dir():
    base = os.environ.get("APPDATA") or os.path.expanduser("~")
    d = os.path.join(base, APP_NAME)
    os.makedirs(d, exist_ok=True)
    return d


def _prefs_path():
    return os.path.join(_appdata_dir(), "设置.json")


def _records_path():
    return os.path.join(_appdata_dir(), "打印记录.csv")


def _natural_key(text):
    """文件名自然排序：2 排在 10 前面"""
    import re
    return [int(x) if x.isdigit() else x.lower() for x in re.split(r"(\d+)", text or "")]


def _res_path(name):
    """打包成 exe 后资源被解压到临时目录，这里统一找"""
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, name)


EXCEL_EXT = wps_print.EXCEL_EXT
WORD_EXT = wps_print.WORD_EXT
PDF_EXT = wps_print.PDF_EXT
SUPPORTED_EXT = EXCEL_EXT + WORD_EXT + PDF_EXT
KIND_LABEL = {"excel": "Excel", "word": "Word", "pdf": "PDF"}

QSS = """
QLabel { color: #2c2a3a; font-family: "Microsoft YaHei UI"; background: transparent; font-size: 13px; }
QLabel#title { font-size: 18px; font-weight: 700; letter-spacing: 1px; }
QLabel#sub { color: #5d5978; font-size: 12px; }
QLabel#section { font-size: 14px; font-weight: 600; color: #3a3550; }
QLabel#muted { color: #5d5978; font-size: 12px; }
QLabel#chip {
    background: rgba(255,255,255,0.72); border: 1px solid rgba(255,255,255,0.9);
    border-radius: 12px; padding: 4px 11px; color: #474360; font-size: 12px;
}
QLabel#badge {
    background: rgba(255,255,255,0.65); border: 1px solid rgba(255,255,255,0.95);
    border-radius: 12px; padding: 5px 12px; color: #474360; font-size: 12px;
}

/* 3D 凸起按钮：上浅下深的渐变 + 立体边 */
QPushButton {
    background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
        stop:0 rgba(255,255,255,0.98), stop:1 rgba(240,236,250,0.92));
    border: 1px solid rgba(255,255,255,0.95);
    border-bottom: 2px solid rgba(196,184,226,0.75);
    border-radius: 10px; padding: 6px 14px; color: #3a3550;
    font-family: "Microsoft YaHei UI"; font-size: 13px;
}
QPushButton:hover {
    background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
        stop:0 #ffffff, stop:1 #f4eeff);
    border-bottom: 2px solid rgba(183,157,240,0.9);
}
QPushButton:pressed {
    background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
        stop:0 #eee6ff, stop:1 #f7f2ff);
    border-top: 2px solid rgba(196,184,226,0.8);
    border-bottom: 1px solid rgba(255,255,255,0.9);
    padding-top: 8px; padding-bottom: 4px;
}
QPushButton:focus { border: 2px solid #6a5cd6; }
QPushButton:disabled { color: #8a86a3; background: rgba(255,255,255,0.55);
    border-bottom: 2px solid rgba(226,220,240,0.7); }
QPushButton#ghost { padding: 5px 12px; font-size: 12px; }
QPushButton#danger { color: #b93a45; }
/* ②表格里的三件套（份数/方向/分页）统一成同样大小 */
QPushButton#cellBtn {
    padding: 0px 4px; font-size: 13px; border-radius: 10px;
    min-height: 0px; max-height: 999px;
}
QComboBox#cellCombo {
    padding: 0px 6px; font-size: 13px; border-radius: 10px;
    min-height: 26px; max-height: 28px;
}
QPushButton#primary {
    background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
        stop:0 #ffb3d0, stop:0.5 #b9a0f2, stop:1 #86c9f3);
    color: white; font-weight: 700; border: 1px solid rgba(255,255,255,0.9);
    border-bottom: 3px solid rgba(120,100,180,0.55);
    padding: 10px 28px; border-radius: 14px; font-size: 14px; letter-spacing: 1px;
}
QPushButton#primary:hover {
    background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
        stop:0 #ffc2da, stop:0.5 #c6b1f7, stop:1 #97d3f6);
}
QPushButton#primary:pressed {
    background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
        stop:0 #f0a4c4, stop:0.5 #a891e8, stop:1 #7bbde8);
    padding-top: 12px; padding-bottom: 8px;
}
QPushButton#winBtn, QPushButton#winClose {
    background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
        stop:0 #ffffff, stop:1 #f1ecfa);
    border: 1px solid rgba(255,255,255,0.98);
    border-bottom: 2px solid rgba(190,176,225,0.8);
    border-radius: 9px;
    color: #5f5b7a; font-size: 14px; padding: 0px;
    min-width: 32px; max-width: 32px; min-height: 30px; max-height: 30px;
}
QPushButton#winBtn:focus, QPushButton#winClose:focus {
    border: 2px solid #6a5cd6;
}
QPushButton#winBtn:hover {
    background: qlineargradient(x1:0, y1:0, x2:0, y2:1, stop:0 #ffffff, stop:1 #f5f0ff);
    border-bottom: 2px solid rgba(172,146,236,0.95); color: #3a3550;
}
QPushButton#winBtn:pressed, QPushButton#winClose:pressed {
    background: qlineargradient(x1:0, y1:0, x2:0, y2:1, stop:0 #ece4fb, stop:1 #f7f2ff);
    border-top: 1px solid rgba(190,176,225,0.9);
    border-bottom: 1px solid rgba(255,255,255,0.9);
    padding: 1px 0 0 0;
}
QPushButton#winClose:hover {
    background: qlineargradient(x1:0, y1:0, x2:0, y2:1, stop:0 #ff9bb0, stop:1 #f47f96);
    border-bottom: 2px solid rgba(160,60,82,0.6); color: white;
}

QComboBox, QSpinBox {
    background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
        stop:0 #ffffff, stop:1 #f4f1fb);
    border: 1px solid rgba(255,255,255,0.95);
    border-bottom: 2px solid rgba(199,188,228,0.7);
    border-radius: 10px; padding: 4px 9px; font-family: "Microsoft YaHei UI";
    font-size: 13px; min-height: 22px; max-height: 30px;
}
QComboBox:focus, QSpinBox:focus { border: 2px solid #6a5cd6; }
QCheckBox { color: #2c2a3a; font-size: 13px; spacing: 8px; }
QCheckBox::indicator { width: 18px; height: 18px; border-radius: 5px; border: 1.5px solid #a9a2c4; background: #ffffff; }
QCheckBox::indicator:hover { border-color: #6a5cd6; }
QCheckBox::indicator:checked { background: #6a5cd6; border: 1.5px solid #6a5cd6; image: url(CHECK_SVG); }
QCheckBox::indicator:disabled { background: #ece9f3; border-color: #d5d0e2; }
QComboBox:hover, QSpinBox:hover { border-bottom: 2px solid #b79df0; }
QComboBox::drop-down { border: none; width: 16px; }
QComboBox QAbstractItemView {
    background: #ffffff; border: 1px solid rgba(200,190,225,0.6);
    selection-background-color: rgba(183,157,240,0.25); selection-color: #2c2a3a;
}
QListWidget#chips { background: transparent; border: none; outline: none; }

QSplitter#mainSplit::handle {
    background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
        stop:0 rgba(255,255,255,0.65), stop:1 rgba(200,190,235,0.45));
    height: 8px; border-radius: 4px; margin: 4px 0px;
}
QSplitter#mainSplit::handle:hover {
    background: qlineargradient(x1:0, y1:0, x2:1, y2:0,
        stop:0 #ffb3d0, stop:0.5 #b9a0f2, stop:1 #86c9f3);
}

QTableWidget {
    background: rgba(255,255,255,0.52); border: 1px solid rgba(255,255,255,0.85);
    border-radius: 12px; gridline-color: rgba(210,203,232,0.35);
    font-family: "Microsoft YaHei UI"; font-size: 13px; color: #2c2a3a;
    selection-background-color: rgba(183,157,240,0.2); outline: none;
}
QTableWidget:focus { border: 2px solid #6a5cd6; }
QListWidget#chips:focus { border: 2px solid #6a5cd6; border-radius: 10px; }
QTableWidget::item { padding: 4px 5px; border: none; }
QHeaderView::section {
    background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
        stop:0 rgba(255,214,232,0.35), stop:1 rgba(214,206,246,0.35));
    color: #474360; border: none; border-bottom: 1px solid rgba(255,255,255,0.9);
    padding: 8px 6px; font-family: "Microsoft YaHei UI"; font-size: 12px; font-weight: 600;
}
QTextEdit#log {
    background: rgba(255,255,255,0.55); border: 1px solid rgba(255,255,255,0.9);
    border-radius: 10px; color: #4f4b66; font-family: Consolas, "Microsoft YaHei UI";
    font-size: 12px; padding: 4px 6px;
}
QScrollBar:vertical { background: transparent; width: 9px; margin: 2px; }
QScrollBar::handle:vertical {
    background: rgba(183,157,240,0.55); border-radius: 4px; min-height: 24px;
}
QScrollBar::handle:vertical:hover { background: rgba(150,120,225,0.8); }
QScrollBar::add-line, QScrollBar::sub-line { height: 0px; }
QScrollBar::add-page, QScrollBar::sub-page { background: transparent; }
"""


def _check_png_url():
    """用 QImage 画一个白色勾，存成 PNG 给 QSS 的 indicator:checked 用（不依赖 QtSvg）"""
    try:
        from PySide6.QtGui import QImage, QPen
        d = _appdata_dir()
        os.makedirs(d, exist_ok=True)
        f = os.path.join(d, "check.png")
        img = QImage(36, 36, QImage.Format_ARGB32)
        img.fill(Qt.transparent)
        p = QPainter(img)
        p.setRenderHint(QPainter.Antialiasing, True)
        pen = QPen(QColor("#ffffff"))
        pen.setWidthF(4.6)
        pen.setCapStyle(Qt.RoundCap)
        pen.setJoinStyle(Qt.RoundJoin)
        p.setPen(pen)
        p.drawLine(9, 19, 15, 25)
        p.drawLine(15, 25, 27, 11)
        p.end()
        img.scaled(18, 18, Qt.KeepAspectRatio, Qt.SmoothTransformation).save(f, "PNG")
        return f.replace("\\", "/")
    except Exception:
        return ""


QSS = QSS.replace("CHECK_SVG", _check_png_url())


# ------------------------------------------------------------------ 背景 / 玻璃壳
class AuroraShell(QFrame):
    """整窗底板：极光光斑 + 磨砂玻璃圆角"""

    def __init__(self):
        super().__init__()
        self.setObjectName("shell")
        self._radius = 22

    def paintEvent(self, event):
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing, True)
        rect = self.rect()
        path = QPainterPath()
        path.addRoundedRect(rect.adjusted(0.5, 0.5, -0.5, -0.5), self._radius, self._radius)

        # 底色
        base = QLinearGradient(rect.topLeft(), rect.bottomRight())
        base.setColorAt(0.0, QColor("#fdf7ff"))
        base.setColorAt(0.35, QColor("#f6f2fd"))
        base.setColorAt(0.7, QColor("#eef4fd"))
        base.setColorAt(1.0, QColor("#fdf5f8"))
        p.setClipPath(path)
        p.fillPath(path, QBrush(base))

        # 极光光斑
        w, h = rect.width(), rect.height()
        blobs = [
            (0.14 * w, 0.06 * h, 0.55 * w, QColor(255, 176, 208, 120)),
            (0.78 * w, 0.02 * h, 0.60 * w, QColor(178, 158, 246, 140)),
            (0.55 * w, 0.92 * h, 0.65 * w, QColor(150, 205, 246, 130)),
            (0.03 * w, 0.55 * h, 0.45 * w, QColor(168, 240, 226, 90)),
        ]
        for cx, cy, r, col in blobs:
            g = QRadialGradient(cx, cy, r)
            g.setColorAt(0.0, col)
            mid = QColor(col)
            mid.setAlpha(0)
            g.setColorAt(1.0, mid)
            p.fillPath(path, QBrush(g))

        # 磨砂玻璃罩（提高通透感的乳白层）
        p.fillPath(path, QColor(255, 255, 255, 62))

        # 外描边 + 顶部高光（3D 凸起感）
        p.setPen(QPen(QColor(255, 255, 255, 210), 1))
        p.drawPath(path)
        hi = QLinearGradient(rect.topLeft(), rect.bottomLeft())
        hi.setColorAt(0.0, QColor(255, 255, 255, 120))
        hi.setColorAt(0.25, QColor(255, 255, 255, 0))
        p.fillPath(path, QBrush(hi))


class GlassCard(QFrame):
    """半透明磨砂玻璃卡 + 立体投影"""

    def __init__(self, deep=False):
        super().__init__()
        self.setObjectName("cardDeep" if deep else "card")
        self.setAttribute(Qt.WA_StyledBackground, True)
        eff = QGraphicsDropShadowEffect(self)
        eff.setBlurRadius(28)
        eff.setOffset(0, 6)
        eff.setColor(QColor(150, 132, 190, 70))
        self.setGraphicsEffect(eff)
        self.setStyleSheet(
            "QFrame#card, QFrame#cardDeep {"
            "background: qlineargradient(x1:0, y1:0, x2:0, y2:1,"
            "  stop:0 rgba(255,255,255,0.80), stop:0.55 rgba(255,255,255,0.66),"
            "  stop:1 rgba(243,239,252,0.72));"
            "border: 1px solid rgba(255,255,255,0.98);"
            "border-bottom: 2px solid rgba(206,196,232,0.55);"
            "border-radius: 16px; }")


class WinButton(QPushButton):
    def __init__(self, text, close=False):
        super().__init__(text)
        self.setObjectName("winClose" if close else "winBtn")
        self.setCursor(Qt.PointingHandCursor)


class GlassStepper(QFrame):
    """玻璃风份数调节器：− 数字 + ，替代带黑三角的 QSpinBox"""

    valueChanged = Signal(int)

    def __init__(self, value=1, minimum=1, maximum=99):
        super().__init__()
        self._min = minimum
        self._max = maximum
        self._value = max(minimum, min(maximum, int(value)))
        self.setObjectName("stepper")
        self.setFixedHeight(28)
        self.setMinimumWidth(72)
        self.setAttribute(Qt.WA_StyledBackground, True)
        self.setStyleSheet(
            "QFrame#stepper { background: qlineargradient(x1:0, y1:0, x2:0, y2:1,"
            "  stop:0 #ffffff, stop:1 #f4f1fb);"
            "  border: 1px solid rgba(255,255,255,0.95);"
            "  border-bottom: 2px solid rgba(199,188,228,0.65);"
            "  border-radius: 10px; }")
        lay = QHBoxLayout(self)
        lay.setContentsMargins(2, 0, 2, 0)
        lay.setSpacing(0)
        self.minus = self._btn("−", lambda: self._step(-1))
        lay.addWidget(self.minus)
        self.label = QLabel(str(self._value))
        self.label.setAlignment(Qt.AlignCenter)
        self.label.setStyleSheet("color:#3a3550; font-size:13px; font-weight:600;")
        lay.addWidget(self.label, 1)
        self.plus = self._btn("+", lambda: self._step(1))
        lay.addWidget(self.plus)

    def _btn(self, text, slot):
        b = QPushButton(text)
        b.setCursor(Qt.PointingHandCursor)
        b.setFixedSize(24, 22)
        b.setStyleSheet(
            "QPushButton { border: none; background: transparent; color: #5f5b7a;"
            "  font-size: 14px; font-weight: 600; padding: 0px; border-radius: 7px; }"
            "QPushButton:hover { background: rgba(183,157,240,0.35); color: #3a3550; }"
            "QPushButton:pressed { background: rgba(183,157,240,0.55); }"
            "QPushButton:focus { border: 2px solid #6a5cd6; }")
        b.clicked.connect(slot)
        return b

    def _step(self, delta):
        new = max(self._min, min(self._max, self._value + delta))
        if new != self._value:
            self.setValue(new)

    def value(self):
        return self._value

    def setValue(self, v):
        v = max(self._min, min(self._max, int(v)))
        if v == self._value:
            return
        self._value = v
        self.label.setText(str(v))
        self.valueChanged.emit(v)


class PageCopiesDialog(QDialog):
    """打印设置：双面 / 每张页数（拼版） / 逐页份数（打哪几页、各打几份）"""

    def __init__(self, parent, title, pages, blank_pages, base, overrides,
                 duplex="default", nup=1, allow_pages=True):
        super().__init__(parent)
        self.setWindowFlags(Qt.Dialog | Qt.FramelessWindowHint)
        self.setFixedSize(460, 560 if allow_pages else 300)
        self.setAttribute(Qt.WA_TranslucentBackground, True)
        self.setModal(True)
        self.setStyleSheet(QSS)
        self.pages = list(pages or [])
        self.blanks = set(int(p) for p in (blank_pages or []))
        self.base = max(1, int(base))
        self.steppers = {}
        self.checks = {}
        self.allow_pages = allow_pages
        self._drag = None

        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        shell = AuroraShell()
        shell._radius = 20
        outer.addWidget(shell)
        shell_lay = QVBoxLayout(shell)
        shell_lay.setContentsMargins(12, 12, 12, 12)
        sheet = GlassCard()
        shell_lay.addWidget(sheet)
        lay = QVBoxLayout(sheet)
        lay.setContentsMargins(16, 12, 16, 12)
        lay.setSpacing(10)

        head = QHBoxLayout()
        t = QLabel()
        t.setObjectName("title")
        tf = QFont("Microsoft YaHei UI")
        tf.setPixelSize(17)
        tf.setBold(True)
        tf.setLetterSpacing(QFont.AbsoluteSpacing, 1.0)
        t.setFont(tf)
        fm = QFontMetrics(tf)
        t.setFixedWidth(358)
        t.setText(fm.elidedText(title, Qt.ElideMiddle, 354))
        t.setToolTip(title)
        head.addWidget(t)
        head.addStretch(1)
        close_btn = WinButton("✕", close=True)
        close_btn.clicked.connect(self.reject)
        head.addWidget(close_btn)
        lay.addLayout(head)

        # ---- 双面 / 拼版
        opt1 = QHBoxLayout()
        opt1.setSpacing(8)
        l1 = QLabel("双面打印")
        l1.setMinimumWidth(72)
        opt1.addWidget(l1)
        self.duplex_combo = QComboBox()
        for label, val in (("打印机默认", "default"), ("单面", "simplex"),
                           ("双面 · 长边翻页", "long"), ("双面 · 短边翻页", "short")):
            self.duplex_combo.addItem(label, val)
        self.duplex_combo.setCurrentIndex(max(0, self.duplex_combo.findData(duplex or "default")))
        self.duplex_combo.setFixedHeight(30)
        opt1.addWidget(self.duplex_combo, 1)
        lay.addLayout(opt1)

        opt2 = QHBoxLayout()
        opt2.setSpacing(8)
        l2 = QLabel("每张页数")
        l2.setMinimumWidth(72)
        opt2.addWidget(l2)
        self.nup_combo = QComboBox()
        for label, val in (("每张 1 页（正常）", 1), ("每张 2 页（2 合 1）", 2),
                           ("每张 4 页（4 合 1）", 4)):
            self.nup_combo.addItem(label, val)
        try:
            self.nup_combo.setCurrentIndex(max(0, self.nup_combo.findData(int(nup or 1))))
        except Exception:
            pass
        self.nup_combo.setFixedHeight(30)
        opt2.addWidget(self.nup_combo, 1)
        lay.addLayout(opt2)

        if not allow_pages:
            hint = QLabel("Excel 工作表不能逐页设置；双面 / 拼版会先把这张表转成 PDF 再送打印机。")
            hint.setObjectName("sub")
            hint.setWordWrap(True)
            lay.addWidget(hint)
            lay.addStretch(1)
        else:
            hint = QLabel("勾选要打的页并设份数；不打勾的页不送打印机。没单独设的页按右侧「份数」列的 %d 份打。" % self.base)
            hint.setObjectName("sub")
            hint.setWordWrap(True)
            lay.addWidget(hint)

            scroll = QScrollArea()
            scroll.setWidgetResizable(True)
            scroll.setFrameShape(QFrame.NoFrame)
            scroll.setStyleSheet("QScrollArea { background: transparent; }")
            scroll.setMinimumHeight(120)
            scroll.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
            inner = QWidget()
            inner.setStyleSheet("background: transparent;")
            v = QVBoxLayout(inner)
            v.setContentsMargins(0, 0, 6, 0)
            v.setSpacing(4)
            for no in self.pages:
                row = QHBoxLayout()
                row.setSpacing(8)
                if no in self.blanks:
                    chk = QCheckBox("第 %d 页" % no)
                    chk.setEnabled(False)
                    chk.setChecked(False)
                    row.addWidget(chk)
                    note = QLabel("空白页，不打印")
                    note.setObjectName("sub")
                    row.addStretch(1)
                    row.addWidget(note)
                else:
                    cur = int(overrides.get(no, self.base))
                    chk = QCheckBox("第 %d 页" % no)
                    chk.setChecked(cur > 0)
                    chk.setMinimumHeight(28)
                    self.checks[no] = chk
                    row.addWidget(chk)
                    row.addStretch(1)
                    spin = GlassStepper(max(1, cur) if cur > 0 else max(1, self.base))
                    spin.setFixedWidth(104)
                    spin.setFixedHeight(28)
                    spin.setEnabled(cur > 0)
                    chk.toggled.connect(spin.setEnabled)
                    self.steppers[no] = spin
                    row.addWidget(spin, 0, Qt.AlignRight)
                v.addLayout(row)
            v.addStretch(1)
            scroll.setWidget(inner)
            lay.addWidget(scroll, 1)

        foot = QHBoxLayout()
        if allow_pages:
            b1 = QPushButton("全部按 %d 份" % self.base)
            b1.setObjectName("ghost")
            b1.clicked.connect(self._all_base)
            foot.addWidget(b1)
            b_all = QPushButton("全选")
            b_all.setObjectName("ghost")
            b_all.clicked.connect(lambda: [c.setChecked(True) for c in self.checks.values()])
            foot.addWidget(b_all)
        foot.addStretch(1)
        ok = QPushButton("确定")
        ok.setObjectName("primary")
        ok.setMinimumWidth(96)
        ok.clicked.connect(self.accept)
        foot.addWidget(ok)
        lay.addLayout(foot)

    def _all_base(self):
        for no, spin in self.steppers.items():
            spin.setValue(self.base)
            if no in self.checks:
                self.checks[no].setChecked(True)

    def duplex(self):
        return self.duplex_combo.currentData() or "default"

    def nup(self):
        try:
            return int(self.nup_combo.currentData())
        except Exception:
            return 1

    def result_pages(self):
        """返回 {页码: 份数}；0 表示这页不打印。只保留与基础份数不同的页"""
        out = {}
        for no, spin in self.steppers.items():
            if no in self.checks and not self.checks[no].isChecked():
                out[no] = 0
                continue
            v = int(spin.value())
            if v != self.base:
                out[no] = v
        return out

    def mousePressEvent(self, event):
        if event.button() == Qt.LeftButton:
            self._drag = event.globalPosition().toPoint() - self.frameGeometry().topLeft()
            event.accept()

    def mouseMoveEvent(self, event):
        if self._drag is not None and event.buttons() & Qt.LeftButton:
            self.move(event.globalPosition().toPoint() - self._drag)
            event.accept()

    def mouseReleaseEvent(self, event):
        self._drag = None


class AboutDialog(QDialog):
    """关于：作者 / 版本 / 许可 / 免责声明"""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowFlags(Qt.Dialog | Qt.FramelessWindowHint)
        self.setFixedSize(540, 470)
        self.setAttribute(Qt.WA_TranslucentBackground, True)
        self.setModal(True)
        self.setStyleSheet(QSS)
        self._drag = None

        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        shell = AuroraShell()
        shell._radius = 20
        outer.addWidget(shell)
        shell_lay = QVBoxLayout(shell)
        shell_lay.setContentsMargins(12, 12, 12, 12)
        sheet = GlassCard()
        shell_lay.addWidget(sheet)
        lay = QVBoxLayout(sheet)
        lay.setContentsMargins(16, 12, 16, 12)
        lay.setSpacing(8)

        head = QHBoxLayout()
        t = QLabel("关于 %s" % APP_NAME)
        t.setObjectName("title")
        head.addWidget(t)
        head.addStretch(1)
        close_btn = WinButton("✕", close=True)
        close_btn.clicked.connect(self.accept)
        head.addWidget(close_btn)
        lay.addLayout(head)

        for k, v in (("版本", "v%s" % APP_VERSION),
                     ("作者", APP_AUTHOR),
                     ("许可", APP_LICENSE)):
            row = QHBoxLayout()
            row.setSpacing(8)
            kl = QLabel(k)
            kl.setObjectName("muted")
            kl.setFixedWidth(48)
            row.addWidget(kl)
            vl = QLabel(v)
            vl.setTextInteractionFlags(Qt.TextSelectableByMouse)
            row.addWidget(vl, 1)
            lay.addLayout(row)

        dl = QLabel("免责声明与使用条款")
        dl.setObjectName("section")
        lay.addWidget(dl)
        box = QTextEdit()
        box.setReadOnly(True)
        box.setPlainText(DISCLAIMER)
        box.setStyleSheet("QTextEdit { background: rgba(255,255,255,0.72); border: 1px solid rgba(255,255,255,0.95);"
                          " border-radius: 10px; color: #2c2a3a; font-size: 13px; padding: 6px 8px; }")
        lay.addWidget(box, 1)

        foot = QHBoxLayout()
        open_log = QPushButton("打开打印记录")
        open_log.setObjectName("ghost")
        open_log.clicked.connect(self._open_records)
        foot.addWidget(open_log)
        foot.addStretch(1)
        ok = QPushButton("关闭")
        ok.setObjectName("primary")
        ok.setMinimumWidth(92)
        ok.clicked.connect(self.accept)
        foot.addWidget(ok)
        lay.addLayout(foot)

    def _open_records(self):
        path = _records_path()
        if not os.path.exists(path):
            try:
                with open(path, "w", encoding="utf-8-sig", newline="") as fh:
                    fh.write("时间,文件,内容,份数,页数,方向,双面,拼版,状态,说明,打印机\r\n")
            except Exception:
                pass
        try:
            os.startfile(os.path.dirname(path))
        except Exception:
            pass

    def mousePressEvent(self, event):
        if event.button() == Qt.LeftButton:
            self._drag = event.globalPosition().toPoint() - self.frameGeometry().topLeft()
            event.accept()

    def mouseMoveEvent(self, event):
        if self._drag is not None and event.buttons() & Qt.LeftButton:
            self.move(event.globalPosition().toPoint() - self._drag)
            event.accept()

    def mouseReleaseEvent(self, event):
        self._drag = None


class PreviewWorker(QThread):
    """把 Word / Excel 导出成临时 PDF 供预览（PDF 直接用原文件）"""
    ready = Signal(str)
    failed = Signal(str)

    def __init__(self, kind, path, sheet_name="", orient="keep", tmpdir=""):
        super().__init__()
        self.kind = kind
        self.path = path
        self.sheet_name = sheet_name
        self.orient = orient
        self.tmpdir = tmpdir

    def run(self):
        try:
            if self.kind == "pdf":
                self.ready.emit(self.path)
                return
            out = os.path.join(self.tmpdir, "preview.pdf")
            if self.kind == "word":
                sess = doc_print.WpsWriterSession()
                try:
                    o = self.orient if self.orient in ("landscape", "portrait") else None
                    doc_print.export_word_pdf(sess, self.path, out, orient=o)
                finally:
                    sess.quit()
            else:
                sess = wps_print.WpsSession()
                try:
                    wps_print.export_sheet_pdf(sess, self.path, self.sheet_name, out, orient=self.orient)
                finally:
                    sess.quit()
            self.ready.emit(out)
        except Exception as e:  # noqa: BLE001
            self.failed.emit(str(e))


class PreviewDialog(QDialog):
    """打印预览：每页缩略图"""

    THUMB_W = 210
    MAX_PAGES = 60

    def __init__(self, parent, title, kind, path, sheet_name="", orient="keep"):
        super().__init__(parent)
        self.setWindowFlags(Qt.Dialog | Qt.FramelessWindowHint)
        self.setFixedSize(860, 660)
        self.setAttribute(Qt.WA_TranslucentBackground, True)
        self.setModal(True)
        self.setStyleSheet(QSS)
        self._drag = None
        self._tmpdir = tempfile.mkdtemp(prefix="bp_prev_")
        self._worker = None
        self._pdf = None

        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        shell = AuroraShell()
        shell._radius = 20
        outer.addWidget(shell)
        shell_lay = QVBoxLayout(shell)
        shell_lay.setContentsMargins(12, 12, 12, 12)
        sheet = GlassCard()
        shell_lay.addWidget(sheet)
        lay = QVBoxLayout(sheet)
        lay.setContentsMargins(16, 12, 16, 12)
        lay.setSpacing(10)

        head = QHBoxLayout()
        self.title_label = QLabel()
        self.title_label.setObjectName("title")
        tf = QFont("Microsoft YaHei UI")
        tf.setPixelSize(17)
        tf.setBold(True)
        tf.setLetterSpacing(QFont.AbsoluteSpacing, 1.0)
        fm = QFontMetrics(tf)
        self.title_label.setFixedWidth(700)
        self.title_label.setFont(tf)
        self.title_label.setText(fm.elidedText(title, Qt.ElideMiddle, 700))
        self.title_label.setToolTip(title)
        head.addWidget(self.title_label)
        head.addStretch(1)
        close_btn = WinButton("✕", close=True)
        close_btn.clicked.connect(self.accept)
        head.addWidget(close_btn)
        lay.addLayout(head)

        self.hint = QLabel("正在生成预览…")
        self.hint.setObjectName("sub")
        lay.addWidget(self.hint)

        self.scroll = QScrollArea()
        self.scroll.setWidgetResizable(True)
        self.scroll.setFrameShape(QFrame.NoFrame)
        self.scroll.setStyleSheet("QScrollArea { background: transparent; }")
        self._inner = QWidget()
        self._inner.setStyleSheet("background: transparent;")
        self._grid = QGridLayout(self._inner)
        self._grid.setContentsMargins(4, 4, 4, 4)
        self._grid.setSpacing(14)
        self._grid.setAlignment(Qt.AlignTop | Qt.AlignLeft)
        self.scroll.setWidget(self._inner)
        lay.addWidget(self.scroll, 1)

        foot = QHBoxLayout()
        foot.addStretch(1)
        ok = QPushButton("关闭")
        ok.setObjectName("primary")
        ok.setMinimumWidth(92)
        ok.clicked.connect(self.accept)
        foot.addWidget(ok)
        lay.addLayout(foot)

        self._worker = PreviewWorker(kind, path, sheet_name, orient, self._tmpdir)
        self._worker.ready.connect(self._on_ready)
        self._worker.failed.connect(self._on_failed)
        self._worker.start()

    def _on_failed(self, msg):
        self.hint.setText("预览失败：%s" % msg)

    def _on_ready(self, pdf_path):
        try:
            import pypdfium2 as pdfium
            doc = pdfium.PdfDocument(pdf_path)
        except Exception as e:  # noqa: BLE001
            self.hint.setText("预览失败：%s" % e)
            return
        self._pdf = doc
        n = len(doc)
        show = min(n, self.MAX_PAGES)
        cols = 3
        for i in range(show):
            try:
                page = doc[i]
                w_pt, h_pt = page.get_size()
                scale = self.THUMB_W / float(w_pt or 1)
                pil = page.render(scale=scale).to_pil().convert("RGB")
            except Exception:
                pil = None
            if pil is not None:
                img = pil.convert("RGB")
                buf = io.BytesIO()
                img.save(buf, format="PNG")
                pm = QPixmap()
                pm.loadFromData(buf.getvalue(), "PNG")
                lab_img = QLabel()
                lab_img.setPixmap(pm)
                lab_img.setStyleSheet("background: white; border: 1px solid rgba(170,160,200,0.55); border-radius: 4px;")
                cap = QLabel("第 %d 页" % (i + 1))
                cap.setAlignment(Qt.AlignCenter)
                cap.setObjectName("sub")
                cell = QVBoxLayout()
                cell.setSpacing(3)
                cell.addWidget(lab_img, 0, Qt.AlignHCenter)
                cell.addWidget(cap)
                box = QWidget()
                box.setLayout(cell)
                self._grid.addWidget(box, i // cols, i % cols)
        if n > show:
            self.hint.setText("共 %d 页，这里显示前 %d 页" % (n, show))
        else:
            self.hint.setText("共 %d 页（缩略图仅供核对内容，实际以打印为准）" % n)

    def closeEvent(self, event):
        self._cleanup()
        super().closeEvent(event)

    def done(self, r):
        self._cleanup()
        super().done(r)

    def _cleanup(self):
        try:
            if self._pdf is not None:
                self._pdf.close()
                self._pdf = None
        except Exception:
            pass
        try:
            shutil.rmtree(self._tmpdir, ignore_errors=True)
        except Exception:
            pass

    def mousePressEvent(self, event):
        if event.button() == Qt.LeftButton:
            self._drag = event.globalPosition().toPoint() - self.frameGeometry().topLeft()
            event.accept()

    def mouseMoveEvent(self, event):
        if self._drag is not None and event.buttons() & Qt.LeftButton:
            self.move(event.globalPosition().toPoint() - self._drag)
            event.accept()

    def mouseReleaseEvent(self, event):
        self._drag = None


class MergeWorker(QThread):
    """把勾选的内容合并导出成一个 PDF"""
    progress = Signal(str)
    done = Signal(str, int)
    failed = Signal(str)

    def __init__(self, sources, out_path):
        super().__init__()
        self.sources = sources      # [{"kind","path","sheet","orient","name"}]
        self.out_path = out_path
        self._tmpdir = tempfile.mkdtemp(prefix="bp_merge_")

    def run(self):
        import pypdfium2 as pdfium
        try:
            parts = []
            excel_sess = None
            word_sess = None
            try:
                for idx, src in enumerate(self.sources, 1):
                    kind = src["kind"]
                    self.progress.emit("正在导出 %d/%d：%s" % (idx, len(self.sources), src.get("name") or ""))
                    if kind == "pdf":
                        parts.append(src["path"])
                    elif kind == "word":
                        if word_sess is None:
                            word_sess = doc_print.WpsWriterSession()
                        out = os.path.join(self._tmpdir, "w%03d.pdf" % idx)
                        o = src.get("orient")
                        doc_print.export_word_pdf(word_sess, src["path"], out,
                                                  orient=o if o in ("landscape", "portrait") else None)
                        parts.append(out)
                    elif kind == "excel":
                        if excel_sess is None:
                            excel_sess = wps_print.WpsSession()
                        out = os.path.join(self._tmpdir, "x%03d.pdf" % idx)
                        wps_print.export_sheet_pdf(excel_sess, src["path"], src["sheet"], out,
                                                   orient=src.get("orient") or "keep")
                        parts.append(out)
            finally:
                try:
                    if word_sess is not None:
                        word_sess.quit()
                except Exception:
                    pass
                try:
                    if excel_sess is not None:
                        excel_sess.quit()
                except Exception:
                    pass
            self.progress.emit("正在合并 PDF…")
            dst = pdfium.PdfDocument.new()
            total = 0
            for pth in parts:
                sdoc = pdfium.PdfDocument(pth)
                try:
                    n = len(sdoc)
                    if n:
                        dst.import_pages(sdoc, list(range(n)))
                        total += n
                finally:
                    sdoc.close()
            dst.save(self.out_path)
            try:
                dst.close()
            except Exception:
                pass
            self.done.emit(self.out_path, total)
        except Exception as e:  # noqa: BLE001
            self.failed.emit(str(e))
        finally:
            shutil.rmtree(self._tmpdir, ignore_errors=True)


class TitleBar(QFrame):
    """自绘标题栏：拖动窗口、双击最大化"""

    def __init__(self, window):
        super().__init__()
        self.win = window
        self._drag_offset = None
        lay = QHBoxLayout(self)
        lay.setContentsMargins(6, 6, 6, 0)
        lay.setSpacing(8)

        self.icon_label = QLabel()
        self.icon_label.setFixedSize(34, 34)
        self.icon_label.setScaledContents(True)
        lay.addWidget(self.icon_label)

        box = QVBoxLayout()
        box.setSpacing(0)
        t = QLabel("批量打印")
        t.setObjectName("title")
        self.sub_label = QLabel("Excel 按工作表选打 · Word / PDF 整篇打印 · 全程静默")
        self.sub_label.setObjectName("sub")
        box.addWidget(t)
        box.addWidget(self.sub_label)
        lay.addLayout(box)
        lay.addStretch(1)

        self.badge = QLabel("正在检测 WPS…")
        self.badge.setObjectName("badge")
        lay.addWidget(self.badge)

        self.min_btn = WinButton("—")
        self.max_btn = WinButton("□")
        self.close_btn = WinButton("✕", close=True)
        for b, slot in ((self.min_btn, self.win.showMinimized),
                        (self.max_btn, self._toggle_max),
                        (self.close_btn, self.win.close)):
            b.clicked.connect(slot)
            lay.addWidget(b)

    def set_icon(self, pixmap):
        self.icon_label.setPixmap(pixmap)

    def _toggle_max(self):
        if self.win.isMaximized():
            self.win.showNormal()
            self.max_btn.setText("□")
        else:
            self.win.showMaximized()
            self.max_btn.setText("❐")

    def mousePressEvent(self, event):
        if event.button() == Qt.LeftButton:
            self._drag_offset = event.globalPosition().toPoint() - self.win.frameGeometry().topLeft()
            event.accept()

    def mouseMoveEvent(self, event):
        if self._drag_offset is not None and event.buttons() & Qt.LeftButton:
            if self.win.isMaximized():
                self.win.showNormal()
            self.win.move(event.globalPosition().toPoint() - self._drag_offset)
            event.accept()

    def mouseReleaseEvent(self, event):
        self._drag_offset = None

    def mouseDoubleClickEvent(self, event):
        self._toggle_max()


# ------------------------------------------------------------------ 后台线程
class InspectWorker(QThread):
    fileReady = Signal(dict)
    error = Signal(str)
    finishedAll = Signal()

    def __init__(self, pairs):
        super().__init__()
        self.pairs = pairs  # [(fid, path, kind)]

    def run(self):
        session = None
        writer = None
        try:
            for fid, path, kind in self.pairs:
                if kind == "excel":
                    if session is None:
                        session = wps_print.WpsSession()
                    data = wps_print.inspect_workbook(session, path)
                elif kind == "word":
                    if writer is None:
                        writer = doc_print.WpsWriterSession()
                    data = doc_print.inspect_word(writer, path)
                else:
                    data = doc_print.inspect_pdf(path)
                self.fileReady.emit({"id": fid, "data": data})
        except Exception as e:  # noqa: BLE001
            self.error.emit(str(e))
        finally:
            if session:
                session.quit()
            if writer:
                writer.quit()
            self.finishedAll.emit()


class PrintWorker(QThread):
    event = Signal(dict)

    def __init__(self, printer, items):
        super().__init__()
        self.printer = printer
        self.items = items
        self.stop_flag = threading.Event()

    def run(self):
        try:
            wps_print.print_batch(self.printer, self.items,
                                  lambda ev: self.event.emit(ev),
                                  self.stop_flag, verify_seconds=0)
        except Exception as e:  # noqa: BLE001
            self.event.emit({"type": "fatal", "error": str(e)})


# ------------------------------------------------------------------ 任务卡片
class TaskChipDelegate(QStyledItemDelegate):
    """把每条任务画成一张扁平卡片：独占一行，行高 24px"""

    ROW_H = 24

    def sizeHint(self, option, index):
        view = self.parent()
        w = view.viewport().width() if view is not None else 800
        return QSize(max(240, w - 6), self.ROW_H)

    def paint(self, painter, option, index):
        painter.save()
        painter.setRenderHint(QPainter.Antialiasing, True)
        rect = option.rect.adjusted(2, 2, -10, -2)
        selected = bool(option.state & QStyle.State_Selected)
        # 底色
        if selected:
            painter.setBrush(QBrush(QColor(183, 157, 240, 60)))
            painter.setPen(QColor("#b79df0"))
        else:
            painter.setBrush(QBrush(QColor(255, 255, 255, 210)))
            painter.setPen(QColor(210, 200, 235, 140))
        painter.drawRoundedRect(rect, 7, 7)

        # 文字
        font = QFont(option.font)
        font.setPixelSize(13)
        fm = QFontMetrics(font)
        text_rect = rect.adjusted(10, 0, -10, 0)
        text = fm.elidedText(str(index.data(Qt.DisplayRole) or ""), Qt.ElideRight,
                             text_rect.width())
        painter.setPen(QColor("#2c2a3a"))
        painter.setFont(font)
        painter.drawText(text_rect, Qt.AlignVCenter | Qt.AlignLeft, text)
        painter.restore()


# ------------------------------------------------------------------ 可接收拖拽的文件列表
class FileList(QListWidget):
    filesDropped = Signal(list)
    deleteRequested = Signal()

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setAcceptDrops(True)
        self.setDragDropMode(QAbstractItemView.InternalMove)

    def keyPressEvent(self, event):
        if event.key() in (Qt.Key_Delete, Qt.Key_Backspace):
            self.deleteRequested.emit()
            return
        super().keyPressEvent(event)

    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
            return
        super().dragEnterEvent(event)

    def dragMoveEvent(self, event):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
            return
        super().dragMoveEvent(event)

    def dropEvent(self, event):
        if event.mimeData().hasUrls():
            paths = [u.toLocalFile() for u in event.mimeData().urls() if u.isLocalFile()]
            if paths:
                self.filesDropped.emit(paths)
            event.acceptProposedAction()
            return
        super().dropEvent(event)


# ------------------------------------------------------------------ 主窗口
class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("批量打印")
        self.resize(1240, 900)
        self.setMinimumSize(1020, 700)
        self.setAcceptDrops(True)
        self.setWindowFlags(Qt.FramelessWindowHint | Qt.WindowMinMaxButtonsHint)
        self.setAttribute(Qt.WA_TranslucentBackground, True)

        self.files = []          # [{id,name,path,sheets,inspected,error}]
        self.settings = {}       # {fid: {sheet: {print,copies,orient}}}
        self.seq = 0
        self.print_worker = None
        self.inspect_worker = None
        self._inspect_queue = []     # 待读取的文件（串行，防崩）
        self._rebuild_timer = None
        self.row_map = {}        # row -> (fid, sheet)
        self.status_rows = {}    # (fid, sheet) -> row
        self.print_seq_keys = {}  # 打印序号 -> (fid, sheet)
        self.print_state = {}    # (fid, sheet) -> (状态, 说明)
        self.split_manual = False
        self.prefs = self._load_prefs()
        self._failed_keys = set()
        self.merge_worker = None
        self.preview_dlg = None

        self._build_ui()
        self._load_printers()
        self._load_wps_badge()
        self._restore_ui()
        self._install_shortcuts()

        # 队列只读轮询：每 2 秒扫一次打印队列，只显示“还有几项在排队”，不阻塞发送流程
        self.queue_timer = QTimer(self)
        self.queue_timer.setInterval(2000)
        self.queue_timer.timeout.connect(self._poll_queue)
        self.queue_timer.start()

    def _poll_queue(self):
        name = self.printer_combo.currentData() if hasattr(self, "printer_combo") else None
        if not name:
            self.queue_chip.setText("队列 —")
            return
        try:
            jobs = wps_print.job_state(name) or {}
            n = len(jobs)
        except Exception:
            self.queue_chip.setText("队列 ?")
            return
        if n <= 0:
            self.queue_chip.setText("队列空闲")
            self.queue_chip.setStyleSheet("color:#1f7a5b;")
            self.queue_chip.setToolTip("打印队列已清空，纸已出完")
        else:
            pages = sum(int(v.get("pages") or 0) for v in jobs.values())
            self.queue_chip.setText("排队 %d 项" % n)
            self.queue_chip.setStyleSheet("color:#9a6a16;font-weight:600;")
            self.queue_chip.setToolTip("还有 %d 个任务、约 %d 页在队列里（只读统计，不影响新任务发送）" % (n, pages))

    # ---------- 偏好设置（记住窗口 / 打印机 / 每个文件上次的设置）
    def _load_prefs(self):
        try:
            with open(_prefs_path(), "r", encoding="utf-8") as fh:
                return json.load(fh) or {}
        except Exception:
            return {}

    def _pref_entry(self, path):
        return ((self.prefs or {}).get("files") or {}).get(os.path.normcase(path)) or {}

    def _save_prefs(self):
        try:
            files = {}
            for f in self.files:
                key = os.path.normcase(f["path"])
                sheets = {}
                for name, st in (self.settings.get(f["id"]) or {}).items():
                    sheets[name] = {k: st.get(k) for k in ("print", "copies", "orient", "duplex", "nup")}
                entry = {"sheets": sheets}
                if f.get("page_copies"):
                    entry["page_copies"] = {str(k): int(v) for k, v in f["page_copies"].items()}
                files[key] = entry
            prefs = dict(self.prefs or {})
            prefs["files"] = files
            prefs["printer"] = self.printer_combo.currentData()
            prefs["geometry"] = bytes(self.saveGeometry().toBase64()).decode("ascii")
            try:
                prefs["split"] = [int(x) for x in self.main_split.sizes()]
            except Exception:
                pass
            with open(_prefs_path(), "w", encoding="utf-8") as fh:
                json.dump(prefs, fh, ensure_ascii=False, indent=1)
            self.prefs = prefs
        except Exception:
            pass

    def _restore_ui(self):
        try:
            g = (self.prefs or {}).get("geometry")
            if g:
                self.restoreGeometry(QByteArray.fromBase64(g.encode("ascii")))
        except Exception:
            pass
        try:
            sizes = (self.prefs or {}).get("split")
            if isinstance(sizes, list) and len(sizes) == 2 and all(isinstance(x, int) for x in sizes):
                self.split_manual = True
                self.main_split.setSizes(sizes)
        except Exception:
            pass
        try:
            name = (self.prefs or {}).get("printer")
            if name:
                idx = self.printer_combo.findData(name)
                if idx >= 0:
                    self.printer_combo.setCurrentIndex(idx)
        except Exception:
            pass

    def _install_shortcuts(self):
        QShortcut(QKeySequence("Ctrl+O"), self, activated=self._add_files)
        QShortcut(QKeySequence("Ctrl+Shift+O"), self, activated=self._add_folder)
        QShortcut(QKeySequence("Ctrl+P"), self, activated=self._start_print)
        QShortcut(QKeySequence("Ctrl+S"), self, activated=self._sort_by_name)

    # ---------- UI 构建
    def _build_ui(self):
        holder = QWidget()
        holder.setObjectName("holder")
        self.setCentralWidget(holder)
        hb = QVBoxLayout(holder)
        hb.setContentsMargins(14, 14, 14, 14)
        hb.setSpacing(0)

        self.shell = AuroraShell()
        shadow = QGraphicsDropShadowEffect(self.shell)
        shadow.setBlurRadius(48)
        shadow.setOffset(0, 12)
        shadow.setColor(QColor(120, 100, 170, 90))
        self.shell.setGraphicsEffect(shadow)
        hb.addWidget(self.shell)

        outer = QVBoxLayout(self.shell)
        outer.setContentsMargins(18, 10, 18, 14)
        outer.setSpacing(10)

        # 标题栏
        self.titlebar = TitleBar(self)
        icon = QPixmap(_res_path("图标.png"))
        if not icon.isNull():
            icon = icon.scaled(34, 34, Qt.KeepAspectRatio, Qt.SmoothTransformation)
            self.titlebar.set_icon(icon)
            self.setWindowIcon(QIcon(icon))
        self.wps_badge = self.titlebar.badge
        outer.addWidget(self.titlebar)

        # 打印机条
        card = GlassCard()
        row = QHBoxLayout(card)
        row.setContentsMargins(14, 8, 14, 8)
        row.setSpacing(8)
        lab = QLabel("打 印 机")
        lab.setObjectName("section")
        row.addWidget(lab)
        self.printer_combo = QComboBox()
        self.printer_combo.setMinimumWidth(340)
        self.printer_combo.currentIndexChanged.connect(self._on_printer_change)
        row.addWidget(self.printer_combo)
        btn = QPushButton("刷新")
        btn.setObjectName("ghost")
        btn.clicked.connect(self._load_printers)
        row.addWidget(btn)
        self.printer_state = QLabel("")
        self.printer_state.setObjectName("muted")
        row.addWidget(self.printer_state, 1)
        self.queue_chip = QLabel("队列 —")
        self.queue_chip.setObjectName("chip")
        self.queue_chip.setToolTip("打印机队列里还有多少任务在排队（只读，不影响发送）")
        row.addWidget(self.queue_chip, 0)
        outer.addWidget(card)

        # ============ 区域① 导入文件（可上下自由拖高）
        card1 = GlassCard()
        v1 = QVBoxLayout(card1)
        v1.setContentsMargins(14, 10, 14, 10)
        v1.setSpacing(8)
        h1 = QHBoxLayout()
        h1.setSpacing(8)
        lab1 = QLabel("① 导入文件（Excel / Word / PDF）")
        lab1.setObjectName("section")
        h1.addWidget(lab1)
        self.file_count_chip = QLabel("0 个任务")
        self.file_count_chip.setObjectName("chip")
        h1.addWidget(self.file_count_chip)
        h1.addStretch(1)
        for text, slot in (("添加文件", self._add_files),
                           ("添加文件夹", self._add_folder),
                           ("删除选中", self._delete_selected),
                           ("按名称排序", self._sort_by_name),
                           ("合并导出 PDF", self._merge_export_pdf)):
            b = QPushButton(text)
            b.setObjectName("ghost")
            b.clicked.connect(slot)
            h1.addWidget(b)
        v1.addLayout(h1)

        self.file_list = FileList()
        self.file_list.setObjectName("chips")
        self.file_list.setDefaultDropAction(Qt.MoveAction)
        self.file_list.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.file_list.setViewMode(QListWidget.ListMode)
        self.file_list.setFlow(QListWidget.TopToBottom)
        self.file_list.setWrapping(False)
        self.file_list.setSpacing(0)
        self.file_list.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.file_list.setMinimumHeight(48)
        self.chip_delegate = TaskChipDelegate(self.file_list)
        self.file_list.setItemDelegate(self.chip_delegate)
        self.file_list.deleteRequested.connect(self._delete_selected)
        self.file_list.filesDropped.connect(self._add_paths)
        self.file_list.model().rowsMoved.connect(self._on_rows_moved)
        v1.addWidget(self.file_list, 1)

        self.drop_hint = QLabel("拖文件或文件夹进来；一行一个任务，Ctrl 多选后点「删除选中」，Ctrl+A 全选")
        self.drop_hint.setObjectName("muted")
        v1.addWidget(self.drop_hint)
        card1.setMinimumHeight(110)

        # ============ 区域② 确认内容 + 实时状态（合并原②③）
        card2 = GlassCard()
        card2.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
        v2 = QVBoxLayout(card2)
        v2.setContentsMargins(14, 10, 14, 10)
        v2.setSpacing(8)

        h2 = QHBoxLayout()
        h2.setSpacing(8)
        lab2 = QLabel("② 确认要打印的内容 · 状态实时更新")
        lab2.setObjectName("section")
        h2.addWidget(lab2)
        self.stat_line = QLabel("已选 0 · 份数 0 · 页数 —")
        self.stat_line.setObjectName("chip")
        h2.addWidget(self.stat_line)
        h2.addStretch(1)
        for text, val in (("全选", True), ("全不选", False)):
            b3 = QPushButton(text)
            b3.setObjectName("ghost")
            b3.clicked.connect(lambda _=False, v=val: self._toggle_all(v))
            h2.addWidget(b3)
        self.retry_btn = QPushButton("重试失败项")
        self.retry_btn.setObjectName("ghost")
        self.retry_btn.setVisible(False)
        self.retry_btn.setToolTip("只把上次状态是「失败」的那几项重新发一遍")
        self.retry_btn.clicked.connect(self._retry_failed)
        h2.addWidget(self.retry_btn)
        self.stop_btn = QPushButton("中止")
        self.stop_btn.setObjectName("danger")
        self.stop_btn.setVisible(False)
        self.stop_btn.clicked.connect(self._stop_print)
        h2.addWidget(self.stop_btn)
        self.print_btn = QPushButton("开始打印")
        self.print_btn.setObjectName("primary")
        self.print_btn.setCursor(Qt.PointingHandCursor)
        self.print_btn.setMinimumWidth(126)
        self.print_btn.clicked.connect(self._start_print)
        h2.addWidget(self.print_btn)
        self.status_label = QLabel("就绪")
        self.status_label.setObjectName("muted")
        v2.addLayout(h2)

        self.table = QTableWidget(0, 9)
        self.table.setHorizontalHeaderLabels(["打印", "文件", "内容", "页数", "状态", "份数", "方向", "设置", "预览"])
        self.table.verticalHeader().setVisible(False)
        self.table.verticalHeader().setDefaultSectionSize(40)
        self.table.setSelectionMode(QAbstractItemView.NoSelection)
        self.table.setShowGrid(False)
        self.table.setIconSize(QSize(14, 14))
        hdr = self.table.horizontalHeader()
        for i in (0, 3, 4, 5, 6, 7, 8):
            hdr.setSectionResizeMode(i, QHeaderView.Fixed)
        hdr.setSectionResizeMode(1, QHeaderView.Interactive)
        hdr.setSectionResizeMode(2, QHeaderView.Stretch)
        hdr.setDefaultAlignment(Qt.AlignCenter)
        for c in (0, 3, 4, 5, 6, 7, 8):
            it = self.table.horizontalHeaderItem(c)
            if it is not None:
                it.setTextAlignment(Qt.AlignCenter)
        self.table.setColumnWidth(0, 48)
        self.table.setColumnWidth(1, 230)
        self.table.setColumnWidth(3, 56)
        self.table.setColumnWidth(4, 150)
        self.table.setColumnWidth(5, 112)
        self.table.setColumnWidth(6, 112)
        self.table.setColumnWidth(7, 136)
        self.table.setColumnWidth(8, 64)
        self.table.itemChanged.connect(self._on_item_changed)
        v2.addWidget(self.table, 1)

        # 日志（默认收起）
        self.log_toggle = QPushButton("显示日志 ▾")
        self.log_toggle.setObjectName("ghost")
        self.log_toggle.setCheckable(True)
        self.log_toggle.clicked.connect(self._toggle_log)
        foot = QHBoxLayout()
        foot.setSpacing(8)
        foot.addWidget(self.status_label, 0, Qt.AlignLeft | Qt.AlignVCenter)
        foot.addStretch(1)
        self.foot_about = QPushButton("关于")
        self.foot_about.setObjectName("ghost")
        self.foot_about.clicked.connect(self._show_about)
        foot.addWidget(self.foot_about, 0, Qt.AlignRight)
        self.foot_log = QPushButton("打印记录")
        self.foot_log.setObjectName("ghost")
        self.foot_log.setToolTip("打开打印记录 CSV（在资源管理器中定位）")
        self.foot_log.clicked.connect(self._open_records)
        foot.addWidget(self.foot_log, 0, Qt.AlignRight)
        foot.addWidget(self.log_toggle, 0, Qt.AlignRight)
        v2.addLayout(foot)
        self.log = QTextEdit()
        self.log.setObjectName("log")
        self.log.setReadOnly(True)
        self.log.setMaximumHeight(78)
        self.log.setVisible(False)
        v2.addWidget(self.log)

        # ①② 可上下自由拖拽高度
        split = QSplitter(Qt.Vertical)
        split.setObjectName("mainSplit")
        split.setChildrenCollapsible(False)
        split.addWidget(card1)
        split.addWidget(card2)
        split.setStretchFactor(0, 0)
        split.setStretchFactor(1, 1)
        split.setSizes([150, 640])
        split.splitterMoved.connect(lambda *_: setattr(self, "split_manual", True))
        self.main_split = split
        outer.addWidget(split, 1)

        # 右下角缩放把手
        bottom = QHBoxLayout()
        bottom.setContentsMargins(0, 0, 0, 0)
        bottom.addStretch(1)
        grip = QSizeGrip(self.shell)
        grip.setFixedSize(14, 14)
        bottom.addWidget(grip, 0, Qt.AlignBottom | Qt.AlignRight)
        outer.addLayout(bottom)

    def _card(self, deep=False):
        return GlassCard(deep)

    def _muted(self, text):
        lab = QLabel(text)
        lab.setObjectName("muted")
        return lab

    def closeEvent(self, event):
        """关窗前把后台线程收干净，避免退出时崩"""
        try:
            self._save_prefs()
        except Exception:
            pass
        try:
            if self.print_worker is not None and self.print_worker.isRunning():
                self.print_worker.stop_flag.set()
                self.print_worker.wait(3000)
            if self.inspect_worker is not None and self.inspect_worker.isRunning():
                self.inspect_worker.wait(3000)
        except Exception:  # noqa: BLE001
            pass
        super().closeEvent(event)

    def _toggle_log(self):
        on = self.log_toggle.isChecked()
        self.log.setVisible(on)
        self.log_toggle.setText("隐藏日志 ▴" if on else "显示日志 ▾")

    def _make_logo(self):
        pm = QPixmap(40, 40)
        pm.fill(Qt.transparent)
        p = QPainter(pm)
        p.setRenderHint(QPainter.Antialiasing)
        grad = QLinearGradient(0, 0, 40, 40)
        grad.setColorAt(0, QColor("#f7a8c4"))
        grad.setColorAt(0.55, QColor("#b79df0"))
        grad.setColorAt(1, QColor("#8fc7f2"))
        p.setBrush(QBrush(grad))
        p.setPen(Qt.NoPen)
        p.drawRoundedRect(0, 0, 40, 40, 13, 13)
        p.setPen(QColor("white"))
        f = QFont("Microsoft YaHei UI")
        f.setPointSize(17)
        f.setBold(True)
        p.setFont(f)
        p.drawText(pm.rect(), Qt.AlignCenter, "印")
        p.end()
        return pm

    # ---------- 打印机 / WPS
    def _load_printers(self):
        printers = wps_print.list_printers()
        self.printers = printers
        self.printer_combo.blockSignals(True)
        self.printer_combo.clear()
        for p in printers:
            label = p["name"]
            if p["virtual"]:
                label += "  · 虚拟"
            if p["status_text"] and p["status_text"] != "就绪":
                label += "  · " + p["status_text"]
            self.printer_combo.addItem(label, p["name"])
            if p["is_default"]:
                self.printer_combo.setCurrentIndex(self.printer_combo.count() - 1)
        self.printer_combo.blockSignals(False)
        self._on_printer_change()

    def _on_printer_change(self):
        name = self.printer_combo.currentData()
        p = next((x for x in getattr(self, "printers", []) if x["name"] == name), None)
        if not p:
            self.printer_state.setText("未选择打印机")
            return
        if p["virtual"]:
            self.printer_state.setText("虚拟打印机：会弹「另存为」，不适合批量")
        else:
            self.printer_state.setText("端口 %s · 状态 %s" % (p["port"] or "?", p["status_text"]))
        self._poll_queue()

    def _load_wps_badge(self):
        info = None
        try:
            import win32api
            info = _wps_version_info(win32api)
        except Exception:
            info = None
        if info:
            self.wps_badge.setText("本机 WPS %s" % info)
        else:
            self.wps_badge.setText("未检测到 WPS")

    # ---------- 拖拽导入
    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
            return
        super().dragEnterEvent(event)

    def dragMoveEvent(self, event):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
            return
        super().dragMoveEvent(event)

    def dropEvent(self, event):
        if event.mimeData().hasUrls():
            paths = [u.toLocalFile() for u in event.mimeData().urls() if u.isLocalFile()]
            if paths:
                self._add_paths(paths)
            event.acceptProposedAction()
            return
        super().dropEvent(event)

    # ---------- 导入
    def _collect_files(self, paths, depth=0):
        """把文件夹展开成支持的文件清单（最多 3 层）"""
        out = []
        for p in paths:
            if os.path.isdir(p):
                if depth >= 3:
                    continue
                try:
                    names = sorted(os.listdir(p))
                except Exception:
                    continue
                out.extend(self._collect_files([os.path.join(p, n) for n in names], depth + 1))
            elif wps_print.file_kind(p):
                out.append(p)
        return out

    def _add_files(self):
        paths, _ = QFileDialog.getOpenFileNames(
            self, "选择要打印的文件", "",
            "支持的文件 (*.xlsx *.xls *.xlsm *.xlsb *.doc *.docx *.docm *.rtf *.wps *.pdf);;"
            "Excel 表格 (*.xlsx *.xls *.xlsm *.xlsb);;"
            "Word 文档 (*.doc *.docx *.docm *.rtf *.wps);;"
            "PDF (*.pdf);;所有文件 (*.*)")
        self._add_paths(paths)

    def _add_folder(self):
        d = QFileDialog.getExistingDirectory(self, "选择文件夹（会导入里面的表格/文档/PDF）")
        if d:
            self._add_paths([d])

    def _add_paths(self, paths):
        candidates = self._collect_files(paths)
        new_ids = []
        skipped = 0
        for p in candidates:
            p = os.path.abspath(p)
            if not os.path.exists(p):
                continue
            kind = wps_print.file_kind(p)
            if not kind:
                skipped += 1
                continue
            if any(os.path.normcase(f["path"]) == os.path.normcase(p) for f in self.files):
                skipped += 1
                continue
            self.seq += 1
            rec = {"id": "f%d" % self.seq, "name": os.path.basename(p), "path": p,
                   "kind": kind, "sheets": [], "inspected": False, "error": None,
                   "blank_pages": [], "page_copies": {}}
            self.files.append(rec)
            new_ids.append(rec["id"])
        self._refresh_file_list()
        if paths and not candidates:
            self.status_label.setText("这些文件不支持，只支持 Excel / Word / PDF")
        elif skipped and not new_ids:
            self.status_label.setText("没有新文件（重复或不支持的类型）")
        if new_ids:
            self._inspect(new_ids)

    def _delete_selected(self):
        """删除任务栏里选中的任务（支持 Ctrl 多选 / Ctrl+A 全选）"""
        ids = [it.data(Qt.UserRole) for it in self.file_list.selectedItems()]
        if not ids:
            self.status_label.setText("先在任务栏里选中要删的任务：Ctrl 点选多个，Ctrl+A 全选")
            return
        names = [f["name"] for f in self.files if f["id"] in ids]
        self.files = [f for f in self.files if f["id"] not in ids]
        for i in ids:
            self.settings.pop(i, None)
        self._inspect_queue = [q for q in self._inspect_queue if q[0] not in ids]
        self._refresh_file_list()
        self._rebuild_table()
        self._update_summary()
        self.status_label.setText("已删除 %d 个任务：%s" % (
            len(names), "、".join(names[:3]) + ("…" if len(names) > 3 else "")))

    def _clear_files(self):
        self._inspect_queue = []
        self.files = []
        self.settings = {}
        self.row_map = {}
        self.table.setRowCount(0)
        self._refresh_file_list()
        self._update_summary()

    # ---------- 读工作表
    def _inspect(self, ids):
        for fid in ids:
            rec = next((f for f in self.files if f["id"] == fid), None)
            if rec is None:
                continue
            self._inspect_queue.append((fid, rec["path"], rec["kind"]))
        self.status_label.setText("正在读取文件内容…%d 个待读" % len(self._inspect_queue))
        self.print_btn.setEnabled(False)
        self._pump_inspect()

    def _pump_inspect(self):
        """同一时刻只跑一个读取线程，一批最多 12 个文件，读完自动接下一批。
        这样连着拖好几次、或者一次拖几十个文件时，不会出现「线程还没结束就被替换」的闪退。"""
        running = getattr(self, "inspect_worker", None)
        if running is not None and running.isRunning():
            return
        if not self._inspect_queue:
            self.status_label.setText("就绪")
            self.print_btn.setEnabled(True)
            return
        batch = self._inspect_queue[:12]
        del self._inspect_queue[:12]
        self.inspect_worker = InspectWorker(batch)
        self.inspect_worker.fileReady.connect(self._on_file_inspected)
        self.inspect_worker.error.connect(lambda msg: self._append_log("读取失败：%s" % msg))
        self.inspect_worker.finishedAll.connect(self._on_inspect_finished)
        self.inspect_worker.start()

    def _on_file_inspected(self, payload):
        rec = next((f for f in self.files if f["id"] == payload["id"]), None)
        if not rec:
            return
        data = payload["data"]
        rec["sheets"] = data["sheets"]
        rec["error"] = data.get("error")
        rec["chart_sheets"] = data.get("chart_sheets", 0)
        rec["blank_pages"] = data.get("blank_pages") or []
        rec["inspected"] = True
        self._refresh_file_list()
        self._schedule_rebuild()

    def _schedule_rebuild(self):
        """把「重建表格」合并成一次：一次拖几十个文件时不会每读一个文件就重造整张表"""
        if getattr(self, "_rebuild_timer", None) is None:
            self._rebuild_timer = QTimer(self)
            self._rebuild_timer.setSingleShot(True)
            self._rebuild_timer.timeout.connect(self._flush_rebuild)
        self._rebuild_timer.start(250)

    def _flush_rebuild(self):
        self._rebuild_table()
        self._refresh_file_list()
        self._update_summary()

    def _on_inspect_finished(self):
        self._flush_rebuild()
        if getattr(self, "_inspect_queue", None):
            self.status_label.setText("正在读取文件内容…还剩 %d 个" % len(self._inspect_queue))
            self._pump_inspect()
            return
        self.status_label.setText("就绪")
        self.print_btn.setEnabled(True)

    # ---------- 文件列表
    def _refresh_file_list(self):
        self.file_list.blockSignals(True)
        self.file_list.clear()
        for idx, f in enumerate(self.files, 1):
            chosen = sum(1 for s in f["sheets"]
                         if self.settings.get(f["id"], {}).get(s["name"], {}).get("print"))
            if not f["inspected"]:
                meta = "读取中…"
            elif f["error"]:
                meta = "读取失败"
            elif f.get("kind") == "excel":
                meta = "%d表 · 已选%d" % (len(f["sheets"]), chosen)
            elif f.get("kind") == "word":
                meta = "Word · 已选%d" % chosen
            else:
                meta = "PDF · 已选%d" % chosen
            text = "%d. %s  ·  %s" % (idx, f["name"], meta)
            item = QListWidgetItem(text)
            item.setData(Qt.UserRole, f["id"])
            item.setToolTip("%s\n%s" % (f["path"], meta))
            self.file_list.addItem(item)
        self.file_list.blockSignals(False)
        self.file_count_chip.setText("%d 个任务" % len(self.files))
        self._fit_file_area()

    def _fit_file_area(self):
        """任务多了就把上面这块自动撑高；用户自己拖过之后就不再自动改"""
        if not hasattr(self, "main_split") or self.split_manual:
            return
        need = min(96 + len(self.files) * TaskChipDelegate.ROW_H, 420)
        sizes = self.main_split.sizes()
        if len(sizes) == 2 and sizes[0] < need:
            total = max(sum(sizes), 700)
            self.main_split.setSizes([need, max(150, total - need)])

    def _on_rows_moved(self, *_args):
        order = []
        for i in range(self.file_list.count()):
            fid = self.file_list.item(i).data(Qt.UserRole)
            order.append(fid)
        by_id = {f["id"]: f for f in self.files}
        self.files = [by_id[i] for i in order if i in by_id] + \
                     [f for f in self.files if f["id"] not in order]
        self._refresh_file_list()
        self._rebuild_table()

    # ---------- 工作表表
    DUPLEX_LABEL = {"long": "双面·长边", "short": "双面·短边", "simplex": "单面"}
    ORIENT_LABEL = {"keep": "原样", "landscape": "横向", "portrait": "纵向", "fitwidth": "适应一页宽"}

    def _settings_label(self, f, st):
        parts = []
        per = f.get("page_copies") or {}
        kind = f.get("kind")
        if per and kind in ("word", "pdf"):
            zeros = [k for k, v in per.items() if int(v) == 0]
            if zeros:
                parts.append("跳过%d页" % len(zeros))
            pos = {k: v for k, v in per.items() if int(v) > 0}
            if len(pos) == 1:
                k0 = next(iter(pos))
                parts.append("第%d页×%d" % (k0, int(pos[k0])))
            elif len(pos) > 1:
                parts.append("%d页单独" % len(pos))
        dup = st.get("duplex", "default")
        if dup in self.DUPLEX_LABEL:
            parts.append(self.DUPLEX_LABEL[dup])
        try:
            nup = int(st.get("nup") or 1)
        except Exception:
            nup = 1
        if nup > 1:
            parts.append("%d合1" % nup)
        if not parts:
            return "打印设置"
        label = " ".join(parts)
        fnt = QFont("Microsoft YaHei UI")
        fnt.setPixelSize(12)
        if QFontMetrics(fnt).horizontalAdvance(label) > 118:
            return "已自定义"
        return label

    def _rebuild_table(self):
        rows = []
        for f in self.files:
            if not f["inspected"] or f["error"]:
                continue
            saved = self._pref_entry(f["path"])
            if f.get("kind") in ("word", "pdf") and f["sheets"] and not f.get("_pref_done"):
                f["_pref_done"] = True
                if not f.get("page_copies") and saved.get("page_copies"):
                    total = int(f["sheets"][0].get("pages") or 0)
                    pc = {}
                    for k, v in saved["page_copies"].items():
                        try:
                            kk = int(k)
                        except Exception:
                            continue
                        if 1 <= kk <= total:
                            pc[kk] = max(0, int(v))
                    if pc:
                        f["page_copies"] = pc
            for s in f["sheets"]:
                default_on = (s.get("visible") not in ("隐藏", "深度隐藏")
                              and not s.get("blank"))
                smap = self.settings.setdefault(f["id"], {})
                if s["name"] not in smap:
                    st = {"print": default_on, "copies": 1, "orient": "keep",
                          "duplex": "default", "nup": 1}
                    prev = (saved.get("sheets") or {}).get(s["name"])
                    if isinstance(prev, dict):
                        try:
                            st["copies"] = max(1, int(prev.get("copies", 1)))
                        except Exception:
                            pass
                        if prev.get("orient") in self.ORIENT_LABEL:
                            st["orient"] = prev["orient"]
                        if prev.get("duplex") in ("default", "simplex", "long", "short"):
                            st["duplex"] = prev["duplex"]
                        try:
                            nv = int(prev.get("nup", 1))
                            if nv in (1, 2, 4):
                                st["nup"] = nv
                        except Exception:
                            pass
                    smap[s["name"]] = st
                st = smap[s["name"]]
                rows.append((f, s, st))
        self.table.blockSignals(True)
        self.table.setRowCount(len(rows))
        self.row_map = {}
        self.status_rows = {}
        for i, (f, s, st) in enumerate(rows):
            key = (f["id"], s["name"])
            self.row_map[i] = key
            self.status_rows[key] = i
            chk = QTableWidgetItem()
            chk.setFlags(Qt.ItemIsUserCheckable | Qt.ItemIsEnabled)
            chk.setCheckState(Qt.Checked if st["print"] else Qt.Unchecked)
            self.table.setItem(i, 0, chk)
            name_item = QTableWidgetItem(f["name"])
            name_item.setToolTip(f["path"])
            self.table.setItem(i, 1, name_item)
            content = s["name"]
            if s.get("blank"):
                content += "（空白，默认不打印）"
            if s.get("visible") in ("隐藏", "深度隐藏"):
                content += "（隐藏）"
            blanks = f.get("blank_pages") or []
            per = f.get("page_copies") or {}
            if blanks and f.get("kind") in ("word", "pdf"):
                content += "（跳过 %d 页空白）" % len(blanks)
            content_item = QTableWidgetItem(content)
            content_item.setToolTip(s.get("note") or "")
            self.table.setItem(i, 2, content_item)
            pages = s["pages"]
            pages_tip = ""
            if pages is not None and f.get("kind") in ("word", "pdf"):
                blankset = set(int(p) for p in blanks)
                if per:
                    base_c = int(st.get("copies", 1))
                    sent = sum(int(per.get(p, base_c))
                               for p in range(1, int(s["pages"]) + 1) if p not in blankset)
                    pages = "%d→%d" % (s["pages"], sent)
                    pages_tip = "共 %d 页，按分页份数实际送 %d 个页面" % (s["pages"], sent)
                elif blanks:
                    real = max(0, int(pages) - len(blankset))
                    pages = "%d→%d" % (pages, real)
            pages = "—" if pages is None else str(pages)
            pages_item = QTableWidgetItem(pages)
            pages_item.setTextAlignment(Qt.AlignCenter)
            if pages_tip:
                pages_item.setToolTip(pages_tip)
            self.table.setItem(i, 3, pages_item)
            self.table.setItem(i, 4, QTableWidgetItem(""))
            spin = GlassStepper(int(st["copies"]))
            spin.setFixedSize(104, 30)
            spin.valueChanged.connect(lambda v, r=i: self._set_cell(r, "copies", v))
            self.table.setCellWidget(i, 5, spin)
            combo = QComboBox()
            combo.setObjectName("cellCombo")
            for label, val in (("保持原样", "keep"), ("横向", "landscape"),
                               ("纵向", "portrait"), ("适应一页宽", "fitwidth")):
                combo.addItem(label, val)
            idx = combo.findData(st["orient"])
            combo.setCurrentIndex(max(0, idx))
            combo.setFixedSize(104, 30)
            combo.currentIndexChanged.connect(
                lambda _i, r=i, c=combo: self._set_cell(r, "orient", c.currentData()))
            self.table.setCellWidget(i, 6, combo)
            btn = QPushButton(self._settings_label(f, st))
            btn.setObjectName("cellBtn")
            btn.setCursor(Qt.PointingHandCursor)
            btn.setFixedSize(104, 30)
            btn.setToolTip("打印设置：逐页份数 / 双面 / 每张多页（Excel 工作表只支持双面与拼版）")
            btn.clicked.connect(lambda _=False, ff=f, ss=s: self._edit_page_copies(ff, ss))
            self.table.setCellWidget(i, 7, btn)
            pbtn = QPushButton("预览")
            pbtn.setObjectName("cellBtn")
            pbtn.setCursor(Qt.PointingHandCursor)
            pbtn.setFixedSize(56, 30)
            pbtn.setToolTip("打印前先看一眼这一项的内容")
            pbtn.clicked.connect(lambda _=False, idx=f["id"], ss=s["name"]: self._on_preview(idx, ss))
            self.table.setCellWidget(i, 8, pbtn)
            if key not in self.print_state:
                self.print_state[key] = ("待打印", "")
            self._paint_status(i, key)
        self.table.blockSignals(False)
        self._update_summary()

    # ---------- 实时打印状态
    STATE_STYLE = {
        "待打印": ("#8b87a3", QColor(255, 255, 255, 0)),
        "正在发送": ("#1f6fa8", QColor(150, 205, 246, 90)),
        "正在打印": ("#1f6fa8", QColor(150, 205, 246, 90)),
        "已发送": ("#1f7a5b", QColor(150, 240, 200, 90)),
        "已打印": ("#1f7a5b", QColor(150, 240, 200, 90)),
        "已送出": ("#9a6a16", QColor(255, 224, 168, 120)),
        "失败": ("#a8323b", QColor(255, 190, 200, 110)),
    }

    def _style_of(self, state):
        for k, v in self.STATE_STYLE.items():
            if state.startswith(k):
                return k, v[0], v[1]
        return state, "#8b87a3", QColor(0, 0, 0, 0)

    def _paint_status(self, row, key):
        state, note = self.print_state.get(key, ("待打印", ""))
        item = self.table.item(row, 4)
        if item is None:
            item = QTableWidgetItem("")
            self.table.setItem(row, 4, item)
        item.setText(state if not note else state)
        item.setTextAlignment(Qt.AlignCenter)
        style_key, color, bg = self._style_of(state)
        item.setForeground(QColor(color))
        item.setBackground(bg)
        item.setToolTip(note or state)
        font = item.font()
        font.setBold(style_key in ("正在发送", "正在打印", "已发送", "已打印"))
        item.setFont(font)

    def _set_status(self, key, state, note=""):
        self.print_state[key] = (state, note)
        row = self.status_rows.get(key)
        if row is not None:
            self._paint_status(row, key)

    def _on_item_changed(self, item):
        if item.column() != 0:
            return
        fid, sheet = self.row_map.get(item.row(), (None, None))
        if not fid:
            return
        self.settings[fid][sheet]["print"] = item.checkState() == Qt.Checked
        self._update_summary()
        self._refresh_file_list()

    def _set_cell(self, row, key, value):
        fid, sheet = self.row_map.get(row, (None, None))
        if not fid:
            return
        self.settings[fid][sheet][key] = value
        self._update_summary()
        self._save_prefs()

    def _apply_all(self, kind, value=None):
        """统一设置（界面上不再放这一排按钮，保留接口给自检/批量操作）"""
        for fid, sheets in self.settings.items():
            for name, st in sheets.items():
                if kind == "copies" and value is not None:
                    st["copies"] = max(1, int(value))
                elif kind == "orient" and value is not None:
                    st["orient"] = value
        self._rebuild_table()

    def _edit_page_copies(self, f, s):
        """打印设置窗口：逐页份数（仅 Word/PDF）+ 双面 + 每张页数"""
        kind = f.get("kind", "excel")
        total = int(s["pages"] or 0)
        allow_pages = kind in ("word", "pdf") and total > 0
        st = self.settings.get(f["id"], {}).get(s["name"], {})
        base = int(st.get("copies", 1))
        overrides = f.get("page_copies") or {}
        title = "打印设置 · %s" % f["name"]
        dlg = PageCopiesDialog(self, title,
                               range(1, total + 1) if allow_pages else [],
                               f.get("blank_pages") or [] if allow_pages else [],
                               base, overrides if allow_pages else {},
                               duplex=st.get("duplex", "default"),
                               nup=int(st.get("nup") or 1),
                               allow_pages=allow_pages)
        dlg.move(self.geometry().center() - dlg.rect().center())
        if dlg.exec() == QDialog.Accepted:
            st["duplex"] = dlg.duplex()
            st["nup"] = dlg.nup()
            if allow_pages:
                f["page_copies"] = dlg.result_pages()
            self._rebuild_table()
            self._refresh_file_list()
            self._update_summary()
            self._save_prefs()

    def _on_preview(self, fid, sheet_name):
        f = next((x for x in self.files if x["id"] == fid), None)
        if not f:
            return
        s = next((x for x in f["sheets"] if x["name"] == sheet_name), None)
        if not s:
            return
        st = self.settings.get(fid, {}).get(sheet_name, {})
        orient = st.get("orient", "keep")
        dlg = PreviewDialog(self, "%s · %s" % (f["name"], sheet_name),
                            f.get("kind", "excel"), f["path"],
                            sheet_name=sheet_name, orient=orient)
        dlg.move(self.geometry().center() - dlg.rect().center())
        self.preview_dlg = dlg
        dlg.exec()
        self.preview_dlg = None

    def _page_copies_of(self, f):
        return f.get("page_copies") or {}

    def _toggle_all(self, on):
        for fid, sheets in self.settings.items():
            for st in sheets.values():
                st["print"] = on
        self._rebuild_table()
        self._refresh_file_list()
        self._save_prefs()

    def _update_summary(self):
        sheets = copies = papers = 0
        for f in self.files:
            smap = self.settings.get(f["id"], {})
            kind = f.get("kind")
            per = f.get("page_copies") or {}
            blanks = set(int(p) for p in (f.get("blank_pages") or ()))
            for s in f["sheets"]:
                st = smap.get(s["name"])
                if not st or not st["print"]:
                    continue
                sheets += 1
                base = max(1, int(st.get("copies", 1)))
                copies += base
                total_pages = int(s["pages"] or 0)
                if kind in ("word", "pdf") and total_pages > 0:
                    sent = 0
                    for p in range(1, total_pages + 1):
                        if p in blanks:
                            continue
                        sent += int(per.get(p, base))
                else:
                    sent = total_pages * base
                try:
                    nup = max(1, int(st.get("nup") or 1))
                except Exception:
                    nup = 1
                paper = (sent + nup - 1) // nup if sent else 0
                if st.get("duplex") in ("long", "short"):
                    paper = (paper + 1) // 2
                papers += paper
        self.stat_line.setText("已选 %d · 份数 %d · 页数 %s" % (
            sheets, copies, papers if papers else "—"))

    # ---------- 打印
    def _build_items(self, only_keys=None):
        items = []
        for f in self.files:
            smap = self.settings.get(f["id"], {})
            sheets = []
            for s in f["sheets"]:
                key = (f["id"], s["name"])
                if only_keys is not None and key not in only_keys:
                    continue
                st = smap.get(s["name"], {})
                if not st.get("print"):
                    continue
                sheets.append({"name": s["name"],
                               "copies": int(st["copies"]),
                               "orientation": st["orient"],
                               "duplex": st.get("duplex", "default"),
                               "nup": int(st.get("nup") or 1)})
            if not sheets:
                continue
            items.append({
                "path": f["path"],
                "kind": f.get("kind", "excel"),
                "fid": f["id"],
                "name": f.get("name", ""),
                "blank_pages": f.get("blank_pages") or [],
                "page_copies": f.get("page_copies") or {},
                "sheets": sheets,
            })
        return items

    def _start_print(self, only_keys=None):
        if not isinstance(only_keys, (set, frozenset, list, tuple)):
            only_keys = None
        if self.print_worker is not None and self.print_worker.isRunning():
            return
        printer = self.printer_combo.currentData()
        items = self._build_items(only_keys)
        if not printer:
            self.status_label.setText("请先选择打印机")
            return
        if not items:
            self.status_label.setText("还没有勾选任何要打印的内容")
            return
        total = sum(len(i["sheets"]) for i in items)
        # 建立「打印序号 -> 表格行」映射，让状态列实时变化
        self.print_seq_keys = {}
        self._print_meta = {}
        seq = 0
        for it in items:
            for sh in it["sheets"]:
                seq += 1
                key = (it.get("fid"), sh["name"])
                self.print_seq_keys[seq] = key
                ff = next((x for x in self.files if x["id"] == it.get("fid")), None)
                ss = next((x for x in (ff["sheets"] if ff else []) if x["name"] == sh["name"]), None)
                self._print_meta[key] = (it, sh, ss)
        for it in items:
            for sh in it["sheets"]:
                key = (it.get("fid"), sh["name"])
                self.print_state[key] = ("待打印", "")
                row = self.status_rows.get(key)
                if row is not None:
                    self._paint_status(row, key)
        self._failed_keys = set()
        self._rec = {}
        self._rec_order = []
        self.retry_btn.setVisible(False)
        self.log.clear()
        self.print_btn.setEnabled(False)
        self.stop_btn.setVisible(True)
        self._printed = 0
        self._total_print = total
        self.status_label.setText("正在发送 · 0/%d" % total)
        self.print_btn.setText("发送中…")
        self._append_log("开始打印，共 %d 项" % total)
        self._save_prefs()
        self.print_worker = PrintWorker(printer, items)
        self.print_worker.event.connect(self._on_print_event)
        self.print_worker.start()

    def _retry_failed(self):
        keys = set(self._failed_keys)
        if not keys:
            return
        for fid, name in keys:
            smap = self.settings.get(fid)
            if smap and name in smap:
                smap[name]["print"] = True
        self._rebuild_table()
        self._start_print(only_keys=keys)

    def _stop_print(self):
        if self.print_worker:
            self.print_worker.stop_flag.set()
            self.status_label.setText("正在中止…")

    def _on_print_event(self, ev):
        t = ev.get("type")
        if t == "printer":
            self._append_log("打印机：" + ev.get("message", ""))
        elif t == "file_begin":
            self._append_log("处理 %s（%d/%d）" % (ev["file"], ev["index"], ev["total"]))
        elif t == "sheet_begin":
            key = self.print_seq_keys.get(ev.get("seq"))
            if key:
                self._set_status(key, "正在发送", "%d 份 · 正在送往打印机" % ev.get("copies", 1))
                meta = (getattr(self, "_print_meta", {}) or {}).get(key)
                it, sh, ss = meta if meta else ({}, {}, None)
                self._rec[key] = {
                    "时间": time.strftime("%Y-%m-%d %H:%M:%S"),
                    "文件": ev.get("file") or it.get("name", ""),
                    "内容": ev.get("sheet", ""),
                    "份数": ev.get("copies", sh.get("copies", 1)),
                    "页数": self._sent_pages(it, sh, ss),
                    "方向": self.ORIENT_LABEL.get(sh.get("orientation", "keep"), sh.get("orientation", "")),
                    "双面": {"default": "打印机默认", "simplex": "单面", "long": "双面·长边", "short": "双面·短边"}.get(sh.get("duplex", "default"), sh.get("duplex", "")),
                    "拼版": ("%d合1" % sh.get("nup")) if int(sh.get("nup") or 1) > 1 else "1页/张",
                    "状态": "正在发送",
                    "说明": "",
                    "打印机": self.printer_combo.currentData() or "",
                }
                self._rec_order.append(key)
            self.status_label.setText("正在发送 · 第 %d/%d 项：%s %s" % (
                ev.get("seq", 0), getattr(self, "_total_print", 0),
                ev.get("file", ""), ev.get("sheet", "")))
        elif t == "sheet_tick":
            key = self.print_seq_keys.get(ev.get("seq"))
            if key:
                p, tot = ev.get("printed", 0), ev.get("pages", 0)
                text = "正在打印 %d/%d页" % (p, tot) if tot else "正在打印"
                self._set_status(key, text, "已出纸 %d / %d 页" % (p, tot))
            self.status_label.setText("正在发送 · 第 %d/%d 项：%s %s" % (
                ev.get("seq", 0), getattr(self, "_total_print", 0),
                ev.get("file", ""), ev.get("sheet", "")))
        elif t in ("sheet_ok", "sheet_error"):
            key = self.print_seq_keys.get(ev.get("seq"))
            if key:
                if t == "sheet_ok":
                    state = "已发送"
                    self._set_status(key, state, ev.get("note", ""))
                    self._printed = getattr(self, "_printed", 0) + 1
                    r = (getattr(self, "_rec", {}) or {}).get(key)
                    if r is not None:
                        r["状态"] = "已发送"
                        r["说明"] = ev.get("note", "")
                        r["页数"] = ev.get("pages", "")
                else:
                    self._set_status(key, "失败", ev.get("error", ""))
                    self._failed_keys.add(key)
                    r = (getattr(self, "_rec", {}) or {}).get(key)
                    if r is not None:
                        r["状态"] = "失败"
                        r["说明"] = ev.get("error", "")
            if t == "sheet_error":
                self._append_log("失败：" + ev.get("error", ""))
            else:
                self._append_log("%s %s · %s" % (ev.get("file", ""),
                                                key[1] if key else ev.get("seq", ""),
                                                ev.get("note", "")))
            self.status_label.setText("正在发送 · 已发送 %d/%d" % (
                getattr(self, "_printed", 0), getattr(self, "_total_print", 0)))
        elif t == "file_error":
            self._append_log("文件打不开：%s —— %s" % (ev.get("file", ""), ev.get("error", "")))
            for k in list(getattr(self, "print_seq_keys", {}).values()):
                if k[0] == ev.get("fid") or (ev.get("file") and self._rec.get(k, {}).get("文件") == ev.get("file")):
                    if self.print_state.get(k, ("", ""))[0] == "待打印":
                        self._set_status(k, "失败", ev.get("error", ""))
                        self._failed_keys.add(k)
                        r = self._rec.get(k)
                        if r is not None:
                            r["状态"] = "失败"
                            r["说明"] = ev.get("error", "")
        elif t == "fatal":
            self._append_log("中断：" + ev.get("error", ""))
        elif t == "done":
            self._append_log("全部执行完毕")
        elif t == "stopped":
            self._append_log("已手动中止")

        if t in ("done", "fatal", "stopped"):
            self.print_btn.setEnabled(True)
            self.print_btn.setText("开始打印")
            self.stop_btn.setVisible(False)
            ok = getattr(self, "_printed", 0)
            total = getattr(self, "_total_print", 0)
            if t == "done":
                self.status_label.setText("全部发送完毕 · 已发送 %d/%d" % (ok, total))
            elif t == "stopped":
                self.status_label.setText("已中止 · 已发送 %d/%d" % (ok, total))
            else:
                self.status_label.setText("已中断 · 已发送 %d/%d" % (ok, total))
            for k in getattr(self, "print_seq_keys", {}).values():
                r = (getattr(self, "_rec", {}) or {}).get(k)
                if r is not None and r.get("状态") == "正在发送":
                    r["状态"] = "未完成"
            self._flush_records()
            self._save_prefs()
            if self._failed_keys:
                self.retry_btn.setVisible(True)

    def _sent_pages(self, it, sh, ss):
        """送进打印机的页面张数（按跳过页 / 逐页份数折算）"""
        try:
            if not ss or ss.get("pages") is None:
                return ""
            total = int(ss["pages"])
            base = max(1, int(sh.get("copies", 1)))
            if it.get("kind") in ("word", "pdf"):
                blanks = set(int(x) for x in (it.get("blank_pages") or ()))
                per = it.get("page_copies") or {}
                n = 0
                for pg in range(1, total + 1):
                    if pg in blanks:
                        continue
                    n += int(per.get(pg, base))
                return n
            return total * base
        except Exception:
            return ""

    # ---------- 打印记录 CSV
    REC_COLS = ["时间", "文件", "内容", "份数", "页数", "方向", "双面", "拼版", "状态", "说明", "打印机"]

    def _flush_records(self):
        rec = getattr(self, "_rec", None)
        if not rec:
            return
        path = _records_path()
        new = not os.path.exists(path)
        try:
            os.makedirs(os.path.dirname(path), exist_ok=True)
            with open(path, "a", encoding="utf-8-sig" if new else "utf-8", newline="") as fh:
                w = csv.writer(fh)
                if new:
                    w.writerow(self.REC_COLS)
                for k in getattr(self, "_rec_order", []):
                    r = rec.get(k)
                    if r is not None:
                        w.writerow([r.get(c, "") for c in self.REC_COLS])
        except Exception:
            pass

    def _open_records(self):
        path = _records_path()
        if not os.path.exists(path):
            try:
                os.makedirs(os.path.dirname(path), exist_ok=True)
                with open(path, "w", encoding="utf-8-sig", newline="") as fh:
                    csv.writer(fh).writerow(self.REC_COLS)
            except Exception:
                pass
        try:
            os.startfile(path)
        except Exception:
            try:
                os.startfile(os.path.dirname(path))
            except Exception:
                pass

    # ---------- 排序 / 合并导出 / 关于
    def _sort_by_name(self):
        if not self.files:
            return
        self.files.sort(key=lambda f: _natural_key(f.get("name") or os.path.basename(f["path"])))
        self._refresh_file_list()
        self._rebuild_table()
        self.status_label.setText("已按文件名排序")

    def _merge_export_pdf(self):
        if self.merge_worker is not None and self.merge_worker.isRunning():
            self.status_label.setText("正在合并导出，请稍候…")
            return
        items = self._build_items()
        sources = []
        for it in items:
            for sh in it["sheets"]:
                sources.append({
                    "kind": it["kind"],
                    "path": it["path"],
                    "sheet": sh["name"],
                    "orient": sh.get("orientation", "keep"),
                    "name": "%s · %s" % (it.get("name") or os.path.basename(it["path"]), sh["name"]),
                })
        if not sources:
            self.status_label.setText("还没有勾选任何要合并的内容")
            return
        out, _ = QFileDialog.getSaveFileName(self, "合并导出为 PDF", "合并导出.pdf", "PDF 文件 (*.pdf)")
        if not out:
            return
        if not out.lower().endswith(".pdf"):
            out += ".pdf"
        self.status_label.setText("正在合并导出 %d 项…" % len(sources))
        self.foot_log.setEnabled(False)
        self.merge_worker = MergeWorker(sources, out)
        self.merge_worker.progress.connect(lambda msg: self.status_label.setText(msg))
        self.merge_worker.done.connect(lambda pth, total: self._on_merge_done(pth, total))
        self.merge_worker.failed.connect(lambda msg: self._on_merge_failed(msg))
        self.merge_worker.start()

    def _on_merge_done(self, path, total):
        self.foot_log.setEnabled(True)
        self.status_label.setText("合并导出完成：共 %d 页 → %s" % (total, path))
        self._append_log("合并导出 PDF：%s（%d 页）" % (path, total))
        try:
            os.startfile(os.path.dirname(path))
        except Exception:
            pass

    def _on_merge_failed(self, msg):
        self.foot_log.setEnabled(True)
        self.status_label.setText("合并导出失败：%s" % msg)
        self._append_log("合并导出失败：%s" % msg)

    def _show_about(self):
        dlg = AboutDialog(self)
        dlg.move(self.geometry().center() - dlg.rect().center())
        dlg.exec()

    def _append_log(self, msg):
        self.log.append("[%s] %s" % (time.strftime("%H:%M:%S"), msg))


def _wps_version_info(win32api):
    roots = [
        os.path.join(os.environ.get("LOCALAPPDATA", ""), "Kingsoft", "WPS Office"),
        r"C:\Program Files\Kingsoft\WPS Office",
        r"C:\Program Files (x86)\Kingsoft\WPS Office",
    ]
    found = []
    for root in roots:
        if not os.path.isdir(root):
            continue
        for d in os.listdir(root):
            exe = os.path.join(root, d, "office6", "et.exe")
            if os.path.exists(exe):
                found.append((d, exe))
    if not found:
        return None
    found.sort(key=lambda x: [int(n) if n.isdigit() else 0
                              for n in __import__("re").findall(r"\d+", x[0])])
    try:
        return found[-1][0]
    except Exception:
        return None


def _selftest(argv):
    """无界面自检：python 批量打印.exe --selftest 文件1 文件2 --printer 打印机名"""
    import tempfile
    out_path = os.path.join(tempfile.gettempdir(), "batchprint_selftest.txt")
    files = [a for a in argv if a.lower().endswith(SUPPORTED_EXT)]
    printer = ""
    if "--printer" in argv:
        i = argv.index("--printer")
        if i + 1 < len(argv):
            printer = argv[i + 1]
    copies = 1
    if "--copies" in argv:
        i = argv.index("--copies")
        if i + 1 < len(argv):
            try:
                copies = max(1, int(argv[i + 1]))
            except Exception:  # noqa: BLE001
                copies = 1
    buf = []

    def flush():
        with open(out_path, "w", encoding="utf-8") as fh:
            fh.write("\n".join(str(x) for x in buf))

    app = QApplication(sys.argv[:1])
    app.setStyleSheet(QSS)
    w = MainWindow()
    w.show()

    def add():
        w._add_paths(files)
        buf.append("add: %d files" % len(files))
        flush()

    def do_print():
        buf.append("files=%d rows=%d summary=%s" % (
            len(w.files), w.table.rowCount(), w.stat_line.text()))
        for f in w.files:
            buf.append("F %s inspected=%s sheets=%d err=%s" % (
                f["name"], f["inspected"], len(f["sheets"]), f["error"]))
        if copies > 1:
            w._apply_all("copies", copies)
            buf.append("copies applied=%s (summary %s)" % (copies, w.stat_line.text()))
        if printer:
            idx = w.printer_combo.findData(printer)
            if idx >= 0:
                w.printer_combo.setCurrentIndex(idx)
            w._start_print()
            buf.append("print started with " + printer)
        else:
            buf.append("no printer, skip print")
        flush()

    def finish():
        states = {}
        for r in range(w.table.rowCount()):
            it = w.table.item(r, 4)
            s = it.text() if it else ""
            states[s] = states.get(s, 0) + 1
        buf.append("rows=%d states=%s status=%s" % (
            w.table.rowCount(), states, w.status_label.text()))
        buf.append("log=" + w.log.toPlainText().replace("\n", " || "))
        flush()
        w.close()
        app.quit()

    QTimer.singleShot(200, add)
    QTimer.singleShot(12000, do_print)
    QTimer.singleShot(34000, finish)
    app.exec()
    return out_path


def main():
    if "--selftest" in sys.argv:
        path = _selftest([a for a in sys.argv[1:] if a != "--selftest"])
        print("selftest result:", path)
        return
    app = QApplication(sys.argv)
    app.setStyleSheet(QSS)
    w = MainWindow()
    w.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
