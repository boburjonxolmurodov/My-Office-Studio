import ast
import atexit
import csv
import io
import operator
import os
import pathlib
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import uuid

import pymupdf
import openpyxl
from openpyxl.styles import Font as XLFont, PatternFill as XLFill, Alignment as XLAlign
from openpyxl.utils import get_column_letter, column_index_from_string

from docx import Document as DocxDocument
from docx.shared import Pt as DocxPt, RGBColor as DocxRGB, Inches as DocxInches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.text.paragraph import Paragraph as DocxParagraph
from docx.table import Table as DocxTable

from pptx import Presentation
from pptx.util import Pt as PptxPt, Emu, Inches as PptxInches
from pptx.dml.color import RGBColor as PptxRGB
from pptx.enum.shapes import MSO_SHAPE_TYPE, MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.enum.dml import MSO_FILL

from PyQt6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QListWidget, QListWidgetItem, QLabel, QScrollArea, QTabWidget,
    QToolButton, QFileDialog, QMessageBox, QInputDialog, QLineEdit,
    QDoubleSpinBox, QSpinBox, QColorDialog, QPushButton, QFrame,
    QSlider, QStackedWidget, QGridLayout, QTextEdit, QFontComboBox,
    QTableWidget, QTableWidgetItem, QHeaderView, QDialog, QDialogButtonBox,
    QMenu, QComboBox, QTabBar
)
from PyQt6.QtGui import (
    QPixmap, QImage, QPainter, QPen, QColor, QIcon, QBrush, QFont,
    QPainterPath, QKeySequence, QShortcut, QPolygon, QLinearGradient,
    QTextCharFormat, QTextBlockFormat, QTextListFormat, QTextTableFormat,
    QTextImageFormat, QTextCursor, QTextTable, QPdfWriter, QPageSize,
    QPageLayout, QTextDocument
)
from PyQt6.QtCore import (
    Qt, QSize, QRect, QRectF, QPoint, QPointF, QEvent,
    QMarginsF, QSizeF, QThread, QTimer, pyqtSignal
)
from PyQt6.QtCore import (
    Qt, QSize, QRect, QRectF, QPoint, QPointF, QEvent,
    QMarginsF, QSizeF, QThread, QTimer, QUrl, pyqtSignal
)

# =========================================================
# 1. LIBREOFFICE HD DVIJOGI VA UMUMIY YORDAMCHILAR
# =========================================================

SUPPORTED_PDF_EXTS = {".pdf", ".xps", ".epub", ".cbz", ".fb2", ".svg"}
SUPPORTED_IMG_EXTS = {".png", ".jpg", ".jpeg", ".bmp", ".webp", ".tif", ".tiff"}
SUPPORTED_PPTX_EXTS = {".pptx"}
SUPPORTED_DOCX_EXTS = {".docx", ".txt", ".md", ".html", ".htm", ".json", ".xml", ".py", ".log", ".ini"}
SUPPORTED_XLSX_EXTS = {".xlsx", ".xlsm", ".csv"}

LEGACY_CONVERT_MAP = {
    ".ppt": "pptx",
    ".odp": "pptx",
    ".pps": "pptx",
    ".ppsx": "pptx",
    ".doc": "docx",
    ".odt": "docx",
    ".rtf": "docx",
    ".xls": "xlsx",
    ".ods": "xlsx",
}

ALL_OPEN_FILTER = (
    "Barcha Office va PDF fayllar ("
    "*.pdf *.pptx *.ppt *.odp *.docx *.doc *.odt *.rtf *.xlsx *.xlsm *.xls *.ods *.csv "
    "*.txt *.md *.html *.htm *.xps *.epub *.cbz *.png *.jpg *.jpeg *.bmp *.webp);;"
    "PowerPoint Taqdimot (*.pptx *.ppt *.odp);;"
    "Word va Matn (*.docx *.doc *.odt *.rtf *.txt *.md *.html);;"
    "Excel Jadval (*.xlsx *.xlsm *.xls *.ods *.csv);;"
    "PDF va Rasmlar (*.pdf *.xps *.epub *.cbz *.png *.jpg *.jpeg *.bmp *.webp);;"
    "Barcha fayllar (*.*)"
)

APP_TEMP_ROOT = tempfile.mkdtemp(prefix="myoffice_studio_")
LO_PROFILE_DIR = os.path.join(APP_TEMP_ROOT, "lo_profile")
os.makedirs(LO_PROFILE_DIR, exist_ok=True)
atexit.register(lambda: shutil.rmtree(APP_TEMP_ROOT, ignore_errors=True))

LO_LOCK = threading.Lock()


def find_libreoffice() -> str | None:
    """Windows va Linux tizimlarida LibreOffice (soffice) manzilini topadi."""
    candidates = [
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        shutil.which("soffice"),
        shutil.which("libreoffice"),
    ]
    for path in candidates:
        if path and os.path.isfile(path):
            return path
    return None


def libreoffice_convert(input_path: str, target_ext: str, out_dir: str, timeout: int = 60) -> str | None:
    """LibreOffice orqali faylni orqa fonda (qora oynasiz) kerakli formatga o'giradi."""
    soffice = find_libreoffice()
    if not soffice:
        return None

    profile_uri = pathlib.Path(LO_PROFILE_DIR).as_uri()
    cmd = [
        soffice,
        "--headless",
        "--nologo",
        "--nodefault",
        "--nofirststartwizard",
        f"-env:UserInstallation={profile_uri}",
        "--convert-to", target_ext,
        "--outdir", out_dir,
        input_path,
    ]
    flags = subprocess.CREATE_NO_WINDOW if sys.platform == "win32" else 0

    with LO_LOCK:
        try:
            proc = subprocess.run(
                cmd,
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                creationflags=flags,
                timeout=timeout,
            )
            if proc.returncode != 0:
                return None
        except Exception:
            return None

    stem = os.path.splitext(os.path.basename(input_path))[0]
    expected = os.path.join(out_dir, f"{stem}.{target_ext}")
    if os.path.isfile(expected):
        return expected

    for fn in os.listdir(out_dir):
        if fn.lower().endswith("." + target_ext.lower()):
            return os.path.join(out_dir, fn)
    return None


class PPTXRenderWorker(QThread):
    """PowerPoint faylini UI ni qotirmasdan orqa fonda LibreOffice orqali HD PDF ga aylantiradi."""
    rendered = pyqtSignal(int, bytes)
    failed = pyqtSignal(int, str)

    def __init__(self, req_id: int, pptx_bytes: bytes):
        super().__init__()
        self.req_id = req_id
        self.pptx_bytes = pptx_bytes

    def run(self):
        work_dir = tempfile.mkdtemp(prefix="pptx_hd_", dir=APP_TEMP_ROOT)
        try:
            in_path = os.path.join(work_dir, "slide_src.pptx")
            with open(in_path, "wb") as f:
                f.write(self.pptx_bytes)

            pdf_path = libreoffice_convert(in_path, "pdf", work_dir, timeout=45)
            if pdf_path and os.path.isfile(pdf_path):
                with open(pdf_path, "rb") as f:
                    self.rendered.emit(self.req_id, f.read())
            else:
                self.failed.emit(self.req_id, "LibreOffice konvertatsiyasi ishlamadi.")
        except Exception as e:
            self.failed.emit(self.req_id, str(e))
        finally:
            shutil.rmtree(work_dir, ignore_errors=True)


def get_system_fonts():
    reg_candidates = [
        r"C:\Windows\Fonts\arial.ttf",
        r"C:\Windows\Fonts\calibri.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
    ]
    bold_candidates = [
        r"C:\Windows\Fonts\arialbd.ttf",
        r"C:\Windows\Fonts\calibrib.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
    ]
    reg = next((p for p in reg_candidates if os.path.exists(p)), None)
    bold = next((p for p in bold_candidates if os.path.exists(p)), reg)
    return reg, bold


FONT_REGULAR, FONT_BOLD = get_system_fonts()


def build_app_icon() -> QIcon:
    from PyQt6.QtGui import QRadialGradient
    size = 128
    pm = QPixmap(size, size)
    pm.fill(Qt.GlobalColor.transparent)
    p = QPainter(pm)
    p.setRenderHint(QPainter.RenderHint.Antialiasing)

    m = size * 0.055
    rect = QRectF(m, m, size - 2 * m, size - 2 * m)
    radius = size * 0.23

    bg = QLinearGradient(rect.topLeft(), rect.bottomRight())
    bg.setColorAt(0.0, QColor("#FF5848"))
    bg.setColorAt(0.55, QColor("#E23A2E"))
    bg.setColorAt(1.0, QColor("#B91C22"))
    p.setPen(Qt.PenStyle.NoPen)
    p.setBrush(bg)
    p.drawRoundedRect(rect, radius, radius)

    glow = QRadialGradient(QPointF(size * 0.28, size * 0.18), size * 0.65)
    glow.setColorAt(0.0, QColor(255, 255, 255, 65))
    glow.setColorAt(1.0, QColor(255, 255, 255, 0))
    p.setBrush(glow)
    p.drawRoundedRect(rect, radius, radius)

    sw = size * 0.105
    x_l, x_c, x_r = size * 0.245, size * 0.500, size * 0.755
    y_t, y_v, y_b = size * 0.245, size * 0.495, size * 0.625

    p.setPen(QPen(QColor("#FFD8D4"), sw, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap, Qt.PenJoinStyle.RoundJoin))
    legs = QPainterPath()
    legs.moveTo(x_l, y_b); legs.lineTo(x_l, y_t)
    legs.moveTo(x_r, y_t); legs.lineTo(x_r, y_b)
    p.drawPath(legs)

    p.setPen(QPen(QColor("#FFFFFF"), sw, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap, Qt.PenJoinStyle.RoundJoin))
    v_part = QPainterPath()
    v_part.moveTo(x_l, y_t); v_part.lineTo(x_c, y_v); v_part.lineTo(x_r, y_t)
    p.drawPath(v_part)

    tray_w, tray_h = size * 0.58, size * 0.125
    tray_x, tray_y = (size - tray_w) / 2, size * 0.745
    p.setPen(Qt.PenStyle.NoPen)
    p.setBrush(QColor(0, 0, 0, 52))
    p.drawRoundedRect(QRectF(tray_x, tray_y, tray_w, tray_h), tray_h / 2, tray_h / 2)

    colors = ["#38BDF8", "#FBBF24", "#4ADE80", "#FFFFFF"]
    pad, gap = tray_w * 0.08, tray_w * 0.055
    pill_w = (tray_w - 2 * pad - 3 * gap) / 4
    pill_h = tray_h * 0.52
    pill_y = tray_y + (tray_h - pill_h) / 2
    for i, hx in enumerate(colors):
        p.setBrush(QColor(hx))
        p.drawRoundedRect(QRectF(tray_x + pad + i * (pill_w + gap), pill_y, pill_w, pill_h), pill_h / 2, pill_h / 2)

    p.end()
    return QIcon(pm)


def make_icon(kind: str) -> QIcon:
    size = 32
    pm = QPixmap(size, size)
    pm.fill(Qt.GlobalColor.transparent)
    p = QPainter(pm)
    p.setRenderHint(QPainter.RenderHint.Antialiasing)

    def pen(hex_color, width=2.2):
        return QPen(
            QColor(hex_color), width, Qt.PenStyle.SolidLine,
            Qt.PenCapStyle.RoundCap, Qt.PenJoinStyle.RoundJoin
        )

    if kind == "open":
        p.setPen(pen("#D97706", 2.0))
        p.setBrush(QColor("#FEF3C7"))
        path = QPainterPath()
        path.moveTo(4, 9); path.lineTo(13, 9); path.lineTo(15, 12)
        path.lineTo(28, 12); path.lineTo(28, 25); path.lineTo(4, 25)
        path.closeSubpath()
        p.drawPath(path)

    elif kind == "save":
        p.setPen(pen("#2563EB", 2.0))
        p.setBrush(QColor("#DBEAFE"))
        p.drawRoundedRect(5, 5, 22, 22, 3, 3)
        p.setBrush(QColor("#FFFFFF"))
        p.drawRect(10, 5, 12, 8)
        p.drawRect(9, 17, 14, 10)

    elif kind == "save_as":
        p.setPen(pen("#0D9488", 2.0))
        p.setBrush(QColor("#CCFBF1"))
        p.drawRoundedRect(5, 5, 22, 22, 3, 3)
        p.setBrush(QColor("#FFFFFF"))
        p.drawRect(10, 5, 12, 7)
        p.setPen(pen("#0F766E", 2.2))
        p.drawLine(16, 16, 16, 24)
        p.drawLine(12, 20, 20, 20)

    elif kind == "pdf_export":
        p.setPen(pen("#E23A2E", 2.0))
        p.setBrush(QColor("#FEE2E2"))
        p.drawRoundedRect(5, 4, 22, 24, 3, 3)
        p.setFont(QFont("Segoe UI", 8, QFont.Weight.Black))
        p.drawText(QRect(5, 4, 22, 24), Qt.AlignmentFlag.AlignCenter, "PDF")

    elif kind == "play":
        p.setPen(pen("#16A34A", 2.0))
        p.setBrush(QColor("#DCFCE7"))
        p.drawRoundedRect(4, 6, 24, 20, 4, 4)
        p.setBrush(QColor("#16A34A"))
        p.drawPolygon(QPolygon([QPoint(13, 11), QPoint(13, 21), QPoint(22, 16)]))

    elif kind == "refresh":
        p.setPen(pen("#0284C7", 2.3))
        p.drawArc(7, 7, 18, 18, 30 * 16, 280 * 16)
        p.drawLine(22, 8, 25, 13)
        p.drawLine(25, 13, 19, 14)

    elif kind == "undo":
        p.setPen(pen("#475569", 2.4))
        p.drawArc(9, 11, 16, 14, 0, 180 * 16)
        p.drawLine(9, 14, 15, 10)
        p.drawLine(9, 14, 15, 18)

    elif kind == "redo":
        p.setPen(pen("#475569", 2.4))
        p.drawArc(7, 11, 16, 14, 0, 180 * 16)
        p.drawLine(23, 14, 17, 10)
        p.drawLine(23, 14, 17, 18)

    elif kind == "view":
        p.setPen(pen("#334155", 2.0))
        p.setBrush(QColor("#E2E8F0"))
        p.drawPolygon(QPolygon([QPoint(10, 6), QPoint(10, 24), QPoint(15, 19), QPoint(22, 19)]))

    elif kind == "edit_text":
        p.setPen(pen("#2563EB", 2.0))
        p.setFont(QFont("Segoe UI", 15, QFont.Weight.Bold))
        p.drawText(QRect(2, 2, 22, 24), Qt.AlignmentFlag.AlignCenter, "A")
        p.setPen(pen("#E23A2E", 2.4))
        p.drawLine(18, 25, 27, 16)
        p.drawLine(25, 14, 29, 18)

    elif kind == "add_text":
        p.setPen(pen("#059669", 2.0))
        p.setFont(QFont("Segoe UI", 15, QFont.Weight.Bold))
        p.drawText(QRect(2, 2, 20, 26), Qt.AlignmentFlag.AlignCenter, "T")
        p.setPen(pen("#059669", 2.4))
        p.drawLine(23, 15, 23, 25)
        p.drawLine(18, 20, 28, 20)

    elif kind == "image":
        p.setPen(pen("#7C3AED", 2.0))
        p.setBrush(QColor("#EDE9FE"))
        p.drawRoundedRect(4, 6, 24, 20, 3, 3)
        p.setBrush(QColor("#7C3AED"))
        p.drawEllipse(9, 10, 4, 4)
        p.drawLine(6, 23, 14, 16)
        p.drawLine(14, 16, 19, 20)
        p.drawLine(19, 20, 23, 17)
        p.drawLine(23, 17, 26, 23)

    elif kind == "shape":
        p.setPen(pen("#EA580C", 2.0))
        p.setBrush(QColor("#FFEDD5"))
        p.drawRoundedRect(5, 8, 22, 16, 4, 4)

    elif kind == "bg_color":
        p.setPen(pen("#0284C7", 2.0))
        p.setBrush(QColor("#BAE6FD"))
        p.drawRoundedRect(5, 5, 22, 22, 5, 5)
        p.setBrush(QColor("#0284C7"))
        p.drawEllipse(12, 12, 8, 8)

    elif kind == "redact":
        p.setPen(pen("#E11D48", 2.0))
        p.setBrush(QColor("#FFE4E6"))
        p.drawRoundedRect(5, 11, 22, 12, 3, 3)
        p.drawLine(13, 11, 13, 23)

    elif kind == "highlight":
        p.setPen(pen("#CA8A04", 2.0))
        p.setBrush(QColor("#FEF08A"))
        p.drawRoundedRect(5, 19, 22, 7, 2, 2)
        p.setPen(pen("#475569", 2.2))
        p.drawLine(10, 17, 21, 6)
        p.drawLine(21, 6, 25, 10)
        p.drawLine(25, 10, 14, 21)

    elif kind == "draw":
        p.setPen(pen("#EA580C", 2.4))
        path = QPainterPath()
        path.moveTo(6, 24)
        path.cubicTo(11, 8, 19, 26, 26, 8)
        p.drawPath(path)

    elif kind == "merge":
        p.setPen(pen("#2563EB", 2.0))
        p.setBrush(QColor("#EFF6FF"))
        p.drawRoundedRect(5, 5, 13, 17, 2, 2)
        p.setBrush(QColor("#DBEAFE"))
        p.drawRoundedRect(13, 10, 14, 17, 2, 2)
        p.setPen(pen("#1D4ED8", 2.0))
        p.drawLine(20, 14, 20, 22)
        p.drawLine(16, 18, 24, 18)

    elif kind == "blank":
        p.setPen(pen("#059669", 2.0))
        p.setBrush(QColor("#ECFDF5"))
        p.drawRoundedRect(7, 4, 18, 24, 2, 2)
        p.drawLine(16, 12, 16, 20)
        p.drawLine(12, 16, 20, 16)

    elif kind == "duplicate":
        p.setPen(pen("#EA580C", 2.0))
        p.setBrush(QColor("#FFF7ED"))
        p.drawRoundedRect(5, 8, 16, 18, 2, 2)
        p.setBrush(QColor("#FFEDD5"))
        p.drawRoundedRect(11, 5, 16, 18, 2, 2)

    elif kind == "rot_left":
        p.setPen(pen("#0284C7", 2.3))
        p.drawArc(7, 7, 18, 18, 30 * 16, 260 * 16)
        p.drawLine(9, 10, 9, 16)
        p.drawLine(9, 10, 15, 10)

    elif kind == "rot_right":
        p.setPen(pen("#0284C7", 2.3))
        p.drawArc(7, 7, 18, 18, -110 * 16, 260 * 16)
        p.drawLine(23, 10, 23, 16)
        p.drawLine(23, 10, 17, 10)

    elif kind == "up":
        p.setPen(pen("#475569", 2.4))
        p.drawLine(16, 25, 16, 7)
        p.drawLine(16, 7, 10, 13)
        p.drawLine(16, 7, 22, 13)

    elif kind == "down":
        p.setPen(pen("#475569", 2.4))
        p.drawLine(16, 7, 16, 25)
        p.drawLine(16, 25, 10, 19)
        p.drawLine(16, 25, 22, 19)

    elif kind == "delete":
        p.setPen(pen("#DC2626", 2.0))
        p.setBrush(QColor("#FEE2E2"))
        p.drawRoundedRect(8, 10, 16, 17, 2, 2)
        p.drawLine(6, 10, 26, 10)
        p.drawLine(12, 6, 20, 6)
        p.drawLine(13, 14, 13, 23)
        p.drawLine(19, 14, 19, 23)

    elif kind == "export":
        p.setPen(pen("#9333EA", 2.2))
        p.drawRoundedRect(5, 14, 22, 13, 3, 3)
        p.drawLine(16, 5, 16, 19)
        p.drawLine(16, 5, 11, 10)
        p.drawLine(16, 5, 21, 10)

    elif kind == "table":
        p.setPen(pen("#16A34A", 2.0))
        p.setBrush(QColor("#DCFCE7"))
        p.drawRoundedRect(5, 6, 22, 20, 2, 2)
        p.drawLine(5, 13, 27, 13)
        p.drawLine(5, 20, 27, 20)
        p.drawLine(13, 6, 13, 26)
        p.drawLine(20, 6, 20, 26)

    elif kind == "search":
        p.setPen(pen("#2563EB", 2.3))
        p.drawEllipse(6, 6, 14, 14)
        p.drawLine(18, 18, 26, 26)

    elif kind == "list":
        p.setPen(pen("#334155", 2.2))
        for y in (9, 16, 23):
            p.drawPoint(7, y)
            p.drawLine(12, y, 25, y)

    elif kind == "row_add":
        p.setPen(pen("#16A34A", 2.0))
        p.setBrush(QColor("#DCFCE7"))
        p.drawRect(5, 11, 22, 10)
        p.drawLine(16, 5, 16, 10)
        p.drawLine(13, 7, 19, 7)

    elif kind == "col_add":
        p.setPen(pen("#16A34A", 2.0))
        p.setBrush(QColor("#DCFCE7"))
        p.drawRect(11, 5, 10, 22)
        p.drawLine(5, 16, 10, 16)
        p.drawLine(7, 13, 7, 19)

    p.end()
    return QIcon(pm)


def make_ribbon_btn(icon_name: str, label: str, callback, checkable: bool = False) -> QToolButton:
    btn = QToolButton()
    btn.setProperty("class", "RibbonBtn")
    btn.setIcon(make_icon(icon_name))
    btn.setIconSize(QSize(24, 24))
    btn.setText(label)
    btn.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextUnderIcon)
    btn.setCursor(Qt.CursorShape.PointingHandCursor)
    btn.setCheckable(checkable)
    btn.clicked.connect(callback)
    return btn


def add_vsep(layout):
    sep = QFrame()
    sep.setFrameShape(QFrame.Shape.VLine)
    sep.setStyleSheet("color: #E2E8F0; margin: 6px 4px;")
    layout.addWidget(sep)


# =========================================================
# 2. PDF EDITOR MODULI
# =========================================================

class InlineTextBox(QFrame):
    committed = pyqtSignal(str)
    cancelled = pyqtSignal()

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setObjectName("InlineTextBox")
        self.setStyleSheet("""
            #InlineTextBox {
                background-color: rgba(255, 255, 255, 248);
                border: 2px solid #2563EB;
                border-radius: 6px;
            }
        """)
        layout = QHBoxLayout(self)
        layout.setContentsMargins(4, 2, 4, 2)
        layout.setSpacing(4)

        self.edit = QLineEdit()
        self.edit.setStyleSheet("QLineEdit { border: none; background: transparent; padding: 2px 4px; }")
        self.edit.returnPressed.connect(self._commit)
        self.edit.installEventFilter(self)
        layout.addWidget(self.edit, 1)

        ok_btn = QPushButton("✓")
        ok_btn.setFixedSize(26, 26)
        ok_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        ok_btn.setStyleSheet("QPushButton { background: #16A34A; color: white; border: none; border-radius: 4px; font-weight: bold; } QPushButton:hover { background: #15803D; }")
        ok_btn.clicked.connect(self._commit)
        layout.addWidget(ok_btn)

        cancel_btn = QPushButton("✕")
        cancel_btn.setFixedSize(26, 26)
        cancel_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        cancel_btn.setStyleSheet("QPushButton { background: #EF4444; color: white; border: none; border-radius: 4px; font-weight: bold; } QPushButton:hover { background: #DC2626; }")
        cancel_btn.clicked.connect(self._cancel)
        layout.addWidget(cancel_btn)
        self.hide()

    def eventFilter(self, obj, event):
        if obj is self.edit and event.type() == QEvent.Type.KeyPress:
            if event.key() == Qt.Key.Key_Escape:
                self._cancel()
                return True
        return super().eventFilter(obj, event)

    def open_at(self, x, y, width, text, px_size, rgb, bold, max_w, max_h):
        self.edit.setText(text)
        self.apply_style(px_size, rgb, bold)
        box_w = max(230, min(width + 95, max(250, max_w - 16)))
        box_h = max(36, int(px_size * 1.65) + 12)
        pos_x = max(6, min(x - 4, max_w - box_w - 6))
        pos_y = max(6, min(y - 4, max_h - box_h - 6))
        self.setGeometry(pos_x, pos_y, box_w, box_h)
        self.show()
        self.raise_()
        self.edit.setFocus()
        self.edit.selectAll()

    def apply_style(self, px_size, rgb, bold):
        r, g, b = [int(c * 255) for c in rgb]
        weight = "bold" if bold else "normal"
        clamped_px = max(11, min(42, int(px_size)))
        self.edit.setStyleSheet(f"""
            QLineEdit {{
                border: none; background: transparent;
                color: rgb({r},{g},{b});
                font-family: Arial, 'Segoe UI';
                font-size: {clamped_px}px; font-weight: {weight};
                padding: 1px 4px;
            }}
        """)

    def _commit(self):
        text = self.edit.text()
        self.hide()
        self.committed.emit(text)

    def _cancel(self):
        self.hide()
        self.cancelled.emit()


class PDFCanvas(QLabel):
    clicked_pos = pyqtSignal(float, float)
    rect_drawn = pyqtSignal(float, float, float, float)
    stroke_drawn = pyqtSignal(list)

    def __init__(self):
        super().__init__()
        self.setAlignment(Qt.AlignmentFlag.AlignTop | Qt.AlignmentFlag.AlignLeft)
        self.setMouseTracking(True)
        self.setStyleSheet("background-color: white; border: 1px solid #CBD5E1;")

        self.mode = "view"
        self.highlight_rects = []
        self.hovered_index = -1
        self.dragging = False
        self.drag_start = QPointF()
        self.drag_current = QPointF()
        self.stroke_points = []
        self.preview_color = QColor(250, 204, 21)
        self.preview_width = 3
        self.inline_editor = InlineTextBox(self)

    def set_mode(self, mode: str):
        self.mode = mode
        self.dragging = False
        self.stroke_points = []
        self.hovered_index = -1
        self.inline_editor.hide()
        cursors = {
            "view": Qt.CursorShape.ArrowCursor,
            "edit_text": Qt.CursorShape.ArrowCursor,
            "add_text": Qt.CursorShape.IBeamCursor,
            "add_image": Qt.CursorShape.CrossCursor,
            "highlight": Qt.CursorShape.CrossCursor,
            "redact": Qt.CursorShape.CrossCursor,
            "draw": Qt.CursorShape.CrossCursor,
        }
        self.setCursor(cursors.get(mode, Qt.CursorShape.ArrowCursor))
        self.update()

    def set_highlights(self, rects):
        self.highlight_rects = rects
        self.hovered_index = -1
        self.update()

    def paintEvent(self, event):
        super().paintEvent(event)
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)

        if self.mode == "edit_text" and self.highlight_rects:
            for idx, rect in enumerate(self.highlight_rects):
                if idx == self.hovered_index:
                    painter.setPen(QPen(QColor("#2563EB"), 1.5, Qt.PenStyle.SolidLine))
                    painter.setBrush(QColor(37, 99, 235, 35))
                else:
                    painter.setPen(QPen(QColor(37, 99, 235, 110), 1, Qt.PenStyle.DashLine))
                    painter.setBrush(Qt.BrushStyle.NoBrush)
                painter.drawRect(rect)

        if self.dragging and self.mode in ("highlight", "redact"):
            rx = int(min(self.drag_start.x(), self.drag_current.x()))
            ry = int(min(self.drag_start.y(), self.drag_current.y()))
            rw = int(abs(self.drag_current.x() - self.drag_start.x()))
            rh = int(abs(self.drag_current.y() - self.drag_start.y()))
            c = QColor(self.preview_color)
            if self.mode == "highlight":
                c.setAlpha(105)
                painter.setPen(QPen(self.preview_color, 1))
            else:
                c.setAlpha(215)
                painter.setPen(QPen(QColor("#E11D48"), 1.5, Qt.PenStyle.DashLine))
            painter.setBrush(c)
            painter.drawRect(QRect(rx, ry, rw, rh))

        if self.dragging and self.mode == "draw" and len(self.stroke_points) > 1:
            pen = QPen(
                self.preview_color, max(1, self.preview_width),
                Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap, Qt.PenJoinStyle.RoundJoin
            )
            painter.setPen(pen)
            for i in range(1, len(self.stroke_points)):
                painter.drawLine(self.stroke_points[i - 1], self.stroke_points[i])

        painter.end()

    def mousePressEvent(self, event):
        if event.button() != Qt.MouseButton.LeftButton:
            return
        pos = event.position()
        if self.inline_editor.isVisible():
            self.inline_editor._cancel()
        if self.mode in ("highlight", "redact"):
            self.dragging = True
            self.drag_start = pos
            self.drag_current = pos
            self.update()
        elif self.mode == "draw":
            self.dragging = True
            self.stroke_points = [pos]
            self.update()
        else:
            self.clicked_pos.emit(pos.x(), pos.y())

    def mouseMoveEvent(self, event):
        pos = event.position()
        if self.mode == "edit_text" and self.highlight_rects:
            found = -1
            pt = QPoint(int(pos.x()), int(pos.y()))
            for idx, rect in enumerate(self.highlight_rects):
                if rect.adjusted(-3, -3, 3, 3).contains(pt):
                    found = idx
                    break
            if found != self.hovered_index:
                self.hovered_index = found
                self.setCursor(Qt.CursorShape.IBeamCursor if found != -1 else Qt.CursorShape.ArrowCursor)
                self.update()
        elif self.dragging and self.mode in ("highlight", "redact"):
            self.drag_current = pos
            self.update()
        elif self.dragging and self.mode == "draw":
            self.stroke_points.append(pos)
            self.update()

    def mouseReleaseEvent(self, event):
        if event.button() != Qt.MouseButton.LeftButton or not self.dragging:
            return
        self.dragging = False
        if self.mode in ("highlight", "redact"):
            x0 = min(self.drag_start.x(), self.drag_current.x())
            y0 = min(self.drag_start.y(), self.drag_current.y())
            x1 = max(self.drag_start.x(), self.drag_current.x())
            y1 = max(self.drag_start.y(), self.drag_current.y())
            if (x1 - x0) >= 4 and (y1 - y0) >= 4:
                self.rect_drawn.emit(x0, y0, x1, y1)
        elif self.mode == "draw":
            if len(self.stroke_points) >= 2:
                self.stroke_drawn.emit([(p.x(), p.y()) for p in self.stroke_points])
            self.stroke_points = []
        self.update()


class PDFEditorWidget(QWidget):
    doc_type = "pdf"
    accent_color = "#E23A2E"
    title_changed = pyqtSignal(str)

    def __init__(self, file_path: str | None = None, parent=None):
        super().__init__(parent)
        self.file_path = file_path
        self.doc = None
        self.modified = False
        self.current_page_idx = 0
        self.zoom = 1.3
        self.mode = "view"
        self.cached_lines = []
        self.pending_edit_context = None
        self.undo_stack = []
        self.redo_stack = []

        self.current_font_size = 13.0
        self.current_bold = False
        self.current_color = (0.08, 0.08, 0.1)
        self.current_highlight_color = (1.0, 0.9, 0.15)
        self.current_redact_color = (1.0, 1.0, 1.0)
        self.current_pen_width = 3

        self._build_ui()
        self._load_initial(file_path)

    def _build_ui(self):
        root = QVBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)

        self.ribbon = QTabWidget()
        self.ribbon.setObjectName("RibbonTabs")
        self.ribbon.setFixedHeight(98)

        tab_home = QWidget()
        h1 = QHBoxLayout(tab_home); h1.setContentsMargins(10, 4, 10, 4); h1.setSpacing(4)
        h1.addWidget(make_ribbon_btn("save", "Saqlash", self.save_file))
        h1.addWidget(make_ribbon_btn("save_as", "Boshqa nom", self.save_file_as))
        add_vsep(h1)
        h1.addWidget(make_ribbon_btn("undo", "Orqaga", self.undo))
        h1.addWidget(make_ribbon_btn("redo", "Oldinga", self.redo))
        add_vsep(h1)
        h1.addWidget(make_ribbon_btn("view", "Ko'rish", lambda: self.set_mode("view"), True))
        h1.addWidget(make_ribbon_btn("edit_text", "Matn tahrir", lambda: self.set_mode("edit_text"), True))
        h1.addWidget(make_ribbon_btn("add_text", "Yangi matn", lambda: self.set_mode("add_text"), True))
        h1.addWidget(make_ribbon_btn("highlight", "Marker", lambda: self.set_mode("highlight"), True))
        h1.addWidget(make_ribbon_btn("draw", "Qalam", lambda: self.set_mode("draw"), True))
        h1.addWidget(make_ribbon_btn("redact", "Oqartirish", lambda: self.set_mode("redact"), True))
        h1.addWidget(make_ribbon_btn("image", "Rasm/Imzo", lambda: self.set_mode("add_image"), True))
        h1.addStretch()
        self.ribbon.addTab(tab_home, "Tahrirlash va Izoh")

        tab_pages = QWidget()
        h2 = QHBoxLayout(tab_pages); h2.setContentsMargins(10, 4, 10, 4); h2.setSpacing(4)
        h2.addWidget(make_ribbon_btn("merge", "PDF qo'shish", self.merge_pdf))
        h2.addWidget(make_ribbon_btn("blank", "Bo'sh sahifa", self.add_blank_page))
        add_vsep(h2)
        h2.addWidget(make_ribbon_btn("rot_left", "Chapga 90°", lambda: self.rotate_page(-90)))
        h2.addWidget(make_ribbon_btn("rot_right", "O'ngga 90°", lambda: self.rotate_page(90)))
        add_vsep(h2)
        h2.addWidget(make_ribbon_btn("up", "Yuqoriga", self.move_page_up))
        h2.addWidget(make_ribbon_btn("down", "Pastga", self.move_page_down))
        h2.addWidget(make_ribbon_btn("delete", "O'chirish", self.delete_page))
        add_vsep(h2)
        h2.addWidget(make_ribbon_btn("export", "PNG eksport", self.export_page_png))
        h2.addStretch()
        self.ribbon.addTab(tab_pages, "Sahifalar")

        self.all_mode_btns = [
            b for i in range(self.ribbon.count())
            for b in self.ribbon.widget(i).findChildren(QToolButton) if b.isCheckable()
        ]
        root.addWidget(self.ribbon)

        body = QHBoxLayout(); body.setContentsMargins(0, 0, 0, 0); body.setSpacing(0)

        left = QFrame(); left.setObjectName("LeftPanel"); left.setFixedWidth(188)
        ll = QVBoxLayout(left); ll.setContentsMargins(0, 0, 0, 0); ll.setSpacing(0)
        self.thumb_header = QLabel("SAHIFALAR (0)"); self.thumb_header.setObjectName("PanelHeader")
        ll.addWidget(self.thumb_header)
        self.thumb_list = QListWidget(); self.thumb_list.setObjectName("ThumbList")
        self.thumb_list.setViewMode(QListWidget.ViewMode.IconMode)
        self.thumb_list.setFlow(QListWidget.Flow.TopToBottom)
        self.thumb_list.setWrapping(False)
        self.thumb_list.setMovement(QListWidget.Movement.Static)
        self.thumb_list.setIconSize(QSize(124, 158))
        self.thumb_list.setGridSize(QSize(160, 198))
        self.thumb_list.currentRowChanged.connect(self.on_page_selected)
        ll.addWidget(self.thumb_list, 1)
        body.addWidget(left)

        self.canvas = PDFCanvas()
        self.canvas.clicked_pos.connect(self.on_canvas_click)
        self.canvas.rect_drawn.connect(self.on_rect_drawn)
        self.canvas.stroke_drawn.connect(self.on_stroke_drawn)
        self.canvas.inline_editor.committed.connect(self.on_inline_committed)
        self.canvas.inline_editor.cancelled.connect(self.on_inline_cancelled)

        self.scroll_area = QScrollArea()
        self.scroll_area.setWidgetResizable(False)
        self.scroll_area.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.scroll_area.setWidget(self.canvas)
        self.scroll_area.setStyleSheet("QScrollArea { background-color: #EAEEF4; border: none; }")
        self.scroll_area.viewport().installEventFilter(self)
        body.addWidget(self.scroll_area, 1)

        right = QFrame(); right.setObjectName("RightPanel"); right.setFixedWidth(228)
        rl = QVBoxLayout(right); rl.setContentsMargins(12, 10, 12, 12); rl.setSpacing(9)
        hdr = QLabel("PDF XUSUSIYATLARI")
        hdr.setStyleSheet("color: #1E293B; font-size: 12px; font-weight: 800; padding-bottom: 6px; border-bottom: 1px solid #E2E8F0;")
        rl.addWidget(hdr)

        self.mode_info_lbl = QLabel("Ko'rish rejimi")
        self.mode_info_lbl.setWordWrap(True)
        self.mode_info_lbl.setStyleSheet("background:#FFF5F5; color:#B91C1C; border:1px solid #FECACA; border-radius:8px; padding:8px; font-size:12px; font-weight:600;")
        rl.addWidget(self.mode_info_lbl)

        l1 = QLabel("SHRIFT O'LCHAMI VA QALINLIK"); l1.setProperty("class", "SectionLabel"); rl.addWidget(l1)
        fr = QHBoxLayout()
        self.size_spin = QDoubleSpinBox()
        self.size_spin.setRange(6.0, 96.0); self.size_spin.setValue(13.0); self.size_spin.setSuffix(" pt")
        self.size_spin.valueChanged.connect(self.on_style_changed)
        fr.addWidget(self.size_spin, 1)
        self.bold_btn = QPushButton("B"); self.bold_btn.setObjectName("BoldBtn"); self.bold_btn.setCheckable(True); self.bold_btn.setFixedWidth(36)
        self.bold_btn.toggled.connect(self.on_style_changed)
        fr.addWidget(self.bold_btn)
        rl.addLayout(fr)

        l2 = QLabel("RANG TANLASH"); l2.setProperty("class", "SectionLabel"); rl.addWidget(l2)
        grid = QGridLayout(); grid.setSpacing(6)
        swatches = ["#111827", "#E23A2E", "#2563EB", "#16A34A", "#FACC15", "#EA580C", "#7C3AED", "#0EA5E9", "#64748B", "#FFFFFF"]
        for i, hx in enumerate(swatches):
            b = QPushButton(); b.setFixedSize(34, 26); b.setCursor(Qt.CursorShape.PointingHandCursor)
            bd = "#94A3B8" if hx == "#FFFFFF" else hx
            b.setStyleSheet(f"QPushButton {{ background:{hx}; border:2px solid {bd}; border-radius:6px; }} QPushButton:hover {{ border:2px solid #0F172A; }}")
            b.clicked.connect(lambda checked, c=hx: self.select_hex_color(c))
            grid.addWidget(b, i // 5, i % 5)
        rl.addLayout(grid)

        self.custom_color_btn = QPushButton("Boshqa rang...")
        self.custom_color_btn.clicked.connect(self.pick_custom_color)
        rl.addWidget(self.custom_color_btn)

        l3 = QLabel("QALAM QALINLIGI"); l3.setProperty("class", "SectionLabel"); rl.addWidget(l3)
        self.pen_spin = QSpinBox(); self.pen_spin.setRange(1, 20); self.pen_spin.setValue(3); self.pen_spin.setSuffix(" px")
        self.pen_spin.valueChanged.connect(self.on_pen_width_changed)
        rl.addWidget(self.pen_spin)
        rl.addStretch()
        body.addWidget(right)
        root.addLayout(body, 1)

        bar = QFrame(); bar.setObjectName("BottomBar")
        bl = QHBoxLayout(bar); bl.setContentsMargins(12, 0, 12, 0); bl.setSpacing(8)
        self.status_lbl = QLabel("PDF tayyor"); self.status_lbl.setStyleSheet("color:#475569; font-size:12px;")
        bl.addWidget(self.status_lbl, 1)

        bp = QPushButton("◀"); bp.setProperty("class", "NavBtn"); bp.clicked.connect(lambda: self.go_to_page(self.current_page_idx - 1)); bl.addWidget(bp)
        self.page_lbl = QLabel("0 / 0"); self.page_lbl.setStyleSheet("font-weight:700; min-width:52px;"); self.page_lbl.setAlignment(Qt.AlignmentFlag.AlignCenter); bl.addWidget(self.page_lbl)
        bn = QPushButton("▶"); bn.setProperty("class", "NavBtn"); bn.clicked.connect(lambda: self.go_to_page(self.current_page_idx + 1)); bl.addWidget(bn)
        add_vsep(bl)

        self.zoom_slider = QSlider(Qt.Orientation.Horizontal); self.zoom_slider.setRange(50, 300); self.zoom_slider.setValue(130); self.zoom_slider.setFixedWidth(110)
        self.zoom_slider.valueChanged.connect(self.on_zoom_slider)
        bl.addWidget(self.zoom_slider)
        self.zoom_lbl = QLabel("130%"); self.zoom_lbl.setStyleSheet("font-weight:700; min-width:40px;"); bl.addWidget(self.zoom_lbl)
        bf = QPushButton("Moslash"); bf.setProperty("class", "NavBtn"); bf.clicked.connect(self.fit_to_width); bl.addWidget(bf)
        root.addWidget(bar)

        self._update_color_preview()
        self.set_mode("view")

    def _load_initial(self, file_path):
        if not file_path:
            self.doc = pymupdf.open()
            self.doc.new_page(width=595, height=842)
        else:
            ext = os.path.splitext(file_path)[1].lower()
            if ext != ".pdf":
                raw = pymupdf.open(file_path)
                pdf_bytes = raw.convert_to_pdf()
                raw.close()
                self.doc = pymupdf.open("pdf", pdf_bytes)
                self.file_path = os.path.splitext(file_path)[0] + ".pdf"
                self.modified = True
            else:
                self.doc = pymupdf.open(file_path)
        self.refresh_thumbnails()
        self.render_current_page()

    def eventFilter(self, obj, event):
        if obj is self.scroll_area.viewport() and event.type() == QEvent.Type.Wheel:
            if event.modifiers() & Qt.KeyboardModifier.ControlModifier:
                step = 12 if event.angleDelta().y() > 0 else -12
                self.zoom_slider.setValue(max(50, min(300, self.zoom_slider.value() + step)))
                return True
        return super().eventFilter(obj, event)

    def _active_rgb(self):
        if self.mode == "highlight": return self.current_highlight_color
        if self.mode == "redact": return self.current_redact_color
        return self.current_color

    def _update_color_preview(self):
        r, g, b = [int(c * 255) for c in self._active_rgb()]
        txt = "#FFFFFF" if (r * 0.299 + g * 0.587 + b * 0.114) < 145 else "#1E293B"
        self.custom_color_btn.setStyleSheet(
            f"QPushButton {{ background:rgb({r},{g},{b}); color:{txt}; border:1px solid #94A3B8; border-radius:6px; padding:6px; font-weight:600; }}"
        )
        self.canvas.preview_color = QColor(r, g, b)
        self.canvas.preview_width = max(1, int(self.current_pen_width * self.zoom))

    def select_hex_color(self, hx):
        c = QColor(hx)
        rgb = (c.red() / 255.0, c.green() / 255.0, c.blue() / 255.0)
        if self.mode == "highlight": self.current_highlight_color = rgb
        elif self.mode == "redact": self.current_redact_color = rgb
        else: self.current_color = rgb
        self._update_color_preview()
        self.on_style_changed()

    def pick_custom_color(self):
        r, g, b = [int(c * 255) for c in self._active_rgb()]
        c = QColorDialog.getColor(QColor(r, g, b), self, "Rang tanlang")
        if c.isValid():
            self.select_hex_color(c.name())

    def on_style_changed(self):
        self.current_font_size = self.size_spin.value()
        self.current_bold = self.bold_btn.isChecked()
        if self.canvas.inline_editor.isVisible():
            self.canvas.inline_editor.apply_style(self.current_font_size * self.zoom, self.current_color, self.current_bold)

    def on_pen_width_changed(self, v):
        self.current_pen_width = v
        self._update_color_preview()

    def set_mode(self, mode):
        self.mode = mode
        self.pending_edit_context = None
        labels = {
            "view": "Ko'rish", "edit_text": "Matn tahrir", "add_text": "Yangi matn",
            "highlight": "Marker", "draw": "Qalam", "redact": "Oqartirish", "add_image": "Rasm/Imzo"
        }
        for b in self.all_mode_btns:
            b.setChecked(b.text() == labels.get(mode))
        tips = {
            "view": "Ko'rish rejimi — Ctrl+g'ildirak bilan kattalashtiring.",
            "edit_text": "Matn tahrirlash — ko'k ramka ustiga bosing va to'g'ridan-to'g'ri yozing.",
            "add_text": "Yangi matn — sahifaning istalgan joyini bosing.",
            "highlight": "Marker — sichqoncha bilan tortib belgilang.",
            "draw": "Qalam — erkin chizing yoki imzo qo'ying.",
            "redact": "Oqartirish — yopmoqchi bo'lgan hudud ustidan torting.",
            "add_image": "Rasm/Imzo — rasm joylashadigan nuqtani bosing.",
        }
        self.mode_info_lbl.setText(tips[mode])
        self.status_lbl.setText(tips[mode])
        self.canvas.set_mode(mode)
        self._update_color_preview()
        if self.doc:
            self.render_current_page()

    def _push_undo(self):
        if not self.doc: return
        self.undo_stack.append((self.doc.tobytes(), self.current_page_idx))
        if len(self.undo_stack) > 15:
            self.undo_stack.pop(0)
        self.redo_stack.clear()
        self.modified = True

    def undo(self):
        if not self.undo_stack or not self.doc: return
        self.canvas.inline_editor.hide()
        self.redo_stack.append((self.doc.tobytes(), self.current_page_idx))
        data, idx = self.undo_stack.pop()
        self.doc.close()
        self.doc = pymupdf.open(stream=data, filetype="pdf")
        self.current_page_idx = min(idx, len(self.doc) - 1)
        self.refresh_thumbnails()
        self.render_current_page()

    def redo(self):
        if not self.redo_stack or not self.doc: return
        self.canvas.inline_editor.hide()
        self.undo_stack.append((self.doc.tobytes(), self.current_page_idx))
        data, idx = self.redo_stack.pop()
        self.doc.close()
        self.doc = pymupdf.open(stream=data, filetype="pdf")
        self.current_page_idx = min(idx, len(self.doc) - 1)
        self.refresh_thumbnails()
        self.render_current_page()

    def refresh_thumbnails(self):
        self.thumb_list.blockSignals(True)
        self.thumb_list.clear()
        total = len(self.doc) if self.doc else 0
        self.thumb_header.setText(f"SAHIFALAR ({total})")
        mat = pymupdf.Matrix(0.2, 0.2)
        for i in range(total):
            pix = self.doc[i].get_pixmap(matrix=mat, alpha=False)
            qimg = QImage(pix.samples, pix.width, pix.height, pix.stride, QImage.Format.Format_RGB888).copy()
            item = QListWidgetItem(QIcon(QPixmap.fromImage(qimg)), f"{i + 1}")
            item.setTextAlignment(Qt.AlignmentFlag.AlignHCenter)
            self.thumb_list.addItem(item)
        if 0 <= self.current_page_idx < total:
            self.thumb_list.setCurrentRow(self.current_page_idx)
        self.thumb_list.blockSignals(False)

    def on_page_selected(self, row):
        if self.doc and 0 <= row < len(self.doc):
            self.canvas.inline_editor.hide()
            self.current_page_idx = row
            self.render_current_page()

    def go_to_page(self, idx):
        if not self.doc: return
        idx = max(0, min(len(self.doc) - 1, idx))
        self.current_page_idx = idx
        self.thumb_list.setCurrentRow(idx)

    def render_current_page(self):
        if not self.doc or len(self.doc) == 0: return
        page = self.doc[self.current_page_idx]
        pix = page.get_pixmap(matrix=pymupdf.Matrix(self.zoom, self.zoom), alpha=False)
        qimg = QImage(pix.samples, pix.width, pix.height, pix.stride, QImage.Format.Format_RGB888).copy()
        pm = QPixmap.fromImage(qimg)
        self.canvas.setPixmap(pm)
        self.canvas.setFixedSize(pm.size())
        self.page_lbl.setText(f"{self.current_page_idx + 1} / {len(self.doc)}")

        self.cached_lines = []
        highlights = []
        if self.mode == "edit_text":
            for b in page.get_text("dict").get("blocks", []):
                if b.get("type") != 0: continue
                for line in b.get("lines", []):
                    spans = line.get("spans", [])
                    if not spans: continue
                    txt = "".join(s["text"] for s in spans)
                    if not txt.strip(): continue
                    bbox = line["bbox"]
                    first = spans[0]
                    ci = first.get("color", 0)
                    rgb = (((ci >> 16) & 255) / 255.0, ((ci >> 8) & 255) / 255.0, (ci & 255) / 255.0)
                    fn = first.get("font", "").lower()
                    is_bold = ("bold" in fn) or ("black" in fn) or bool(first.get("flags", 0) & 16)
                    self.cached_lines.append({"bbox": bbox, "text": txt, "size": first.get("size", 11.0), "color": rgb, "bold": is_bold})
                    x0, y0, x1, y1 = [int(v * self.zoom) for v in bbox]
                    highlights.append(QRect(x0, y0, max(4, x1 - x0), max(4, y1 - y0)))
        self.canvas.set_highlights(highlights)

    def on_zoom_slider(self, val):
        self.zoom = val / 100.0
        self.zoom_lbl.setText(f"{val}%")
        self._update_color_preview()
        self.render_current_page()

    def fit_to_width(self):
        if not self.doc: return
        avail = max(300, self.scroll_area.viewport().width() - 40)
        self.zoom_slider.setValue(int(max(50, min(300, (avail / self.doc[self.current_page_idx].rect.width) * 100))))

    def _font_args(self):
        if self.current_bold and FONT_BOLD: return "c_bold", FONT_BOLD
        if FONT_REGULAR: return "c_reg", FONT_REGULAR
        return ("hebo" if self.current_bold else "helv"), None

    def on_canvas_click(self, cx, cy):
        if not self.doc: return
        px, py = cx / self.zoom, cy / self.zoom
        if self.mode == "edit_text":
            target = next((l for l in self.cached_lines if (l["bbox"][0] - 3) <= px <= (l["bbox"][2] + 3) and (l["bbox"][1] - 3) <= py <= (l["bbox"][3] + 3)), None)
            if not target: return
            self.current_font_size, self.current_color, self.current_bold = target["size"], target["color"], target["bold"]
            self.size_spin.blockSignals(True); self.size_spin.setValue(target["size"]); self.size_spin.blockSignals(False)
            self.bold_btn.blockSignals(True); self.bold_btn.setChecked(target["bold"]); self.bold_btn.blockSignals(False)
            self._update_color_preview()
            self.pending_edit_context = ("edit", target)
            x0, y0, x1, y1 = target["bbox"]
            self.canvas.inline_editor.open_at(int(x0 * self.zoom), int(y0 * self.zoom), int((x1 - x0) * self.zoom), target["text"], self.current_font_size * self.zoom, self.current_color, self.current_bold, self.canvas.width(), self.canvas.height())
        elif self.mode == "add_text":
            self.pending_edit_context = ("add", px, py)
            self.canvas.inline_editor.open_at(int(cx), int(cy), 220, "", self.current_font_size * self.zoom, self.current_color, self.current_bold, self.canvas.width(), self.canvas.height())
        elif self.mode == "add_image":
            img_path, _ = QFileDialog.getOpenFileName(self, "Rasm tanlang", "", "Images (*.png *.jpg *.jpeg *.bmp *.webp)")
            if not img_path: return
            pm = QPixmap(img_path)
            if pm.isNull(): return
            w, ok = QInputDialog.getInt(self, "Rasm kengligi", "Kenglik (pt):", 160, 20, 1200)
            if not ok: return
            self._push_undo()
            h = w * (pm.height() / max(1, pm.width()))
            self.doc[self.current_page_idx].insert_image(pymupdf.Rect(px, py, px + w, py + h), filename=img_path)
            self.render_current_page(); self.refresh_thumbnails()

    def on_inline_committed(self, text):
        if not self.doc or not self.pending_edit_context: return
        page = self.doc[self.current_page_idx]
        fn, ff = self._font_args()
        kind = self.pending_edit_context[0]
        if kind == "edit":
            t = self.pending_edit_context[1]
            self._push_undo()
            r = pymupdf.Rect(t["bbox"])
            page.add_redact_annot(r, fill=False)
            page.apply_redactions(images=pymupdf.PDF_REDACT_IMAGE_NONE)
            if text.strip():
                page.insert_text(pymupdf.Point(r.x0, r.y1 - self.current_font_size * 0.2), text, fontsize=self.current_font_size, fontname=fn, fontfile=ff, color=self.current_color)
        elif kind == "add" and text.strip():
            _, px, py = self.pending_edit_context
            self._push_undo()
            page.insert_text(pymupdf.Point(px, py + self.current_font_size * 0.85), text, fontsize=self.current_font_size, fontname=fn, fontfile=ff, color=self.current_color)
        self.pending_edit_context = None
        self.render_current_page(); self.refresh_thumbnails()

    def on_inline_cancelled(self):
        self.pending_edit_context = None

    def on_rect_drawn(self, x0, y0, x1, y1):
        if not self.doc: return
        page = self.doc[self.current_page_idx]
        r = pymupdf.Rect(x0 / self.zoom, y0 / self.zoom, x1 / self.zoom, y1 / self.zoom)
        self._push_undo()
        if self.mode == "highlight":
            page.draw_rect(r, color=None, fill=self.current_highlight_color, fill_opacity=0.36)
        elif self.mode == "redact":
            page.add_redact_annot(r, fill=self.current_redact_color)
            page.apply_redactions(images=pymupdf.PDF_REDACT_IMAGE_NONE)
            page.draw_rect(r, color=None, fill=self.current_redact_color)
        self.render_current_page(); self.refresh_thumbnails()

    def on_stroke_drawn(self, pts):
        if not self.doc or len(pts) < 2: return
        self._push_undo()
        pdf_pts = [pymupdf.Point(x / self.zoom, y / self.zoom) for x, y in pts]
        self.doc[self.current_page_idx].draw_polyline(pdf_pts, color=self.current_color, width=self.current_pen_width, lineCap=1, lineJoin=1)
        self.render_current_page(); self.refresh_thumbnails()

    def merge_pdf(self):
        path, _ = QFileDialog.getOpenFileName(self, "Qo'shiladigan PDF ni tanlang", "", "PDF Files (*.pdf)")
        if not path: return
        self._push_undo()
        other = pymupdf.open(path)
        self.doc.insert_pdf(other); other.close()
        self.refresh_thumbnails(); self.render_current_page()

    def add_blank_page(self):
        self._push_undo()
        r = self.doc[self.current_page_idx].rect
        self.doc.new_page(pno=self.current_page_idx + 1, width=r.width, height=r.height)
        self.current_page_idx += 1
        self.refresh_thumbnails(); self.render_current_page()

    def rotate_page(self, angle):
        self._push_undo()
        p = self.doc[self.current_page_idx]
        p.set_rotation((p.rotation + angle) % 360)
        self.render_current_page(); self.refresh_thumbnails()

    def move_page_up(self):
        if self.current_page_idx <= 0: return
        self._push_undo()
        self.doc.move_page(self.current_page_idx, self.current_page_idx - 1)
        self.current_page_idx -= 1
        self.refresh_thumbnails(); self.render_current_page()

    def move_page_down(self):
        if self.current_page_idx >= len(self.doc) - 1: return
        self._push_undo()
        self.doc.move_page(self.current_page_idx + 1, self.current_page_idx)
        self.current_page_idx += 1
        self.refresh_thumbnails(); self.render_current_page()

    def delete_page(self):
        if len(self.doc) <= 1:
            QMessageBox.warning(self, "Ogohlantirish", "Oxirgi sahifani o'chirib bo'lmaydi.")
            return
        self._push_undo()
        self.doc.delete_page(self.current_page_idx)
        self.current_page_idx = min(self.current_page_idx, len(self.doc) - 1)
        self.refresh_thumbnails(); self.render_current_page()

    def export_page_png(self):
        out, _ = QFileDialog.getSaveFileName(self, "PNG saqlash", f"sahifa_{self.current_page_idx + 1}.png", "PNG (*.png)")
        if out:
            self.doc[self.current_page_idx].get_pixmap(dpi=200, alpha=False).save(out)
            self.status_lbl.setText(f"PNG saqlandi: {out}")

    def save_file(self):
        if not self.file_path:
            return self.save_file_as()
        try:
            tmp = self.file_path + ".tmp_save.pdf"
            self.doc.save(tmp, garbage=4, deflate=True)
            self.doc.close()
            os.replace(tmp, self.file_path)
            self.doc = pymupdf.open(self.file_path)
            self.modified = False
            self.status_lbl.setText(f"Saqlandi: {self.file_path}")
            self.title_changed.emit(os.path.basename(self.file_path))
            return True
        except Exception as e:
            QMessageBox.critical(self, "Saqlashda xatolik", str(e))
            return False

    def save_file_as(self):
        out, _ = QFileDialog.getSaveFileName(self, "PDF ni saqlash", self.file_path or "hujjat.pdf", "PDF (*.pdf)")
        if not out: return False
        self.file_path = out
        return self.save_file()

    def cleanup(self):
        if self.doc:
            try:
                self.doc.close()
            except Exception:
                pass


# =========================================================
# 3. POWERPOINT (.PPTX) HD VIZUAL TAHRIRLASH MODULI
# =========================================================

def safe_pptx_rgb(color_format) -> QColor | None:
    try:
        if color_format and color_format.type is not None and color_format.rgb:
            rgb = color_format.rgb
            return QColor(rgb[0], rgb[1], rgb[2])
    except Exception:
        pass
    return None


def safe_shape_fill_color(shape) -> QColor | None:
    try:
        if shape.fill and shape.fill.type == MSO_FILL.SOLID:
            return safe_pptx_rgb(shape.fill.fore_color)
    except Exception:
        pass
    return None


def get_shape_text_style(shape):
    size_pt = 18.0
    bold = False
    italic = False
    color = QColor("#1E293B")
    align = Qt.AlignmentFlag.AlignLeft
    font_name = None
    try:
        tf = shape.text_frame
        if tf and tf.paragraphs:
            p0 = tf.paragraphs[0]
            if p0.alignment == PP_ALIGN.CENTER:
                align = Qt.AlignmentFlag.AlignHCenter
            elif p0.alignment == PP_ALIGN.RIGHT:
                align = Qt.AlignmentFlag.AlignRight
            font_obj = p0.runs[0].font if p0.runs else p0.font
            if font_obj.name:
                font_name = font_obj.name
            if font_obj.size:
                size_pt = font_obj.size.pt
            elif shape.is_placeholder and shape.placeholder_format.idx == 0:
                size_pt = 32.0
            if font_obj.bold is not None:
                bold = bool(font_obj.bold)
            if font_obj.italic is not None:
                italic = bool(font_obj.italic)
            c = safe_pptx_rgb(font_obj.color)
            if c:
                color = c
    except Exception:
        pass
    return size_pt, bold, italic, color, align, font_name


def paint_slide_fallback(painter: QPainter, prs: Presentation, slide, target_rect: QRectF):
    """LibreOffice hali yuklanayotganda yoki o'rnatilmaganda ishlaydigan tezkor chizgich."""
    sw = max(1, int(prs.slide_width))
    sh = max(1, int(prs.slide_height))
    sx = target_rect.width() / sw
    sy = target_rect.height() / sh

    painter.save()
    painter.setRenderHint(QPainter.RenderHint.Antialiasing)
    painter.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform)

    bg_color = QColor("#FFFFFF")
    try:
        if slide.background.fill.type == MSO_FILL.SOLID:
            c = safe_pptx_rgb(slide.background.fill.fore_color)
            if c:
                bg_color = c
    except Exception:
        pass
    painter.fillRect(target_rect, bg_color)

    def draw_shape(shp):
        x = target_rect.x() + int((shp.left or 0) * sx)
        y = target_rect.y() + int((shp.top or 0) * sy)
        w = max(4, int((shp.width or 0) * sx))
        h = max(4, int((shp.height or 0) * sy))
        r = QRectF(x, y, w, h)

        if shp.shape_type == MSO_SHAPE_TYPE.GROUP:
            try:
                for sub in shp.shapes:
                    draw_shape(sub)
            except Exception:
                pass
            return

        if shp.shape_type == MSO_SHAPE_TYPE.PICTURE:
            try:
                pm = QPixmap()
                pm.loadFromData(shp.image.blob)
                if not pm.isNull():
                    painter.drawPixmap(r.toRect(), pm)
            except Exception:
                pass
            return

        if shp.has_table:
            tbl = shp.table
            rows, cols = len(tbl.rows), len(tbl.columns)
            if rows > 0 and cols > 0:
                cw, ch = w / cols, h / rows
                f = QFont("Segoe UI")
                f.setPixelSize(max(7, int(11 * 12700 * sy)))
                painter.setFont(f)
                for ri in range(rows):
                    for ci in range(cols):
                        cr = QRectF(x + ci * cw, y + ri * ch, cw, ch)
                        painter.fillRect(cr, QColor("#EFF6FF") if ri == 0 else QColor("#FFFFFF"))
                        painter.setPen(QPen(QColor("#94A3B8"), 1))
                        painter.drawRect(cr)
                        painter.setPen(QColor("#1E293B"))
                        painter.drawText(cr.adjusted(4, 2, -4, -2), Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft | Qt.TextFlag.TextWordWrap, tbl.cell(ri, ci).text)
            return

        fill_c = safe_shape_fill_color(shp)
        if fill_c:
            painter.setBrush(fill_c)
            painter.setPen(Qt.PenStyle.NoPen)
            painter.drawRoundedRect(r, 4, 4)

        if shp.has_text_frame and shp.text_frame.text:
            size_pt, bold, italic, color, align, fname = get_shape_text_style(shp)
            f = QFont(fname or "Arial")
            f.setPixelSize(max(6, int(size_pt * 12700 * sy)))
            f.setBold(bold)
            f.setItalic(italic)
            painter.setFont(f)
            painter.setPen(color)
            painter.drawText(r.adjusted(4, 3, -4, -3), align | Qt.AlignmentFlag.AlignTop | Qt.TextFlag.TextWordWrap, shp.text_frame.text)

    for shp in slide.shapes:
        draw_shape(shp)
    painter.restore()


class SlideTableDialog(QDialog):
    def __init__(self, table, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Slayd jadvalini tahrirlash")
        self.resize(620, 400)
        self.ppt_table = table
        lay = QVBoxLayout(self)

        rows, cols = len(table.rows), len(table.columns)
        self.grid = QTableWidget(rows, cols)
        for r in range(rows):
            for c in range(cols):
                self.grid.setItem(r, c, QTableWidgetItem(table.cell(r, c).text))
        self.grid.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        lay.addWidget(self.grid)

        btns = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        btns.accepted.connect(self._apply)
        btns.rejected.connect(self.reject)
        lay.addWidget(btns)

    def _apply(self):
        for r in range(self.grid.rowCount()):
            for c in range(self.grid.columnCount()):
                item = self.grid.item(r, c)
                self.ppt_table.cell(r, c).text = item.text() if item else ""
        self.accept()


class SlideshowDialog(QDialog):
    """F5 bosilganda slaydlarni to'liq ekranda ko'rsatuvchi namoyish oynasi."""
    def __init__(self, render_func, total_slides: int, start_idx: int = 0, parent=None):
        super().__init__(parent)
        self.render_func = render_func
        self.total = total_slides
        self.idx = start_idx
        self.setWindowTitle("Taqdimot namoyishi")
        self.setStyleSheet("background-color: #000000;")

        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        self.img_lbl = QLabel()
        self.img_lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
        lay.addWidget(self.img_lbl, 1)

        self.hint_lbl = QLabel("")
        self.hint_lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.hint_lbl.setStyleSheet("color: rgba(255,255,255,0.65); padding: 6px; font-size: 12px;")
        lay.addWidget(self.hint_lbl)

        self.showFullScreen()
        QTimer.singleShot(50, self._show_current)

    def _show_current(self):
        scr = self.size()
        pm = self.render_func(self.idx, max(800, scr.width() - 20), max(500, scr.height() - 40))
        if pm and not pm.isNull():
            self.img_lbl.setPixmap(pm.scaled(scr.width(), scr.height() - 32, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation))
        self.hint_lbl.setText(f"{self.idx + 1} / {self.total}   •   Keyingi: → / Space   •   Oldingi: ←   •   Chiqish: Esc")

    def keyPressEvent(self, event):
        k = event.key()
        if k in (Qt.Key.Key_Escape, Qt.Key.Key_Q):
            self.close()
        elif k in (Qt.Key.Key_Right, Qt.Key.Key_Space, Qt.Key.Key_Return, Qt.Key.Key_PageDown):
            if self.idx < self.total - 1:
                self.idx += 1
                self._show_current()
            else:
                self.close()
        elif k in (Qt.Key.Key_Left, Qt.Key.Key_Backspace, Qt.Key.Key_PageUp):
            if self.idx > 0:
                self.idx -= 1
                self._show_current()

    def mousePressEvent(self, event):
        if event.button() == Qt.MouseButton.LeftButton:
            if self.idx < self.total - 1:
                self.idx += 1
                self._show_current()
            else:
                self.close()
        elif event.button() == Qt.MouseButton.RightButton and self.idx > 0:
            self.idx -= 1
            self._show_current()


class SlideCanvas(QWidget):
    shape_selected = pyqtSignal(int)
    shape_double_clicked = pyqtSignal(int)
    shape_geometry_changed = pyqtSignal()

    def __init__(self):
        super().__init__()
        self.prs = None
        self.slide = None
        self.hd_pixmap: QPixmap | None = None
        self.selected_idx = -1
        self.hovered_idx = -1
        self.drag_mode = None
        self.drag_start = QPointF()
        self.orig_geom = (0, 0, 0, 0)
        self.setMouseTracking(True)
        self.setStyleSheet("background: white; border: 1px solid #CBD5E1;")

    def set_slide(self, prs, slide, hd_pixmap: QPixmap | None = None, selected_idx: int = -1):
        self.prs = prs
        self.slide = slide
        self.hd_pixmap = hd_pixmap
        self.selected_idx = selected_idx
        self.update()

    def _scales(self):
        if not self.prs:
            return 1.0, 1.0
        return self.width() / max(1, int(self.prs.slide_width)), self.height() / max(1, int(self.prs.slide_height))

    def _shape_rect_px(self, shp) -> QRect:
        sx, sy = self._scales()
        return QRect(
            int((shp.left or 0) * sx),
            int((shp.top or 0) * sy),
            max(8, int((shp.width or 0) * sx)),
            max(8, int((shp.height or 0) * sy)),
        )

    def paintEvent(self, event):
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        painter.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform)

        # 1. Asosiy slayd tasviri (LibreOffice HD yoki tezkor fallback)
        if self.hd_pixmap and not self.hd_pixmap.isNull():
            painter.drawPixmap(self.rect(), self.hd_pixmap)
        elif self.prs and self.slide:
            paint_slide_fallback(painter, self.prs, self.slide, QRectF(0, 0, self.width(), self.height()))
        else:
            painter.fillRect(self.rect(), QColor("#FFFFFF"))

        # 2. Sichqoncha ustida turgan obyekt uchun yengil ramka
        if self.slide and 0 <= self.hovered_idx < len(self.slide.shapes) and self.hovered_idx != self.selected_idx:
            hr = self._shape_rect_px(self.slide.shapes[self.hovered_idx])
            painter.setPen(QPen(QColor(37, 99, 235, 130), 1, Qt.PenStyle.DashLine))
            painter.setBrush(Qt.BrushStyle.NoBrush)
            painter.drawRect(hr)

        # 3. Tanlangan obyekt ramkasi va o'lcham tutqichi
        if self.slide and 0 <= self.selected_idx < len(self.slide.shapes):
            r = self._shape_rect_px(self.slide.shapes[self.selected_idx])
            painter.setPen(QPen(QColor("#EA580C"), 2, Qt.PenStyle.DashLine))
            painter.setBrush(QColor(234, 88, 12, 22) if self.drag_mode else Qt.BrushStyle.NoBrush)
            painter.drawRect(r)
            painter.setPen(QPen(QColor("#FFFFFF"), 1.5))
            painter.setBrush(QColor("#EA580C"))
            painter.drawRect(QRect(r.right() - 6, r.bottom() - 6, 12, 12))

        painter.end()

    def mousePressEvent(self, event):
        if event.button() != Qt.MouseButton.LeftButton or not self.slide:
            return
        pt = event.position().toPoint()

        if 0 <= self.selected_idx < len(self.slide.shapes):
            shp = self.slide.shapes[self.selected_idx]
            r = self._shape_rect_px(shp)
            if QRect(r.right() - 9, r.bottom() - 9, 18, 18).contains(pt):
                self.drag_mode = "resize"
                self.drag_start = event.position()
                self.orig_geom = (int(shp.left or 0), int(shp.top or 0), int(shp.width or 0), int(shp.height or 0))
                return

        hit = -1
        for i in range(len(self.slide.shapes) - 1, -1, -1):
            if self._shape_rect_px(self.slide.shapes[i]).contains(pt):
                hit = i
                break

        self.selected_idx = hit
        self.shape_selected.emit(hit)
        if hit != -1:
            shp = self.slide.shapes[hit]
            self.drag_mode = "move"
            self.drag_start = event.position()
            self.orig_geom = (int(shp.left or 0), int(shp.top or 0), int(shp.width or 0), int(shp.height or 0))
        self.update()

    def mouseMoveEvent(self, event):
        if not self.slide:
            return
        if self.drag_mode and 0 <= self.selected_idx < len(self.slide.shapes):
            sx, sy = self._scales()
            dx = int((event.position().x() - self.drag_start.x()) / sx)
            dy = int((event.position().y() - self.drag_start.y()) / sy)
            shp = self.slide.shapes[self.selected_idx]
            ox, oy, ow, oh = self.orig_geom
            if self.drag_mode == "move":
                shp.left = Emu(max(0, ox + dx))
                shp.top = Emu(max(0, oy + dy))
            elif self.drag_mode == "resize":
                shp.width = Emu(max(12700 * 30, ow + dx))
                shp.height = Emu(max(12700 * 20, oh + dy))
            self.update()
            return

        pt = event.position().toPoint()
        if 0 <= self.selected_idx < len(self.slide.shapes):
            r = self._shape_rect_px(self.slide.shapes[self.selected_idx])
            if QRect(r.right() - 9, r.bottom() - 9, 18, 18).contains(pt):
                self.setCursor(Qt.CursorShape.SizeFDiagCursor)
                return
            if r.contains(pt):
                self.setCursor(Qt.CursorShape.SizeAllCursor)
                return

        hov = -1
        for i in range(len(self.slide.shapes) - 1, -1, -1):
            if self._shape_rect_px(self.slide.shapes[i]).contains(pt):
                hov = i
                break
        if hov != self.hovered_idx:
            self.hovered_idx = hov
            self.update()
        self.setCursor(Qt.CursorShape.PointingHandCursor if hov != -1 else Qt.CursorShape.ArrowCursor)

    def mouseReleaseEvent(self, event):
        if self.drag_mode:
            was_moved = (
                abs(event.position().x() - self.drag_start.x()) > 2
                or abs(event.position().y() - self.drag_start.y()) > 2
            )
            self.drag_mode = None
            if was_moved:
                self.shape_geometry_changed.emit()
            self.update()

    def mouseDoubleClickEvent(self, event):
        if 0 <= self.selected_idx < len(self.slide.shapes):
            self.shape_double_clicked.emit(self.selected_idx)


class PPTXEditorWidget(QWidget):
    doc_type = "pptx"
    accent_color = "#EA580C"
    title_changed = pyqtSignal(str)

    def __init__(self, file_path: str | None = None, parent=None):
        super().__init__(parent)
        self.file_path = file_path
        self.modified = False
        self.current_slide_idx = 0
        self.selected_shape_idx = -1
        self.zoom = 1.0
        self.current_text_color = QColor("#1E293B")

        # LibreOffice HD render holati
        self.hd_pdf_doc: pymupdf.Document | None = None
        self.hd_available = find_libreoffice() is not None
        self._render_req_id = 0
        self._active_workers: list[PPTXRenderWorker] = []

        self._hd_debounce = QTimer(self)
        self._hd_debounce.setSingleShot(True)
        self._hd_debounce.setInterval(750)
        self._hd_debounce.timeout.connect(self.trigger_hd_render)

        if file_path and os.path.exists(file_path):
            self.prs = Presentation(file_path)
        else:
            self.prs = Presentation()
            self.prs.slide_width = PptxInches(13.333)
            self.prs.slide_height = PptxInches(7.5)
            slide = self.prs.slides.add_slide(self._pick_layout(0))
            if slide.shapes.title:
                slide.shapes.title.text = "Yangi taqdimot sarlavhasi"
            if len(slide.placeholders) > 1:
                slide.placeholders[1].text = "Matnni tahrirlash uchun ustiga bosing"

        if len(self.prs.slides) == 0:
            self.prs.slides.add_slide(self._pick_layout(6))

        self._build_ui()
        self.refresh_slides()
        if self.hd_available:
            self.trigger_hd_render()

    def _pick_layout(self, idx: int):
        return self.prs.slide_layouts[idx] if idx < len(self.prs.slide_layouts) else self.prs.slide_layouts[-1]

    def _build_ui(self):
        root = QVBoxLayout(self); root.setContentsMargins(0, 0, 0, 0); root.setSpacing(0)

        ribbon = QTabWidget(); ribbon.setObjectName("RibbonTabs"); ribbon.setFixedHeight(98)

        t1 = QWidget(); h1 = QHBoxLayout(t1); h1.setContentsMargins(10, 4, 10, 4); h1.setSpacing(4)
        h1.addWidget(make_ribbon_btn("save", "Saqlash", self.save_file))
        h1.addWidget(make_ribbon_btn("save_as", "Boshqa nom", self.save_file_as))
        h1.addWidget(make_ribbon_btn("pdf_export", "PDF eksport", self.export_pdf))
        add_vsep(h1)
        h1.addWidget(make_ribbon_btn("play", "Namoyish (F5)", self.start_slideshow))
        h1.addWidget(make_ribbon_btn("refresh", "HD Yangilash", self.trigger_hd_render))
        add_vsep(h1)
        h1.addWidget(make_ribbon_btn("blank", "Yangi slayd", self.add_slide))
        h1.addWidget(make_ribbon_btn("duplicate", "Nusxalash", self.duplicate_slide))
        h1.addWidget(make_ribbon_btn("up", "Yuqoriga", self.move_slide_up))
        h1.addWidget(make_ribbon_btn("down", "Pastga", self.move_slide_down))
        h1.addWidget(make_ribbon_btn("delete", "Slaydni o'chir", self.delete_slide))
        add_vsep(h1)
        h1.addWidget(make_ribbon_btn("add_text", "Matn qutisi", self.add_textbox))
        h1.addWidget(make_ribbon_btn("image", "Rasm", self.add_image))
        h1.addWidget(make_ribbon_btn("shape", "Shakl", self.add_rect_shape))
        h1.addWidget(make_ribbon_btn("bg_color", "Slayd foni", self.change_slide_bg))
        h1.addStretch()
        ribbon.addTab(t1, "Taqdimot (PowerPoint)")
        root.addWidget(ribbon)

        # Agar LibreOffice o'rnatilmagan bo'lsa, yumshoq ogohlantirish satri
        if not self.hd_available:
            warn = QLabel(
                "  ⚠ PowerPoint bezaklari va shablon fonlarini 100% aniq ko'rish uchun bepul LibreOffice dasturini o'rnating "
                "(terminalda: winget install -e --id TheDocumentFoundation.LibreOffice). Hozir tezkor rejim ishlayapti."
            )
            warn.setStyleSheet("background:#FEF3C7; color:#92400E; padding:6px 12px; font-size:12px; font-weight:600; border-bottom:1px solid #FDE68A;")
            root.addWidget(warn)

        body = QHBoxLayout(); body.setContentsMargins(0, 0, 0, 0); body.setSpacing(0)

        left = QFrame(); left.setObjectName("LeftPanel"); left.setFixedWidth(206)
        ll = QVBoxLayout(left); ll.setContentsMargins(0, 0, 0, 0); ll.setSpacing(0)
        self.slide_header = QLabel("SLAYDLAR (0)"); self.slide_header.setObjectName("PanelHeader")
        ll.addWidget(self.slide_header)
        self.slide_list = QListWidget(); self.slide_list.setObjectName("ThumbList")
        self.slide_list.setViewMode(QListWidget.ViewMode.IconMode)
        self.slide_list.setFlow(QListWidget.Flow.TopToBottom)
        self.slide_list.setWrapping(False)
        self.slide_list.setMovement(QListWidget.Movement.Static)
        self.slide_list.setIconSize(QSize(156, 94))
        self.slide_list.setGridSize(QSize(178, 132))
        self.slide_list.currentRowChanged.connect(self.on_slide_selected)
        ll.addWidget(self.slide_list, 1)
        body.addWidget(left)

        self.canvas = SlideCanvas()
        self.canvas.shape_selected.connect(self.on_shape_selected)
        self.canvas.shape_double_clicked.connect(self.on_shape_double_clicked)
        self.canvas.shape_geometry_changed.connect(self.on_shape_moved)

        self.scroll = QScrollArea()
        self.scroll.setWidgetResizable(False)
        self.scroll.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.scroll.setWidget(self.canvas)
        self.scroll.setStyleSheet("QScrollArea { background-color: #EAEEF4; border: none; }")
        body.addWidget(self.scroll, 1)

        right = QFrame(); right.setObjectName("RightPanel"); right.setFixedWidth(280)
        rl = QVBoxLayout(right); rl.setContentsMargins(12, 10, 12, 12); rl.setSpacing(8)
        hdr = QLabel("OBYEKT VA MATN TAHRIRI")
        hdr.setStyleSheet("color:#1E293B; font-size:12px; font-weight:800; padding-bottom:6px; border-bottom:1px solid #E2E8F0;")
        rl.addWidget(hdr)

        self.sel_info = QLabel("Slayddagi istalgan matn, rasm yoki jadvalni bosing.")
        self.sel_info.setWordWrap(True)
        self.sel_info.setStyleSheet("background:#FFF7ED; color:#C2410C; border:1px solid #FED7AA; border-radius:8px; padding:8px; font-size:11px; font-weight:600;")
        rl.addWidget(self.sel_info)

        l_txt = QLabel("TANLANGAN MATN"); l_txt.setProperty("class", "SectionLabel"); rl.addWidget(l_txt)
        self.text_editor = QTextEdit()
        self.text_editor.setPlaceholderText("Matnli obyekt tanlang...")
        self.text_editor.setFixedHeight(150)
        self.text_editor.setStyleSheet("QTextEdit { background:#F8FAFC; border:1px solid #CBD5E1; border-radius:6px; padding:6px; font-size:13px; }")
        self.text_editor.textChanged.connect(self.on_text_edited)
        rl.addWidget(self.text_editor)

        l_st = QLabel("SHRIFT VA TEKISLASH"); l_st.setProperty("class", "SectionLabel"); rl.addWidget(l_st)
        row1 = QHBoxLayout()
        self.font_spin = QDoubleSpinBox(); self.font_spin.setRange(8.0, 120.0); self.font_spin.setValue(20.0); self.font_spin.setSuffix(" pt")
        self.font_spin.valueChanged.connect(self.apply_text_style)
        row1.addWidget(self.font_spin, 1)

        self.btn_bold = QPushButton("B"); self.btn_bold.setObjectName("BoldBtn"); self.btn_bold.setCheckable(True); self.btn_bold.setFixedWidth(34)
        self.btn_bold.toggled.connect(self.apply_text_style); row1.addWidget(self.btn_bold)

        self.btn_italic = QPushButton("I"); self.btn_italic.setObjectName("BoldBtn"); self.btn_italic.setCheckable(True); self.btn_italic.setFixedWidth(34)
        self.btn_italic.toggled.connect(self.apply_text_style); row1.addWidget(self.btn_italic)
        rl.addLayout(row1)

        row_al = QHBoxLayout()
        for label, al in [("Chap", PP_ALIGN.LEFT), ("O'rta", PP_ALIGN.CENTER), ("O'ng", PP_ALIGN.RIGHT)]:
            b = QPushButton(label); b.setProperty("class", "NavBtn")
            b.clicked.connect(lambda checked, a=al: self.apply_alignment(a))
            row_al.addWidget(b)
        rl.addLayout(row_al)

        l_col = QLabel("MATN RANGI"); l_col.setProperty("class", "SectionLabel"); rl.addWidget(l_col)
        cg = QGridLayout(); cg.setSpacing(5)
        for i, hx in enumerate(["#111827", "#FFFFFF", "#EA580C", "#E23A2E", "#2563EB", "#16A34A", "#FACC15", "#7C3AED"]):
            b = QPushButton(); b.setFixedSize(28, 24); b.setCursor(Qt.CursorShape.PointingHandCursor)
            bd = "#94A3B8" if hx == "#FFFFFF" else hx
            b.setStyleSheet(f"QPushButton {{ background:{hx}; border:2px solid {bd}; border-radius:5px; }}")
            b.clicked.connect(lambda checked, c=hx: self.apply_text_color(QColor(c)))
            cg.addWidget(b, i // 4, i % 4)
        rl.addLayout(cg)

        btn_fill = QPushButton("Shakl fon rangini o'zgartirish")
        btn_fill.setProperty("class", "NavBtn")
        btn_fill.clicked.connect(self.change_shape_fill)
        rl.addWidget(btn_fill)

        btn_del_shp = QPushButton("Tanlangan obyektni o'chirish")
        btn_del_shp.setStyleSheet("QPushButton { background:#FEE2E2; color:#DC2626; border:1px solid #FECACA; border-radius:6px; padding:7px; font-weight:700; } QPushButton:hover { background:#FECACA; }")
        btn_del_shp.clicked.connect(self.delete_selected_shape)
        rl.addWidget(btn_del_shp)
        rl.addStretch()
        body.addWidget(right)
        root.addLayout(body, 1)

        bar = QFrame(); bar.setObjectName("BottomBar")
        bl = QHBoxLayout(bar); bl.setContentsMargins(12, 0, 12, 0); bl.setSpacing(8)
        self.status_lbl = QLabel("PowerPoint tayyor"); self.status_lbl.setStyleSheet("color:#475569; font-size:12px;")
        bl.addWidget(self.status_lbl, 1)

        self.hd_badge = QLabel("✓ HD Dvijok" if self.hd_available else "Tezkor rejim")
        self.hd_badge.setStyleSheet(
            "background:#DCFCE7; color:#15803D; border-radius:8px; padding:2px 8px; font-size:11px; font-weight:700;"
            if self.hd_available else
            "background:#FEF3C7; color:#92400E; border-radius:8px; padding:2px 8px; font-size:11px; font-weight:700;"
        )
        bl.addWidget(self.hd_badge)

        self.slide_lbl = QLabel("1 / 1"); self.slide_lbl.setStyleSheet("font-weight:700;"); bl.addWidget(self.slide_lbl)
        add_vsep(bl)
        self.zoom_slider = QSlider(Qt.Orientation.Horizontal); self.zoom_slider.setRange(50, 180); self.zoom_slider.setValue(100); self.zoom_slider.setFixedWidth(110)
        self.zoom_slider.valueChanged.connect(self.on_zoom_changed)
        bl.addWidget(self.zoom_slider)
        self.zoom_lbl = QLabel("100%"); self.zoom_lbl.setStyleSheet("font-weight:700; min-width:42px;"); bl.addWidget(self.zoom_lbl)
        root.addWidget(bar)

        QShortcut(QKeySequence("F5"), self, self.start_slideshow)

    # -------------------------
    # LIBREOFFICE HD RENDERING
    # -------------------------
    def schedule_hd_render(self):
        if self.hd_available:
            self._hd_debounce.start()

    def trigger_hd_render(self):
        self.hd_available = find_libreoffice() is not None
        if not self.hd_available:
            self.status_lbl.setText("LibreOffice topilmadi. Tezkor rejimda ishlayapti.")
            return

        buf = io.BytesIO()
        try:
            self.prs.save(buf)
        except Exception as e:
            self.status_lbl.setText(f"HD tayyorlashda xatolik: {e}")
            return

        self._render_req_id += 1
        req_id = self._render_req_id
        self.status_lbl.setText("HD ko'rinish yuklanmoqda (LibreOffice)...")

        worker = PPTXRenderWorker(req_id, buf.getvalue())
        worker.rendered.connect(self._on_hd_rendered)
        worker.failed.connect(self._on_hd_failed)
        worker.finished.connect(lambda w=worker: self._cleanup_worker(w))
        self._active_workers.append(worker)
        worker.start()

    def _cleanup_worker(self, worker):
        if worker in self._active_workers:
            self._active_workers.remove(worker)
        worker.deleteLater()

    def _on_hd_rendered(self, req_id: int, pdf_bytes: bytes):
        if req_id != self._render_req_id:
            return
        try:
            if self.hd_pdf_doc:
                self.hd_pdf_doc.close()
            self.hd_pdf_doc = pymupdf.open(stream=pdf_bytes, filetype="pdf")
            self.refresh_slides()
            self.status_lbl.setText("✓ HD ko'rinish tayyor (PowerPoint aniqligida)")
        except Exception as e:
            self.status_lbl.setText(f"HD ochishda xatolik: {e}")

    def _on_hd_failed(self, req_id: int, msg: str):
        if req_id == self._render_req_id:
            self.status_lbl.setText(f"Tezkor rejim ({msg})")

    def _render_slide_pixmap(self, slide_idx: int, target_w: int, target_h: int | None = None) -> QPixmap:
        if self.hd_pdf_doc and 0 <= slide_idx < len(self.hd_pdf_doc):
            page = self.hd_pdf_doc[slide_idx]
            scale = target_w / max(1.0, page.rect.width)
            if target_h:
                scale = min(scale, target_h / max(1.0, page.rect.height))
            scale = max(0.2, min(4.0, scale))
            pix = page.get_pixmap(matrix=pymupdf.Matrix(scale, scale), alpha=False)
            qimg = QImage(pix.samples, pix.width, pix.height, pix.stride, QImage.Format.Format_RGB888).copy()
            return QPixmap.fromImage(qimg)

        sl = self.prs.slides[slide_idx]
        ratio = int(self.prs.slide_height) / max(1, int(self.prs.slide_width))
        h = target_h or max(40, int(target_w * ratio))
        pm = QPixmap(target_w, h)
        p = QPainter(pm)
        paint_slide_fallback(p, self.prs, sl, QRectF(0, 0, target_w, h))
        p.end()
        return pm

    # -------------------------
    # SLAYD VA OBYEKTLAR BOSHQARUVI
    # -------------------------
    def _current_slide(self):
        return self.prs.slides[self.current_slide_idx]

    def _selected_shape(self):
        sl = self._current_slide()
        if 0 <= self.selected_shape_idx < len(sl.shapes):
            return sl.shapes[self.selected_shape_idx]
        return None

    def refresh_slides(self):
        self.slide_list.blockSignals(True)
        self.slide_list.clear()
        total = len(self.prs.slides)
        self.slide_header.setText(f"SLAYDLAR ({total})")
        for i in range(total):
            pm = self._render_slide_pixmap(i, 152)
            item = QListWidgetItem(QIcon(pm), f"{i + 1}-slayd")
            item.setTextAlignment(Qt.AlignmentFlag.AlignHCenter)
            self.slide_list.addItem(item)
        self.current_slide_idx = max(0, min(self.current_slide_idx, total - 1))
        self.slide_list.setCurrentRow(self.current_slide_idx)
        self.slide_list.blockSignals(False)
        self.render_current_slide()

    def render_current_slide(self):
        sl = self._current_slide()
        base_w = 880
        ratio = int(self.prs.slide_height) / max(1, int(self.prs.slide_width))
        w = int(base_w * self.zoom)
        h = int(w * ratio)
        self.canvas.setFixedSize(w, h)

        hd_pm = None
        if self.hd_pdf_doc and 0 <= self.current_slide_idx < len(self.hd_pdf_doc):
            # Yuqori sifat uchun 1.35x piksellarda render qilib, yumshoq chiqaramiz
            hd_pm = self._render_slide_pixmap(self.current_slide_idx, int(w * 1.35))

        self.canvas.set_slide(self.prs, sl, hd_pm, self.selected_shape_idx)
        self.slide_lbl.setText(f"{self.current_slide_idx + 1} / {len(self.prs.slides)}")

    def start_slideshow(self):
        dlg = SlideshowDialog(self._render_slide_pixmap, len(self.prs.slides), self.current_slide_idx, self)
        dlg.exec()

    def on_zoom_changed(self, val):
        self.zoom = val / 100.0
        self.zoom_lbl.setText(f"{val}%")
        self.render_current_slide()

    def on_slide_selected(self, row):
        if 0 <= row < len(self.prs.slides):
            self.current_slide_idx = row
            self.selected_shape_idx = -1
            self.on_shape_selected(-1)
            self.render_current_slide()

    def on_shape_selected(self, idx):
        self.selected_shape_idx = idx
        shp = self._selected_shape()
        self.text_editor.blockSignals(True)
        self.font_spin.blockSignals(True)
        self.btn_bold.blockSignals(True)
        self.btn_italic.blockSignals(True)

        if shp is None:
            self.sel_info.setText("Obyekt tanlanmagan. Slayd ustidagi matn, rasm yoki jadvalni bosing.")
            self.text_editor.setPlainText("")
            self.text_editor.setEnabled(False)
        elif shp.has_table:
            self.sel_info.setText("Jadval tanlandi — tahrirlash uchun ustiga 2 marta bosing.")
            self.text_editor.setPlainText("")
            self.text_editor.setEnabled(False)
        elif shp.has_text_frame:
            size_pt, bold, italic, color, _, _ = get_shape_text_style(shp)
            self.current_text_color = color
            self.sel_info.setText("Matn obyekti tanlandi — pastda tahrirlang yoki slaydda sudrab ko'chiring.")
            self.text_editor.setEnabled(True)
            self.text_editor.setPlainText(shp.text_frame.text)
            self.font_spin.setValue(size_pt)
            self.btn_bold.setChecked(bold)
            self.btn_italic.setChecked(italic)
        elif shp.shape_type == MSO_SHAPE_TYPE.PICTURE:
            self.sel_info.setText("Rasm tanlandi — sudrab ko'chiring yoki pastki-o'ng burchagidan kattalashtiring.")
            self.text_editor.setPlainText("")
            self.text_editor.setEnabled(False)
        else:
            self.sel_info.setText("Shakl tanlandi — ko'chirish, o'lchamini o'zgartirish yoki o'chirish mumkin.")
            self.text_editor.setPlainText("")
            self.text_editor.setEnabled(False)

        self.text_editor.blockSignals(False)
        self.font_spin.blockSignals(False)
        self.btn_bold.blockSignals(False)
        self.btn_italic.blockSignals(False)

    def on_shape_double_clicked(self, idx):
        shp = self._selected_shape()
        if not shp: return
        if shp.has_table:
            dlg = SlideTableDialog(shp.table, self)
            if dlg.exec() == QDialog.DialogCode.Accepted:
                self.modified = True
                self.trigger_hd_render()
        elif shp.has_text_frame:
            self.text_editor.setFocus()
            self.text_editor.selectAll()

    def on_shape_moved(self):
        self.modified = True
        if self.hd_available:
            self.trigger_hd_render()
        else:
            self.refresh_slides()

    def on_text_edited(self):
        shp = self._selected_shape()
        if not shp or not shp.has_text_frame:
            return
        new_text = self.text_editor.toPlainText()
        tf = shp.text_frame
        old_size, _, _, _, old_align, old_font = get_shape_text_style(shp)
        tf.clear()
        for i, ln in enumerate(new_text.split("\n")):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            if old_align == Qt.AlignmentFlag.AlignHCenter: p.alignment = PP_ALIGN.CENTER
            elif old_align == Qt.AlignmentFlag.AlignRight: p.alignment = PP_ALIGN.RIGHT
            run = p.add_run()
            run.text = ln
            if old_font:
                run.font.name = old_font
            run.font.size = PptxPt(self.font_spin.value() or old_size)
            run.font.bold = self.btn_bold.isChecked()
            run.font.italic = self.btn_italic.isChecked()
            run.font.color.rgb = PptxRGB(self.current_text_color.red(), self.current_text_color.green(), self.current_text_color.blue())
        self.modified = True
        self.schedule_hd_render()
        if not self.hd_available:
            self.canvas.update()

    def apply_text_style(self):
        shp = self._selected_shape()
        if not shp or not shp.has_text_frame: return
        for p in shp.text_frame.paragraphs:
            if not p.runs and p.text:
                p.font.size = PptxPt(self.font_spin.value())
                p.font.bold = self.btn_bold.isChecked()
                p.font.italic = self.btn_italic.isChecked()
            for r in p.runs:
                r.font.size = PptxPt(self.font_spin.value())
                r.font.bold = self.btn_bold.isChecked()
                r.font.italic = self.btn_italic.isChecked()
        self.modified = True
        self.schedule_hd_render()
        if not self.hd_available:
            self.canvas.update()

    def apply_alignment(self, pp_align):
        shp = self._selected_shape()
        if not shp or not shp.has_text_frame: return
        for p in shp.text_frame.paragraphs:
            p.alignment = pp_align
        self.modified = True
        self.trigger_hd_render()

    def apply_text_color(self, qcol: QColor):
        self.current_text_color = qcol
        shp = self._selected_shape()
        if not shp or not shp.has_text_frame: return
        rgb = PptxRGB(qcol.red(), qcol.green(), qcol.blue())
        for p in shp.text_frame.paragraphs:
            for r in p.runs:
                r.font.color.rgb = rgb
            p.font.color.rgb = rgb
        self.modified = True
        self.trigger_hd_render()

    def change_shape_fill(self):
        shp = self._selected_shape()
        if not shp or shp.shape_type == MSO_SHAPE_TYPE.PICTURE: return
        c = QColorDialog.getColor(QColor("#FFEDD5"), self, "Shakl fon rangini tanlang")
        if c.isValid():
            try:
                shp.fill.solid()
                shp.fill.fore_color.rgb = PptxRGB(c.red(), c.green(), c.blue())
                self.modified = True
                self.trigger_hd_render()
            except Exception as e:
                QMessageBox.warning(self, "Xatolik", str(e))

    def change_slide_bg(self):
        c = QColorDialog.getColor(QColor("#FFFFFF"), self, "Slayd fon rangini tanlang")
        if c.isValid():
            bg = self._current_slide().background
            bg.fill.solid()
            bg.fill.fore_color.rgb = PptxRGB(c.red(), c.green(), c.blue())
            self.modified = True
            self.trigger_hd_render()

    def add_textbox(self):
        sl = self._current_slide()
        tb = sl.shapes.add_textbox(PptxInches(1.2), PptxInches(1.2), PptxInches(5.5), PptxInches(1.2))
        tb.text_frame.word_wrap = True
        p = tb.text_frame.paragraphs[0]
        r = p.add_run(); r.text = "Yangi matn qutisi"
        r.font.size = PptxPt(24); r.font.color.rgb = PptxRGB(30, 41, 59)
        self.selected_shape_idx = len(sl.shapes) - 1
        self.modified = True
        self.on_shape_selected(self.selected_shape_idx)
        self.render_current_slide()
        self.trigger_hd_render()

    def add_rect_shape(self):
        sl = self._current_slide()
        shp = sl.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, PptxInches(1.8), PptxInches(2.0), PptxInches(3.2), PptxInches(1.6))
        shp.fill.solid(); shp.fill.fore_color.rgb = PptxRGB(234, 88, 12)
        p = shp.text_frame.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
        r = p.add_run(); r.text = "Matn"; r.font.size = PptxPt(20); r.font.bold = True; r.font.color.rgb = PptxRGB(255, 255, 255)
        self.selected_shape_idx = len(sl.shapes) - 1
        self.modified = True
        self.on_shape_selected(self.selected_shape_idx)
        self.render_current_slide()
        self.trigger_hd_render()

    def add_image(self):
        path, _ = QFileDialog.getOpenFileName(self, "Rasm tanlang", "", "Images (*.png *.jpg *.jpeg *.bmp)")
        if not path: return
        sl = self._current_slide()
        sl.shapes.add_picture(path, PptxInches(1.5), PptxInches(1.5), width=PptxInches(4.0))
        self.selected_shape_idx = len(sl.shapes) - 1
        self.modified = True
        self.on_shape_selected(self.selected_shape_idx)
        self.render_current_slide()
        self.trigger_hd_render()

    def delete_selected_shape(self):
        shp = self._selected_shape()
        if not shp: return
        sp = shp._element
        sp.getparent().remove(sp)
        self.selected_shape_idx = -1
        self.modified = True
        self.on_shape_selected(-1)
        self.render_current_slide()
        self.trigger_hd_render()

    def add_slide(self):
        self.prs.slides.add_slide(self._pick_layout(1))
        self.current_slide_idx = len(self.prs.slides) - 1
        self.selected_shape_idx = -1
        self.modified = True
        self.refresh_slides()
        self.trigger_hd_render()

    def duplicate_slide(self):
        src = self._current_slide()
        dst = self.prs.slides.add_slide(self._pick_layout(6))
        try:
            if src.background.fill.type == MSO_FILL.SOLID:
                c = safe_pptx_rgb(src.background.fill.fore_color)
                if c:
                    dst.background.fill.solid()
                    dst.background.fill.fore_color.rgb = PptxRGB(c.red(), c.green(), c.blue())
        except Exception:
            pass
        for shp in src.shapes:
            try:
                if shp.shape_type == MSO_SHAPE_TYPE.PICTURE:
                    dst.shapes.add_picture(io.BytesIO(shp.image.blob), shp.left, shp.top, shp.width, shp.height)
                elif shp.has_text_frame:
                    tb = dst.shapes.add_textbox(shp.left, shp.top, shp.width, shp.height)
                    tb.text_frame.word_wrap = True
                    sz, bd, it, col, _, fn = get_shape_text_style(shp)
                    for i, ln in enumerate(shp.text_frame.text.split("\n")):
                        p = tb.text_frame.paragraphs[0] if i == 0 else tb.text_frame.add_paragraph()
                        r = p.add_run(); r.text = ln
                        if fn: r.font.name = fn
                        r.font.size = PptxPt(sz); r.font.bold = bd; r.font.italic = it
                        r.font.color.rgb = PptxRGB(col.red(), col.green(), col.blue())
            except Exception:
                pass
        self.current_slide_idx = len(self.prs.slides) - 1
        self.modified = True
        self.refresh_slides()
        self.trigger_hd_render()

    def _move_slide(self, old_idx, new_idx):
        sld_list = self.prs.slides._sldIdLst
        el = sld_list[old_idx]
        sld_list.remove(el)
        sld_list.insert(new_idx, el)
        self.current_slide_idx = new_idx
        self.modified = True
        self.refresh_slides()
        self.trigger_hd_render()

    def move_slide_up(self):
        if self.current_slide_idx > 0:
            self._move_slide(self.current_slide_idx, self.current_slide_idx - 1)

    def move_slide_down(self):
        if self.current_slide_idx < len(self.prs.slides) - 1:
            self._move_slide(self.current_slide_idx, self.current_slide_idx + 1)

    def delete_slide(self):
        if len(self.prs.slides) <= 1:
            QMessageBox.warning(self, "Ogohlantirish", "Oxirgi bitta slaydni o'chirib bo'lmaydi.")
            return
        sld_list = self.prs.slides._sldIdLst
        rId = sld_list[self.current_slide_idx].rId
        self.prs.part.drop_rel(rId)
        del sld_list[self.current_slide_idx]
        self.current_slide_idx = min(self.current_slide_idx, len(self.prs.slides) - 1)
        self.selected_shape_idx = -1
        self.modified = True
        self.refresh_slides()
        self.trigger_hd_render()

    def export_pdf(self):
        default_name = (os.path.splitext(self.file_path)[0] + ".pdf") if self.file_path else "taqdimot.pdf"
        out, _ = QFileDialog.getSaveFileName(self, "PDF sifatida eksport", default_name, "PDF (*.pdf)")
        if not out: return
        try:
            # 1-usul: LibreOffice HD PDF eksport (100% bezaklari bilan)
            if find_libreoffice():
                tmp_dir = tempfile.mkdtemp(prefix="pptx_exp_", dir=APP_TEMP_ROOT)
                try:
                    tmp_pptx = os.path.join(tmp_dir, "export_src.pptx")
                    self.prs.save(tmp_pptx)
                    pdf_res = libreoffice_convert(tmp_pptx, "pdf", tmp_dir, timeout=60)
                    if pdf_res and os.path.isfile(pdf_res):
                        shutil.copy2(pdf_res, out)
                        self.status_lbl.setText(f"✓ HD PDF eksport qilindi: {out}")
                        return
                finally:
                    shutil.rmtree(tmp_dir, ignore_errors=True)

            # 2-usul: Zaxira PDF eksport
            w_mm = (int(self.prs.slide_width) / 914400.0) * 25.4
            h_mm = (int(self.prs.slide_height) / 914400.0) * 25.4
            writer = QPdfWriter(out)
            writer.setPageSize(QPageSize(QSizeF(w_mm, h_mm), QPageSize.Unit.Millimeter))
            writer.setPageMargins(QMarginsF(0, 0, 0, 0), QPageLayout.Unit.Millimeter)
            painter = QPainter(writer)
            page_rect = QRectF(0, 0, writer.width(), writer.height())
            for i, sl in enumerate(self.prs.slides):
                if i > 0:
                    writer.newPage()
                paint_slide_fallback(painter, self.prs, sl, page_rect)
            painter.end()
            self.status_lbl.setText(f"PDF ga eksport qilindi: {out}")
        except Exception as e:
            QMessageBox.critical(self, "Eksport xatoligi", str(e))

    def save_file(self):
        if not self.file_path:
            return self.save_file_as()
        try:
            self.prs.save(self.file_path)
            self.modified = False
            self.status_lbl.setText(f"Saqlandi: {self.file_path}")
            self.title_changed.emit(os.path.basename(self.file_path))
            return True
        except Exception as e:
            QMessageBox.critical(self, "Saqlashda xatolik", str(e))
            return False

    def save_file_as(self):
        out, _ = QFileDialog.getSaveFileName(self, "Taqdimotni saqlash", self.file_path or "taqdimot.pptx", "PowerPoint (*.pptx)")
        if not out: return False
        self.file_path = out
        return self.save_file()

    def cleanup(self):
        self._hd_debounce.stop()
        self._render_req_id += 1
        for w in list(self._active_workers):
            try:
                w.rendered.disconnect()
                w.failed.disconnect()
                w.wait(1500)
            except Exception:
                pass
        if self.hd_pdf_doc:
            try:
                self.hd_pdf_doc.close()
            except Exception:
                pass


# =========================================================
# 4. WORD (.DOCX, .DOC, .RTF, .ODT, .TXT, .HTML) MODULI
# =========================================================

class DOCXEditorWidget(QWidget):
    doc_type = "docx"
    accent_color = "#2563EB"
    title_changed = pyqtSignal(str)

    def __init__(self, file_path: str | None = None, parent=None):
        super().__init__(parent)
        self.file_path = file_path
        self.modified = False
        self.embedded_images: dict[str, bytes] = {}
        self._build_ui()
        if file_path and os.path.exists(file_path):
            self._load_file(file_path)

    def _build_ui(self):
        root = QVBoxLayout(self); root.setContentsMargins(0, 0, 0, 0); root.setSpacing(0)

        ribbon = QTabWidget(); ribbon.setObjectName("RibbonTabs"); ribbon.setFixedHeight(102)
        t1 = QWidget(); h1 = QHBoxLayout(t1); h1.setContentsMargins(10, 4, 10, 4); h1.setSpacing(5)
        h1.addWidget(make_ribbon_btn("save", "Saqlash", self.save_file))
        h1.addWidget(make_ribbon_btn("save_as", "Boshqa nom", self.save_file_as))
        h1.addWidget(make_ribbon_btn("pdf_export", "PDF eksport", self.export_pdf))
        add_vsep(h1)

        fmt_box = QVBoxLayout(); fmt_box.setSpacing(4)
        r_top = QHBoxLayout(); r_top.setSpacing(4)
        self.font_combo = QFontComboBox(); self.font_combo.setFixedWidth(150); self.font_combo.setCurrentFont(QFont("Calibri"))
        self.font_combo.currentFontChanged.connect(lambda f: self._merge_char_fmt(font_family=f.family()))
        r_top.addWidget(self.font_combo)

        self.size_combo = QComboBox(); self.size_combo.setEditable(True); self.size_combo.setFixedWidth(62)
        self.size_combo.addItems(["9", "10", "11", "12", "14", "16", "18", "20", "24", "28", "36", "48"])
        self.size_combo.setCurrentText("12")
        self.size_combo.currentTextChanged.connect(self._on_font_size)
        r_top.addWidget(self.size_combo)

        self.style_combo = QComboBox(); self.style_combo.setFixedWidth(105)
        self.style_combo.addItems(["Oddiy matn", "Sarlavha 1", "Sarlavha 2", "Sarlavha 3"])
        self.style_combo.currentIndexChanged.connect(self._apply_heading)
        r_top.addWidget(self.style_combo)
        fmt_box.addLayout(r_top)

        r_bot = QHBoxLayout(); r_bot.setSpacing(4)
        for text, slot, tip in [
            ("B", self._toggle_bold, "Qalin (Ctrl+B)"),
            ("I", self._toggle_italic, "Kursiv (Ctrl+I)"),
            ("U", self._toggle_underline, "Tagchiziq (Ctrl+U)"),
            ("A▾", self._pick_text_color, "Matn rangi"),
            ("🖍", self._pick_bg_color, "Marker"),
            ("⫷", lambda: self.editor.setAlignment(Qt.AlignmentFlag.AlignLeft), "Chapga"),
            ("☰", lambda: self.editor.setAlignment(Qt.AlignmentFlag.AlignCenter), "O'rtaga"),
            ("⫸", lambda: self.editor.setAlignment(Qt.AlignmentFlag.AlignRight), "O'ngga"),
            ("≡", lambda: self.editor.setAlignment(Qt.AlignmentFlag.AlignJustify), "Ikki chetga"),
        ]:
            b = QPushButton(text); b.setProperty("class", "NavBtn"); b.setToolTip(tip); b.setFixedHeight(26)
            b.clicked.connect(slot); r_bot.addWidget(b)
        fmt_box.addLayout(r_bot)
        h1.addLayout(fmt_box)

        add_vsep(h1)
        h1.addWidget(make_ribbon_btn("list", "Ro'yxat", self.insert_bullet_list))
        h1.addWidget(make_ribbon_btn("table", "Jadval", self.insert_table))
        h1.addWidget(make_ribbon_btn("image", "Rasm", self.insert_image))
        h1.addWidget(make_ribbon_btn("search", "Qidirish", self.find_text))
        h1.addStretch()
        ribbon.addTab(t1, "Hujjat (Word / Matn)")
        root.addWidget(ribbon)

        desk = QWidget(); desk.setStyleSheet("background-color: #EAEEF4;")
        dl = QHBoxLayout(desk); dl.setContentsMargins(24, 18, 24, 18)
        dl.addStretch()

        self.editor = QTextEdit()
        self.editor.setMinimumWidth(780)
        self.editor.setMaximumWidth(860)
        self.editor.setFont(QFont("Calibri", 12))
        self.editor.setStyleSheet("""
            QTextEdit {
                background-color: #FFFFFF; color: #111827;
                border: 1px solid #CBD5E1; border-radius: 4px;
                padding: 44px 52px; selection-background-color: #BFDBFE;
            }
        """)
        self.editor.textChanged.connect(self._on_text_changed)
        dl.addWidget(self.editor, 1)
        dl.addStretch()
        root.addWidget(desk, 1)

        bar = QFrame(); bar.setObjectName("BottomBar")
        bl = QHBoxLayout(bar); bl.setContentsMargins(14, 0, 14, 0)
        self.status_lbl = QLabel("Hujjat tayyor"); self.status_lbl.setStyleSheet("color:#475569; font-size:12px;")
        bl.addWidget(self.status_lbl, 1)
        self.word_count_lbl = QLabel("So'zlar: 0 | Belgilar: 0"); self.word_count_lbl.setStyleSheet("font-weight:700; color:#1E293B; font-size:12px;")
        bl.addWidget(self.word_count_lbl)
        root.addWidget(bar)

    def _on_text_changed(self):
        self.modified = True
        txt = self.editor.toPlainText()
        words = len(txt.split()) if txt.strip() else 0
        self.word_count_lbl.setText(f"So'zlar: {words} | Belgilar: {len(txt)}")

    def _merge_char_fmt(self, **kwargs):
        fmt = QTextCharFormat()
        if "font_family" in kwargs: fmt.setFontFamilies([kwargs["font_family"]])
        if "size" in kwargs: fmt.setFontPointSize(kwargs["size"])
        if "bold" in kwargs: fmt.setFontWeight(QFont.Weight.Bold if kwargs["bold"] else QFont.Weight.Normal)
        if "italic" in kwargs: fmt.setFontItalic(kwargs["italic"])
        if "underline" in kwargs: fmt.setFontUnderline(kwargs["underline"])
        if "color" in kwargs: fmt.setForeground(QBrush(kwargs["color"]))
        if "bg" in kwargs: fmt.setBackground(QBrush(kwargs["bg"]))
        cursor = self.editor.textCursor()
        if not cursor.hasSelection():
            self.editor.mergeCurrentCharFormat(fmt)
        else:
            cursor.mergeCharFormat(fmt)
        self.editor.setFocus()

    def _on_font_size(self, text):
        try:
            v = float(text)
            if 5 <= v <= 144:
                self._merge_char_fmt(size=v)
        except ValueError:
            pass

    def _toggle_bold(self):
        cur = self.editor.currentCharFormat().fontWeight() == QFont.Weight.Bold
        self._merge_char_fmt(bold=not cur)

    def _toggle_italic(self):
        self._merge_char_fmt(italic=not self.editor.currentCharFormat().fontItalic())

    def _toggle_underline(self):
        self._merge_char_fmt(underline=not self.editor.currentCharFormat().fontUnderline())

    def _pick_text_color(self):
        c = QColorDialog.getColor(QColor("#111827"), self, "Matn rangi")
        if c.isValid(): self._merge_char_fmt(color=c)

    def _pick_bg_color(self):
        c = QColorDialog.getColor(QColor("#FEF08A"), self, "Marker rangi")
        if c.isValid(): self._merge_char_fmt(bg=c)

    def _apply_heading(self, idx):
        sizes = {0: (12.0, False), 1: (22.0, True), 2: (17.0, True), 3: (14.0, True)}
        sz, bd = sizes.get(idx, (12.0, False))
        self._merge_char_fmt(size=sz, bold=bd)

    def insert_bullet_list(self):
        self.editor.textCursor().insertList(QTextListFormat.Style.ListDisc)

    def insert_table(self):
        rows, ok1 = QInputDialog.getInt(self, "Jadval qo'shish", "Qatorlar soni:", 3, 1, 50)
        if not ok1: return
        cols, ok2 = QInputDialog.getInt(self, "Jadval qo'shish", "Ustunlar soni:", 3, 1, 20)
        if not ok2: return
        fmt = QTextTableFormat(); fmt.setBorder(1); fmt.setCellPadding(6); fmt.setCellSpacing(0)
        self.editor.textCursor().insertTable(rows, cols, fmt)

    def insert_image(self):
        path, _ = QFileDialog.getOpenFileName(
            self, "Rasm tanlang", "", "Images (*.png *.jpg *.jpeg *.bmp)"
        )
        if not path:
            return
        try:
            with open(path, "rb") as f:
                raw = f.read()
            img = QImage.fromData(raw)
            if img.isNull():
                QMessageBox.warning(self, "Xatolik", "Rasm faylini o'qib bo'lmadi.")
                return

            name = f"img_{uuid.uuid4().hex}.png"
            self.embedded_images[name] = raw

            if img.width() > 540:
                img = img.scaledToWidth(540, Qt.TransformationMode.SmoothTransformation)

            res_url = QUrl(name)
            self.editor.document().addResource(
                int(QTextDocument.ResourceType.ImageResource.value),
                res_url,
                img,
            )
            fmt = QTextImageFormat()
            fmt.setName(res_url.toString())
            fmt.setWidth(float(img.width()))
            fmt.setHeight(float(img.height()))
            self.editor.textCursor().insertImage(fmt)
            self.modified = True
            self.status_lbl.setText(f"Rasm qo'shildi: {os.path.basename(path)}")
        except Exception as e:
            QMessageBox.critical(self, "Rasm qo'shishda xatolik", str(e))

    def find_text(self):
        q, ok = QInputDialog.getText(self, "Matn qidirish", "Qidiriladigan so'z:")
        if ok and q:
            if not self.editor.find(q):
                self.editor.moveCursor(QTextCursor.MoveOperation.Start)
                if not self.editor.find(q):
                    QMessageBox.information(self, "Qidirish", f"'{q}' topilmadi.")

    def _load_file(self, path: str):
        ext = os.path.splitext(path)[1].lower()
        self.editor.blockSignals(True)
        self.editor.clear()
        try:
            if ext == ".docx":
                doc = DocxDocument(path)
                cursor = self.editor.textCursor()
                first_block = True
                for child in doc.element.body.iterchildren():
                    tag = child.tag.split("}")[-1]
                    if tag == "p":
                        p = DocxParagraph(child, doc)
                        if not first_block:
                            cursor.insertBlock()
                        first_block = False

                        bfmt = QTextBlockFormat()
                        if p.alignment == WD_ALIGN_PARAGRAPH.CENTER: bfmt.setAlignment(Qt.AlignmentFlag.AlignCenter)
                        elif p.alignment == WD_ALIGN_PARAGRAPH.RIGHT: bfmt.setAlignment(Qt.AlignmentFlag.AlignRight)
                        elif p.alignment == WD_ALIGN_PARAGRAPH.JUSTIFY: bfmt.setAlignment(Qt.AlignmentFlag.AlignJustify)
                        else: bfmt.setAlignment(Qt.AlignmentFlag.AlignLeft)
                        cursor.setBlockFormat(bfmt)

                        sname = (p.style.name or "").lower() if p.style else ""
                        h_size = 20.0 if "heading 1" in sname else (16.0 if "heading 2" in sname else (14.0 if "heading 3" in sname else None))

                        for run in p.runs:
                            blips = run._element.findall(".//{http://schemas.openxmlformats.org/drawingml/2006/main}blip")
                            for blip in blips:
                                rid = blip.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed")
                                if rid and rid in doc.part.related_parts:
                                    blob = doc.part.related_parts[rid].blob
                                    img = QImage.fromData(blob)
                                    if not img.isNull():
                                        nm = f"img_{uuid.uuid4().hex}.png"
                                        self.embedded_images[nm] = blob
                                        if img.width() > 540:
                                            img = img.scaledToWidth(540, Qt.TransformationMode.SmoothTransformation)
                                        res_url = QUrl(nm)
                                        self.editor.document().addResource(
                                            int(QTextDocument.ResourceType.ImageResource.value),
                                            res_url,
                                            img,
                                        )
                                        ifmt = QTextImageFormat()
                                        ifmt.setName(res_url.toString())
                                        ifmt.setWidth(float(img.width()))
                                        ifmt.setHeight(float(img.height()))
                                        cursor.insertImage(ifmt)

                            if run.text:
                                cfmt = QTextCharFormat()
                                if run.font.name: cfmt.setFontFamilies([run.font.name])
                                if run.font.size: cfmt.setFontPointSize(run.font.size.pt)
                                elif h_size: cfmt.setFontPointSize(h_size)
                                else: cfmt.setFontPointSize(12.0)
                                if run.bold or h_size: cfmt.setFontWeight(QFont.Weight.Bold)
                                if run.italic: cfmt.setFontItalic(True)
                                if run.underline: cfmt.setFontUnderline(True)
                                if run.font.color and run.font.color.rgb:
                                    rgb = run.font.color.rgb
                                    cfmt.setForeground(QBrush(QColor(rgb[0], rgb[1], rgb[2])))
                                cursor.insertText(run.text, cfmt)

                    elif tag == "tbl":
                        tbl = DocxTable(child, doc)
                        rows, cols = len(tbl.rows), len(tbl.columns)
                        if rows > 0 and cols > 0:
                            if not first_block:
                                cursor.insertBlock()
                            first_block = False
                            tfmt = QTextTableFormat(); tfmt.setBorder(1); tfmt.setCellPadding(5); tfmt.setCellSpacing(0)
                            qtbl = cursor.insertTable(rows, cols, tfmt)
                            for ri in range(rows):
                                for ci in range(cols):
                                    qtbl.cellAt(ri, ci).firstCursorPosition().insertText(tbl.cell(ri, ci).text)
                            cursor.movePosition(QTextCursor.MoveOperation.End)
            elif ext in (".html", ".htm"):
                with open(path, "r", encoding="utf-8", errors="replace") as f:
                    self.editor.setHtml(f.read())
            else:
                with open(path, "r", encoding="utf-8", errors="replace") as f:
                    self.editor.setPlainText(f.read())
        except Exception as e:
            QMessageBox.critical(self, "Ochishda xatolik", str(e))
        self.editor.blockSignals(False)
        self._on_text_changed()
        self.modified = False

    def _save_to_docx(self, path: str):
        doc = DocxDocument()
        root = self.editor.document().rootFrame()
        it = root.begin()
        while not it.atEnd():
            frame = it.currentFrame()
            if isinstance(frame, QTextTable):
                rows, cols = frame.rows(), frame.columns()
                dtbl = doc.add_table(rows=rows, cols=cols)
                try:
                    dtbl.style = "Table Grid"
                except Exception:
                    pass
                for r in range(rows):
                    for c in range(cols):
                        cell = frame.cellAt(r, c)
                        cur = cell.firstCursorPosition()
                        cur.setPosition(cell.lastCursorPosition().position(), QTextCursor.MoveMode.KeepAnchor)
                        dtbl.cell(r, c).text = cur.selectedText().replace("\u2029", "\n")
            else:
                block = it.currentBlock()
                if block.isValid():
                    p = doc.add_paragraph()
                    al = block.blockFormat().alignment()
                    if al & Qt.AlignmentFlag.AlignCenter: p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    elif al & Qt.AlignmentFlag.AlignRight: p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                    elif al & Qt.AlignmentFlag.AlignJustify: p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

                    fit = block.begin()
                    while not fit.atEnd():
                        frag = fit.fragment()
                        if frag.isValid():
                            cfmt = frag.charFormat()
                            if cfmt.isImageFormat():
                                blob = self.embedded_images.get(cfmt.toImageFormat().name())
                                if blob:
                                    p.add_run().add_picture(io.BytesIO(blob), width=DocxInches(4.5))
                            else:
                                txt = frag.text()
                                if txt:
                                    run = p.add_run(txt)
                                    run.bold = cfmt.fontWeight() >= QFont.Weight.Bold
                                    run.italic = cfmt.fontItalic()
                                    run.underline = cfmt.fontUnderline()
                                    if cfmt.fontPointSize() > 0:
                                        run.font.size = DocxPt(cfmt.fontPointSize())
                                    fams = cfmt.fontFamilies()
                                    if fams:
                                        run.font.name = fams[0]
                                    fg = cfmt.foreground().color()
                                    if fg.isValid() and cfmt.foreground().style() != Qt.BrushStyle.NoBrush:
                                        run.font.color.rgb = DocxRGB(fg.red(), fg.green(), fg.blue())
                        fit += 1
            it += 1
        doc.save(path)

    def export_pdf(self):
        default_name = (os.path.splitext(self.file_path)[0] + ".pdf") if self.file_path else "hujjat.pdf"
        out, _ = QFileDialog.getSaveFileName(self, "PDF eksport", default_name, "PDF (*.pdf)")
        if not out: return
        if find_libreoffice():
            tmp_dir = tempfile.mkdtemp(prefix="docx_exp_", dir=APP_TEMP_ROOT)
            try:
                tmp_docx = os.path.join(tmp_dir, "doc.docx")
                self._save_to_docx(tmp_docx)
                pdf_res = libreoffice_convert(tmp_docx, "pdf", tmp_dir, timeout=45)
                if pdf_res and os.path.isfile(pdf_res):
                    shutil.copy2(pdf_res, out)
                    self.status_lbl.setText(f"✓ HD PDF ga saqlandi: {out}")
                    return
            finally:
                shutil.rmtree(tmp_dir, ignore_errors=True)

        writer = QPdfWriter(out)
        writer.setPageSize(QPageSize(QPageSize.PageSizeId.A4))
        writer.setPageMargins(QMarginsF(15, 15, 15, 15), QPageLayout.Unit.Millimeter)
        self.editor.document().print(writer)
        self.status_lbl.setText(f"PDF ga saqlandi: {out}")

    def save_file(self):
        if not self.file_path:
            return self.save_file_as()
        try:
            ext = os.path.splitext(self.file_path)[1].lower()
            if ext == ".docx":
                self._save_to_docx(self.file_path)
            elif ext in (".html", ".htm"):
                with open(self.file_path, "w", encoding="utf-8") as f:
                    f.write(self.editor.toHtml())
            else:
                with open(self.file_path, "w", encoding="utf-8") as f:
                    f.write(self.editor.toPlainText())
            self.modified = False
            self.status_lbl.setText(f"Saqlandi: {self.file_path}")
            self.title_changed.emit(os.path.basename(self.file_path))
            return True
        except Exception as e:
            QMessageBox.critical(self, "Saqlashda xatolik", str(e))
            return False

    def save_file_as(self):
        out, _ = QFileDialog.getSaveFileName(
            self, "Hujjatni saqlash", self.file_path or "hujjat.docx",
            "Word Hujjat (*.docx);;Matn Fayl (*.txt);;HTML (*.html)"
        )
        if not out: return False
        self.file_path = out
        return self.save_file()


# =========================================================
# 5. EXCEL (.XLSX, .XLS, .ODS, .CSV) JADVAL MODULI
# =========================================================

_SAFE_OPS = {
    ast.Add: operator.add, ast.Sub: operator.sub,
    ast.Mult: operator.mul, ast.Div: operator.truediv,
    ast.Pow: operator.pow, ast.USub: operator.neg, ast.UAdd: operator.pos,
}


def safe_eval_math(expr: str):
    node = ast.parse(expr, mode="eval").body
    def _eval(n):
        if isinstance(n, ast.Constant) and isinstance(n.value, (int, float)):
            return n.value
        if isinstance(n, ast.BinOp) and type(n.op) in _SAFE_OPS:
            return _SAFE_OPS[type(n.op)](_eval(n.left), _eval(n.right))
        if isinstance(n, ast.UnaryOp) and type(n.op) in _SAFE_OPS:
            return _SAFE_OPS[type(n.op)](_eval(n.operand))
        raise ValueError("Unsupported")
    return _eval(node)


class XLSXEditorWidget(QWidget):
    doc_type = "xlsx"
    accent_color = "#16A34A"
    title_changed = pyqtSignal(str)

    def __init__(self, file_path: str | None = None, parent=None):
        super().__init__(parent)
        self.file_path = file_path
        self.modified = False
        self.sheets: dict[str, QTableWidget] = {}
        self.sheet_order: list[str] = []
        self._build_ui()

        if file_path and os.path.exists(file_path):
            self._load_file(file_path)
        else:
            self._add_sheet("Varaq1", 40, 15)

    def _build_ui(self):
        root = QVBoxLayout(self); root.setContentsMargins(0, 0, 0, 0); root.setSpacing(0)

        ribbon = QTabWidget(); ribbon.setObjectName("RibbonTabs"); ribbon.setFixedHeight(98)
        t1 = QWidget(); h1 = QHBoxLayout(t1); h1.setContentsMargins(10, 4, 10, 4); h1.setSpacing(4)
        h1.addWidget(make_ribbon_btn("save", "Saqlash", self.save_file))
        h1.addWidget(make_ribbon_btn("save_as", "Boshqa nom", self.save_file_as))
        h1.addWidget(make_ribbon_btn("pdf_export", "PDF eksport", self.export_pdf))
        add_vsep(h1)
        h1.addWidget(make_ribbon_btn("row_add", "Qator +", self.add_row))
        h1.addWidget(make_ribbon_btn("col_add", "Ustun +", self.add_col))
        h1.addWidget(make_ribbon_btn("delete", "Qatorni o'chir", self.delete_row))
        add_vsep(h1)

        for txt, slot, tip in [
            ("B", self.toggle_bold, "Qalin"),
            ("I", self.toggle_italic, "Kursiv"),
            ("A▾", self.pick_fg_color, "Matn rangi"),
            ("🎨", self.pick_bg_color, "Katak foni"),
            ("Chap", lambda: self.set_align(Qt.AlignmentFlag.AlignLeft), "Chapga"),
            ("O'rta", lambda: self.set_align(Qt.AlignmentFlag.AlignCenter), "O'rtaga"),
            ("O'ng", lambda: self.set_align(Qt.AlignmentFlag.AlignRight), "O'ngga"),
            ("Auto-kenglik", self.autofit_cols, "Ustunlarni moslash"),
        ]:
            b = QPushButton(txt); b.setProperty("class", "NavBtn"); b.setToolTip(tip); b.setFixedHeight(32)
            b.clicked.connect(slot); h1.addWidget(b)
        h1.addStretch()
        ribbon.addTab(t1, "Jadval (Excel / CSV)")
        root.addWidget(ribbon)

        fbar = QFrame(); fbar.setStyleSheet("background:#FFFFFF; border-bottom:1px solid #D8DFE8;")
        fl = QHBoxLayout(fbar); fl.setContentsMargins(10, 5, 10, 5); fl.setSpacing(8)
        self.cell_addr = QLabel("A1")
        self.cell_addr.setFixedWidth(64); self.cell_addr.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.cell_addr.setStyleSheet("background:#F1F5F9; border:1px solid #CBD5E1; border-radius:4px; font-weight:700; padding:3px;")
        fl.addWidget(self.cell_addr)

        fx_lbl = QLabel("fx"); fx_lbl.setStyleSheet("color:#16A34A; font-style:italic; font-weight:900; font-size:14px;")
        fl.addWidget(fx_lbl)

        self.formula_input = QLineEdit()
        self.formula_input.setPlaceholderText("Qiymat yoki formula (masalan: =SUM(A1:A5) yoki =A1+B1*2)")
        self.formula_input.setStyleSheet("QLineEdit { border:1px solid #CBD5E1; border-radius:4px; padding:4px 8px; background:#F8FAFC; }")
        self.formula_input.returnPressed.connect(self._apply_formula_bar)
        fl.addWidget(self.formula_input, 1)
        root.addWidget(fbar)

        self.sheet_stack = QStackedWidget()
        root.addWidget(self.sheet_stack, 1)

        bar = QFrame(); bar.setObjectName("BottomBar")
        bl = QHBoxLayout(bar); bl.setContentsMargins(8, 0, 12, 0); bl.setSpacing(6)
        self.sheet_tabs = QTabBar()
        self.sheet_tabs.setExpanding(False)
        self.sheet_tabs.currentChanged.connect(self.sheet_stack.setCurrentIndex)
        bl.addWidget(self.sheet_tabs)

        btn_add_sh = QPushButton("+ Varaq"); btn_add_sh.setProperty("class", "NavBtn"); btn_add_sh.clicked.connect(self._prompt_new_sheet); bl.addWidget(btn_add_sh)
        btn_ren_sh = QPushButton("Nomlash"); btn_ren_sh.setProperty("class", "NavBtn"); btn_ren_sh.clicked.connect(self._rename_sheet); bl.addWidget(btn_ren_sh)
        btn_del_sh = QPushButton("✕"); btn_del_sh.setProperty("class", "NavBtn"); btn_del_sh.clicked.connect(self._delete_sheet); bl.addWidget(btn_del_sh)

        bl.addStretch()
        self.status_lbl = QLabel("Jadval tayyor"); self.status_lbl.setStyleSheet("color:#475569; font-size:12px;")
        bl.addWidget(self.status_lbl)
        root.addWidget(bar)

    def _current_table(self) -> QTableWidget | None:
        return self.sheet_stack.currentWidget()

    def _create_table_widget(self, rows: int, cols: int) -> QTableWidget:
        tbl = QTableWidget(rows, cols)
        tbl.setHorizontalHeaderLabels([get_column_letter(c + 1) for c in range(cols)])
        tbl.setStyleSheet("""
            QTableWidget { background:#FFFFFF; gridline-color:#E2E8F0; selection-background-color:#DCFCE7; selection-color:#0F172A; }
            QHeaderView::section { background:#F8FAFC; color:#475569; border:1px solid #E2E8F0; font-weight:700; padding:4px; }
        """)
        tbl.currentCellChanged.connect(self._on_cell_focus)
        tbl.itemChanged.connect(self._on_item_changed)
        return tbl

    def _add_sheet(self, name: str, rows=40, cols=15) -> QTableWidget:
        tbl = self._create_table_widget(rows, cols)
        self.sheets[name] = tbl
        self.sheet_order.append(name)
        self.sheet_stack.addWidget(tbl)
        idx = self.sheet_tabs.addTab(name)
        self.sheet_tabs.setCurrentIndex(idx)
        return tbl

    def _prompt_new_sheet(self):
        name, ok = QInputDialog.getText(self, "Yangi varaq", "Varaq nomi:", text=f"Varaq{len(self.sheet_order) + 1}")
        if ok and name.strip() and name.strip() not in self.sheets:
            self._add_sheet(name.strip())
            self.modified = True

    def _rename_sheet(self):
        idx = self.sheet_tabs.currentIndex()
        if idx < 0: return
        old = self.sheet_order[idx]
        new, ok = QInputDialog.getText(self, "Varaq nomini o'zgartirish", "Yangi nom:", text=old)
        if ok and new.strip() and new.strip() != old and new.strip() not in self.sheets:
            new = new.strip()
            self.sheets[new] = self.sheets.pop(old)
            self.sheet_order[idx] = new
            self.sheet_tabs.setTabText(idx, new)
            self.modified = True

    def _delete_sheet(self):
        if len(self.sheet_order) <= 1:
            QMessageBox.warning(self, "Ogohlantirish", "Oxirgi varaqni o'chirib bo'lmaydi.")
            return
        idx = self.sheet_tabs.currentIndex()
        name = self.sheet_order.pop(idx)
        tbl = self.sheets.pop(name)
        self.sheet_stack.removeWidget(tbl)
        tbl.deleteLater()
        self.sheet_tabs.removeTab(idx)
        self.modified = True

    def _on_cell_focus(self, row, col, *_):
        tbl = self._current_table()
        if not tbl or row < 0 or col < 0: return
        self.cell_addr.setText(f"{get_column_letter(col + 1)}{row + 1}")
        item = tbl.item(row, col)
        raw = item.data(Qt.ItemDataRole.UserRole) if item else None
        self.formula_input.setText(str(raw) if raw is not None else (item.text() if item else ""))

    def _apply_formula_bar(self):
        tbl = self._current_table()
        if not tbl: return
        r, c = tbl.currentRow(), tbl.currentColumn()
        if r < 0 or c < 0: return
        val = self.formula_input.text()
        item = tbl.item(r, c) or QTableWidgetItem()
        if tbl.item(r, c) is None:
            tbl.setItem(r, c, item)
        item.setText(val)

    def _eval_formula(self, tbl: QTableWidget, formula: str, depth=0):
        if depth > 12:
            return "#REF!"
        expr = formula.strip()[1:].strip()

        def cell_num(ref: str) -> float:
            m = re.match(r"^([A-Za-z]+)(\d+)$", ref.strip())
            if not m: return 0.0
            ci = column_index_from_string(m.group(1).upper()) - 1
            ri = int(m.group(2)) - 1
            if 0 <= ri < tbl.rowCount() and 0 <= ci < tbl.columnCount():
                it = tbl.item(ri, ci)
                if not it: return 0.0
                raw = it.data(Qt.ItemDataRole.UserRole)
                if isinstance(raw, str) and raw.startswith("="):
                    v = self._eval_formula(tbl, raw, depth + 1)
                    return float(v) if isinstance(v, (int, float)) else 0.0
                try:
                    return float(it.text().replace(",", "."))
                except ValueError:
                    return 0.0
            return 0.0

        def range_nums(rng: str) -> list[float]:
            parts = rng.split(":")
            if len(parts) != 2: return []
            m1 = re.match(r"^([A-Za-z]+)(\d+)$", parts[0].strip())
            m2 = re.match(r"^([A-Za-z]+)(\d+)$", parts[1].strip())
            if not m1 or not m2: return []
            c1, r1 = column_index_from_string(m1.group(1).upper()) - 1, int(m1.group(2)) - 1
            c2, r2 = column_index_from_string(m2.group(1).upper()) - 1, int(m2.group(2)) - 1
            nums = []
            for rr in range(min(r1, r2), max(r1, r2) + 1):
                for cc in range(min(c1, c2), max(c1, c2) + 1):
                    if 0 <= rr < tbl.rowCount() and 0 <= cc < tbl.columnCount():
                        it = tbl.item(rr, cc)
                        if it and it.text().strip():
                            try:
                                nums.append(float(it.text().replace(",", ".")))
                            except ValueError:
                                pass
            return nums

        def repl_func(m):
            fn = m.group(1).upper()
            vals = []
            for piece in m.group(2).split(","):
                piece = piece.strip()
                if ":" in piece:
                    vals.extend(range_nums(piece))
                elif re.match(r"^[A-Za-z]+\d+$", piece):
                    vals.append(cell_num(piece))
                else:
                    try: vals.append(float(piece))
                    except ValueError: pass
            if not vals: return "0"
            if fn == "SUM": return str(sum(vals))
            if fn in ("AVERAGE", "AVG"): return str(sum(vals) / len(vals))
            if fn == "MIN": return str(min(vals))
            if fn == "MAX": return str(max(vals))
            if fn == "COUNT": return str(len(vals))
            return "0"

        expr = re.sub(r"\b(SUM|AVERAGE|AVG|MIN|MAX|COUNT)\(([^)]+)\)", repl_func, expr, flags=re.IGNORECASE)
        expr = re.sub(r"\b([A-Za-z]+\d+)\b", lambda m: str(cell_num(m.group(1))), expr)
        try:
            res = safe_eval_math(expr)
            return int(res) if isinstance(res, float) and res.is_integer() else round(res, 4)
        except Exception:
            return None

    def _recalculate_sheet(self, tbl: QTableWidget):
        tbl.blockSignals(True)
        for r in range(tbl.rowCount()):
            for c in range(tbl.columnCount()):
                it = tbl.item(r, c)
                if not it: continue
                raw = it.data(Qt.ItemDataRole.UserRole)
                if isinstance(raw, str) and raw.startswith("="):
                    val = self._eval_formula(tbl, raw)
                    if val is not None:
                        it.setText(str(val))
        tbl.blockSignals(False)

    def _on_item_changed(self, item: QTableWidgetItem):
        tbl = item.tableWidget()
        txt = item.text()
        tbl.blockSignals(True)
        if txt.startswith("="):
            item.setData(Qt.ItemDataRole.UserRole, txt)
            val = self._eval_formula(tbl, txt)
            if val is not None:
                item.setText(str(val))
        else:
            item.setData(Qt.ItemDataRole.UserRole, None)
        tbl.blockSignals(False)
        self._recalculate_sheet(tbl)
        self.modified = True
        self._on_cell_focus(tbl.currentRow(), tbl.currentColumn())

    def _selected_items_or_create(self):
        tbl = self._current_table()
        if not tbl: return []
        items = []
        for idx in tbl.selectedIndexes():
            it = tbl.item(idx.row(), idx.column())
            if it is None:
                it = QTableWidgetItem("")
                tbl.setItem(idx.row(), idx.column(), it)
            items.append(it)
        return items

    def toggle_bold(self):
        for it in self._selected_items_or_create():
            f = it.font(); f.setBold(not f.bold()); it.setFont(f)
        self.modified = True

    def toggle_italic(self):
        for it in self._selected_items_or_create():
            f = it.font(); f.setItalic(not f.italic()); it.setFont(f)
        self.modified = True

    def pick_fg_color(self):
        c = QColorDialog.getColor(QColor("#111827"), self, "Matn rangi")
        if c.isValid():
            for it in self._selected_items_or_create():
                it.setForeground(QBrush(c))
            self.modified = True

    def pick_bg_color(self):
        c = QColorDialog.getColor(QColor("#DCFCE7"), self, "Katak foni")
        if c.isValid():
            for it in self._selected_items_or_create():
                it.setBackground(QBrush(c))
            self.modified = True

    def set_align(self, al):
        for it in self._selected_items_or_create():
            it.setTextAlignment(al | Qt.AlignmentFlag.AlignVCenter)
        self.modified = True

    def add_row(self):
        tbl = self._current_table()
        if tbl:
            tbl.insertRow(max(0, tbl.currentRow() + 1) if tbl.currentRow() >= 0 else tbl.rowCount())
            self.modified = True

    def delete_row(self):
        tbl = self._current_table()
        if tbl and tbl.rowCount() > 1 and tbl.currentRow() >= 0:
            tbl.removeRow(tbl.currentRow())
            self.modified = True

    def add_col(self):
        tbl = self._current_table()
        if tbl:
            tbl.insertColumn(tbl.columnCount())
            tbl.setHorizontalHeaderLabels([get_column_letter(c + 1) for c in range(tbl.columnCount())])
            self.modified = True

    def autofit_cols(self):
        tbl = self._current_table()
        if tbl: tbl.resizeColumnsToContents()

    def _load_file(self, path: str):
        ext = os.path.splitext(path)[1].lower()
        try:
            if ext == ".csv":
                with open(path, "r", encoding="utf-8-sig", errors="replace") as f:
                    rows = list(csv.reader(f))
                tbl = self._add_sheet("CSV", max(30, len(rows) + 5), max(12, max((len(r) for r in rows), default=1) + 3))
                tbl.blockSignals(True)
                for ri, row in enumerate(rows):
                    for ci, val in enumerate(row):
                        tbl.setItem(ri, ci, QTableWidgetItem(val))
                tbl.blockSignals(False)
            else:
                wb = openpyxl.load_workbook(path, data_only=False)
                wb_val = openpyxl.load_workbook(path, data_only=True)
                for name in wb.sheetnames:
                    ws = wb[name]
                    ws_val = wb_val[name]
                    tbl = self._add_sheet(name, max(35, ws.max_row + 10), max(14, ws.max_column + 5))
                    tbl.blockSignals(True)
                    for r in range(1, ws.max_row + 1):
                        for c in range(1, ws.max_column + 1):
                            cell = ws.cell(r, c)
                            cval = ws_val.cell(r, c).value
                            if cell.value is None and (not cell.fill or not cell.fill.fill_type):
                                continue
                            it = QTableWidgetItem()
                            if isinstance(cell.value, str) and cell.value.startswith("="):
                                it.setData(Qt.ItemDataRole.UserRole, cell.value)
                                it.setText("" if cval is None else str(cval))
                            else:
                                it.setText("" if cell.value is None else str(cell.value))

                            if cell.font:
                                f = it.font()
                                if cell.font.bold: f.setBold(True)
                                if cell.font.italic: f.setItalic(True)
                                it.setFont(f)
                                if cell.font.color and isinstance(cell.font.color.rgb, str) and len(cell.font.color.rgb) >= 6:
                                    hx = cell.font.color.rgb[-6:]
                                    if hx != "000000":
                                        it.setForeground(QBrush(QColor("#" + hx)))
                            if cell.fill and cell.fill.fill_type == "solid" and cell.fill.fgColor:
                                rgb = cell.fill.fgColor.rgb
                                if isinstance(rgb, str) and len(rgb) >= 6 and rgb != "00000000":
                                    it.setBackground(QBrush(QColor("#" + rgb[-6:])))
                            if cell.alignment and cell.alignment.horizontal:
                                mp = {"center": Qt.AlignmentFlag.AlignCenter, "right": Qt.AlignmentFlag.AlignRight}
                                if cell.alignment.horizontal in mp:
                                    it.setTextAlignment(mp[cell.alignment.horizontal] | Qt.AlignmentFlag.AlignVCenter)
                            tbl.setItem(r - 1, c - 1, it)
                    tbl.blockSignals(False)
                    self._recalculate_sheet(tbl)
                wb.close(); wb_val.close()
                self.sheet_tabs.setCurrentIndex(0)
        except Exception as e:
            QMessageBox.critical(self, "Jadvalni ochishda xatolik", str(e))
            if not self.sheet_order:
                self._add_sheet("Varaq1")
        self.modified = False

    def _build_workbook(self) -> openpyxl.Workbook:
        wb = openpyxl.Workbook()
        wb.remove(wb.active)
        for name in self.sheet_order:
            ws = wb.create_sheet(title=name)
            tbl = self.sheets[name]
            for r in range(tbl.rowCount()):
                for c in range(tbl.columnCount()):
                    it = tbl.item(r, c)
                    if not it: continue
                    raw = it.data(Qt.ItemDataRole.UserRole)
                    txt = raw if isinstance(raw, str) and raw.startswith("=") else it.text()
                    has_bg = it.background().style() != Qt.BrushStyle.NoBrush
                    if not txt and not has_bg:
                        continue
                    cell = ws.cell(r + 1, c + 1)
                    if isinstance(txt, str) and txt.startswith("="):
                        cell.value = txt
                    else:
                        try:
                            cell.value = float(txt) if "." in txt else int(txt)
                        except ValueError:
                            cell.value = txt
                    f = it.font()
                    fg = it.foreground().color()
                    fg_hex = fg.name().lstrip("#") if it.foreground().style() != Qt.BrushStyle.NoBrush else None
                    if f.bold or f.italic or fg_hex:
                        cell.font = XLFont(bold=f.bold(), italic=f.italic(), color=fg_hex)
                    if has_bg:
                        bg_hex = it.background().color().name().lstrip("#")
                        cell.fill = XLFill(start_color=bg_hex, end_color=bg_hex, fill_type="solid")
                    al = it.textAlignment()
                    if al & Qt.AlignmentFlag.AlignCenter: cell.alignment = XLAlign(horizontal="center")
                    elif al & Qt.AlignmentFlag.AlignRight: cell.alignment = XLAlign(horizontal="right")
        return wb

    def export_pdf(self):
        out, _ = QFileDialog.getSaveFileName(self, "PDF eksport", "jadval.pdf", "PDF (*.pdf)")
        if not out: return
        if find_libreoffice():
            tmp_dir = tempfile.mkdtemp(prefix="xlsx_exp_", dir=APP_TEMP_ROOT)
            try:
                tmp_xlsx = os.path.join(tmp_dir, "sheet.xlsx")
                self._build_workbook().save(tmp_xlsx)
                pdf_res = libreoffice_convert(tmp_xlsx, "pdf", tmp_dir, timeout=45)
                if pdf_res and os.path.isfile(pdf_res):
                    shutil.copy2(pdf_res, out)
                    self.status_lbl.setText(f"✓ HD PDF ga saqlandi: {out}")
                    return
            finally:
                shutil.rmtree(tmp_dir, ignore_errors=True)

        tbl = self._current_table()
        if not tbl: return
        max_r, max_c = 1, 1
        for r in range(tbl.rowCount()):
            for c in range(tbl.columnCount()):
                it = tbl.item(r, c)
                if it and it.text().strip():
                    max_r, max_c = max(max_r, r + 1), max(max_c, c + 1)
        html = ["<html><head><style>table{border-collapse:collapse;width:100%;font-family:Arial;font-size:9pt;} td{border:1px solid #94A3B8;padding:4px 6px;}</style></head><body><table>"]
        for r in range(max_r):
            html.append("<tr>")
            for c in range(max_c):
                it = tbl.item(r, c)
                txt = (it.text() if it else "").replace("&", "&amp;").replace("<", "&lt;")
                html.append(f"<td>{txt}</td>")
            html.append("</tr>")
        html.append("</table></body></html>")
        doc = QTextDocument(); doc.setHtml("".join(html))
        writer = QPdfWriter(out)
        writer.setPageSize(QPageSize(QPageSize.PageSizeId.A4))
        writer.setPageOrientation(QPageLayout.Orientation.Landscape)
        writer.setPageMargins(QMarginsF(10, 10, 10, 10), QPageLayout.Unit.Millimeter)
        doc.print(writer)
        self.status_lbl.setText(f"PDF ga saqlandi: {out}")

    def save_file(self):
        if not self.file_path:
            return self.save_file_as()
        try:
            ext = os.path.splitext(self.file_path)[1].lower()
            if ext == ".csv":
                tbl = self._current_table()
                with open(self.file_path, "w", encoding="utf-8-sig", newline="") as f:
                    w = csv.writer(f)
                    max_r, max_c = 0, 0
                    for r in range(tbl.rowCount()):
                        for c in range(tbl.columnCount()):
                            if tbl.item(r, c) and tbl.item(r, c).text().strip():
                                max_r, max_c = max(max_r, r + 1), max(max_c, c + 1)
                    for r in range(max_r):
                        w.writerow([tbl.item(r, c).text() if tbl.item(r, c) else "" for c in range(max_c)])
            else:
                self._build_workbook().save(self.file_path)
            self.modified = False
            self.status_lbl.setText(f"Saqlandi: {self.file_path}")
            self.title_changed.emit(os.path.basename(self.file_path))
            return True
        except Exception as e:
            QMessageBox.critical(self, "Saqlashda xatolik", str(e))
            return False

    def save_file_as(self):
        out, _ = QFileDialog.getSaveFileName(self, "Jadvalni saqlash", self.file_path or "jadval.xlsx", "Excel (*.xlsx);;CSV (*.csv)")
        if not out: return False
        self.file_path = out
        return self.save_file()


# =========================================================
# 6. ASOSIY WPS USLUBIDAGI OYNA
# =========================================================

APP_STYLESHEET = """
QMainWindow {
    background-color: #EAEEF4;
    font-family: 'Segoe UI', Arial, sans-serif;
}
#BrandTitle {
    color: #FFFFFF; font-size: 14px; font-weight: 800; padding-left: 6px;
}
QPushButton#QuickTopBtn {
    background-color: rgba(255, 255, 255, 0.18);
    color: white; border: none; border-radius: 6px;
    padding: 5px 12px; font-size: 12px; font-weight: 700;
}
QPushButton#QuickTopBtn:hover { background-color: rgba(255, 255, 255, 0.30); }

QTabWidget#MainDocTabs::pane { border: none; }
QTabWidget#MainDocTabs QTabBar { background-color: #DDE3EC; }
QTabWidget#MainDocTabs QTabBar::tab {
    background-color: #E8EDF4; color: #475569;
    padding: 7px 14px; margin-right: 2px; margin-top: 4px;
    border-top-left-radius: 8px; border-top-right-radius: 8px;
    font-size: 12px; font-weight: 600;
}
QTabWidget#MainDocTabs QTabBar::tab:selected {
    background-color: #FFFFFF; color: #0F172A; font-weight: 700;
}

QTabWidget#RibbonTabs::pane { border: none; border-bottom: 1px solid #D8DFE8; background: #FFFFFF; }
QTabWidget#RibbonTabs QTabBar { background: #F8FAFC; }
QTabWidget#RibbonTabs QTabBar::tab {
    background: transparent; color: #475569;
    padding: 6px 18px; font-size: 12px; font-weight: 700;
    border: none; border-bottom: 2px solid transparent;
}
QTabWidget#RibbonTabs QTabBar::tab:selected {
    color: #0F172A; background: #FFFFFF; border-bottom: 3px solid #E23A2E;
}

QToolButton[class="RibbonBtn"] {
    background: transparent; border: 1px solid transparent;
    border-radius: 8px; padding: 4px 8px; color: #334155;
    font-size: 11px; font-weight: 600; min-width: 60px;
}
QToolButton[class="RibbonBtn"]:hover { background: #F1F5F9; border: 1px solid #E2E8F0; }
QToolButton[class="RibbonBtn"]:checked { background: #FFF0EE; border: 1px solid #F5A39B; color: #C92A20; font-weight: 700; }

#LeftPanel { background: #F8FAFC; border-right: 1px solid #D8DFE8; }
#PanelHeader { color: #475569; font-size: 11px; font-weight: 800; padding: 9px 12px; border-bottom: 1px solid #E2E8F0; }
QListWidget#ThumbList { background: #F8FAFC; border: none; outline: none; padding: 6px; }
QListWidget#ThumbList::item {
    background: #FFFFFF; border: 2px solid #E2E8F0; border-radius: 8px;
    margin: 4px; padding: 5px; color: #334155; font-size: 11px; font-weight: 700;
}
QListWidget#ThumbList::item:selected { background: #FFF5F5; border: 2px solid #E23A2E; color: #C92A20; }

#RightPanel { background: #FFFFFF; border-left: 1px solid #D8DFE8; }
QLabel[class="SectionLabel"] { color: #64748B; font-size: 10px; font-weight: 800; margin-top: 6px; }
QDoubleSpinBox, QSpinBox { background: #F8FAFC; border: 1px solid #CBD5E1; border-radius: 6px; padding: 4px 6px; font-size: 12px; }
QPushButton#BoldBtn { background: #F8FAFC; border: 1px solid #CBD5E1; border-radius: 6px; padding: 5px; font-weight: 800; color: #334155; }
QPushButton#BoldBtn:checked { background: #FFF0EE; border: 1px solid #E23A2E; color: #E23A2E; }

#BottomBar { background: #FFFFFF; border-top: 1px solid #D8DFE8; min-height: 34px; max-height: 34px; }
QPushButton[class="NavBtn"] {
    background: #F1F5F9; border: 1px solid #CBD5E1; border-radius: 5px;
    padding: 3px 9px; color: #334155; font-size: 12px; font-weight: 600;
}
QPushButton[class="NavBtn"]:hover { background: #E2E8F0; }
QSlider::groove:horizontal { height: 4px; background: #CBD5E1; border-radius: 2px; }
QSlider::handle:horizontal { background: #E23A2E; width: 13px; height: 13px; margin: -5px 0; border-radius: 6px; }
"""


class OfficeStudioWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("MyOffice Studio — Cheklovsiz Office va PDF")
        self.resize(1380, 860)
        self.setAcceptDrops(True)
        self.setStyleSheet(APP_STYLESHEET)

        self._build_ui()
        self._bind_shortcuts()

    def _build_ui(self):
        root = QWidget()
        self.setCentralWidget(root)
        lay = QVBoxLayout(root); lay.setContentsMargins(0, 0, 0, 0); lay.setSpacing(0)

        self.brand_bar = QFrame()
        self.brand_bar.setFixedHeight(42)
        self._set_brand_color("#E23A2E")
        bl = QHBoxLayout(self.brand_bar); bl.setContentsMargins(14, 0, 14, 0); bl.setSpacing(10)

        self.logo_pill = QLabel("WPS")
        self.logo_pill.setStyleSheet("background:white; color:#E23A2E; font-weight:900; font-size:11px; padding:3px 7px; border-radius:4px;")
        bl.addWidget(self.logo_pill)

        title = QLabel("MyOffice Studio")
        title.setObjectName("BrandTitle")
        bl.addWidget(title)

        self.mode_badge = QLabel("Cheklovsiz Office & PDF")
        self.mode_badge.setStyleSheet("color:rgba(255,255,255,0.92); background:rgba(0,0,0,0.16); border-radius:10px; padding:3px 12px; font-size:12px;")
        bl.addWidget(self.mode_badge)
        bl.addStretch()

        btn_new = QPushButton("+ Yangi")
        btn_new.setObjectName("QuickTopBtn"); btn_new.setCursor(Qt.CursorShape.PointingHandCursor)
        menu = QMenu(self)
        menu.addAction("PowerPoint Taqdimot (.pptx)", lambda: self.create_new("pptx"))
        menu.addAction("Word Hujjat (.docx)", lambda: self.create_new("docx"))
        menu.addAction("Excel Jadval (.xlsx)", lambda: self.create_new("xlsx"))
        menu.addAction("Bo'sh PDF (.pdf)", lambda: self.create_new("pdf"))
        btn_new.setMenu(menu)
        bl.addWidget(btn_new)

        btn_open = QPushButton("Ochish (Ctrl+O)")
        btn_open.setObjectName("QuickTopBtn"); btn_open.setCursor(Qt.CursorShape.PointingHandCursor)
        btn_open.clicked.connect(self.open_file_dialog)
        bl.addWidget(btn_open)

        btn_save = QPushButton("Saqlash (Ctrl+S)")
        btn_save.setObjectName("QuickTopBtn"); btn_save.setCursor(Qt.CursorShape.PointingHandCursor)
        btn_save.clicked.connect(self.save_current_tab)
        bl.addWidget(btn_save)
        lay.addWidget(self.brand_bar)

        self.tabs = QTabWidget()
        self.tabs.setObjectName("MainDocTabs")
        self.tabs.setTabsClosable(True)
        self.tabs.setMovable(True)
        self.tabs.tabCloseRequested.connect(self.close_tab)
        self.tabs.currentChanged.connect(self.on_tab_changed)
        lay.addWidget(self.tabs, 1)

        self.tabs.addTab(self._build_home_dashboard(), "🏠 Bosh sahifa")
        self.tabs.tabBar().setTabButton(0, QTabBar.ButtonPosition.RightSide, None)

    def _set_brand_color(self, hex_color: str):
        self.brand_bar.setStyleSheet(f"background-color: {hex_color};")

    def _build_home_dashboard(self):
        page = QWidget(); page.setStyleSheet("background-color: #EAEEF4;")
        vl = QVBoxLayout(page); vl.setAlignment(Qt.AlignmentFlag.AlignCenter); vl.setSpacing(20)

        h1 = QLabel("MyOffice Studio")
        h1.setStyleSheet("color:#0F172A; font-size:28px; font-weight:900;")
        h1.setAlignment(Qt.AlignmentFlag.AlignCenter)
        vl.addWidget(h1)

        sub = QLabel("PDF, PowerPoint (.pptx/.ppt), Word (.docx/.doc), Excel (.xlsx/.xls) va rasmlarni cheklovlarsiz tahrirlang")
        sub.setStyleSheet("color:#475569; font-size:14px;")
        sub.setAlignment(Qt.AlignmentFlag.AlignCenter)
        vl.addWidget(sub)

        lo_ok = find_libreoffice() is not None
        engine_pill = QLabel(
            "✓ LibreOffice HD Dvijogi ulandi — PowerPoint va barcha Office formatlari to'liq aniqlikda ochiladi"
            if lo_ok else
            "⚠ LibreOffice topilmadi — HD PowerPoint va eski .ppt/.doc/.xls fayllar uchun LibreOffice o'rnating"
        )
        engine_pill.setAlignment(Qt.AlignmentFlag.AlignCenter)
        engine_pill.setStyleSheet(
            "background:#DCFCE7; color:#166534; border:1px solid #86EFAC; border-radius:12px; padding:6px 16px; font-size:12px; font-weight:700;"
            if lo_ok else
            "background:#FEF3C7; color:#92400E; border:1px solid #FDE68A; border-radius:12px; padding:6px 16px; font-size:12px; font-weight:700;"
        )
        vl.addWidget(engine_pill, 0, Qt.AlignmentFlag.AlignCenter)

        cards_row = QHBoxLayout(); cards_row.setSpacing(16); cards_row.setAlignment(Qt.AlignmentFlag.AlignCenter)
        specs = [
            ("PPTX", "PowerPoint", "HD slaydlar, matn,\nrasm va F5 namoyish", "#EA580C", "#FFF7ED", "pptx"),
            ("DOCX", "Word Hujjat", "Matn, jadval va\nrasmli hujjatlar", "#2563EB", "#EFF6FF", "docx"),
            ("XLSX", "Excel Jadval", "Formulalar va ko'p\nvaraqli jadvallar", "#16A34A", "#F0FDF4", "xlsx"),
            ("PDF", "PDF Editor", "Matn, imzo, marker\nva sahifalar", "#E23A2E", "#FFF5F5", "pdf"),
        ]
        for code, title, desc, color, bg, kind in specs:
            btn = QPushButton()
            btn.setFixedSize(195, 175)
            btn.setCursor(Qt.CursorShape.PointingHandCursor)
            btn.setStyleSheet(f"""
                QPushButton {{ background: #FFFFFF; border: 2px solid #E2E8F0; border-radius: 16px; }}
                QPushButton:hover {{ border: 2px solid {color}; background: {bg}; }}
            """)
            cl = QVBoxLayout(btn); cl.setAlignment(Qt.AlignmentFlag.AlignCenter); cl.setSpacing(8)
            badge = QLabel(code)
            badge.setFixedSize(62, 42); badge.setAlignment(Qt.AlignmentFlag.AlignCenter)
            badge.setStyleSheet(f"background:{color}; color:white; border-radius:10px; font-size:15px; font-weight:900; border:none;")
            cl.addWidget(badge, 0, Qt.AlignmentFlag.AlignCenter)
            lt = QLabel(title); lt.setStyleSheet("color:#0F172A; font-size:15px; font-weight:800; border:none;")
            cl.addWidget(lt, 0, Qt.AlignmentFlag.AlignCenter)
            ld = QLabel(desc); ld.setAlignment(Qt.AlignmentFlag.AlignCenter); ld.setStyleSheet("color:#64748B; font-size:11px; border:none;")
            cl.addWidget(ld, 0, Qt.AlignmentFlag.AlignCenter)
            btn.clicked.connect(lambda checked, k=kind: self.create_new(k))
            cards_row.addWidget(btn)
        vl.addLayout(cards_row)

        drop_card = QFrame()
        drop_card.setFixedSize(828, 122)
        drop_card.setStyleSheet("QFrame { background:#FFFFFF; border:2px dashed #94A3B8; border-radius:16px; }")
        dl = QHBoxLayout(drop_card); dl.setContentsMargins(28, 16, 28, 16)
        info = QLabel("Istalgan faylni (.pptx, .ppt, .docx, .doc, .xlsx, .xls, .pdf, .csv, .png) shu oynaga sudrab tashlang\nyoki kompyuterdan tanlang")
        info.setStyleSheet("border:none; color:#334155; font-size:14px; font-weight:600;")
        dl.addWidget(info, 1)

        open_btn = QPushButton("Fayl ochish")
        open_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        open_btn.setStyleSheet("QPushButton { background:#E23A2E; color:white; border:none; border-radius:10px; padding:14px 30px; font-size:14px; font-weight:800; } QPushButton:hover { background:#C62828; }")
        open_btn.clicked.connect(self.open_file_dialog)
        dl.addWidget(open_btn)
        vl.addWidget(drop_card, 0, Qt.AlignmentFlag.AlignCenter)
        return page

    def _bind_shortcuts(self):
        QShortcut(QKeySequence("Ctrl+O"), self, self.open_file_dialog)
        QShortcut(QKeySequence("Ctrl+S"), self, self.save_current_tab)
        QShortcut(QKeySequence("Ctrl+W"), self, lambda: self.close_tab(self.tabs.currentIndex()))

    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()

    def dropEvent(self, event):
        for url in event.mimeData().urls():
            path = url.toLocalFile()
            if os.path.isfile(path):
                self.open_path(path)

    def create_new(self, kind: str):
        if kind == "pptx":
            w, label = PPTXEditorWidget(), "🟠 Yangi taqdimot.pptx"
        elif kind == "docx":
            w, label = DOCXEditorWidget(), "🔵 Yangi hujjat.docx"
        elif kind == "xlsx":
            w, label = XLSXEditorWidget(), "🟢 Yangi jadval.xlsx"
        else:
            w, label = PDFEditorWidget(), "🔴 Yangi.pdf"
        self._register_editor_tab(w, label)

    def open_file_dialog(self):
        paths, _ = QFileDialog.getOpenFileNames(self, "Fayl tanlang", "", ALL_OPEN_FILTER)
        for p in paths:
            self.open_path(p)

    def open_path(self, path: str):
        ext = os.path.splitext(path)[1].lower()
        name = os.path.basename(path)
        try:
            # Eski yoki OpenDocument formatlarni LibreOffice orqali avtomatik zamonaviy formatga o'girish
            if ext in LEGACY_CONVERT_MAP:
                target_ext = LEGACY_CONVERT_MAP[ext]
                if not find_libreoffice():
                    QMessageBox.information(
                        self, "LibreOffice kerak",
                        f"'{name}' ({ext}) formatini ochish uchun bepul LibreOffice dasturini o'rnating."
                    )
                    return
                QApplication.setOverrideCursor(Qt.CursorShape.WaitCursor)
                conv_dir = tempfile.mkdtemp(prefix="legacy_", dir=APP_TEMP_ROOT)
                converted = libreoffice_convert(path, target_ext, conv_dir, timeout=60)
                QApplication.restoreOverrideCursor()
                if not converted:
                    QMessageBox.critical(self, "Xatolik", f"'{name}' faylini konvertatsiya qilib bo'lmadi.")
                    return
                path = converted
                ext = "." + target_ext
                name = os.path.splitext(name)[0] + ext

            if ext in SUPPORTED_PPTX_EXTS:
                w, prefix = PPTXEditorWidget(path), "🟠 "
            elif ext in SUPPORTED_DOCX_EXTS:
                w, prefix = DOCXEditorWidget(path), "🔵 "
            elif ext in SUPPORTED_XLSX_EXTS:
                w, prefix = XLSXEditorWidget(path), "🟢 "
            elif ext in SUPPORTED_PDF_EXTS or ext in SUPPORTED_IMG_EXTS:
                w, prefix = PDFEditorWidget(path), "🔴 "
            else:
                w, prefix = DOCXEditorWidget(path), "📄 "

            self._register_editor_tab(w, prefix + name)
        except Exception as e:
            QApplication.restoreOverrideCursor()
            QMessageBox.critical(self, "Faylni ochib bo'lmadi", f"{name}\n\nXatolik: {e}")

    def _register_editor_tab(self, widget, label: str):
        idx = self.tabs.addTab(widget, label)
        prefix = label.split(" ")[0] + " "
        widget.title_changed.connect(lambda new_name, w=widget, pf=prefix: self._rename_tab_for(w, pf + new_name))
        self.tabs.setCurrentIndex(idx)

    def _rename_tab_for(self, widget, new_label):
        idx = self.tabs.indexOf(widget)
        if idx >= 0:
            self.tabs.setTabText(idx, new_label)

    def on_tab_changed(self, idx):
        w = self.tabs.widget(idx)
        color = getattr(w, "accent_color", "#E23A2E")
        self._set_brand_color(color)
        self.logo_pill.setStyleSheet(f"background:white; color:{color}; font-weight:900; font-size:11px; padding:3px 7px; border-radius:4px;")
        labels = {"pptx": "PowerPoint HD Tahrirlagich", "docx": "Word / Matn Tahrirlagich", "xlsx": "Excel Jadval Tahrirlagich", "pdf": "PDF Tahrirlagich"}
        self.mode_badge.setText(labels.get(getattr(w, "doc_type", ""), "Cheklovsiz Office & PDF"))

    def save_current_tab(self):
        w = self.tabs.currentWidget()
        if hasattr(w, "save_file"):
            w.save_file()

    def close_tab(self, idx):
        if idx <= 0:
            return
        w = self.tabs.widget(idx)
        if getattr(w, "modified", False):
            ans = QMessageBox.question(
                self, "Saqlanmagan o'zgarishlar",
                f"'{self.tabs.tabText(idx)}' faylidagi o'zgarishlarni saqlaysizmi?",
                QMessageBox.StandardButton.Save | QMessageBox.StandardButton.Discard | QMessageBox.StandardButton.Cancel,
            )
            if ans == QMessageBox.StandardButton.Cancel:
                return
            if ans == QMessageBox.StandardButton.Save and hasattr(w, "save_file"):
                if not w.save_file():
                    return
        if hasattr(w, "cleanup"):
            w.cleanup()
        self.tabs.removeTab(idx)
        w.deleteLater()

    def closeEvent(self, event):
        for i in range(self.tabs.count() - 1, 0, -1):
            w = self.tabs.widget(i)
            if getattr(w, "modified", False):
                self.tabs.setCurrentIndex(i)
                ans = QMessageBox.question(
                    self, "Chiqishdan oldin saqlash",
                    f"'{self.tabs.tabText(i)}' saqlanmagan. Saqlaysizmi?",
                    QMessageBox.StandardButton.Save | QMessageBox.StandardButton.Discard | QMessageBox.StandardButton.Cancel,
                )
                if ans == QMessageBox.StandardButton.Cancel:
                    event.ignore()
                    return
                if ans == QMessageBox.StandardButton.Save and hasattr(w, "save_file"):
                    if not w.save_file():
                        event.ignore()
                        return
        for i in range(self.tabs.count() - 1, 0, -1):
            w = self.tabs.widget(i)
            if hasattr(w, "cleanup"):
                w.cleanup()
        event.accept()


def resource_path(filename: str) -> str:
    """Faylni ham oddiy Python ishga tushganda, ham PyInstaller .exe ichidan topadi."""
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, filename)


def apply_windows_taskbar_icon(window, ico_path: str):
    """Windows Taskbar va oyna burchagiga .ico faylni to'g'ridan-to'g'ri majburan o'rnatadi."""
    if sys.platform != "win32" or not ico_path or not os.path.isfile(ico_path):
        return
    try:
        import ctypes
        from ctypes import wintypes

        user32 = ctypes.windll.user32
        user32.LoadImageW.argtypes = [
            wintypes.HINSTANCE, wintypes.LPCWSTR, wintypes.UINT,
            ctypes.c_int, ctypes.c_int, wintypes.UINT,
        ]
        user32.LoadImageW.restype = wintypes.HANDLE

        user32.SendMessageW.argtypes = [
            wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM,
        ]
        user32.SendMessageW.restype = ctypes.c_ssize_t

        IMAGE_ICON = 1
        LR_LOADFROMFILE = 0x00000010
        WM_SETICON = 0x0080
        ICON_SMALL = 0
        ICON_BIG = 1

        hwnd = int(window.winId())
        hicon_big = user32.LoadImageW(None, ico_path, IMAGE_ICON, 48, 48, LR_LOADFROMFILE)
        hicon_small = user32.LoadImageW(None, ico_path, IMAGE_ICON, 16, 16, LR_LOADFROMFILE)
        if hicon_big:
            user32.SendMessageW(hwnd, WM_SETICON, ICON_BIG, hicon_big)
        if hicon_small:
            user32.SendMessageW(hwnd, WM_SETICON, ICON_SMALL, hicon_small)
    except Exception:
        pass


if __name__ == "__main__":
    if sys.platform == "win32":
        try:
            import ctypes
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("MyOfficeStudio.App.4")
        except Exception:
            pass

    app = QApplication(sys.argv)
    app.setStyle("Fusion")

    ico_path = resource_path("office_icon.ico")
    icon = QIcon(ico_path) if os.path.isfile(ico_path) else build_app_icon()
    if icon.isNull():
        icon = build_app_icon()
    app.setWindowIcon(icon)

    win = OfficeStudioWindow()
    win.setWindowIcon(icon)
    win.show()
    apply_windows_taskbar_icon(win, ico_path)

    for arg in sys.argv[1:]:
        if os.path.isfile(arg):
            win.open_path(arg)

    sys.exit(app.exec())