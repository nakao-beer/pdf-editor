#!/usr/bin/env python3
"""
PDFテキスト追加＆編集ツール（モダンUI・縦連続スクロール・サムネイル一覧対応版）
- 全ページ縦連続スクロール表示（ページ間の余白・枠・影付き、ホイールでページをまたいで滑らかに移動）
- 左側ページサムネイル一覧パネル（開閉可能・クリックでジャンプ・スクロール連動・ドラッグ並べ替え・右クリックで回転/削除）
- ペイント風の範囲選択・切り取り・コピー・貼り付け（Ctrl+X/C/V・ツールバー・右クリック・青い枠内の直接ドラッグ移動・白抜き対応）
- Excel風テキストボックス（枠付き・塗りつぶし／塗りつぶしなし・枠線の色・直接文字編集・8つまみリサイズ）
- Excel風の図形（四角形・楕円）の追加・移動・リサイズ・塗りつぶし・枠線の色
- 文字追加・編集（サイズ・フォント・太字・色・配置）
- ズーム（拡大・縮小・幅に合わせる・全体表示）・Ctrl+ホイールでズーム・Shift+ホイールで横スクロール
- ページ回転・削除・並べ替え・PDF結合・保存（上書き／別名保存）
- 日本語フォント対応（Windows / macOS / Linux）
"""

import sys
import os
import math
import json
import datetime
import shutil
import tempfile
import platform
import hashlib
import base64
import uuid

try:
    from PySide6.QtWidgets import (
        QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout, QFormLayout,
        QPushButton, QFileDialog, QLabel, QLineEdit, QSpinBox, QDoubleSpinBox,
        QGraphicsView, QGraphicsScene, QGraphicsPixmapItem, QGraphicsTextItem,
        QGraphicsRectItem, QMessageBox, QComboBox, QCheckBox, QColorDialog,
        QToolBar, QStatusBar, QGraphicsItem, QStyle, QStyleOptionGraphicsItem,
        QDialog, QDialogButtonBox, QListWidget, QListWidgetItem, QAbstractItemView,
        QRubberBand, QMenu, QSplitter, QToolButton, QFrame, QSizePolicy,
        QAbstractSpinBox, QInputDialog
    )
    from PySide6.QtGui import (
        QPixmap, QImage, QFont, QFontDatabase, QFontMetricsF, QColor, QPainter,
        QTextOption, QAction, QPen, QBrush, QCursor, QPainterPath,
        QPainterPathStroker, QPolygonF, QMouseEvent, QIcon, QPageLayout, QDrag,
        QGuiApplication
    )
    from PySide6.QtCore import (
        Qt, QRectF, QPointF, QPoint, QRect, QSize, QTimer, QEvent,
        QBuffer, QIODevice, QByteArray, QMimeData, QSettings
    )
    try:
        from PySide6.QtPrintSupport import QPrinter, QPrintDialog
    except ImportError:
        QPrinter = None
        QPrintDialog = None
    import fitz
except ImportError as e:
    print(f"必要なライブラリが入ってへんよ: {e}")
    print("pip install PySide6 PyMuPDF")
    sys.exit(1)


HANDLE = 8  # リサイズ用のつまみの大きさ（画面上のピクセル）
MIN_BOX_WIDTH = 80.0
MIN_BOX_HEIGHT = 36.0
DEFAULT_FILL_COLOR = QColor(255, 255, 255)  # 初期の塗りつぶし色は白
DEFAULT_BORDER_COLOR = QColor(30, 30, 30)  # 初期の枠線の色
MIN_SHAPE_WIDTH = 30.0
MIN_SHAPE_HEIGHT = 30.0
DEFAULT_SHAPE_WIDTH = 140.0
DEFAULT_SHAPE_HEIGHT = 80.0
MIN_IMAGE_WIDTH = 20.0
MIN_IMAGE_HEIGHT = 20.0
DEFAULT_SHAPE_LINE_WIDTH = 1.5   # 四角形・楕円の初期の線の太さ（PDF上のポイント）
DEFAULT_BOX_BORDER_WIDTH = 1.0   # テキストボックス枠線の初期の太さ（PDF上のポイント）
MIN_LINE_THICKNESS = 0.5
MAX_LINE_THICKNESS = 20.0
DEFAULT_ARROW_COLOR = QColor(220, 30, 30)  # 矢印の初期色は目立つ赤
DEFAULT_ARROW_THICKNESS = 2.5  # 矢印の初期の太さ（PDF上のポイント）
MIN_ARROW_THICKNESS = MIN_LINE_THICKNESS
MAX_ARROW_THICKNESS = MAX_LINE_THICKNESS
DEFAULT_STAMP_COLOR = QColor("#D92B2B")  # 印鑑・日付印の初期色（朱色）
MM_TO_PT = 72.0 / 25.4
MERGE_MIME_TYPE = "application/x-pdfeditor-merge-pages" 
# 別ウィンドウ（別プロセスの PDFEditor.exe 同士も含む）へページをドラッグ結合するための専用形式
WINDOW_PAGE_DRAG_MIME = "application/x-pdfeditor-window-pages"
WINDOW_PAGE_DRAG_MAX_BYTES = 300 * 1024 * 1024  # ドラッグで運べるPDFデータの上限
ARROW_RENDER_SCALE = 2.0  # 画面表示の倍率（PDFTextAdder.render_scale と同じ）
DEFAULT_ARROW_LENGTH = 160.0  # クリックだけで置いたときの矢印の長さ（シーン座標）
PAGE_GAP = 28.0       # 連続表示時のページ間の縦余白（シーン座標）
SCENE_MARGIN = 24.0   # シーン外周の余白（シーン座標）
THUMB_WIDTH = 104     # 左側サムネイル画像の最大幅
THUMB_HEIGHT = 140    # 左側サムネイル画像の最大高さ
_UNSET = object()


def resource_path(relative_path):
    """PyInstaller単一exe実行時(_MEIPASS)と通常.py実行時の両方で同梱ファイルのパスを返す。"""
    base_dir = getattr(sys, "_MEIPASS", None)
    if base_dir:
        candidate = os.path.join(base_dir, relative_path)
        if os.path.exists(candidate):
            return candidate
    return os.path.join(os.path.dirname(os.path.abspath(__file__)), relative_path)


def load_app_icon():
    """同梱または同フォルダの app_icon.ico からQIconを読み込む。見つからなければ空のQIcon。"""
    ico = resource_path("app_icon.ico")
    if os.path.exists(ico):
        return QIcon(ico)
    return QIcon()


def extract_startup_pdf_arg(argv):
    """コマンドライン引数から最初に渡されたPDFファイルパスを取り出す（Qtオプションは無視）。"""
    skip_next = False
    for arg in argv[1:]:
        if skip_next:
            skip_next = False
            continue
        if not arg:
            continue
        if arg in ("-platform", "-style", "-stylesheet", "-widgetcount", "-qwindowgeometry", "-qwindowtitle"):
            skip_next = True
            continue
        if arg.startswith("-"):
            continue
        cleaned = arg.strip().strip('"').strip("'")
        if cleaned:
            return os.path.abspath(os.path.expanduser(cleaned))
    return None

# つまみの名前と、マウスカーソルの形
HANDLE_CURSORS = {
    "tl": Qt.SizeFDiagCursor, "br": Qt.SizeFDiagCursor,
    "tr": Qt.SizeBDiagCursor, "bl": Qt.SizeBDiagCursor,
    "l": Qt.SizeHorCursor, "r": Qt.SizeHorCursor,
    "t": Qt.SizeVerCursor, "b": Qt.SizeVerCursor,
}


def find_font_file(family, bold=False):
    """選んだフォントのファイルを、パソコンの種類に合わせて探す。"""
    candidates = []
    system = platform.system()
    windows_fonts = {
        "Yu Gothic": ["YuGothR.ttc", "YuGothM.ttc"],
        "MS Gothic": ["msgothic.ttc"],
        "Meiryo": ["meiryo.ttc"],
        "Yu Mincho": ["yumin.ttf"],
        "Arial": ["arial.ttf"],
        "Times New Roman": ["times.ttf"],
        "Courier New": ["cour.ttf"],
        "Calibri": ["calibri.ttf"],
        "Verdana": ["verdana.ttf"],
    }
    windows_bold = {
        "Yu Gothic": ["YuGothB.ttc"],
        "MS Gothic": ["msgothic.ttc"],
        "Meiryo": ["meiryob.ttc"],
        "Yu Mincho": ["yumindb.ttf"],
        "Arial": ["arialbd.ttf"],
        "Times New Roman": ["timesbd.ttf"],
        "Courier New": ["courbd.ttf"],
        "Calibri": ["calibrib.ttf"],
        "Verdana": ["verdanab.ttf"],
    }
    if system == "Windows":
        folder = os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts")
        names = []
        if bold:
            names += windows_bold.get(family, [])
        names += windows_fonts.get(family, [])
        candidates += [os.path.join(folder, n) for n in names]
    elif system == "Darwin":
        mac = {
            "Yu Gothic": ["/System/Library/Fonts/ヒラギノ角ゴシック W3.ttc"],
            "MS Gothic": ["/System/Library/Fonts/ヒラギノ角ゴシック W3.ttc"],
            "Meiryo": ["/System/Library/Fonts/ヒラギノ角ゴシック W3.ttc"],
            "Yu Mincho": ["/System/Library/Fonts/ヒラギノ明朝 ProN.ttc"],
            "Arial": ["/System/Library/Fonts/Supplemental/Arial.ttf"],
            "Times New Roman": ["/System/Library/Fonts/Supplemental/Times New Roman.ttf"],
            "Courier New": ["/System/Library/Fonts/Supplemental/Courier New.ttf"],
            "Verdana": ["/System/Library/Fonts/Supplemental/Verdana.ttf"],
        }
        candidates += mac.get(family, [])
    else:
        linux_regular = {
            "Yu Gothic": ["/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc"],
            "MS Gothic": ["/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc"],
            "Meiryo": ["/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc"],
            "Yu Mincho": ["/usr/share/fonts/opentype/noto/NotoSerifCJK-Regular.ttc"],
        }
        linux_bold = {
            "Yu Gothic": ["/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc"],
            "MS Gothic": ["/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc"],
            "Meiryo": ["/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc"],
            "Yu Mincho": ["/usr/share/fonts/opentype/noto/NotoSerifCJK-Bold.ttc"],
        }
        if bold:
            candidates += linux_bold.get(family, [])
        candidates += linux_regular.get(family, [])

    for path in candidates:
        if os.path.exists(path):
            return path

    return None


def japanese_fallback_font(bold=False):
    paths = []
    if bold:
        paths += [
            r"C:\Windows\Fonts\YuGothB.ttc",
            r"C:\Windows\Fonts\meiryob.ttc",
            "/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc",
        ]
    paths += [
        r"C:\Windows\Fonts\YuGothR.ttc",
        r"C:\Windows\Fonts\msgothic.ttc",
        r"C:\Windows\Fonts\meiryo.ttc",
        "/System/Library/Fonts/ヒラギノ角ゴシック W3.ttc",
        "/Library/Fonts/Arial Unicode.ttf",
        "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
    ]
    for path in paths:
        if os.path.exists(path):
            return path
    return None



def _best_stamp_font_family():
    """印鑑・日付印に適した明朝体／日本語フォント名を返す。"""
    preferred = [
        "Yu Mincho", "MS Mincho", "BIZ UDPMincho", "Noto Serif CJK JP",
        "Hiragino Mincho ProN", "IPAMincho", "TakaoMincho",
        "Yu Gothic", "Meiryo", "Noto Sans CJK JP", "MS Gothic",
    ]
    try:
        available = set(QFontDatabase.families())
        for name in preferred:
            if name in available:
                return name
    except Exception:
        pass
    return "Yu Mincho"


def format_japanese_era_date(d=None):
    """日付を和暦略記（例: R8.12.21）に変換する。"""
    if d is None:
        d = datetime.date.today()
    if d >= datetime.date(2019, 5, 1):
        yr = d.year - 2018
        return f"R{yr}.{d.month:02d}.{d.day:02d}"
    if d >= datetime.date(1989, 1, 8):
        yr = d.year - 1988
        return f"H{yr}.{d.month:02d}.{d.day:02d}"
    return d.strftime("%Y.%m.%d")


def _fit_font_size(family, text, max_w, max_h, bold=True, min_px=10, max_px=260):
    """指定の枠 (max_w x max_h) に収まる最大のフォントサイズ（ピクセル）を二分探索で求める。"""
    if not text:
        return min_px
    lo, hi = int(min_px), int(max(min_px, max_px))
    best = lo
    while lo <= hi:
        mid = (lo + hi) // 2
        f = QFont(family)
        f.setPixelSize(mid)
        f.setBold(bold)
        fm = QFontMetricsF(f)
        rect = fm.tightBoundingRect(text)
        w = max(fm.horizontalAdvance(text), rect.width())
        h = max(fm.height() * 0.92, rect.height())
        if w <= max_w and h <= max_h:
            best = mid
            lo = mid + 1
        else:
            hi = mid - 1
    return best


def _qimage_to_png_bytes(image: QImage) -> bytes:
    ba = QByteArray()
    buf = QBuffer(ba)
    buf.open(QIODevice.WriteOnly)
    image.save(buf, "PNG")
    buf.close()
    return bytes(ba.data())


def render_hanko_png(name: str, color=None, size_px: int = 512) -> bytes:
    """伝統的な丸印（縦書き／4文字は2x2）を透過背景の高解像度PNGで生成する。"""
    text = (name or "").strip() or "印"
    if len(text) > 4:
        text = text[:4]
    col = QColor(color) if isinstance(color, QColor) and color.isValid() else QColor(DEFAULT_STAMP_COLOR)

    img = QImage(size_px, size_px, QImage.Format_ARGB32_Premultiplied)
    img.fill(Qt.transparent)
    painter = QPainter(img)
    painter.setRenderHint(QPainter.Antialiasing, True)
    painter.setRenderHint(QPainter.TextAntialiasing, True)

    stroke = max(4.0, size_px * 0.044)
    margin = stroke / 2.0 + size_px * 0.03
    diameter = size_px - margin * 2.0
    cx = size_px / 2.0
    cy = size_px / 2.0
    inner_r = diameter / 2.0 - stroke * 0.65

    pen = QPen(col, stroke)
    painter.setPen(pen)
    painter.setBrush(Qt.NoBrush)
    painter.drawEllipse(QRectF(margin, margin, diameter, diameter))

    family = _best_stamp_font_family()
    painter.setPen(col)
    n = len(text)
    if n == 1:
        box_w = inner_r * 1.38
        box_h = inner_r * 1.38
        px = _fit_font_size(family, text, box_w, box_h, bold=True, max_px=int(inner_r * 1.45))
        f = QFont(family)
        f.setPixelSize(px)
        f.setBold(True)
        painter.setFont(f)
        painter.drawText(QRectF(cx - box_w / 2, cy - box_h / 2, box_w, box_h), Qt.AlignCenter, text)
    elif n in (2, 3):
        usable_h = inner_r * (1.56 if n == 2 else 1.72)
        slot_h = usable_h / n
        top_y = cy - usable_h / 2.0
        for i, ch in enumerate(text):
            slot_cy = top_y + slot_h * (i + 0.5)
            dy = abs(slot_cy - cy)
            chord_w = 2.0 * math.sqrt(max(1.0, inner_r * inner_r - dy * dy)) * 0.78
            px = _fit_font_size(family, ch, chord_w, slot_h * 0.94, bold=True, max_px=int(slot_h * 1.05))
            f = QFont(family)
            f.setPixelSize(px)
            f.setBold(True)
            painter.setFont(f)
            painter.drawText(QRectF(cx - chord_w / 2, top_y + slot_h * i, chord_w, slot_h), Qt.AlignCenter, ch)
    else:
        cell = inner_r * 0.78
        coords = [
            (cx + cell * 0.04, cy - cell * 0.96, text[0]),
            (cx + cell * 0.04, cy + cell * 0.02, text[1]),
            (cx - cell * 0.96, cy - cell * 0.96, text[2]),
            (cx - cell * 0.96, cy + cell * 0.02, text[3]),
        ]
        px = min(
            _fit_font_size(family, ch, cell * 0.90, cell * 0.90, bold=True, max_px=int(cell * 0.95))
            for _, _, ch in coords
        )
        f = QFont(family)
        f.setPixelSize(px)
        f.setBold(True)
        painter.setFont(f)
        for rx, ry, ch in coords:
            painter.drawText(QRectF(rx, ry, cell * 0.92, cell * 0.94), Qt.AlignCenter, ch)

    painter.end()
    return _qimage_to_png_bytes(img)


def render_date_stamp_png(dept: str, date_text: str, name: str, color=None, size_px: int = 512) -> bytes:
    """日付印（データー印：上段＝部署名・中段＝日付・下段＝名前）を透過背景の高解像度PNGで生成する。"""
    dept_s = (dept or "").strip()
    date_s = (date_text or "").strip()
    name_s = (name or "").strip()
    col = QColor(color) if isinstance(color, QColor) and color.isValid() else QColor(DEFAULT_STAMP_COLOR)

    img = QImage(size_px, size_px, QImage.Format_ARGB32_Premultiplied)
    img.fill(Qt.transparent)
    painter = QPainter(img)
    painter.setRenderHint(QPainter.Antialiasing, True)
    painter.setRenderHint(QPainter.TextAntialiasing, True)

    stroke = max(3.5, size_px * 0.036)
    line_w = max(2.5, size_px * 0.024)
    margin = stroke / 2.0 + size_px * 0.03
    diameter = size_px - margin * 2.0
    cx = size_px / 2.0
    cy = size_px / 2.0
    radius = diameter / 2.0
    inner_r = radius - stroke * 0.55

    painter.setPen(QPen(col, stroke))
    painter.setBrush(Qt.NoBrush)
    painter.drawEllipse(QRectF(margin, margin, diameter, diameter))

    band_dy = inner_r * 0.30
    y_top = cy - band_dy
    y_bot = cy + band_dy
    chord_half = math.sqrt(max(1.0, radius * radius - band_dy * band_dy)) - stroke * 0.15
    painter.setPen(QPen(col, line_w))
    painter.drawLine(QPointF(cx - chord_half, y_top), QPointF(cx + chord_half, y_top))
    painter.drawLine(QPointF(cx - chord_half, y_bot), QPointF(cx + chord_half, y_bot))

    family = _best_stamp_font_family()
    painter.setPen(col)

    if dept_s:
        top_center_y = (cy - inner_r + y_top) / 2.0 + inner_r * 0.07
        dy_top = abs(top_center_y - cy)
        max_w = 2.0 * math.sqrt(max(1.0, inner_r * inner_r - dy_top * dy_top)) * 0.84
        max_h = (y_top - (cy - inner_r)) * 0.68
        px = _fit_font_size(family, dept_s, max_w, max_h, bold=True, min_px=12, max_px=int(max_h * 0.95))
        f = QFont(family)
        f.setPixelSize(px)
        f.setBold(True)
        painter.setFont(f)
        painter.drawText(QRectF(cx - max_w / 2.0, top_center_y - max_h / 2.0, max_w, max_h), Qt.AlignCenter, dept_s)

    if date_s:
        mid_w = 2.0 * chord_half * 0.88
        mid_h = (y_bot - y_top) * 0.78
        px = _fit_font_size(family, date_s, mid_w, mid_h, bold=True, min_px=12, max_px=int(mid_h * 0.92))
        f = QFont(family)
        f.setPixelSize(px)
        f.setBold(True)
        painter.setFont(f)
        painter.drawText(QRectF(cx - mid_w / 2.0, y_top + (y_bot - y_top - mid_h) / 2.0, mid_w, mid_h), Qt.AlignCenter, date_s)

    if name_s:
        bot_center_y = (y_bot + cy + inner_r) / 2.0 - inner_r * 0.07
        dy_bot = abs(bot_center_y - cy)
        max_w = 2.0 * math.sqrt(max(1.0, inner_r * inner_r - dy_bot * dy_bot)) * 0.84
        max_h = ((cy + inner_r) - y_bot) * 0.68
        px = _fit_font_size(family, name_s, max_w, max_h, bold=True, min_px=12, max_px=int(max_h * 0.95))
        f = QFont(family)
        f.setPixelSize(px)
        f.setBold(True)
        painter.setFont(f)
        painter.drawText(QRectF(cx - max_w / 2.0, bot_center_y - max_h / 2.0, max_w, max_h), Qt.AlignCenter, name_s)

    painter.end()
    return _qimage_to_png_bytes(img)


class HankoDialog(QDialog):
    """印鑑（丸印）の設定とリアルタイムプレビューを行うダイアログ。"""

    def __init__(self, initial_name="中尾", initial_color=None, initial_mm=16.0, parent=None):
        super().__init__(parent)
        self.setWindowTitle("印鑑（丸印）を作成")
        self.setMinimumWidth(360)
        self.stamp_color = QColor(initial_color) if isinstance(initial_color, QColor) and initial_color.isValid() else QColor(DEFAULT_STAMP_COLOR)
        self.png_bytes = b""

        root = QVBoxLayout(self)
        root.setSpacing(10)

        hint = QLabel("名前（1〜4文字）を入れると、ハンコ風の丸印を作れるで！")
        hint.setWordWrap(True)
        hint.setStyleSheet("color: #334155;")
        root.addWidget(hint)

        form = QFormLayout()
        self.name_edit = QLineEdit(initial_name or "中尾")
        self.name_edit.setMaxLength(4)
        self.name_edit.setPlaceholderText("例: 中尾（1〜4文字）")
        self.name_edit.textChanged.connect(self._refresh_preview)
        form.addRow("名前（1〜4文字）:", self.name_edit)

        self.size_spin = QDoubleSpinBox()
        self.size_spin.setRange(8.0, 50.0)
        self.size_spin.setSingleStep(1.0)
        self.size_spin.setDecimals(1)
        self.size_spin.setSuffix(" mm")
        self.size_spin.setValue(float(initial_mm))
        self.size_spin.valueChanged.connect(self._refresh_preview)
        form.addRow("大きさ:", self.size_spin)

        color_row = QHBoxLayout()
        self.color_btn = QPushButton("色を選ぶ")
        self.color_btn.clicked.connect(self._pick_color)
        color_row.addWidget(self.color_btn)
        btn_vermilion = QPushButton("朱色に戻す")
        btn_vermilion.clicked.connect(self._reset_color)
        color_row.addWidget(btn_vermilion)
        color_row.addStretch(1)
        form.addRow("印鑑の色:", color_row)
        root.addLayout(form)

        preview_frame = QFrame()
        preview_frame.setStyleSheet("background: #ffffff; border: 1px solid #cbd5e1; border-radius: 6px;")
        pv_lay = QVBoxLayout(preview_frame)
        pv_lay.setAlignment(Qt.AlignCenter)
        self.preview_label = QLabel()
        self.preview_label.setFixedSize(160, 160)
        self.preview_label.setAlignment(Qt.AlignCenter)
        pv_lay.addWidget(self.preview_label)
        root.addWidget(preview_frame)

        btns = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        btns.button(QDialogButtonBox.Ok).setText("PDFに押す")
        btns.button(QDialogButtonBox.Cancel).setText("キャンセル")
        btns.accepted.connect(self.accept)
        btns.rejected.connect(self.reject)
        root.addWidget(btns)

        self._update_color_btn()
        self._refresh_preview()

    def _update_color_btn(self):
        self.color_btn.setStyleSheet(
            f"background-color: {self.stamp_color.name()}; color: #ffffff; font-weight: bold; padding: 4px 10px;"
        )

    def _pick_color(self):
        c = QColorDialog.getColor(self.stamp_color, self, "印鑑の色")
        if c.isValid():
            self.stamp_color = QColor(c)
            self._update_color_btn()
            self._refresh_preview()

    def _reset_color(self):
        self.stamp_color = QColor(DEFAULT_STAMP_COLOR)
        self._update_color_btn()
        self._refresh_preview()

    def _refresh_preview(self):
        self.png_bytes = render_hanko_png(self.name_edit.text(), self.stamp_color, size_px=512)
        pm = QPixmap()
        pm.loadFromData(self.png_bytes, "PNG")
        self.preview_label.setPixmap(pm.scaled(148, 148, Qt.KeepAspectRatio, Qt.SmoothTransformation))

    def result_values(self):
        return {
            "name": self.name_edit.text().strip() or "印",
            "color": QColor(self.stamp_color),
            "size_mm": float(self.size_spin.value()),
            "png_bytes": self.png_bytes,
        }


class DateStampDialog(QDialog):
    """日付印（データー印：部署名・日付・名前）の設定とリアルタイムプレビューを行うダイアログ。"""

    def __init__(self, initial_dept="営業部", initial_date=None, initial_name="中尾",
                 initial_color=None, initial_mm=24.0, parent=None):
        super().__init__(parent)
        self.setWindowTitle("日付印（データー印）を作成")
        self.setMinimumWidth(400)
        self.stamp_color = QColor(initial_color) if isinstance(initial_color, QColor) and initial_color.isValid() else QColor(DEFAULT_STAMP_COLOR)
        self.png_bytes = b""
        today = datetime.date.today()
        default_date = initial_date if initial_date else today.strftime("%Y.%m.%d")

        root = QVBoxLayout(self)
        root.setSpacing(10)

        hint = QLabel("上段に部署名、中段に日付、下段に名前が入った日付印を作れるで！")
        hint.setWordWrap(True)
        hint.setStyleSheet("color: #334155;")
        root.addWidget(hint)

        form = QFormLayout()
        self.dept_edit = QLineEdit(initial_dept or "")
        self.dept_edit.setPlaceholderText("例: 営業部")
        self.dept_edit.textChanged.connect(self._refresh_preview)
        form.addRow("上段（部署名）:", self.dept_edit)

        self.date_edit = QLineEdit(default_date)
        self.date_edit.setPlaceholderText("例: 2026.12.21 / R8.12.21")
        self.date_edit.textChanged.connect(self._refresh_preview)
        form.addRow("中段（日付）:", self.date_edit)

        fmt_row = QHBoxLayout()
        btn_west = QPushButton(f"西暦 ({today.strftime('%Y.%m.%d')})")
        btn_west.clicked.connect(lambda: self.date_edit.setText(today.strftime("%Y.%m.%d")))
        btn_era = QPushButton(f"和暦 ({format_japanese_era_date(today)})")
        btn_era.clicked.connect(lambda: self.date_edit.setText(format_japanese_era_date(today)))
        btn_short = QPushButton(f"短縮 ({today.strftime("'%y.%m.%d")})")
        btn_short.setToolTip("西暦の下2桁で表示します（例: '26.12.21）")
        btn_short.clicked.connect(lambda: self.date_edit.setText(today.strftime("'%y.%m.%d")))
        btn_slash = QPushButton(f"スラッシュ ({today.strftime('%Y/%m/%d')})")
        btn_slash.clicked.connect(lambda: self.date_edit.setText(today.strftime("%Y/%m/%d")))
        fmt_row.addWidget(btn_west)
        fmt_row.addWidget(btn_short)
        fmt_row.addWidget(btn_era)
        fmt_row.addWidget(btn_slash)
        form.addRow("日付書式:", fmt_row)

        self.name_edit = QLineEdit(initial_name or "")
        self.name_edit.setPlaceholderText("例: 中尾")
        self.name_edit.textChanged.connect(self._refresh_preview)
        form.addRow("下段（名前）:", self.name_edit)

        self.size_spin = QDoubleSpinBox()
        self.size_spin.setRange(12.0, 60.0)
        self.size_spin.setSingleStep(1.0)
        self.size_spin.setDecimals(1)
        self.size_spin.setSuffix(" mm")
        self.size_spin.setValue(float(initial_mm))
        self.size_spin.valueChanged.connect(self._refresh_preview)
        form.addRow("大きさ:", self.size_spin)

        color_row = QHBoxLayout()
        self.color_btn = QPushButton("色を選ぶ")
        self.color_btn.clicked.connect(self._pick_color)
        color_row.addWidget(self.color_btn)
        btn_vermilion = QPushButton("朱色に戻す")
        btn_vermilion.clicked.connect(self._reset_color)
        color_row.addWidget(btn_vermilion)
        color_row.addStretch(1)
        form.addRow("印鑑の色:", color_row)
        root.addLayout(form)

        preview_frame = QFrame()
        preview_frame.setStyleSheet("background: #ffffff; border: 1px solid #cbd5e1; border-radius: 6px;")
        pv_lay = QVBoxLayout(preview_frame)
        pv_lay.setAlignment(Qt.AlignCenter)
        self.preview_label = QLabel()
        self.preview_label.setFixedSize(180, 180)
        self.preview_label.setAlignment(Qt.AlignCenter)
        pv_lay.addWidget(self.preview_label)
        root.addWidget(preview_frame)

        btns = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        btns.button(QDialogButtonBox.Ok).setText("PDFに押す")
        btns.button(QDialogButtonBox.Cancel).setText("キャンセル")
        btns.accepted.connect(self.accept)
        btns.rejected.connect(self.reject)
        root.addWidget(btns)

        self._update_color_btn()
        self._refresh_preview()

    def _update_color_btn(self):
        self.color_btn.setStyleSheet(
            f"background-color: {self.stamp_color.name()}; color: #ffffff; font-weight: bold; padding: 4px 10px;"
        )

    def _pick_color(self):
        c = QColorDialog.getColor(self.stamp_color, self, "日付印の色")
        if c.isValid():
            self.stamp_color = QColor(c)
            self._update_color_btn()
            self._refresh_preview()

    def _reset_color(self):
        self.stamp_color = QColor(DEFAULT_STAMP_COLOR)
        self._update_color_btn()
        self._refresh_preview()

    def _refresh_preview(self):
        self.png_bytes = render_date_stamp_png(
            self.dept_edit.text(), self.date_edit.text(), self.name_edit.text(),
            self.stamp_color, size_px=512,
        )
        pm = QPixmap()
        pm.loadFromData(self.png_bytes, "PNG")
        self.preview_label.setPixmap(pm.scaled(168, 168, Qt.KeepAspectRatio, Qt.SmoothTransformation))

    def result_values(self):
        return {
            "dept": self.dept_edit.text().strip(),
            "date": self.date_edit.text().strip(),
            "name": self.name_edit.text().strip(),
            "color": QColor(self.stamp_color),
            "size_mm": float(self.size_spin.value()),
            "png_bytes": self.png_bytes,
        }


class BoxTextItem(QGraphicsTextItem):
    """テキストボックスの中の文字。クリックして直接編集できる。"""

    def __init__(self, text, parent_box):
        super().__init__(text, parent_box)
        self.box = parent_box
        self.setTextInteractionFlags(Qt.TextEditorInteraction)
        self.setFlag(QGraphicsItem.ItemIsFocusable, True)
        self.document().setDocumentMargin(2)

    def mousePressEvent(self, event):
        # つまみの上をクリックしたときは、文字編集ではなく親ボックスのリサイズを優先する
        parent_pos = self.mapToParent(event.pos())
        if self.box.handle_at(parent_pos):
            event.ignore()
            return
        super().mousePressEvent(event)

    def focusInEvent(self, event):
        super().focusInEvent(event)
        scene = self.scene()
        if scene is not None and not self.box.isSelected():
            scene.clearSelection()
            self.box.setSelected(True)
        self.box.notify_editing_state(True)

    def keyPressEvent(self, event):
        # Escキーで文字の編集を終える
        if event.key() == Qt.Key_Escape:
            self.clearFocus()
            event.accept()
            return
        super().keyPressEvent(event)

    def focusOutEvent(self, event):
        super().focusOutEvent(event)
        self.box.update()
        self.box.notify_editing_state(False)


class TextBoxGroup(QGraphicsRectItem):
    """Excel風テキストボックス（枠 + 文字 + 塗りつぶし/透明 + 8方向リサイズ + 直接編集）

    QGraphicsItemGroup は中の部品にマウスやキーの操作を渡さないため、
    枠の四角形そのものを親にして、文字をその子にしている。
    """

    def __init__(self, text="テキスト", width=180, height=50, fill_color=_UNSET,
                 font=None, text_color=None, alignment=Qt.AlignLeft, owner=None,
                 border_color=None, v_alignment="top", border_width=DEFAULT_BOX_BORDER_WIDTH):
        super().__init__(0, 0, float(width), float(height))
        self.owner = owner
        self.setFlag(QGraphicsItem.ItemIsMovable, True)
        self.setFlag(QGraphicsItem.ItemIsSelectable, True)
        self.setFlag(QGraphicsItem.ItemSendsGeometryChanges, True)
        self.setAcceptHoverEvents(True)

        self.width = max(MIN_BOX_WIDTH, float(width))
        self.height = max(MIN_BOX_HEIGHT, float(height))
        self.setRect(0, 0, self.width, self.height)
        self.resizing = False
        self.resize_handle = None
        self.resize_start_rect = None
        self.resize_start_pos = None

        self.border_width = max(MIN_LINE_THICKNESS, min(MAX_LINE_THICKNESS, float(border_width if border_width is not None else DEFAULT_BOX_BORDER_WIDTH)))
        self.set_border_color(border_color if border_color is not None else DEFAULT_BORDER_COLOR)
        if fill_color is _UNSET:
            self.set_fill_color(DEFAULT_FILL_COLOR)
        else:
            self.set_fill_color(fill_color)
        self.setZValue(1)

        self.text_item = BoxTextItem(text, self)
        self.text_item.setFont(font or QFont("Yu Gothic", 11))
        self.text_item.setDefaultTextColor(text_color or QColor(0, 0, 0))
        self.text_item.setPos(6, 4)
        self.text_item.setTextWidth(max(30, self.width - 12))
        self.text_item.document().contentsChanged.connect(self._on_text_changed)
        self.alignment = alignment
        self.v_alignment = v_alignment if v_alignment in ("top", "center", "bottom") else "top"
        self.apply_alignment()
        self.fit_height_to_text()
        self.apply_vertical_alignment()
        self.setToolTip(
            "中をクリックすると文字を直接編集できます（Enterで改行・Escで終了）。\n"
            "枠をドラッグで移動、周りの青い四角をドラッグで大きさ変更できます。"
        )

    def notify_editing_state(self, editing):
        if self.owner is not None:
            self.owner.on_box_editing_changed(self, editing)

    def _on_text_changed(self):
        self.fit_height_to_text()
        if self.owner is not None and hasattr(self.owner, "schedule_dirty_check"):
            self.owner.schedule_dirty_check()
        if self.owner is not None:
            self.owner.sync_text_input_from_box(self)

    # ---------- 見た目 ----------
    def apply_alignment(self):
        option = QTextOption()
        option.setAlignment(self.alignment)
        self.text_item.document().setDefaultTextOption(option)

    def set_fill_color(self, color):
        """塗りつぶし色を設定する。None または透明色なら「塗りつぶしなし」にする。"""
        if color is None or not isinstance(color, QColor) or not color.isValid() or color.alpha() == 0:
            self.fill_color = None
            self.setBrush(QBrush(Qt.NoBrush))
        else:
            self.fill_color = QColor(color)
            self.setBrush(QBrush(self.fill_color))
        self.update()

    def apply_vertical_alignment(self):
        """テキストボックス内で文字を縦方向（上揃え・上下中央・下揃え）に配置する。"""
        pad = 4.0
        text_h = float(self.text_item.boundingRect().height())
        if self.v_alignment == "center":
            ty = max(pad, (self.height - text_h) / 2.0)
        elif self.v_alignment == "bottom":
            ty = max(pad, self.height - text_h - pad)
        else:
            ty = pad
        self.text_item.setPos(6.0, ty)

    def set_v_alignment(self, v_align: str):
        self.v_alignment = v_align if v_align in ("top", "center", "bottom") else "top"
        self.apply_vertical_alignment()

    def set_border_color(self, color):
        """枠線の色を設定する。"""
        if color is None or not isinstance(color, QColor) or not color.isValid():
            color = DEFAULT_BORDER_COLOR
        self.border_color = QColor(color)
        self.setPen(QPen(self.border_color, self.border_width * ARROW_RENDER_SCALE))
        self.update()

    def set_border_width(self, value):
        """枠線の太さ（PDF上のポイント）を設定する。"""
        self.prepareGeometryChange()
        self.border_width = max(MIN_LINE_THICKNESS, min(MAX_LINE_THICKNESS, float(value)))
        self.setPen(QPen(self.border_color, self.border_width * ARROW_RENDER_SCALE))
        self.update()

    def set_text(self, text: str):
        self.text_item.setPlainText(text)

    def get_text(self) -> str:
        return self.text_item.toPlainText()

    def min_height_for_text(self, width=None):
        """指定した幅で文字がすべて収まる最小の高さを返す。"""
        if width is not None:
            self.text_item.setTextWidth(max(30, float(width) - 12))
        return max(MIN_BOX_HEIGHT, float(self.text_item.boundingRect().height() + 8))

    def update_size(self, w, h):
        self.prepareGeometryChange()
        self.width = max(MIN_BOX_WIDTH, float(w))
        self.height = max(MIN_BOX_HEIGHT, float(h))
        self.setRect(0, 0, self.width, self.height)
        self.text_item.setTextWidth(max(30, self.width - 12))
        self.fit_height_to_text()

    def fit_height_to_text(self):
        """文字が枠からはみ出すときは、文字が収まるまで枠の高さを広げる。"""
        needed = self.text_item.boundingRect().height() + 8
        if needed > self.height:
            self.prepareGeometryChange()
            self.height = float(needed)
            self.setRect(0, 0, self.width, self.height)
        self.apply_vertical_alignment()

    def handle_rects(self):
        """8つのつまみの位置"""
        s = HANDLE
        w, h = self.width, self.height
        cx, cy = w / 2, h / 2
        points = {
            "tl": (0, 0), "t": (cx, 0), "tr": (w, 0),
            "l": (0, cy), "r": (w, cy),
            "bl": (0, h), "b": (cx, h), "br": (w, h),
        }
        return {name: QRectF(x - s / 2, y - s / 2, s, s) for name, (x, y) in points.items()}

    def boundingRect(self):
        margin = max(HANDLE, self.border_width * ARROW_RENDER_SCALE / 2.0 + 2.0)
        return QRectF(-margin, -margin, self.width + margin * 2, self.height + margin * 2)

    def shape(self):
        path = QPainterPath()
        path.addRect(self.boundingRect())
        return path

    def paint(self, painter, option, widget=None):
        # Qt標準の点線選択枠を消して、Excel風の青い選択枠とつまみを描く
        clean_option = QStyleOptionGraphicsItem(option)
        clean_option.state &= ~QStyle.State_Selected
        super().paint(painter, clean_option, widget)
        if self.isSelected():
            painter.setPen(QPen(QColor(0, 120, 215), 1.5, Qt.DashLine))
            painter.setBrush(Qt.NoBrush)
            painter.drawRect(QRectF(0, 0, self.width, self.height))
            painter.setPen(QPen(QColor(0, 120, 215), 1.2))
            painter.setBrush(QBrush(QColor(255, 255, 255)))
            for rect in self.handle_rects().values():
                painter.drawRect(rect)

    def handle_at(self, pos):
        if not self.isSelected():
            return None
        # つまみより少し広めに判定して、つかみやすくする
        for name, rect in self.handle_rects().items():
            if rect.adjusted(-4, -4, 4, 4).contains(pos):
                return name
        return None

    # ---------- マウス操作 ----------
    def hoverMoveEvent(self, event):
        name = self.handle_at(event.pos())
        if name:
            self.setCursor(QCursor(HANDLE_CURSORS[name]))
        else:
            self.unsetCursor()
        super().hoverMoveEvent(event)

    def hoverLeaveEvent(self, event):
        self.unsetCursor()
        super().hoverLeaveEvent(event)

    def mousePressEvent(self, event):
        if event.button() == Qt.LeftButton:
            name = self.handle_at(event.pos())
            if name:
                self.text_item.clearFocus()
                self.resizing = True
                self.resize_handle = name
                self.resize_start_rect = QRectF(self.pos().x(), self.pos().y(), self.width, self.height)
                self.resize_start_pos = event.scenePos()
                event.accept()
                return
        super().mousePressEvent(event)

    def mouseMoveEvent(self, event):
        if self.resizing:
            delta = event.scenePos() - self.resize_start_pos
            r = QRectF(self.resize_start_rect)
            h = self.resize_handle
            left, top, right, bottom = r.left(), r.top(), r.right(), r.bottom()
            if "l" in h:
                left = min(left + delta.x(), right - MIN_BOX_WIDTH)
            if "r" in h:
                right = max(right + delta.x(), left + MIN_BOX_WIDTH)
            new_width = right - left
            min_h = self.min_height_for_text(new_width)
            if "t" in h:
                # 上辺を下げても文字が収まる最小高さで止めて、下辺がズレないようにする
                top = min(top + delta.y(), bottom - min_h)
            if "b" in h:
                bottom = max(bottom + delta.y(), top + min_h)
            self.prepareGeometryChange()
            self.setPos(left, top)
            self.update_size(new_width, bottom - top)
            event.accept()
            return
        super().mouseMoveEvent(event)

    def mouseReleaseEvent(self, event):
        self.resizing = False
        self.resize_handle = None
        super().mouseReleaseEvent(event)

    def mouseDoubleClickEvent(self, event):
        self.text_item.setFocus()
        super().mouseDoubleClickEvent(event)


class ShapeItem(QGraphicsRectItem):
#    Excel風の図形（四角形・楕円）。移動・8方向リサイズ・塗りつぶし・枠線の色に対応。

    SHAPE_NAMES = {"rect": "四角形", "ellipse": "楕円"}

    def __init__(self, shape_type="rect", width=DEFAULT_SHAPE_WIDTH, height=DEFAULT_SHAPE_HEIGHT,
                 fill_color=_UNSET, border_color=None, line_width=DEFAULT_SHAPE_LINE_WIDTH):
        super().__init__(0, 0, float(width), float(height))
        self.shape_type = shape_type if shape_type in self.SHAPE_NAMES else "rect"
        self.setFlag(QGraphicsItem.ItemIsMovable, True)
        self.setFlag(QGraphicsItem.ItemIsSelectable, True)
        self.setFlag(QGraphicsItem.ItemSendsGeometryChanges, True)
        self.setAcceptHoverEvents(True)

        self.width = max(MIN_SHAPE_WIDTH, float(width))
        self.height = max(MIN_SHAPE_HEIGHT, float(height))
        self.setRect(0, 0, self.width, self.height)
        self.resizing = False
        self.resize_handle = None
        self.resize_start_rect = None
        self.resize_start_pos = None

        self.line_width = max(MIN_LINE_THICKNESS, min(MAX_LINE_THICKNESS, float(line_width if line_width is not None else DEFAULT_SHAPE_LINE_WIDTH)))
        self.set_border_color(border_color if border_color is not None else DEFAULT_BORDER_COLOR)
        self.set_fill_color(DEFAULT_FILL_COLOR if fill_color is _UNSET else fill_color)
        # PDFのページ（0）より上、テキストボックスや文字（1）より下に描く。
        # こうすると図形の上に置いた文字やテキストボックスが隠れへん。
        self.setZValue(0.5)
        self.setToolTip(
            f"{self.shape_name()}：ドラッグで移動、周りの青い四角をドラッグで大きさ変更できます。\n"
            "ツールバーの「枠の塗りつぶし色」「塗りつぶしなし」「枠線の色」で見た目を変えられます。"
        )

    def shape_name(self):
        return self.SHAPE_NAMES.get(self.shape_type, "図形")

    # ---------- 見た目 ----------
    def set_fill_color(self, color):
#        塗りつぶし色を設定する。None または透明色なら「塗りつぶしなし」にする。
        if color is None or not isinstance(color, QColor) or not color.isValid() or color.alpha() == 0:
            self.fill_color = None
        else:
            self.fill_color = QColor(color)
        self.update()

    def set_border_color(self, color):
        if color is None or not isinstance(color, QColor) or not color.isValid():
            color = DEFAULT_BORDER_COLOR
        self.border_color = QColor(color)
        self.update()

    def set_line_width(self, value):
        self.prepareGeometryChange()
        self.line_width = max(MIN_LINE_THICKNESS, min(MAX_LINE_THICKNESS, float(value)))
        self.update()

    def update_size(self, w, h):
        self.prepareGeometryChange()
        self.width = max(MIN_SHAPE_WIDTH, float(w))
        self.height = max(MIN_SHAPE_HEIGHT, float(h))
        self.setRect(0, 0, self.width, self.height)

    def handle_rects(self):
        s = HANDLE
        w, h = self.width, self.height
        cx, cy = w / 2, h / 2
        points = {
            "tl": (0, 0), "t": (cx, 0), "tr": (w, 0),
            "l": (0, cy), "r": (w, cy),
            "bl": (0, h), "b": (cx, h), "br": (w, h),
        }
        return {name: QRectF(x - s / 2, y - s / 2, s, s) for name, (x, y) in points.items()}

    def boundingRect(self):
        margin = max(HANDLE, self.line_width * ARROW_RENDER_SCALE / 2.0 + 2.0)
        return QRectF(-margin, -margin, self.width + margin * 2, self.height + margin * 2)

    def shape(self):
        # 透明な図形でも中をクリックして選べるように、外接する四角全体を当たり判定にする
        path = QPainterPath()
        path.addRect(self.boundingRect())
        return path

    def paint(self, painter, option, widget=None):
        # Qt標準の点線選択枠は描かず、自分で図形とExcel風の選択枠・つまみを描く
        painter.save()
        painter.setRenderHint(QPainter.Antialiasing, True)
        painter.setPen(QPen(self.border_color, self.line_width * ARROW_RENDER_SCALE))
        painter.setBrush(QBrush(self.fill_color) if self.fill_color is not None else QBrush(Qt.NoBrush))
        if self.shape_type == "ellipse":
            painter.drawEllipse(QRectF(0, 0, self.width, self.height))
        else:
            painter.drawRect(QRectF(0, 0, self.width, self.height))
        if self.isSelected():
            painter.setPen(QPen(QColor(0, 120, 215), 1.5, Qt.DashLine))
            painter.setBrush(Qt.NoBrush)
            painter.drawRect(QRectF(0, 0, self.width, self.height))
            painter.setPen(QPen(QColor(0, 120, 215), 1.2))
            painter.setBrush(QBrush(QColor(255, 255, 255)))
            for rect in self.handle_rects().values():
                painter.drawRect(rect)
        painter.restore()

    def handle_at(self, pos):
        if not self.isSelected():
            return None
        for name, rect in self.handle_rects().items():
            if rect.adjusted(-4, -4, 4, 4).contains(pos):
                return name
        return None

    # ---------- マウス操作 ----------
    def hoverMoveEvent(self, event):
        name = self.handle_at(event.pos())
        if name:
            self.setCursor(QCursor(HANDLE_CURSORS[name]))
        else:
            self.unsetCursor()
        super().hoverMoveEvent(event)

    def hoverLeaveEvent(self, event):
        self.unsetCursor()
        super().hoverLeaveEvent(event)

    def mousePressEvent(self, event):
        if event.button() == Qt.LeftButton:
            name = self.handle_at(event.pos())
            if name:
                self.resizing = True
                self.resize_handle = name
                self.resize_start_rect = QRectF(self.pos().x(), self.pos().y(), self.width, self.height)
                self.resize_start_pos = event.scenePos()
                event.accept()
                return
        super().mousePressEvent(event)

    def mouseMoveEvent(self, event):
        if self.resizing:
            delta = event.scenePos() - self.resize_start_pos
            r = QRectF(self.resize_start_rect)
            h = self.resize_handle
            left, top, right, bottom = r.left(), r.top(), r.right(), r.bottom()
            if "l" in h:
                left = min(left + delta.x(), right - MIN_SHAPE_WIDTH)
            if "r" in h:
                right = max(right + delta.x(), left + MIN_SHAPE_WIDTH)
            if "t" in h:
                top = min(top + delta.y(), bottom - MIN_SHAPE_HEIGHT)
            if "b" in h:
                bottom = max(bottom + delta.y(), top + MIN_SHAPE_HEIGHT)
            self.prepareGeometryChange()
            self.setPos(left, top)
            self.update_size(right - left, bottom - top)
            event.accept()
            return
        super().mouseMoveEvent(event)

    def mouseReleaseEvent(self, event):
        self.resizing = False
        self.resize_handle = None
        super().mouseReleaseEvent(event)


class ArrowItem(QGraphicsItem):
    """Excel風の矢印。始点（根元）と終点（矢じり）の2点で向きと長さが決まる。
    ドラッグで移動、両端の青いつまみをドラッグすると長さと向き（回転）を自由に変えられる。"""

    def __init__(self, p1, p2, color=None, thickness=None):
        super().__init__()
        self.setFlag(QGraphicsItem.ItemIsMovable, True)
        self.setFlag(QGraphicsItem.ItemIsSelectable, True)
        self.setFlag(QGraphicsItem.ItemSendsGeometryChanges, True)
        self.setAcceptHoverEvents(True)
        self.start_pt = QPointF(p1)
        self.end_pt = QPointF(p2)
        self.color = QColor(color) if isinstance(color, QColor) and color.isValid() else QColor(DEFAULT_ARROW_COLOR)
        self.thickness = float(thickness) if thickness else DEFAULT_ARROW_THICKNESS
        self.thickness = max(MIN_ARROW_THICKNESS, min(MAX_ARROW_THICKNESS, self.thickness))
        self.drag_endpoint = None
        self.setZValue(0.6)
        self.setToolTip(
            "矢印：線をドラッグで移動できます。\n"
            "両端の青いつまみをドラッグすると、長さと向き（矢印の方向）を変えられます。\n"
            "ツールバーの「矢印の色」「矢印の太さ」で見た目を変えられます。"
        )

    # ---------- 見た目・座標 ----------
    def set_color(self, color):
        if isinstance(color, QColor) and color.isValid():
            self.color = QColor(color)
            self.update()

    def set_thickness(self, value):
        self.prepareGeometryChange()
        self.thickness = max(MIN_ARROW_THICKNESS, min(MAX_ARROW_THICKNESS, float(value)))
        self.update()

    def line_width(self):
        """画面（シーン座標）での線の太さ。"""
        return self.thickness * ARROW_RENDER_SCALE

    def arrow_head_polygon(self):
        dx = self.end_pt.x() - self.start_pt.x()
        dy = self.end_pt.y() - self.start_pt.y()
        length = math.hypot(dx, dy)
        if length < 1e-6:
            return QPolygonF([self.end_pt, self.end_pt, self.end_pt]), QPointF(self.end_pt)
        ux, uy = dx / length, dy / length
        lw = self.line_width()
        head_len = min(max(10.0, lw * 4.0), length)
        head_w = max(8.0, lw * 3.2)
        base = QPointF(self.end_pt.x() - ux * head_len, self.end_pt.y() - uy * head_len)
        px, py = -uy, ux
        left = QPointF(base.x() + px * head_w / 2, base.y() + py * head_w / 2)
        right = QPointF(base.x() - px * head_w / 2, base.y() - py * head_w / 2)
        return QPolygonF([QPointF(self.end_pt), left, right]), base

    def endpoint_handles(self):
        s = HANDLE + 3
        return {
            "start": QRectF(self.start_pt.x() - s / 2, self.start_pt.y() - s / 2, s, s),
            "end": QRectF(self.end_pt.x() - s / 2, self.end_pt.y() - s / 2, s, s),
        }

    def boundingRect(self):
        margin = HANDLE + 4 + self.line_width() * 2 + 8
        rect = QRectF(self.start_pt, self.end_pt).normalized()
        return rect.adjusted(-margin, -margin, margin, margin)

    def shape(self):
        # 線の近くをクリックしたときだけ選べるように、線に沿った当たり判定にする
        path = QPainterPath()
        path.moveTo(self.start_pt)
        path.lineTo(self.end_pt)
        stroker = QPainterPathStroker()
        stroker.setWidth(max(12.0, self.line_width() + 8.0))
        result = stroker.createStroke(path)
        head, _ = self.arrow_head_polygon()
        hp = QPainterPath()
        hp.addPolygon(head)
        hp.closeSubpath()
        result = result.united(hp)
        result.setFillRule(Qt.WindingFill)
        if self.isSelected():
            for r in self.endpoint_handles().values():
                result.addRect(r.adjusted(-4, -4, 4, 4))
        return result

    def paint(self, painter, option, widget=None):
        painter.save()
        painter.setRenderHint(QPainter.Antialiasing, True)
        head, base = self.arrow_head_polygon()
        pen = QPen(self.color, self.line_width())
        pen.setCapStyle(Qt.RoundCap)
        painter.setPen(pen)
        painter.drawLine(self.start_pt, base)
        painter.setPen(QPen(self.color, 1))
        painter.setBrush(QBrush(self.color))
        painter.drawPolygon(head)
        if self.isSelected():
            painter.setPen(QPen(QColor(0, 120, 215), 1.2))
            painter.setBrush(QBrush(QColor(255, 255, 255)))
            for rect in self.endpoint_handles().values():
                painter.drawEllipse(rect)
        painter.restore()

    def handle_at(self, pos):
        if not self.isSelected():
            return None
        for name, rect in self.endpoint_handles().items():
            if rect.adjusted(-4, -4, 4, 4).contains(pos):
                return name
        return None

    def scene_start(self):
        return self.mapToScene(self.start_pt)

    def scene_end(self):
        return self.mapToScene(self.end_pt)

    # ---------- マウス操作 ----------
    def hoverMoveEvent(self, event):
        if self.handle_at(event.pos()):
            self.setCursor(QCursor(Qt.CrossCursor))
        else:
            self.unsetCursor()
        super().hoverMoveEvent(event)

    def hoverLeaveEvent(self, event):
        self.unsetCursor()
        super().hoverLeaveEvent(event)

    def mousePressEvent(self, event):
        if event.button() == Qt.LeftButton:
            name = self.handle_at(event.pos())
            if name:
                self.drag_endpoint = name
                event.accept()
                return
        super().mousePressEvent(event)

    def mouseMoveEvent(self, event):
        if self.drag_endpoint:
            self.prepareGeometryChange()
            p = QPointF(event.pos())
            if self.drag_endpoint == "start":
                self.start_pt = p
            else:
                self.end_pt = p
            self.update()
            event.accept()
            return
        super().mouseMoveEvent(event)

    def mouseReleaseEvent(self, event):
        if self.drag_endpoint:
            self.drag_endpoint = None
            # 極端に短くなったら少しだけ長さを戻す
            if math.hypot(self.end_pt.x() - self.start_pt.x(), self.end_pt.y() - self.start_pt.y()) < 4.0:
                self.prepareGeometryChange()
                self.end_pt = QPointF(self.start_pt.x() + 20.0, self.start_pt.y())
            self.update()
            event.accept()
            return
        super().mouseReleaseEvent(event)


class WhiteoutItem(QGraphicsRectItem):
    """ペイントの切り取り後に残る白い塗りつぶしマスク。背景扱いなので移動・選択はできない。"""

    def __init__(self, width, height):
        super().__init__(0, 0, float(width), float(height))
        self.width = float(width)
        self.height = float(height)
        self.setPen(QPen(Qt.NoPen))
        self.setBrush(QBrush(QColor(255, 255, 255)))
        self.setFlag(QGraphicsItem.ItemIsSelectable, False)
        self.setFlag(QGraphicsItem.ItemIsMovable, False)
        self.setFlag(QGraphicsItem.ItemIsFocusable, False)
        self.setZValue(0.2)


class ImageStampItem(QGraphicsRectItem):
    """PDFから切り取り・コピーして貼り付けた画像アイテム。ドラッグで移動、8つのつまみでリサイズできる。"""

    def __init__(self, png_bytes, width=None, height=None, keep_aspect=False, stamp_kind=None, stamp_meta=None):
        self.png_bytes = bytes(png_bytes)
        self.pixmap = QPixmap()
        self.pixmap.loadFromData(self.png_bytes, "PNG")
        w = float(width) if width is not None else float(max(MIN_IMAGE_WIDTH, self.pixmap.width()))
        h = float(height) if height is not None else float(max(MIN_IMAGE_HEIGHT, self.pixmap.height()))
        super().__init__(0, 0, w, h)
        self.width = w
        self.height = h
        self.keep_aspect = bool(keep_aspect)
        self.stamp_kind = stamp_kind
        self.stamp_meta = dict(stamp_meta) if isinstance(stamp_meta, dict) else None
        self.setFlag(QGraphicsItem.ItemIsMovable, True)
        self.setFlag(QGraphicsItem.ItemIsSelectable, True)
        self.setFlag(QGraphicsItem.ItemSendsGeometryChanges, True)
        self.setAcceptHoverEvents(True)
        self.setZValue(0.7)

        self.resizing = False
        self.resize_handle = None
        self.resize_start_rect = QRectF()
        self.resize_start_pos = QPointF()
        self.setToolTip("貼り付けた画像：ドラッグで移動、周りの青い四角で大きさ変更できます（Deleteキーで削除）")

    def update_size(self, w, h):
        self.width = max(MIN_IMAGE_WIDTH, float(w))
        self.height = max(MIN_IMAGE_HEIGHT, float(h))
        self.setRect(0, 0, self.width, self.height)
        self.update()

    def handle_rects(self):
        w, h, s = self.width, self.height, HANDLE
        hs = s / 2.0
        return {
            "tl": QRectF(-hs, -hs, s, s),
            "tr": QRectF(w - hs, -hs, s, s),
            "bl": QRectF(-hs, h - hs, s, s),
            "br": QRectF(w - hs, h - hs, s, s),
            "t": QRectF(w / 2 - hs, -hs, s, s),
            "b": QRectF(w / 2 - hs, h - hs, s, s),
            "l": QRectF(-hs, h / 2 - hs, s, s),
            "r": QRectF(w - hs, h / 2 - hs, s, s),
        }

    def boundingRect(self):
        m = HANDLE + 6
        return QRectF(-m, -m, self.width + m * 2, self.height + m * 2)

    def shape(self):
        path = QPainterPath()
        m = HANDLE + 4
        path.addRect(QRectF(-m, -m, self.width + m * 2, self.height + m * 2))
        return path

    def paint(self, painter, option, widget=None):
        painter.save()
        painter.setRenderHint(QPainter.SmoothPixmapTransform, True)
        if not self.pixmap.isNull():
            painter.drawPixmap(
                QRectF(0, 0, self.width, self.height),
                self.pixmap,
                QRectF(self.pixmap.rect()),
            )
        if self.isSelected():
            painter.setPen(QPen(QColor(0, 120, 215), 1.5, Qt.DashLine))
            painter.setBrush(Qt.NoBrush)
            painter.drawRect(QRectF(0, 0, self.width, self.height))
            painter.setPen(QPen(QColor(0, 120, 215), 1.2))
            painter.setBrush(QBrush(QColor(255, 255, 255)))
            for rect in self.handle_rects().values():
                painter.drawRect(rect)
        painter.restore()

    def handle_at(self, pos):
        if not self.isSelected():
            return None
        for name, rect in self.handle_rects().items():
            if rect.adjusted(-4, -4, 4, 4).contains(pos):
                return name
        return None

    def hoverMoveEvent(self, event):
        name = self.handle_at(event.pos())
        if name:
            self.setCursor(QCursor(HANDLE_CURSORS[name]))
        else:
            self.unsetCursor()
        super().hoverMoveEvent(event)

    def hoverLeaveEvent(self, event):
        self.unsetCursor()
        super().hoverLeaveEvent(event)

    def mousePressEvent(self, event):
        if event.button() == Qt.LeftButton:
            name = self.handle_at(event.pos())
            if name:
                self.resizing = True
                self.resize_handle = name
                self.resize_start_rect = QRectF(self.pos().x(), self.pos().y(), self.width, self.height)
                self.resize_start_pos = event.scenePos()
                event.accept()
                return
        super().mousePressEvent(event)

    def mouseMoveEvent(self, event):
        if self.resizing:
            delta = event.scenePos() - self.resize_start_pos
            r = QRectF(self.resize_start_rect)
            h = self.resize_handle
            left, top, right, bottom = r.left(), r.top(), r.right(), r.bottom()
            if "l" in h:
                left = min(left + delta.x(), right - MIN_IMAGE_WIDTH)
            if "r" in h:
                right = max(right + delta.x(), left + MIN_IMAGE_WIDTH)
            if "t" in h:
                top = min(top + delta.y(), bottom - MIN_IMAGE_HEIGHT)
            if "b" in h:
                bottom = max(bottom + delta.y(), top + MIN_IMAGE_HEIGHT)
            new_w = right - left
            new_h = bottom - top
            if self.keep_aspect:
                if h in ("l", "r"):
                    side = max(MIN_IMAGE_WIDTH, new_w)
                    cy = (r.top() + r.bottom()) / 2.0
                    top = cy - side / 2.0
                    bottom = cy + side / 2.0
                    if h == "l":
                        left = right - side
                    else:
                        right = left + side
                elif h in ("t", "b"):
                    side = max(MIN_IMAGE_HEIGHT, new_h)
                    cx = (r.left() + r.right()) / 2.0
                    left = cx - side / 2.0
                    right = cx + side / 2.0
                    if h == "t":
                        top = bottom - side
                    else:
                        bottom = top + side
                else:
                    side = max(MIN_IMAGE_WIDTH, max(new_w, new_h))
                    if "l" in h:
                        left = right - side
                    else:
                        right = left + side
                    if "t" in h:
                        top = bottom - side
                    else:
                        bottom = top + side
                new_w = right - left
                new_h = bottom - top
            self.prepareGeometryChange()
            self.setPos(left, top)
            self.update_size(new_w, new_h)
            event.accept()
            return
        super().mouseMoveEvent(event)

    def mouseReleaseEvent(self, event):
        self.resizing = False
        self.resize_handle = None
        super().mouseReleaseEvent(event)


class DraggableTextItem(QGraphicsTextItem):
    def __init__(self, text, font, color, alignment=Qt.AlignLeft, owner=None):
        super().__init__(text)
        self.owner = owner
        self.setFlag(QGraphicsTextItem.ItemIsMovable, True)
        self.setFlag(QGraphicsTextItem.ItemIsSelectable, True)
        self.setFlag(QGraphicsTextItem.ItemIsFocusable, True)
        self.setFont(font)
        self.setDefaultTextColor(color)
        self.alignment = alignment
        self.apply_alignment()
        self.setToolTip("ドラッグで移動、ダブルクリックで文字を直接書き換えられます。上の書式ボタンで見た目も変えられます。")

    def apply_alignment(self):
        option = QTextOption()
        option.setAlignment(self.alignment)
        self.document().setDefaultTextOption(option)
        self.setTextWidth(300)

    def mouseDoubleClickEvent(self, event):
        # ダブルクリックで、その場で文字を直接編集できるようにする
        self.setTextInteractionFlags(Qt.TextEditorInteraction)
        self.setFocus()
        cursor = self.textCursor()
        cursor.select(cursor.SelectionType.Document)
        self.setTextCursor(cursor)
        event.accept()

    def focusOutEvent(self, event):
        super().focusOutEvent(event)
        self.setTextInteractionFlags(Qt.NoTextInteraction)
        cursor = self.textCursor()
        cursor.clearSelection()
        self.setTextCursor(cursor)

    def keyPressEvent(self, event):
        if event.key() == Qt.Key_Escape and (self.textInteractionFlags() & Qt.TextEditorInteraction):
            self.clearFocus()
            event.accept()
            return
        super().keyPressEvent(event)

class PDFView(QGraphicsView):
    """全ページ縦連続表示のPDFビューワ。ホイールスクロール・ズーム・ペイント風範囲選択を扱う。"""

    def __init__(self, scene, owner):
        super().__init__(scene)
        self.owner = owner
        self._rb_pending = False   # 範囲選択モードで左ボタンを押している
        self._rb_dragging = False  # 実際にドラッグして四角を描いている
        self._rb_origin = None
        self._rb_start_page = None
        self._drag_preview_item = None
        self._move_sel_pending = False  # 青い破線枠の内側をドラッグしてそのまま移動中
        self._move_sel_item = None
        self._move_sel_origin = None
        self._move_sel_scene_origin = None
        self._move_sel_item_start = None
        self._arrow_pending = False   # 矢印追加モードで左ボタンを押している
        self._arrow_origin_view = None
        self._arrow_origin_scene = None
        self._arrow_preview_item = None
        self.rubber_band = QRubberBand(QRubberBand.Rectangle, self.viewport())
        self.setRenderHint(QPainter.Antialiasing)
        self.setRenderHint(QPainter.SmoothPixmapTransform)
        self.setBackgroundBrush(QBrush(QColor(223, 227, 234)))
        self.setFrameShape(QFrame.NoFrame)
        self.setDragMode(QGraphicsView.RubberBandDrag)
        self.setTransformationAnchor(QGraphicsView.AnchorUnderMouse)
        self.setResizeAnchor(QGraphicsView.AnchorViewCenter)
        self.setMouseTracking(True)
        self.setFocusPolicy(Qt.StrongFocus)
        # 別ウィンドウからページのサムネイルをドロップして結合できるようにする
        self.setAcceptDrops(True)
        self.viewport().setAcceptDrops(True)

    def _window_pages_drop_ok(self, mime):
        if not mime.hasFormat(WINDOW_PAGE_DRAG_MIME):
            return False
        info = decode_window_page_drag_payload(mime, load_pdf=False)
        return info is not None and not self.owner.is_own_window_drag(info)

    def dragEnterEvent(self, event):
        if self._window_pages_drop_ok(event.mimeData()):
            event.setDropAction(Qt.CopyAction)
            event.accept()
            return
        event.ignore()  # エクスプローラーからのPDFドロップは親ウィンドウが従来どおり処理する

    def dragMoveEvent(self, event):
        if self._window_pages_drop_ok(event.mimeData()):
            event.setDropAction(Qt.CopyAction)
            event.accept()
            return
        event.ignore()

    def dropEvent(self, event):
        if self._window_pages_drop_ok(event.mimeData()):
            info = decode_window_page_drag_payload(event.mimeData(), load_pdf=True)
            event.setDropAction(Qt.CopyAction)
            event.accept()
            if info is not None:
                # 表示中のページの後ろに入れる（プレビュー画面で位置は変えられる）
                QTimer.singleShot(0, lambda i=info: self.owner.receive_window_pages(i, None))
            return
        event.ignore()

    def _event_pos(self, event):
        return event.position().toPoint() if hasattr(event, "position") else event.pos()

    def _clear_drag_preview(self):
        if self._drag_preview_item is not None:
            try:
                if self._drag_preview_item.scene() is self.scene():
                    self.scene().removeItem(self._drag_preview_item)
            except RuntimeError:
                pass
            self._drag_preview_item = None

    def _update_drag_preview(self, view_rect: QRect):
        """ドラッグ中も高DPI画面ではっきり見える青い破線プレビューを表示する。"""
        scene_rect = self.mapToScene(view_rect).boundingRect()
        if self._rb_start_page is not None:
            p_rect = self.owner.page_rect(self._rb_start_page)
            if not p_rect.isEmpty():
                scene_rect = scene_rect.intersected(p_rect)
        if self._drag_preview_item is None:
            item = QGraphicsRectItem(scene_rect)
            pen = QPen(QColor(0, 120, 215), 2.0, Qt.DashLine)
            pen.setCosmetic(True)
            item.setPen(pen)
            item.setBrush(QBrush(QColor(0, 120, 215, 36)))
            item.setZValue(11)
            item.setFlag(QGraphicsItem.ItemIsSelectable, False)
            item.setFlag(QGraphicsItem.ItemIsMovable, False)
            self.scene().addItem(item)
            self._drag_preview_item = item
        else:
            self._drag_preview_item.setRect(scene_rect)

    def wheelEvent(self, event):
        """
        一般的なPDFビューワ風のスムーズな連続ホイール操作:
        - Ctrl + ホイール: マウス位置を中心に拡大・縮小
        - Shift + ホイール / 横ホイール: 横スクロール
        - 通常のホイール: 全ページをまたいで途切れなく縦スクロール
        """
        if not self.owner.pdf_doc:
            super().wheelEvent(event)
            return

        mods = event.modifiers()
        angle = event.angleDelta()
        pixel = event.pixelDelta()
        dy = angle.y()
        dx = angle.x()
        py = pixel.y()
        px = pixel.x()

        # 1) Ctrl + ホイールで拡大・縮小
        if mods & Qt.ControlModifier:
            delta = dy if dy != 0 else py
            if delta > 0:
                self.owner.zoom(1.15)
            elif delta < 0:
                self.owner.zoom(1 / 1.15)
            event.accept()
            return

        # 2) Shift + ホイール、または純粋な横ホイールは横スクロール
        if (mods & Qt.ShiftModifier) or (dy == 0 and py == 0 and (dx != 0 or px != 0)):
            hbar = self.horizontalScrollBar()
            if px != 0:
                step = -px
            elif dx != 0:
                step = int(-dx * 0.75)
            elif py != 0:
                step = -py
            else:
                step = int(-dy * 0.75)
            if step == 0:
                step = -30 if (dx > 0 or dy > 0 or px > 0 or py > 0) else 30
            hbar.setValue(hbar.value() + step)
            event.accept()
            return

        # 3) 通常の縦連続スクロール（ページをまたいで途切れず移動）
        vbar = self.verticalScrollBar()
        if py != 0:
            step = -py
        elif dy != 0:
            step = int(-dy * 0.8)
            if step == 0:
                step = -32 if dy > 0 else 32
        else:
            super().wheelEvent(event)
            return

        vbar.setValue(max(vbar.minimum(), min(vbar.maximum(), vbar.value() + step)))
        event.accept()

    def keyPressEvent(self, event):
        if not self.owner.editing_text() and self.owner._handle_shortcut_key(event):
            event.accept()
            return
        super().keyPressEvent(event)

    def contextMenuEvent(self, event):
        """右クリックメニューでも切り取り・コピー・貼り付けを直感的に行えるようにする。"""
        if not self.owner.pdf_doc or self.owner.editing_text():
            super().contextMenuEvent(event)
            return
        scene_pos = self.mapToScene(event.pos())
        if self.owner.is_pos_on_any_page(scene_pos):
            self.owner.record_paste_target(scene_pos)
        menu = QMenu(self)
        has_selection = (self.owner.selected_pdf_rect is not None) or bool(self.owner.selected_targets())
        act_cut = menu.addAction("切り取り (Ctrl+X)")
        act_cut.setEnabled(has_selection)
        act_copy = menu.addAction("コピー (Ctrl+C)")
        act_copy.setEnabled(has_selection)
        act_paste = menu.addAction("貼り付け (Ctrl+V)")
        act_paste.setEnabled(bool(self.owner.clipboard_items))
        act_del = None
        if self.owner.selected_targets():
            menu.addSeparator()
            act_del = menu.addAction("削除 (Delete)")
        act_clear = None
        if self.owner.selected_pdf_rect is not None or self.owner.range_select_mode:
            menu.addSeparator()
            act_clear = menu.addAction("範囲選択を解除 (Esc)")
        chosen = menu.exec(event.globalPos())
        if chosen is act_cut:
            self.owner.cut_selected(from_toolbar=True)
        elif chosen is act_copy:
            self.owner.copy_selected(from_toolbar=True)
        elif chosen is act_paste:
            self.owner.paste_items(from_toolbar=True)
        elif act_del is not None and chosen is act_del:
            self.owner.delete_selected()
        elif act_clear is not None and chosen is act_clear:
            self.owner.clear_pdf_selection()
            if self.owner.range_select_mode:
                self.owner.set_range_select_mode(False)
            self.owner.statusBar().showMessage("範囲選択を終了したで")

    # ---------- 範囲選択（ペイント風のPDF画像切り抜き・直接ドラッグ移動） ----------
    def _clear_arrow_preview(self):
        if self._arrow_preview_item is not None:
            try:
                if self._arrow_preview_item.scene() is self.scene():
                    self.scene().removeItem(self._arrow_preview_item)
            except RuntimeError:
                pass
            self._arrow_preview_item = None

    def cancel_arrow_placement(self):
        self._arrow_pending = False
        self._arrow_origin_view = None
        self._arrow_origin_scene = None
        self._clear_arrow_preview()

    def mousePressEvent(self, event):
        if self.owner.adding_arrow_mode and self.owner.page_entries and event.button() == Qt.LeftButton:
            self.setFocus()
            scene_pos = self.mapToScene(self._event_pos(event))
            if not self.owner.is_pos_on_any_page(scene_pos):
                self.owner.statusBar().showMessage("PDFのページの上でクリックかドラッグしてな（Escでキャンセル）")
                event.accept()
                return
            self._arrow_pending = True
            self._arrow_origin_view = self._event_pos(event)
            self._arrow_origin_scene = QPointF(scene_pos)
            event.accept()
            return
        if self.owner.handle_view_click(event):
            self.setFocus()
            event.accept()
            return
        pos = self._event_pos(event)
        scene_pos = self.mapToScene(pos)

        if self.owner.range_select_mode and event.button() == Qt.LeftButton:
            self.setFocus()
            # すでに青い破線枠があるとき、その内側をドラッグすればペイント同様に切り取って直接移動できる
            if self.owner.selected_pdf_rect is not None and self.owner.selected_pdf_rect.contains(scene_pos):
                self._move_sel_pending = True
                self._move_sel_item = None
                self._move_sel_origin = pos
                self._move_sel_scene_origin = scene_pos
                self._move_sel_item_start = None
                event.accept()
                return
            self._rb_pending = True
            self._rb_dragging = False
            self._rb_origin = pos
            self._rb_start_page = self.owner.page_index_at_scene_pos(scene_pos)
            event.accept()
            return

        # 通常モードでPDFの余白（アイテムがない場所）をクリックしたら貼り付け先の目安として記憶
        if event.button() == Qt.LeftButton and self.owner.pdf_doc:
            clicked_item = self.itemAt(pos)
            is_bg = (
                clicked_item is None
                or isinstance(clicked_item, QGraphicsPixmapItem)
                or (isinstance(clicked_item, QGraphicsRectItem) and clicked_item.zValue() < 0)
                or isinstance(clicked_item, WhiteoutItem)
            )
            if is_bg and self.owner.is_pos_on_any_page(scene_pos):
                self.owner.record_paste_target(scene_pos)
        super().mousePressEvent(event)

    def mouseMoveEvent(self, event):
        if self._arrow_pending:
            pos = self._event_pos(event)
            if (pos - self._arrow_origin_view).manhattanLength() >= QApplication.startDragDistance():
                end = self.owner.clamp_to_page_of(self._arrow_origin_scene, self.mapToScene(pos))
                if self._arrow_preview_item is None:
                    prev = ArrowItem(self._arrow_origin_scene, end,
                                     self.owner.current_arrow_color, self.owner.current_arrow_thickness)
                    prev.setFlag(QGraphicsItem.ItemIsMovable, False)
                    prev.setFlag(QGraphicsItem.ItemIsSelectable, False)
                    prev.setOpacity(0.7)
                    prev.setZValue(12)
                    self.scene().addItem(prev)
                    self._arrow_preview_item = prev
                else:
                    self._arrow_preview_item.prepareGeometryChange()
                    self._arrow_preview_item.end_pt = QPointF(end)
                    self._arrow_preview_item.update()
            event.accept()
            return
        if self._move_sel_pending:
            pos = self._event_pos(event)
            scene_pos = self.mapToScene(pos)
            if self._move_sel_item is None:
                moved = (pos - self._move_sel_origin).manhattanLength()
                if moved >= QApplication.startDragDistance():
                    stamp = self.owner.start_direct_move_pdf_selection()
                    if stamp is not None:
                        self._move_sel_item = stamp
                        self._move_sel_item_start = QPointF(stamp.pos())
            if self._move_sel_item is not None:
                delta = scene_pos - self._move_sel_scene_origin
                self._move_sel_item.setPos(self._move_sel_item_start + delta)
            event.accept()
            return
        if self._rb_pending:
            pos = self._event_pos(event)
            if not self._rb_dragging:
                moved = (pos - self._rb_origin).manhattanLength()
                if moved >= QApplication.startDragDistance():
                    self._rb_dragging = True
                    rect = QRect(self._rb_origin, pos).normalized()
                    self.rubber_band.setGeometry(rect)
                    self.rubber_band.show()
                    self._update_drag_preview(rect)
            if self._rb_dragging:
                rect = QRect(self._rb_origin, pos).normalized()
                self.rubber_band.setGeometry(rect)
                self._update_drag_preview(rect)
            event.accept()
            return
        if self.owner.range_select_mode and self.owner.selected_pdf_rect is not None:
            scene_pos = self.mapToScene(self._event_pos(event))
            cur = Qt.SizeAllCursor if self.owner.selected_pdf_rect.contains(scene_pos) else Qt.CrossCursor
            self.viewport().setCursor(cur)
        super().mouseMoveEvent(event)

    def mouseReleaseEvent(self, event):
        if self._arrow_pending and event.button() == Qt.LeftButton:
            start = QPointF(self._arrow_origin_scene)
            dragged = self._arrow_preview_item is not None
            end = self.owner.clamp_to_page_of(start, self.mapToScene(self._event_pos(event)))
            self.cancel_arrow_placement()
            self.owner.finish_arrow_placement(start, end if dragged else None)
            event.accept()
            return
        if self._move_sel_pending and event.button() == Qt.LeftButton:
            moved_item = self._move_sel_item
            self._move_sel_pending = False
            self._move_sel_item = None
            self._move_sel_origin = None
            self._move_sel_scene_origin = None
            self._move_sel_item_start = None
            if moved_item is not None:
                self.viewport().setCursor(Qt.ArrowCursor)
                self.owner.statusBar().showMessage(
                    "選択した範囲を切り取って移動したで！周りの青い四角でサイズ変更もできるよ"
                )
            event.accept()
            return
        if self._rb_pending and event.button() == Qt.LeftButton:
            self._rb_pending = False
            start_page = self._rb_start_page
            self._rb_start_page = None
            if self._rb_dragging:
                self._rb_dragging = False
                self.rubber_band.hide()
                self._clear_drag_preview()
                rect = QRect(self._rb_origin, self._event_pos(event)).normalized()
                scene_rect = self.mapToScene(rect).boundingRect()
                self.owner.set_pdf_selection(scene_rect, preferred_page=start_page)
            else:
                # ドラッグせずに外側をクリックしただけなら選択枠を消し、貼り付け位置も記録
                click_scene = self.mapToScene(self._rb_origin)
                self.owner.clear_pdf_selection()
                if self.owner.is_pos_on_any_page(click_scene):
                    self.owner.record_paste_target(click_scene)
                self._replay_click(event)
            event.accept()
            return
        super().mouseReleaseEvent(event)

    def _replay_click(self, release_event):
        pos = QPointF(self._rb_origin)
        mods = release_event.modifiers()
        press = QMouseEvent(
            QEvent.MouseButtonPress, pos, pos, self.viewport().mapToGlobal(self._rb_origin),
            Qt.LeftButton, Qt.LeftButton, mods,
        )
        release = QMouseEvent(
            QEvent.MouseButtonRelease, pos, pos, self.viewport().mapToGlobal(self._rb_origin),
            Qt.LeftButton, Qt.NoButton, mods,
        )
        super().mousePressEvent(press)
        super().mouseReleaseEvent(release)

    def cancel_rubber_band(self):
        self._rb_pending = False
        self._rb_dragging = False
        self._rb_start_page = None
        self._move_sel_pending = False
        self._move_sel_item = None
        self.cancel_arrow_placement()
        self.rubber_band.hide()
        self._clear_drag_preview()


class PageThumbnailList(QListWidget):
    """左側のページサムネイル一覧。クリックで移動、ドラッグで並べ替え、右クリックで回転・削除ができる。
    さらに、サムネイルを別の編集ウィンドウ（左右に並べた2つ目のウィンドウ）へドラッグ＆ドロップすると、
    そのウィンドウへページを結合できる（結合前にプレビュー画面で確認できる）。"""

    def __init__(self, owner):
        super().__init__()
        self.owner = owner
        self._rebuilding = False
        self._drop_line_y = None
        self.setIconSize(QSize(THUMB_WIDTH, THUMB_HEIGHT))
        self.setSpacing(6)
        self.setUniformItemSizes(False)
        # Ctrl / Shift クリックで複数ページを選んでまとめてドラッグできるようにする
        self.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.setDragDropMode(QAbstractItemView.InternalMove)
        self.setDefaultDropAction(Qt.MoveAction)
        self.setAcceptDrops(True)
        self.setDropIndicatorShown(True)
        self.setVerticalScrollMode(QAbstractItemView.ScrollPerPixel)
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.setToolTip(
            "クリックでページ移動／ドラッグで順番入れ替え／右クリックで回転・削除ができるで\n"
            "Ctrl・Shiftクリックで複数ページを選んで、別のウィンドウへドラッグするとページを結合できるよ"
        )
        self.itemClicked.connect(self._on_item_clicked)
        self.model().rowsMoved.connect(self._on_rows_moved)

    def _on_item_clicked(self, item):
        if self._rebuilding:
            return
        row = self.row(item)
        if row >= 0:
            self.owner.scroll_to_page(row)

    def _on_rows_moved(self, *args):
        if self._rebuilding or not self.owner.pdf_doc:
            return
        new_order = []
        for i in range(self.count()):
            it = self.item(i)
            if it is not None:
                new_order.append(int(it.data(Qt.UserRole)))
        if len(new_order) == len(self.owner.pdf_doc) and new_order != list(range(len(self.owner.pdf_doc))):
            QTimer.singleShot(0, lambda order=new_order: self.owner.apply_page_order(order))

    # ----- 別ウィンドウへのページドラッグ -----
    def mimeData(self, items):
        mime = super().mimeData(items)
        try:
            rows = sorted({self.row(it) for it in items if self.row(it) >= 0})
            payload = self.owner.build_window_page_drag_payload(rows)
            if payload is not None:
                mime.setData(WINDOW_PAGE_DRAG_MIME, QByteArray(json.dumps(payload).encode("utf-8")))
        except Exception:
            pass
        return mime

    def startDrag(self, supportedActions):
        indexes = [i for i in self.selectedIndexes() if i.isValid()]
        if not indexes or not self.owner.pdf_doc:
            return
        mime = self.mimeData([self.itemFromIndex(i) for i in indexes])
        drag = QDrag(self)
        drag.setMimeData(mime)
        rows = sorted(i.row() for i in indexes)
        pm = self.item(rows[0]).icon().pixmap(72, 96)
        if not pm.isNull():
            if len(rows) > 1:
                pm = _decorate_drag_pixmap_count(pm, len(rows))
            drag.setPixmap(pm)
            drag.setHotSpot(QPoint(pm.width() // 2, pm.height() // 2))
        # 同じ一覧の中では並べ替え（Move）、別ウィンドウではコピーとして扱う
        drag.exec(Qt.MoveAction | Qt.CopyAction, Qt.MoveAction)

    def _drop_row_at(self, pos):
        """ドロップ位置（0〜ページ数）を返す。アイテムの上半分ならその前、下半分ならその後ろ。"""
        item = self.itemAt(pos)
        if item is None:
            if self.count() == 0:
                return 0
            last = self.item(self.count() - 1)
            if pos.y() < self.visualItemRect(self.item(0)).top():
                return 0
            if last is not None and pos.y() > self.visualItemRect(last).bottom():
                return self.count()
            # 左右の余白など：一番近いアイテムで判定
            best, best_d = None, None
            for i in range(self.count()):
                r = self.visualItemRect(self.item(i))
                d = abs(pos.y() - r.center().y())
                if best_d is None or d < best_d:
                    best, best_d = i, d
            if best is None:
                return self.count()
            r = self.visualItemRect(self.item(best))
            return best + (1 if pos.y() > r.center().y() else 0)
        rect = self.visualItemRect(item)
        row = self.row(item)
        return row + (1 if pos.y() > rect.center().y() else 0)

    def _is_external_window_pages(self, mime):
        if not mime.hasFormat(WINDOW_PAGE_DRAG_MIME):
            return False
        info = decode_window_page_drag_payload(mime, load_pdf=False)
        return info is not None and not self.owner.is_own_window_drag(info)

    def _show_drop_line(self, row):
        if self.count() == 0:
            y = 4
        elif row >= self.count():
            y = self.visualItemRect(self.item(self.count() - 1)).bottom() + 3
        else:
            y = self.visualItemRect(self.item(row)).top() - 3
        self._drop_line_y = y
        self.viewport().update()

    def _clear_drop_line(self):
        if self._drop_line_y is not None:
            self._drop_line_y = None
            self.viewport().update()

    def paintEvent(self, event):
        super().paintEvent(event)
        if self._drop_line_y is None:
            return
        p = QPainter(self.viewport())
        p.setRenderHint(QPainter.Antialiasing)
        y = int(self._drop_line_y)
        w = self.viewport().width()
        p.setPen(QPen(QColor(22, 163, 74), 4))
        p.drawLine(8, y, w - 8, y)
        p.setBrush(QBrush(QColor(22, 163, 74)))
        p.setPen(Qt.NoPen)
        p.drawEllipse(QPoint(8, y), 5, 5)
        p.end()

    def dragEnterEvent(self, event):
        if self._is_external_window_pages(event.mimeData()):
            event.setDropAction(Qt.CopyAction)
            event.accept()
            return
        super().dragEnterEvent(event)

    def dragMoveEvent(self, event):
        if self._is_external_window_pages(event.mimeData()):
            pos = event.position().toPoint() if hasattr(event, "position") else event.pos()
            self._show_drop_line(self._drop_row_at(pos))
            event.setDropAction(Qt.CopyAction)
            event.accept()
            return
        super().dragMoveEvent(event)

    def dragLeaveEvent(self, event):
        self._clear_drop_line()
        super().dragLeaveEvent(event)

    def dropEvent(self, event):
        self._clear_drop_line()
        mime = event.mimeData()
        if self._is_external_window_pages(mime):
            pos = event.position().toPoint() if hasattr(event, "position") else event.pos()
            drop_row = self._drop_row_at(pos)
            info = decode_window_page_drag_payload(mime, load_pdf=True)
            event.setDropAction(Qt.CopyAction)
            event.accept()
            if info is not None:
                QTimer.singleShot(0, lambda i=info, r=drop_row: self.owner.receive_window_pages(i, r))
            return
        # 同じウィンドウ内の並べ替え・エクスプローラーからのファイルドロップは従来どおり
        super().dropEvent(event)

    def contextMenuEvent(self, event):
        if not self.owner.pdf_doc:
            return
        item = self.itemAt(event.pos())
        if item is None:
            return
        row = self.row(item)
        if row < 0 or row >= len(self.owner.pdf_doc):
            return
        self.setCurrentRow(row)
        self.owner.scroll_to_page(row)
        menu = QMenu(self)
        act_rot_l = menu.addAction("左に90度回転")
        act_rot_r = menu.addAction("右に90度回転")
        menu.addSeparator()
        act_del = menu.addAction("このページを削除")
        act_del.setEnabled(len(self.owner.pdf_doc) > 1)
        chosen = menu.exec(event.globalPos())
        if chosen is act_rot_l:
            self.owner.rotate_page(-90, page_idx=row)
        elif chosen is act_rot_r:
            self.owner.rotate_page(90, page_idx=row)
        elif chosen is act_del:
            self.owner.delete_page(page_idx=row)


class PageReorderDialog(QDialog):
    """ページの順番を入れ替えるための画面。サムネイルを見ながらドラッグやボタンで並べ替える。"""

    def __init__(self, owner, parent=None):
        super().__init__(parent or owner)
        self.owner = owner
        self.setWindowTitle("ページ並べ替え")
        self.resize(560, 620)

        layout = QVBoxLayout(self)
        info = QLabel(
            "ページをドラッグして動かすか、ページを選んで右のボタンで動かせるで。\n"
            "並べ終わったら「この順番で確定」を押してな。"
        )
        info.setWordWrap(True)
        layout.addWidget(info)

        body = QHBoxLayout()
        self.list_widget = QListWidget()
        self.list_widget.setIconSize(QSize(84, 112))
        self.list_widget.setDragDropMode(QAbstractItemView.InternalMove)
        self.list_widget.setDefaultDropAction(Qt.MoveAction)
        self.list_widget.setSelectionMode(QAbstractItemView.SingleSelection)
        self.list_widget.setToolTip("ページをドラッグすると順番を入れ替えられるで")
        body.addWidget(self.list_widget, 1)

        side = QVBoxLayout()
        self.btn_top = QPushButton("先頭へ")
        self.btn_up = QPushButton("上へ")
        self.btn_down = QPushButton("下へ")
        self.btn_bottom = QPushButton("最後へ")
        self.btn_top.setToolTip("選んだページを一番最初に移動します")
        self.btn_up.setToolTip("選んだページを1つ前に移動します")
        self.btn_down.setToolTip("選んだページを1つ後ろに移動します")
        self.btn_bottom.setToolTip("選んだページを一番最後に移動します")
        self.btn_top.clicked.connect(lambda: self.move_selected("top"))
        self.btn_up.clicked.connect(lambda: self.move_selected("up"))
        self.btn_down.clicked.connect(lambda: self.move_selected("down"))
        self.btn_bottom.clicked.connect(lambda: self.move_selected("bottom"))
        for b in (self.btn_top, self.btn_up, self.btn_down, self.btn_bottom):
            side.addWidget(b)
        side.addStretch()
        body.addLayout(side)
        layout.addLayout(body, 1)

        footer = QHBoxLayout()
        footer.addStretch()
        btn_cancel = QPushButton("キャンセル")
        btn_ok = QPushButton("この順番で確定")
        btn_ok.setDefault(True)
        btn_cancel.clicked.connect(self.reject)
        btn_ok.clicked.connect(self.accept)
        footer.addWidget(btn_cancel)
        footer.addWidget(btn_ok)
        layout.addLayout(footer)

        self.populate()

    def populate(self):
        self.list_widget.clear()
        doc = self.owner.pdf_doc
        if not doc:
            return
        for i in range(len(doc)):
            page = doc[i]
            rect = page.rect
            scale = min(84.0 / max(rect.width, 1.0), 112.0 / max(rect.height, 1.0))
            pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False)
            img = QImage(pix.samples, pix.width, pix.height, pix.stride, QImage.Format_RGB888).copy()
            pixmap = QPixmap.fromImage(img)
            framed = QPixmap(pixmap.width() + 2, pixmap.height() + 2)
            framed.fill(QColor(170, 170, 170))
            p = QPainter(framed)
            p.drawPixmap(1, 1, pixmap)
            p.end()

            extras = []
            if page.rotation:
                extras.append(f"回転 {page.rotation}°")
            count = len(self.owner.page_texts.get(i, []))
            if count:
                extras.append(f"追加項目 {count}件")
            label = f"{i + 1} ページ目"
            if extras:
                label += "  (" + " / ".join(extras) + ")"
            item = QListWidgetItem(QIcon(framed), label)
            item.setData(Qt.UserRole, i)
            item.setSizeHint(QSize(0, max(framed.height() + 12, 64)))
            self.list_widget.addItem(item)
        if 0 <= self.owner.current_page < self.list_widget.count():
            self.list_widget.setCurrentRow(self.owner.current_page)

    def move_selected(self, where):
        row = self.list_widget.currentRow()
        count = self.list_widget.count()
        if row < 0 or count <= 1:
            return
        if where == "top":
            target = 0
        elif where == "up":
            target = max(0, row - 1)
        elif where == "down":
            target = min(count - 1, row + 1)
        else:
            target = count - 1
        if target == row:
            return
        item = self.list_widget.takeItem(row)
        self.list_widget.insertItem(target, item)
        self.list_widget.setCurrentRow(target)

    def get_order(self):
        return [self.list_widget.item(i).data(Qt.UserRole) for i in range(self.list_widget.count())]



class MergePageListWidget(QListWidget):
    """2つのPDFを並べてページをドラッグ＆ドロップで結合・並べ替えできるサムネイルリスト。"""

    def __init__(self, role: str, dialog, parent=None):
        super().__init__(parent)
        self.role = role
        self.dialog = dialog
        self.setViewMode(QListWidget.ListMode)
        self.setIconSize(QSize(84, 112))
        self.setSpacing(6)
        self.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.setDragEnabled(True)
        self.setAcceptDrops(True)
        self.setDropIndicatorShown(True)
        self.setDefaultDropAction(Qt.CopyAction if role == "right" else Qt.MoveAction)
        self.setDragDropMode(QAbstractItemView.DragDrop if role == "left" else QAbstractItemView.DragOnly)
        if role == "right":
            self.setAcceptDrops(True)
        self.setStyleSheet(
            "QListWidget { background: #f8fafc; border: 2px dashed #cbd5e1; border-radius: 6px; padding: 4px; }"
            "QListWidget::item { background: #ffffff; border: 1px solid #e2e8f0; border-radius: 4px; padding: 6px; margin: 2px; }"
            "QListWidget::item:selected { background: #dbeafe; border: 2px solid #2563eb; color: #0f172a; }"
        )

    def startDrag(self, supportedActions):
        items = self.selectedItems()
        if not items:
            return
        rows = sorted(self.row(it) for it in items)
        payload = {"source": self.role, "rows": rows}
        mime = QMimeData()
        mime.setData(MERGE_MIME_TYPE, json.dumps(payload).encode("utf-8"))
        drag = QDrag(self)
        drag.setMimeData(mime)
        pm = items[0].icon().pixmap(64, 84)
        if not pm.isNull():
            drag.setPixmap(pm)
        drag.exec(Qt.CopyAction if self.role == "right" else Qt.MoveAction)

    def _has_pdf_url(self, mime):
        if mime.hasUrls():
            for u in mime.urls():
                if u.isLocalFile() and u.toLocalFile().lower().endswith(".pdf"):
                    return True
        return False

    def dragEnterEvent(self, event):
        mime = event.mimeData()
        if self._has_pdf_url(mime):
            event.acceptProposedAction()
            return
        if self.role == "left" and mime.hasFormat(MERGE_MIME_TYPE):
            event.acceptProposedAction()
            return
        event.ignore()

    def dragMoveEvent(self, event):
        mime = event.mimeData()
        if self._has_pdf_url(mime):
            event.acceptProposedAction()
            return
        if self.role == "left" and mime.hasFormat(MERGE_MIME_TYPE):
            event.acceptProposedAction()
            return
        event.ignore()

    def dropEvent(self, event):
        mime = event.mimeData()
        if self._has_pdf_url(mime):
            for u in mime.urls():
                if u.isLocalFile() and u.toLocalFile().lower().endswith(".pdf"):
                    self.dialog.load_pdf_into_pane(self.role, u.toLocalFile())
                    event.acceptProposedAction()
                    return
        if self.role == "left" and mime.hasFormat(MERGE_MIME_TYPE):
            raw = bytes(mime.data(MERGE_MIME_TYPE).data()).decode("utf-8")
            payload = json.loads(raw)
            pos = event.position().toPoint() if hasattr(event, "position") else event.pos()
            target_item = self.itemAt(pos)
            if target_item is None:
                drop_row = self.count()
            else:
                rect = self.visualItemRect(target_item)
                drop_row = self.row(target_item)
                if pos.y() > rect.center().y():
                    drop_row += 1
            self.dialog.handle_page_drop(payload.get("source"), payload.get("rows", []), drop_row)
            event.acceptProposedAction()
            return
        event.ignore()

    def keyPressEvent(self, event):
        if self.role == "left" and event.key() in (Qt.Key_Delete, Qt.Key_Backspace):
            self.dialog.delete_selected_left_pages()
            event.accept()
            return
        super().keyPressEvent(event)


class PdfMergeDialog(QDialog):
    """2つのPDFを左右に並べて、ドラッグ＆ドロップで好きな位置にページを結合できる画面。"""

    def __init__(self, owner, initial_right_pdf=None, parent=None):
        super().__init__(parent or owner)
        self.owner = owner
        self.setWindowTitle("PDF結合（2つのPDFをドラッグ＆ドロップで合体）")
        self.resize(980, 660)
        self._source_docs = []
        self._left_entries = []
        self._right_entries = []
        self.applied_merged_doc = None
        self.saved_path = None

        root = QVBoxLayout(self)
        root.setSpacing(10)

        guide = QLabel(
            "右の「PDF 2」から左の「PDF 1」へ、ページをドラッグ＆ドロップすると好きな位置に差し込めるで！\n"
            "複数ページ選択（Ctrl / Shiftクリック）や、左の一覧での並べ替え・削除、エクスプローラーからのPDFドロップにも対応してるよ。"
        )
        guide.setWordWrap(True)
        guide.setStyleSheet(
            "background: #eff6ff; border: 1px solid #bfdbfe; border-radius: 6px; padding: 8px 10px; color: #1e3a8a;"
        )
        root.addWidget(guide)

        panes = QHBoxLayout()
        panes.setSpacing(10)

        left_box = QVBoxLayout()
        left_hdr = QHBoxLayout()
        self.left_title = QLabel("PDF 1（結合先・仕上がり順）")
        self.left_title.setStyleSheet("font-weight: bold; font-size: 13px; color: #0f172a;")
        left_hdr.addWidget(self.left_title, 1)
        btn_open_left = QPushButton("PDF 1 を開く...")
        btn_open_left.clicked.connect(lambda: self._browse_pdf("left"))
        left_hdr.addWidget(btn_open_left)
        left_box.addLayout(left_hdr)

        self.left_list = MergePageListWidget("left", self)
        left_box.addWidget(self.left_list, 1)

        left_tools = QHBoxLayout()
        btn_up = QPushButton("↑ 上へ")
        btn_up.clicked.connect(lambda: self.move_left_selected(-1))
        btn_down = QPushButton("↓ 下へ")
        btn_down.clicked.connect(lambda: self.move_left_selected(1))
        btn_del = QPushButton("選択ページを削除")
        btn_del.clicked.connect(self.delete_selected_left_pages)
        btn_rot_l = QPushButton("↺ 左回転")
        btn_rot_l.setToolTip("左の一覧で選んだページを左に90°回転します")
        btn_rot_l.clicked.connect(lambda: self.rotate_left_selected(-90))
        btn_rot_r = QPushButton("↻ 右回転")
        btn_rot_r.setToolTip("左の一覧で選んだページを右に90°回転します")
        btn_rot_r.clicked.connect(lambda: self.rotate_left_selected(90))
        left_tools.addWidget(btn_up)
        left_tools.addWidget(btn_down)
        left_tools.addWidget(btn_rot_l)
        left_tools.addWidget(btn_rot_r)
        left_tools.addWidget(btn_del)
        left_tools.addStretch(1)
        self.left_count_lbl = QLabel("合計: 0 ページ")
        self.left_count_lbl.setStyleSheet("font-weight: bold; color: #2563eb;")
        left_tools.addWidget(self.left_count_lbl)
        left_box.addLayout(left_tools)
        panes.addLayout(left_box, 5)

        mid_box = QVBoxLayout()
        mid_box.addStretch(1)
        self.btn_insert_sel = QPushButton("← 選択ページを挿入")
        self.btn_insert_sel.setToolTip("右で選んだページを、左の選択位置のすぐ後ろに差し込みます")
        self.btn_insert_sel.clicked.connect(self.insert_selected_right_to_left)
        mid_box.addWidget(self.btn_insert_sel)

        self.btn_append_all = QPushButton("← 全ページを末尾に追加")
        self.btn_append_all.setToolTip("右のPDFの全ページを、左のPDFの一番後ろに追加します")
        self.btn_append_all.clicked.connect(self.append_all_right_to_left)
        mid_box.addWidget(self.btn_append_all)
        mid_box.addStretch(1)
        panes.addLayout(mid_box, 0)

        right_box = QVBoxLayout()
        right_hdr = QHBoxLayout()
        self.right_title = QLabel("PDF 2（追加元のPDF）")
        self.right_title.setStyleSheet("font-weight: bold; font-size: 13px; color: #0f172a;")
        right_hdr.addWidget(self.right_title, 1)
        btn_open_right = QPushButton("PDF 2 を開く...")
        btn_open_right.clicked.connect(lambda: self._browse_pdf("right"))
        right_hdr.addWidget(btn_open_right)
        right_box.addLayout(right_hdr)

        self.right_list = MergePageListWidget("right", self)
        right_box.addWidget(self.right_list, 1)

        right_foot = QHBoxLayout()
        self.right_info_lbl = QLabel("PDFファイルをここにドロップしても開けるで！")
        self.right_info_lbl.setStyleSheet("color: #475569;")
        right_foot.addWidget(self.right_info_lbl, 1)
        right_box.addLayout(right_foot)
        panes.addLayout(right_box, 5)

        root.addLayout(panes, 1)

        bottom = QHBoxLayout()
        bottom.addStretch(1)
        self.btn_save_as = QPushButton("結合して別名保存...")
        self.btn_save_as.clicked.connect(self.save_merged_as)
        bottom.addWidget(self.btn_save_as)

        self.btn_apply = QPushButton("結合して編集画面に反映")
        self.btn_apply.setStyleSheet(
            "QPushButton { background: #2563eb; color: #ffffff; font-weight: bold; padding: 6px 16px; border-radius: 5px; }"
            "QPushButton:hover { background: #1d4ed8; }"
        )
        self.btn_apply.clicked.connect(self.apply_to_editor)
        bottom.addWidget(self.btn_apply)

        btn_close = QPushButton("キャンセル")
        btn_close.clicked.connect(self.reject)
        bottom.addWidget(btn_close)
        root.addLayout(bottom)

        if owner is not None and owner.pdf_doc is not None:
            owner.save_all_page_items()
            cur_doc = owner.build_edited_pdf_doc()
            label = os.path.basename(owner.source_path) if owner.source_path else "現在のPDF"
            self._load_doc_into_pane("left", cur_doc, label, owned=True)
        if initial_right_pdf:
            self.load_pdf_into_pane("right", initial_right_pdf)

    def _make_thumb_icon(self, doc, page_idx, extra_rotation=0):
        page = doc[page_idx]
        rect = page.rect
        if extra_rotation % 180:
            rect = fitz.Rect(0, 0, rect.height, rect.width)
        scale = min(84.0 / max(rect.width, 1.0), 112.0 / max(rect.height, 1.0))
        mat = fitz.Matrix(scale, scale)
        if extra_rotation % 360:
            mat = mat * fitz.Matrix(extra_rotation % 360)
        pix = page.get_pixmap(matrix=mat, alpha=False)
        img = QImage(pix.samples, pix.width, pix.height, pix.stride, QImage.Format_RGB888).copy()
        return QIcon(QPixmap.fromImage(img))

    def _browse_pdf(self, pane: str):
        title = "PDF 1（結合先）を開く" if pane == "left" else "PDF 2（追加元）を開く"
        path, _ = QFileDialog.getOpenFileName(self, title, "", "PDF (*.pdf)")
        if path:
            self.load_pdf_into_pane(pane, path)

    def load_pdf_into_pane(self, pane: str, path: str):
        try:
            doc = fitz.open(path)
            if len(doc) == 0:
                doc.close()
                QMessageBox.warning(self, "エラー", "ページが1枚もないPDFやったよ。")
                return False
        except Exception as e:
            QMessageBox.critical(self, "エラー", f"PDFを開けへんかったよ。\n{e}")
            return False
        self._load_doc_into_pane(pane, doc, os.path.basename(path), owned=True)
        return True

    def _load_doc_into_pane(self, pane: str, doc, label: str, owned: bool = True):
        doc_idx = len(self._source_docs)
        self._source_docs.append({"doc": doc, "label": label, "owned": owned})
        entries = []
        for p in range(len(doc)):
            entries.append({
                "doc_idx": doc_idx,
                "page_idx": p,
                "rotation": 0,
                "thumb": self._make_thumb_icon(doc, p),
                "src_label": label,
            })
        if pane == "left":
            self._left_entries = entries
            self.left_title.setText(f"PDF 1（結合先）: {label}")
            self._rebuild_list("left")
        else:
            self._right_entries = entries
            self.right_title.setText(f"PDF 2（追加元）: {label}")
            self.right_info_lbl.setText(f"{label}（全 {len(entries)} ページ）— 左へドラッグして結合！")
            self._rebuild_list("right")

    def _rebuild_list(self, pane: str, select_rows=None):
        lst = self.left_list if pane == "left" else self.right_list
        entries = self._left_entries if pane == "left" else self._right_entries
        lst.clear()
        for idx, ent in enumerate(entries):
            rot_note = f"  ↻{ent.get('rotation', 0) % 360}°" if ent.get("rotation", 0) % 360 else ""
            title = f"{idx + 1}ページ目{rot_note}\n[{ent['src_label']}  P.{ent['page_idx'] + 1}]"
            it = QListWidgetItem(ent["thumb"], title)
            it.setSizeHint(QSize(260, 124))
            lst.addItem(it)
        if select_rows:
            for r in select_rows:
                if 0 <= r < lst.count():
                    lst.item(r).setSelected(True)
        if pane == "left":
            self.left_count_lbl.setText(f"合計: {len(self._left_entries)} ページ")

    def handle_page_drop(self, source_role: str, rows, drop_row: int):
        rows = sorted(set(int(r) for r in rows))
        if not rows:
            return
        drop_row = max(0, min(int(drop_row), len(self._left_entries)))
        if source_role == "right":
            inserted = [dict(self._right_entries[r]) for r in rows if 0 <= r < len(self._right_entries)]
            if not inserted:
                return
            self._left_entries[drop_row:drop_row] = inserted
            self._rebuild_list("left", select_rows=range(drop_row, drop_row + len(inserted)))
        elif source_role == "left":
            valid = [r for r in rows if 0 <= r < len(self._left_entries)]
            if not valid:
                return
            moved = [self._left_entries[r] for r in valid]
            before_count = sum(1 for r in valid if r < drop_row)
            remaining = [e for i, e in enumerate(self._left_entries) if i not in set(valid)]
            ins_at = max(0, min(drop_row - before_count, len(remaining)))
            remaining[ins_at:ins_at] = moved
            self._left_entries = remaining
            self._rebuild_list("left", select_rows=range(ins_at, ins_at + len(moved)))

    def insert_selected_right_to_left(self):
        rows = sorted(self.right_list.row(it) for it in self.right_list.selectedItems())
        if not rows:
            QMessageBox.information(self, "案内", "右の「PDF 2」から入れたいページをクリックして選んでな！")
            return
        left_sel = sorted(self.left_list.row(it) for it in self.left_list.selectedItems())
        drop_row = (left_sel[-1] + 1) if left_sel else len(self._left_entries)
        self.handle_page_drop("right", rows, drop_row)

    def append_all_right_to_left(self):
        if not self._right_entries:
            QMessageBox.information(self, "案内", "先に右の「PDF 2 を開く...」からPDFを選んでな！")
            return
        self.handle_page_drop("right", list(range(len(self._right_entries))), len(self._left_entries))

    def move_left_selected(self, direction: int):
        rows = sorted(self.left_list.row(it) for it in self.left_list.selectedItems())
        if not rows:
            return
        if direction < 0 and rows[0] > 0:
            self.handle_page_drop("left", rows, rows[0] - 1)
        elif direction > 0 and rows[-1] < len(self._left_entries) - 1:
            self.handle_page_drop("left", rows, rows[-1] + 2)

    def delete_selected_left_pages(self):
        rows = sorted(set(self.left_list.row(it) for it in self.left_list.selectedItems()))
        if not rows:
            return
        if len(rows) >= len(self._left_entries):
            QMessageBox.warning(self, "注意", "ページを全部消すことはできへんで（最低1ページ残してな）。")
            return
        row_set = set(rows)
        self._left_entries = [e for i, e in enumerate(self._left_entries) if i not in row_set]
        self._rebuild_list("left")

    def rotate_left_selected(self, angle: int):
        rows = sorted(set(self.left_list.row(it) for it in self.left_list.selectedItems()))
        if not rows:
            cur = self.left_list.currentRow()
            if cur < 0:
                QMessageBox.information(self, "案内", "回転したいページを左の一覧でクリックして選んでな！")
                return
            rows = [cur]
        for r in rows:
            if 0 <= r < len(self._left_entries):
                ent = self._left_entries[r]
                ent["rotation"] = (int(ent.get("rotation", 0)) + angle) % 360
                ent["thumb"] = self._make_thumb_icon(self._source_docs[ent["doc_idx"]]["doc"], ent["page_idx"], ent["rotation"])
        self._rebuild_list("left", select_rows=rows)

    def build_merged_document(self):
        """左ペインの並び順どおりにベクター品質のまま結合した fitz.Document を返す。"""
        if not self._left_entries:
            return None
        out = fitz.open()
        for ent in self._left_entries:
            src_doc = self._source_docs[ent["doc_idx"]]["doc"]
            p = ent["page_idx"]
            out.insert_pdf(src_doc, from_page=p, to_page=p)
            extra = int(ent.get("rotation", 0)) % 360
            if extra:
                new_page = out[-1]
                new_page.set_rotation((new_page.rotation + extra) % 360)
        return out

    def save_merged_as(self):
        if not self._left_entries:
            QMessageBox.warning(self, "案内", "左の「PDF 1」にページがありません。")
            return
        path, _ = QFileDialog.getSaveFileName(self, "結合したPDFを保存", "結合済み.pdf", "PDF (*.pdf)")
        if not path:
            return
        if not path.lower().endswith(".pdf"):
            path += ".pdf"
        out = None
        try:
            out = self.build_merged_document()
            out.save(path, garbage=4, deflate=True)
            self.saved_path = path
            QMessageBox.information(self, "完了", f"結合したPDFを保存したで！（全 {len(out)} ページ）\n{path}")
        except Exception as e:
            QMessageBox.critical(self, "エラー", f"保存できへんかったよ。\n{e}")
        finally:
            if out is not None:
                out.close()

    def apply_to_editor(self):
        if not self._left_entries:
            QMessageBox.warning(self, "案内", "左の「PDF 1」にページがありません。")
            return
        self.applied_merged_doc = self.build_merged_document()
        self.accept()

    def closeEvent(self, event):
        self._cleanup_docs()
        super().closeEvent(event)

    def done(self, r):
        self._cleanup_docs()
        super().done(r)

    def _cleanup_docs(self):
        for info in self._source_docs:
            if info.get("owned") and info.get("doc") is not None:
                try:
                    info["doc"].close()
                except Exception:
                    pass
                info["doc"] = None


def _decorate_drag_pixmap_count(pm, count):
    """複数ページをドラッグしているとき、サムネイルの右上に枚数バッジを付ける。"""
    out = QPixmap(pm.width() + 14, pm.height() + 6)
    out.fill(Qt.transparent)
    p = QPainter(out)
    p.setRenderHint(QPainter.Antialiasing)
    p.drawPixmap(0, 6, pm)
    badge = QRect(out.width() - 26, 0, 26, 20)
    p.setBrush(QBrush(QColor(22, 163, 74)))
    p.setPen(QPen(Qt.white, 1.5))
    p.drawRoundedRect(badge, 8, 8)
    p.setPen(Qt.white)
    f = QFont()
    f.setBold(True)
    f.setPointSize(9)
    p.setFont(f)
    p.drawText(badge, Qt.AlignCenter, str(count))
    p.end()
    return out


def decode_window_page_drag_payload(mime, load_pdf=True):
    """別ウィンドウからのページドラッグのデータを読み取る。
    戻り値: {"window_id", "pid", "filename", "pages", "doc"(load_pdf時)} または None。"""
    if mime is None or not mime.hasFormat(WINDOW_PAGE_DRAG_MIME):
        return None
    try:
        raw = bytes(mime.data(WINDOW_PAGE_DRAG_MIME).data()).decode("utf-8")
        data = json.loads(raw)
    except Exception:
        return None
    if not isinstance(data, dict):
        return None
    info = {
        "window_id": str(data.get("window_id", "")),
        "pid": data.get("pid"),
        "filename": str(data.get("filename") or "別のPDF"),
        "pages": [int(p) for p in data.get("pages", []) if isinstance(p, (int, float))],
    }
    if not load_pdf:
        return info
    pdf_bytes = None
    b64 = data.get("pdf_b64")
    if b64:
        try:
            pdf_bytes = base64.b64decode(b64)
        except Exception:
            pdf_bytes = None
    if not pdf_bytes and data.get("temp_path"):
        try:
            with open(data["temp_path"], "rb") as f:
                pdf_bytes = f.read()
        except Exception:
            pdf_bytes = None
    if not pdf_bytes:
        return None
    try:
        doc = fitz.open(stream=pdf_bytes, filetype="pdf")
        if len(doc) == 0:
            doc.close()
            return None
    except Exception:
        return None
    info["doc"] = doc
    if len(info["pages"]) != len(doc):
        info["pages"] = list(range(len(doc)))
    return info


class MergePreviewDialog(QDialog):
    """別ウィンドウからドロップされたページを結合する前に、仕上がりをプレビューして確認する画面。"""

    PREV_W = 120
    PREV_H = 160

    def __init__(self, target_doc, source_doc, source_filename, source_pages, drop_index,
                 target_filename="", parent=None):
        super().__init__(parent)
        self.target_doc = target_doc      # 結合先（編集内容を反映済み）の fitz.Document または None
        self.source_doc = source_doc      # ドロップされたページだけの fitz.Document
        self.source_filename = source_filename or "別のPDF"
        self.source_pages = list(source_pages or range(len(source_doc)))
        self.target_filename = target_filename or "このPDF"
        self.target_count = len(target_doc) if target_doc is not None else 0
        self.drop_index = max(0, min(int(drop_index), self.target_count))
        self.insert_index = self.drop_index
        self.setWindowTitle("結合プレビュー（確認してから確定）")
        self.resize(900, 640)

        root = QVBoxLayout(self)
        root.setSpacing(10)
        guide = QLabel(
            f"「{self.source_filename}」から {len(self.source_doc)} ページを持ってきたで！\n"
            "下のプレビューで結合後の並び順を確かめて、よければ「この内容で結合を確定」を押してな。"
            "緑の枠が【追加】されるページやで。入れる場所は上の選択欄やボタンで変えられるよ。"
        )
        guide.setWordWrap(True)
        guide.setStyleSheet(
            "background: #eff6ff; border: 1px solid #bfdbfe; border-radius: 6px; padding: 8px 10px; color: #1e3a8a;"
        )
        root.addWidget(guide)

        pos_row = QHBoxLayout()
        lbl = QLabel("入れる場所:")
        lbl.setStyleSheet("font-weight: bold;")
        pos_row.addWidget(lbl)
        self.pos_combo = QComboBox()
        self.pos_combo.setMinimumWidth(260)
        self.pos_combo.setToolTip("追加するページをどこに入れるか選ぶで")
        self._combo_indices = []
        self._fill_combo()
        self.pos_combo.currentIndexChanged.connect(self._on_combo_changed)
        pos_row.addWidget(self.pos_combo)

        self.btn_top = QPushButton("先頭へ")
        self.btn_prev = QPushButton("◀ 1つ前へ")
        self.btn_next = QPushButton("1つ後ろへ ▶")
        self.btn_bottom = QPushButton("末尾へ")
        self.btn_top.setToolTip("追加するページを一番最初に入れる")
        self.btn_prev.setToolTip("追加するページを1ページ分前にずらす")
        self.btn_next.setToolTip("追加するページを1ページ分後ろにずらす")
        self.btn_bottom.setToolTip("追加するページを一番最後に入れる")
        self.btn_top.clicked.connect(lambda: self.set_insert_index(0))
        self.btn_prev.clicked.connect(lambda: self.set_insert_index(self.insert_index - 1))
        self.btn_next.clicked.connect(lambda: self.set_insert_index(self.insert_index + 1))
        self.btn_bottom.clicked.connect(lambda: self.set_insert_index(self.target_count))
        for b in (self.btn_top, self.btn_prev, self.btn_next, self.btn_bottom):
            pos_row.addWidget(b)
        pos_row.addStretch(1)
        root.addLayout(pos_row)

        self.preview_list = QListWidget()
        self.preview_list.setViewMode(QListWidget.IconMode)
        self.preview_list.setFlow(QListWidget.LeftToRight)
        self.preview_list.setWrapping(True)
        self.preview_list.setResizeMode(QListWidget.Adjust)
        self.preview_list.setMovement(QListWidget.Static)
        self.preview_list.setSelectionMode(QAbstractItemView.NoSelection)
        self.preview_list.setSpacing(8)
        self.preview_list.setIconSize(QSize(self.PREV_W + 20, self.PREV_H + 56))
        self.preview_list.setStyleSheet(
            "QListWidget { background: #f1f5f9; border: 1px solid #cbd5e1; border-radius: 6px; padding: 6px; }"
        )
        root.addWidget(self.preview_list, 1)

        self.summary_label = QLabel("")
        self.summary_label.setStyleSheet("font-weight: bold; color: #0f172a; padding: 2px 4px;")
        root.addWidget(self.summary_label)

        footer = QHBoxLayout()
        legend_old = QLabel("  元のページ  ")
        legend_old.setStyleSheet("border: 2px solid #94a3b8; border-radius: 4px; background: white; padding: 2px 6px;")
        legend_new = QLabel("  【追加】されるページ  ")
        legend_new.setStyleSheet(
            "border: 3px solid #16a34a; border-radius: 4px; background: #dcfce7; color: #14532d; font-weight: bold; padding: 2px 6px;"
        )
        footer.addWidget(legend_old)
        footer.addWidget(legend_new)
        footer.addStretch(1)
        self.btn_cancel = QPushButton("キャンセル")
        self.btn_cancel.setToolTip("結合をやめる（このウィンドウのPDFは変わらへんで）")
        self.btn_cancel.clicked.connect(self.reject)
        self.btn_ok = QPushButton("この内容で結合を確定")
        self.btn_ok.setDefault(True)
        self.btn_ok.setStyleSheet(
            "QPushButton { background: #16a34a; color: white; font-weight: bold; border-radius: 5px; padding: 7px 18px; }"
            "QPushButton:hover { background: #15803d; }"
        )
        self.btn_ok.clicked.connect(self.accept)
        footer.addWidget(self.btn_cancel)
        footer.addWidget(self.btn_ok)
        root.addLayout(footer)

        if self.target_count == 0:
            for b in (self.btn_top, self.btn_prev, self.btn_next, self.btn_bottom):
                b.setEnabled(False)
            self.pos_combo.setEnabled(False)
        self.refresh_preview()

    def _drop_label(self):
        if self.drop_index <= 0:
            return "ドロップ位置（先頭）"
        if self.drop_index >= self.target_count:
            return "ドロップ位置（末尾）"
        return f"ドロップ位置（P.{self.drop_index} の後ろ）"

    def _fill_combo(self):
        self.pos_combo.blockSignals(True)
        self.pos_combo.clear()
        self._combo_indices = []
        n = self.target_count
        entries = [(self.drop_index, self._drop_label())]
        if self.drop_index != 0:
            entries.append((0, "先頭に追加"))
        for k in range(1, n):
            if k != self.drop_index:
                entries.append((k, f"P.{k} の後ろ"))
        if self.drop_index != n and n > 0:
            entries.append((n, "末尾に追加"))
        for idx, text in entries:
            self.pos_combo.addItem(text)
            self._combo_indices.append(idx)
        self.pos_combo.blockSignals(False)

    def _on_combo_changed(self, i):
        if 0 <= i < len(self._combo_indices):
            self.set_insert_index(self._combo_indices[i])

    def set_insert_index(self, idx):
        idx = max(0, min(int(idx), self.target_count))
        self.insert_index = idx
        # 選択欄の表示を合わせる（なければ「指定位置」として追加）
        self.pos_combo.blockSignals(True)
        if idx in self._combo_indices:
            self.pos_combo.setCurrentIndex(self._combo_indices.index(idx))
        else:
            self.pos_combo.addItem(f"P.{idx} の後ろ")
            self._combo_indices.append(idx)
            self.pos_combo.setCurrentIndex(len(self._combo_indices) - 1)
        self.pos_combo.blockSignals(False)
        self.refresh_preview()

    def result_order(self):
        """結合後の並び順 [("old", i) / ("new", j), ...] を返す。"""
        order = [("old", i) for i in range(self.insert_index)]
        order += [("new", j) for j in range(len(self.source_doc))]
        order += [("old", i) for i in range(self.insert_index, self.target_count)]
        return order

    def _thumb_pixmap(self, page):
        rect = page.rect
        scale = min(self.PREV_W / max(rect.width, 1.0), self.PREV_H / max(rect.height, 1.0))
        pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False)
        img = QImage(pix.samples, pix.width, pix.height, pix.stride, QImage.Format_RGB888).copy()
        return QPixmap.fromImage(img)

    def _make_card(self, pixmap, is_new, seq_no, caption):
        border = 4 if is_new else 2
        pad = 6
        label_h = 40
        card_w = self.PREV_W + pad * 2 + 8
        card_h = self.PREV_H + pad * 2 + label_h + 4
        card = QPixmap(card_w, card_h)
        card.fill(Qt.transparent)
        p = QPainter(card)
        p.setRenderHint(QPainter.Antialiasing)
        p.setBrush(QBrush(QColor(240, 253, 244) if is_new else QColor(255, 255, 255)))
        p.setPen(QPen(QColor(22, 163, 74) if is_new else QColor(148, 163, 184), border))
        p.drawRoundedRect(QRectF(border / 2, border / 2, card_w - border, card_h - border), 6, 6)
        px = (card_w - pixmap.width()) // 2
        py = pad + (self.PREV_H - pixmap.height()) // 2
        p.drawPixmap(px, py, pixmap)
        p.setBrush(Qt.NoBrush)  # 直前の背景ブラシでサムネイルを塗りつぶさないようにする
        p.setPen(QPen(QColor(203, 213, 225), 1))
        p.drawRect(px, py, pixmap.width() - 1, pixmap.height() - 1)
        # 結合後のページ番号
        p.setPen(QColor(21, 128, 61) if is_new else QColor(51, 65, 85))
        f = QFont("Yu Gothic", 9)
        f.setBold(is_new)
        p.setFont(f)
        p.drawText(QRect(4, pad + self.PREV_H + 2, card_w - 8, 18), Qt.AlignCenter, f"{seq_no} ページ目")
        p.drawText(QRect(4, pad + self.PREV_H + 20, card_w - 8, 18), Qt.AlignCenter, caption)
        if is_new:
            badge = QRect(6, 6, 52, 20)
            p.setBrush(QBrush(QColor(22, 163, 74)))
            p.setPen(Qt.NoPen)
            p.drawRoundedRect(badge, 5, 5)
            p.setPen(Qt.white)
            fb = QFont("Yu Gothic", 9)
            fb.setBold(True)
            p.setFont(fb)
            p.drawText(badge, Qt.AlignCenter, "【追加】")
        p.end()
        return card

    def refresh_preview(self):
        self.preview_list.clear()
        short = self.source_filename
        if len(short) > 10:
            short = short[:9] + "…"
        for seq, (kind, i) in enumerate(self.result_order(), start=1):
            if kind == "old":
                pm = self._thumb_pixmap(self.target_doc[i])
                card = self._make_card(pm, False, seq, f"元 P.{i + 1}")
                tip = f"結合後 {seq} ページ目：もとの {i + 1} ページ目"
            else:
                pm = self._thumb_pixmap(self.source_doc[i])
                src_no = self.source_pages[i] + 1 if i < len(self.source_pages) else i + 1
                card = self._make_card(pm, True, seq, f"【追加】{short} P.{src_no}")
                tip = f"結合後 {seq} ページ目：【追加】{self.source_filename} の {src_no} ページ目"
            item = QListWidgetItem(QIcon(card), "")
            item.setToolTip(tip)
            item.setData(Qt.UserRole, (kind, i))
            item.setSizeHint(QSize(card.width() + 4, card.height() + 4))
            self.preview_list.addItem(item)
        n_new = len(self.source_doc)
        total = self.target_count + n_new
        if self.insert_index <= 0:
            where = "先頭"
        elif self.insert_index >= self.target_count:
            where = "末尾"
        else:
            where = f"P.{self.insert_index} の後ろ"
        self.summary_label.setText(
            f"結合後は全 {total} ページ（もとの {self.target_count} ページ ＋ 追加 {n_new} ページ）　／　入れる場所：{where}"
        )
        self.btn_prev.setEnabled(self.target_count > 0 and self.insert_index > 0)
        self.btn_top.setEnabled(self.target_count > 0 and self.insert_index > 0)
        self.btn_next.setEnabled(self.target_count > 0 and self.insert_index < self.target_count)
        self.btn_bottom.setEnabled(self.target_count > 0 and self.insert_index < self.target_count)


def make_undo_redo_icon(redo=False, size=32):
    """Excel風の曲線矢印アイコン（元に戻す＝左向き／やり直す＝右向き）を描く。"""
    def draw(color):
        pm = QPixmap(size, size)
        pm.fill(Qt.transparent)
        pt = QPainter(pm)
        pt.setRenderHint(QPainter.Antialiasing, True)
        if redo:
            pt.translate(size, 0)
            pt.scale(-1, 1)
        pen = QPen(QColor(color), size * 0.11)
        pen.setCapStyle(Qt.RoundCap)
        pen.setJoinStyle(Qt.RoundJoin)
        pt.setPen(pen)
        pt.setBrush(Qt.NoBrush)
        # 右下から上へ回り込み、左へ向かう曲線
        path = QPainterPath()
        path.moveTo(size * 0.80, size * 0.78)
        path.cubicTo(size * 0.86, size * 0.40, size * 0.62, size * 0.22, size * 0.36, size * 0.30)
        path.lineTo(size * 0.24, size * 0.34)
        pt.drawPath(path)
        # 矢じり（左向き）
        head = QPolygonF([
            QPointF(size * 0.10, size * 0.40),
            QPointF(size * 0.34, size * 0.16),
            QPointF(size * 0.36, size * 0.52),
        ])
        pt.setPen(Qt.NoPen)
        pt.setBrush(QBrush(QColor(color)))
        pt.drawPolygon(head)
        pt.end()
        return pm
    icon = QIcon()
    icon.addPixmap(draw("#2563eb"), QIcon.Normal)
    icon.addPixmap(draw("#2563eb"), QIcon.Active)
    icon.addPixmap(draw("#b6bcc6"), QIcon.Disabled)
    return icon


class PDFTextAdder(QMainWindow):
    # 同じプロセスで開いている編集ウィンドウ一覧（2つ目のウィンドウが消えないよう参照を保持）
    _open_windows = []

    def __init__(self, initial_pdf=None):
        super().__init__()
        self.window_drag_id = uuid.uuid4().hex
        if self not in PDFTextAdder._open_windows:
            PDFTextAdder._open_windows.append(self)
        self._second_windows = []
        self.setWindowTitle("PDFテキスト追加＆編集ツール")
        app_icon = load_app_icon()
        if not app_icon.isNull():
            self.setWindowIcon(app_icon)
        self.setAcceptDrops(True)
        self._initial_pdf = initial_pdf
        # Windowsの1366x768や125%/150% DPI環境でも下部ステータスバーが見切れない初期サイズに収める
        screen = QApplication.primaryScreen()
        if screen is not None:
            avail = screen.availableGeometry()
            init_w = min(1240, max(960, avail.width() - 60))
            init_h = min(760, max(620, avail.height() - 60))
            self.resize(init_w, init_h)
        else:
            self.resize(1200, 740)

        self.pdf_doc = None
        self.source_path = None
        self.current_page = 0
        self.page_texts = {}
        self.page_entries = []  # 全ページ縦連続表示のページ情報リスト
        self.adding_mode = False
        self.adding_box_mode = False
        self.adding_shape_mode = None  # None / "rect" / "ellipse"
        self.adding_arrow_mode = False
        self.adding_stamp_mode = None
        self.current_line_width = DEFAULT_SHAPE_LINE_WIDTH
        self.current_arrow_color = QColor(DEFAULT_ARROW_COLOR)
        self.current_arrow_thickness = DEFAULT_ARROW_THICKNESS
        self.render_scale = 2.0
        self.current_color = QColor(0, 0, 0)
        self.current_fill_color = QColor(DEFAULT_FILL_COLOR)
        self.current_border_color = QColor(DEFAULT_BORDER_COLOR)
        self._undo_stack = []
        self._redo_stack = []
        self._restoring_undo = False
        self._stamp_prefs = self._load_stamp_prefs()
        self.selected_item = None
        self._loading = False
        self._syncing_ui = False
        self._scrolling_programmatically = False
        self.range_select_mode = False
        self.clipboard_items = []
        self.clipboard_page = None
        self._paste_count = 0
        self._last_click_scene_pos = None
        self._view_mode = "fit_width"  # "fit_width" / "fit_page" / "custom"
        self._user_zoomed = False
        self.selected_pdf_rect = None
        self.selected_pdf_page = None
        self._pdf_selection_item = None
        self._event_filter_installed = False
        self.is_dirty = False
        self._clean_signature = None
        self._clean_doc_sig = None
        self._doc_sig_cache = None
        self._dirty_check_pending = False

        self.init_ui()
        self._apply_modern_style()
        self.update_undo_redo_buttons()
        self.scene.changed.connect(self._on_scene_changed_for_dirty)
        app_inst = QApplication.instance()
        if app_inst is not None:
            app_inst.installEventFilter(self)
            self._event_filter_installed = True

    @property
    def pixmap_item(self):
        """現在表示中ページのピクスマップを返す（既存コード・テスト互換用）。"""
        if self.page_entries and 0 <= self.current_page < len(self.page_entries):
            return self.page_entries[self.current_page]["pixmap_item"]
        return None

    def _apply_modern_style(self):
        """見やすくスッキリしたモダンなライトUIスタイルを適用する。"""
        self.setStyleSheet("""
            QMainWindow {
                background-color: #f4f6f9;
            }
            QToolBar {
                background-color: #ffffff;
                border-bottom: 1px solid #dce1e8;
                spacing: 2px;
                padding: 3px 5px;
            }
            QToolBar::separator {
                background-color: #dce1e8;
                width: 1px;
                margin: 4px 3px;
            }
            QToolButton {
                background-color: transparent;
                border: 1px solid transparent;
                border-radius: 5px;
                padding: 4px 5px;
                color: #1f2937;
                font-size: 12px;
            }
            QToolButton:hover {
                background-color: #edf2f9;
                border-color: #c7d4e6;
            }
            QToolButton:pressed {
                background-color: #dce7f7;
            }
            QToolButton:checked {
                background-color: #1d6fd6;
                border-color: #1558ad;
                color: #ffffff;
                font-weight: bold;
            }
            QToolButton:disabled {
                color: #9ca3af;
            }
            QToolButton#undoRedoButton {
                padding: 3px 3px;
                color: #1f2937;
            }
            QToolButton#undoRedoButton:disabled {
                color: #b6bcc6;
                background-color: transparent;
                border-color: transparent;
            }
            QPushButton {
                background-color: #ffffff;
                border: 1px solid #cfd6e0;
                border-radius: 5px;
                padding: 3px 9px;
                color: #1f2937;
                font-size: 12px;
            }
            QPushButton:hover {
                background-color: #edf2f9;
                border-color: #9eb7d9;
            }
            QPushButton:pressed {
                background-color: #dce7f7;
            }
            QLineEdit, QSpinBox, QComboBox {
                background-color: #ffffff;
                border: 1px solid #cfd6e0;
                border-radius: 4px;
                padding: 2px 6px;
                min-height: 22px;
                color: #1f2937;
                font-size: 12px;
            }
            QLineEdit:focus, QSpinBox:focus, QComboBox:focus {
                border-color: #1d6fd6;
            }
            QLabel {
                color: #374151;
                font-size: 12px;
            }
            QCheckBox {
                color: #1f2937;
                font-size: 12px;
                spacing: 4px;
            }
            QSplitter::handle {
                background-color: #dce1e8;
                width: 2px;
            }
            QListWidget#thumbList {
                background-color: #f8fafc;
                border: none;
                padding: 6px 4px;
                outline: none;
            }
            QListWidget#thumbList::item {
                background-color: #ffffff;
                border: 1px solid #e2e8f0;
                border-radius: 6px;
                padding: 6px;
                margin-bottom: 4px;
                color: #334155;
            }
            QListWidget#thumbList::item:hover {
                background-color: #f0f6ff;
                border-color: #93c5fd;
            }
            QListWidget#thumbList::item:selected {
                background-color: #e6f0ff;
                border: 2px solid #1d6fd6;
                color: #0f172a;
                font-weight: bold;
            }
            QStatusBar {
                background-color: #ffffff;
                border-top: 1px solid #dce1e8;
                color: #334155;
                font-size: 12px;
                min-height: 24px;
            }
        """)

    def _disable_toolbar_focus(self, toolbar):
        """ツールバーのボタンをクリックしてもフォーカス移動で選択状態が外れないようにする。"""
        toolbar.setFocusPolicy(Qt.NoFocus)
        for btn in toolbar.findChildren(QToolButton):
            btn.setFocusPolicy(Qt.NoFocus)
        for btn in toolbar.findChildren(QPushButton):
            btn.setFocusPolicy(Qt.NoFocus)

    def init_ui(self):
        # ---------- ツールバー1段目：ファイル ／ 図形・テキスト ／ 範囲選択・編集 ／ ズーム ----------
        main_tb = QToolBar("メイン")
        main_tb.setMovable(False)
        self.addToolBar(main_tb)

        self.act_toggle_thumbs = QAction("ページ一覧", self)
        self.act_toggle_thumbs.setCheckable(True)
        self.act_toggle_thumbs.setChecked(True)
        self.act_toggle_thumbs.setToolTip("左側のページサムネイル一覧パネルを開閉します")
        self.act_toggle_thumbs.toggled.connect(self.toggle_thumbnail_panel)
        main_tb.addAction(self.act_toggle_thumbs)

        act_open = QAction("PDFを開く", self)
        act_open.setToolTip("編集するPDFファイルを開きます")
        act_open.triggered.connect(self.open_pdf)
        main_tb.addAction(act_open)

        self.act_overwrite = QAction("上書き保存", self)
        self.act_overwrite.setToolTip("編集した内容を、いま開いているPDFにそのまま上書き保存します（Ctrl+S）")
        self.act_overwrite.setShortcut("Ctrl+S")
        self.act_overwrite.triggered.connect(self.save_overwrite)
        self.act_overwrite.setEnabled(False)
        main_tb.addAction(self.act_overwrite)

        self.act_save = QAction("名前を付けて保存", self)
        self.act_save.setToolTip("編集した内容を、好きなファイル名・フォルダに別名で保存します（Ctrl+Shift+S）")
        self.act_save.setShortcut("Ctrl+Shift+S")
        self.act_save.triggered.connect(self.save_pdf)
        self.act_save.setEnabled(False)
        main_tb.addAction(self.act_save)

        file_menu = self.menuBar().addMenu("ファイル(&F)")
        act_menu_open = QAction("PDFを開く...", self)
        act_menu_open.triggered.connect(self.open_pdf)
        file_menu.addAction(act_menu_open)
        self.act_open_second = QAction("2つ目のウィンドウを並べて開く...", self)
        self.act_open_second.setToolTip(
            "もう1つのPDFを別ウィンドウで左右に並べて開きます。ページ一覧のサムネイルをもう片方のウィンドウへドラッグすると結合できます"
        )
        self.act_open_second.triggered.connect(lambda: self.open_second_window())
        file_menu.addAction(self.act_open_second)
        file_menu.addSeparator()
        file_menu.addAction(self.act_overwrite)
        file_menu.addAction(self.act_save)

        self.act_print = QAction("印刷", self)
        self.act_print.setToolTip("編集したPDFをそのまま印刷します（Ctrl+P）")
        self.act_print.triggered.connect(self.print_pdf)
        self.act_print.setEnabled(False)
        main_tb.addAction(self.act_print)
        file_menu.addSeparator()
        file_menu.addAction(self.act_print)

        main_tb.addSeparator()

        # Excel風「元に戻す」「やり直す」ボタン（Ctrl+Z / Ctrl+Y と同じ動作）
        self.btn_undo = QToolButton(main_tb)
        self.btn_undo.setObjectName("undoRedoButton")
        self.btn_undo.setText("元に戻す")
        self.btn_undo.setIcon(make_undo_redo_icon(redo=False))
        # 1段目はボタンが多く横幅がぎりぎりなので、Excelのクイックアクセスツールバーと同じ
        # 「曲線矢印アイコンだけ」の表示にして、既存ボタンが隠れないようにする（名前はツールチップで表示）
        self.btn_undo.setToolButtonStyle(Qt.ToolButtonIconOnly)
        self.btn_undo.setIconSize(QSize(22, 22))
        self.btn_undo.setToolTip("元に戻す：ひとつ前の操作に戻します（Ctrl+Z）\n元に戻せる操作がないときはグレーになります")
        self.btn_undo.setFocusPolicy(Qt.NoFocus)
        self.btn_undo.clicked.connect(self.undo)
        main_tb.addWidget(self.btn_undo)

        self.btn_redo = QToolButton(main_tb)
        self.btn_redo.setObjectName("undoRedoButton")
        self.btn_redo.setText("やり直す")
        self.btn_redo.setIcon(make_undo_redo_icon(redo=True))
        self.btn_redo.setToolButtonStyle(Qt.ToolButtonIconOnly)
        self.btn_redo.setIconSize(QSize(22, 22))
        self.btn_redo.setToolTip("やり直す：元に戻した操作をやり直します（Ctrl+Y）\nやり直せる操作がないときはグレーになります")
        self.btn_redo.setFocusPolicy(Qt.NoFocus)
        self.btn_redo.clicked.connect(self.redo)
        main_tb.addWidget(self.btn_redo)

        act_add_box = QAction("テキスト枠", self)
        act_add_box.setToolTip("押したあと、PDF上の置きたい場所をクリックするとExcel風のテキストボックスを置けます")
        act_add_box.triggered.connect(self.start_add_box)
        main_tb.addAction(act_add_box)

        act_add_rect = QAction("四角形", self)
        act_add_rect.setToolTip("押したあと、PDF上の置きたい場所をクリックすると四角形の図形を置けます")
        act_add_rect.triggered.connect(lambda: self.start_add_shape("rect"))
        main_tb.addAction(act_add_rect)

        act_add_ellipse = QAction("楕円", self)
        act_add_ellipse.setToolTip("押したあと、PDF上の置きたい場所をクリックすると楕円（丸）の図形を置けます")
        act_add_ellipse.triggered.connect(lambda: self.start_add_shape("ellipse"))
        main_tb.addAction(act_add_ellipse)

        self.act_add_arrow = QAction("矢印追加", self)
        self.act_add_arrow.setToolTip(
            "Excelのように矢印を置きます。押したあと、PDF上をクリックすると右向きの矢印を置きます。\n"
            "ドラッグすると、ドラッグした向きに矢印を引けます（Escでキャンセル）"
        )
        self.act_add_arrow.triggered.connect(self.start_add_arrow)
        main_tb.addAction(self.act_add_arrow)

        self.act_add_hanko = QAction("印鑑", self)
        self.act_add_hanko.setToolTip("丸印（ハンコ）を作成してPDFの好きな場所に押せます")
        self.act_add_hanko.triggered.connect(self.start_add_hanko)
        main_tb.addAction(self.act_add_hanko)

        self.act_add_date_stamp = QAction("日付印", self)
        self.act_add_date_stamp.setToolTip("部署名・日付・名前が入った日付印（データー印）を作成してPDFに押せます")
        self.act_add_date_stamp.triggered.connect(self.start_add_date_stamp)
        main_tb.addAction(self.act_add_date_stamp)

        main_tb.addSeparator()

        self.act_select_area = QAction("範囲選択", self)
        self.act_select_area.setCheckable(True)
        self.act_select_area.setToolTip(
            "ONにしてPDF上をドラッグするとペイントのように範囲を囲めます。"
            "そのまま切り取り(Ctrl+X)・コピー(Ctrl+C)・枠内ドラッグ移動ができます"
        )
        self.act_select_area.toggled.connect(self.toggle_range_select)
        main_tb.addAction(self.act_select_area)

        self.act_cut = QAction("切り取り", self)
        self.act_cut.setToolTip("選んだ範囲やアイテムを切り取ります（Ctrl+X）")
        self.act_cut.triggered.connect(lambda: self.cut_selected(from_toolbar=True))
        main_tb.addAction(self.act_cut)

        self.act_copy = QAction("コピー", self)
        self.act_copy.setToolTip("選んだ範囲やアイテムをコピーします（Ctrl+C）")
        self.act_copy.triggered.connect(lambda: self.copy_selected(from_toolbar=True))
        main_tb.addAction(self.act_copy)

        self.act_paste = QAction("貼り付け", self)
        self.act_paste.setToolTip("コピー・切り取りした内容を貼り付けます（Ctrl+V）。先にPDFの余白をクリックしておくとその位置に貼れます")
        self.act_paste.triggered.connect(lambda: self.paste_items(from_toolbar=True))
        main_tb.addAction(self.act_paste)

        main_tb.addSeparator()

        act_zoom_out = QAction("縮小", self)
        act_zoom_out.setToolTip("表示を小さくします（Ctrl+ホイール下でもOK）")
        act_zoom_out.triggered.connect(lambda: self.zoom(0.85))
        main_tb.addAction(act_zoom_out)

        act_zoom_in = QAction("拡大", self)
        act_zoom_in.setToolTip("表示を大きくします（Ctrl+ホイール上でもOK）")
        act_zoom_in.triggered.connect(lambda: self.zoom(1.18))
        main_tb.addAction(act_zoom_in)

        act_fit_width = QAction("幅合わせ", self)
        act_fit_width.setToolTip("PDFの横幅を画面に合わせます")
        act_fit_width.triggered.connect(self.fit_to_width)
        main_tb.addAction(act_fit_width)

        act_reset_zoom = QAction("全体表示", self)
        act_reset_zoom.setToolTip("現在のページ全体が見える大きさに合わせます")
        act_reset_zoom.triggered.connect(self.reset_zoom)
        main_tb.addAction(act_reset_zoom)

        self._disable_toolbar_focus(main_tb)
        self.addToolBarBreak()

        # ---------- ツールバー2段目：ページ操作 ／ 書式・文字追加 ----------
        sub_tb = QToolBar("書式とページ")
        sub_tb.setMovable(False)
        self.addToolBar(sub_tb)

        lbl_page = QLabel(" P:")
        sub_tb.addWidget(lbl_page)
        self.page_spin = QSpinBox()
        self.page_spin.setMinimum(1)
        self.page_spin.setMaximum(1)
        self.page_spin.setFixedWidth(48)
        self.page_spin.setToolTip("見たいページ番号を選ぶとそのページへ移動します")
        self.page_spin.valueChanged.connect(self.on_page_changed)
        sub_tb.addWidget(self.page_spin)
        self.page_total_label = QLabel("/ 0 ")
        sub_tb.addWidget(self.page_total_label)

        act_rot_l = QAction("左回転", self)
        act_rot_l.setToolTip("現在のページを左に90度回します")
        act_rot_l.triggered.connect(lambda: self.rotate_page(-90))
        sub_tb.addAction(act_rot_l)

        act_rot_r = QAction("右回転", self)
        act_rot_r.setToolTip("現在のページを右に90度回します")
        act_rot_r.triggered.connect(lambda: self.rotate_page(90))
        sub_tb.addAction(act_rot_r)

        act_reorder = QAction("並べ替え", self)
        act_reorder.setToolTip("サムネイルを見ながらページの順番を入れ替えます")
        act_reorder.triggered.connect(self.open_reorder_dialog)
        sub_tb.addAction(act_reorder)

        act_merge = QAction("PDF結合", self)
        act_merge.setToolTip("別のPDFを後ろにくっつけます")
        act_merge.triggered.connect(self.merge_pdf)
        sub_tb.addAction(act_merge)

        self.act_open_second_tb = QAction("並べて開く", self)
        self.act_open_second_tb.setToolTip(
            "2つ目のウィンドウを右隣に並べて開き、別のPDFを開きます。\n"
            "左のページ一覧のサムネイルを、もう片方のウィンドウへドラッグ＆ドロップすると\n"
            "プレビューで確認してからページを結合できるで（Ctrl・Shiftクリックで複数ページOK）"
        )
        self.act_open_second_tb.triggered.connect(lambda: self.open_second_window())
        sub_tb.addAction(self.act_open_second_tb)

        act_del_page = QAction("ページ削除", self)
        act_del_page.setToolTip("現在のページを削除します")
        act_del_page.triggered.connect(lambda: self.delete_page())
        sub_tb.addAction(act_del_page)

        sub_tb.addSeparator()

        # 「文字:」入力欄は画面から外した（テキストボックスはPDF上で直接クリックして編集する）。
        # 内部参照が残っていても落ちないよう、非表示の部品としてだけ保持する。
        self.text_input = QLineEdit(self)
        self.text_input.hide()

        self.font_combo = QComboBox()
        self.font_combo.addItems([
            "Yu Gothic", "MS Gothic", "Meiryo", "Yu Mincho",
            "Arial", "Times New Roman", "Courier New", "Calibri", "Verdana",
        ])
        self.font_combo.setFixedWidth(96)
        self.font_combo.setToolTip("文字の書体（フォント）")
        self.font_combo.currentTextChanged.connect(self.update_selected_format)
        sub_tb.addWidget(self.font_combo)

        self.size_spin = QSpinBox()
        self.size_spin.setRange(6, 72)
        self.size_spin.setValue(14)
        self.size_spin.setSuffix("pt")
        self.size_spin.setFixedWidth(56)
        self.size_spin.setToolTip("文字の大きさ")
        self.size_spin.valueChanged.connect(self.update_selected_format)
        sub_tb.addWidget(self.size_spin)

        self.bold_check = QCheckBox("太字")
        self.bold_check.setFocusPolicy(Qt.NoFocus)
        self.bold_check.stateChanged.connect(self.update_selected_format)
        sub_tb.addWidget(self.bold_check)

        self.color_btn = QPushButton("文字色")
        self.color_btn.setFixedWidth(50)
        self.color_btn.setToolTip("文字の色を選びます")
        self._apply_color_btn_style(self.current_color)
        self.color_btn.clicked.connect(self.choose_color)
        sub_tb.addWidget(self.color_btn)

        self.align_combo = QComboBox()
        self.align_combo.addItems(["左揃え", "中央", "右揃え"])
        self.align_combo.setFixedWidth(64)
        self.align_combo.setToolTip("文字の横方向の配置（左揃え・中央・右揃え）")
        self.align_combo.currentIndexChanged.connect(self.update_selected_format)
        sub_tb.addWidget(self.align_combo)

        self.valign_combo = QComboBox()
        self.valign_combo.addItems(["上揃え", "上下中央", "下揃え"])
        self.valign_combo.setFixedWidth(74)
        self.valign_combo.setToolTip("テキストボックス内の文字の縦方向の配置（上揃え・上下中央・下揃え）")
        self.valign_combo.currentIndexChanged.connect(self.update_selected_format)
        sub_tb.addWidget(self.valign_combo)

        sub_tb.addSeparator()

        act_fill_color = QAction("塗り色", self)
        act_fill_color.setToolTip("選択中のテキストボックスや図形の塗りつぶし色を変えます")
        act_fill_color.triggered.connect(self.change_fill_color)
        sub_tb.addAction(act_fill_color)

        act_no_fill = QAction("塗りなし", self)
        act_no_fill.setToolTip("選択中のテキストボックスや図形の中を透明にします（枠線だけ表示）")
        act_no_fill.triggered.connect(self.clear_fill_color)
        sub_tb.addAction(act_no_fill)

        act_stroke_color = QAction("線の色", self)
        act_stroke_color.setToolTip("選択中の図形・矢印・テキストボックスの枠線の色を変えます")
        act_stroke_color.triggered.connect(self.change_stroke_color)
        sub_tb.addAction(act_stroke_color)

        lbl_line_w = QLabel(" 太さ:")
        lbl_line_w.setToolTip("図形（四角形・楕円）・矢印・テキスト枠の線の太さ（pt）")
        sub_tb.addWidget(lbl_line_w)
        self.line_width_spin = QDoubleSpinBox()
        self.line_width_spin.setRange(MIN_LINE_THICKNESS, MAX_LINE_THICKNESS)
        self.line_width_spin.setSingleStep(0.5)
        self.line_width_spin.setDecimals(1)
        self.line_width_spin.setSuffix("pt")
        self.line_width_spin.setValue(DEFAULT_SHAPE_LINE_WIDTH)
        self.line_width_spin.setFixedWidth(60)
        self.line_width_spin.setToolTip("四角形・楕円・矢印・テキスト枠の線の太さ。選択中の図形にもすぐ反映されます")
        self.line_width_spin.valueChanged.connect(self.change_line_thickness)
        sub_tb.addWidget(self.line_width_spin)
        self.arrow_width_spin = self.line_width_spin

        self._disable_toolbar_focus(sub_tb)

        # ---------- 中央エリア：左側サムネイル一覧 ＋ 中央PDFビューワ ----------
        self.splitter = QSplitter(Qt.Horizontal)
        self.splitter.setChildrenCollapsible(False)

        self.thumb_panel = QWidget()
        self.thumb_panel.setMinimumWidth(145)
        self.thumb_panel.setMaximumWidth(280)
        thumb_layout = QVBoxLayout(self.thumb_panel)
        thumb_layout.setContentsMargins(0, 0, 0, 0)
        thumb_layout.setSpacing(0)

        thumb_header = QLabel("ページ一覧")
        thumb_header.setStyleSheet(
            "background-color: #ffffff; border-bottom: 1px solid #dce1e8;"
            "padding: 6px 10px; font-weight: bold; color: #334155;"
        )
        thumb_layout.addWidget(thumb_header)

        self.thumb_list = PageThumbnailList(self)
        self.thumb_list.setObjectName("thumbList")
        thumb_layout.addWidget(self.thumb_list, 1)

        self.scene = QGraphicsScene()
        self.scene.selectionChanged.connect(self.on_selection_changed)
        self.view = PDFView(self.scene, self)
        self.view.verticalScrollBar().valueChanged.connect(self._on_view_scrolled)

        self.splitter.addWidget(self.thumb_panel)
        self.splitter.addWidget(self.view)
        self.splitter.setStretchFactor(0, 0)
        self.splitter.setStretchFactor(1, 1)
        self.splitter.setSizes([170, 1030])

        self.setCentralWidget(self.splitter)

        # ---------- 下部ステータスバー ----------
        sb = QStatusBar()
        self.setStatusBar(sb)
        self.status_page_label = QLabel("未読込")
        self.status_page_label.setStyleSheet("padding: 0 8px; color: #475569; font-weight: bold;")
        sb.addPermanentWidget(self.status_page_label)
        sb.showMessage("まず「PDFを開く」を押してファイルを選んでな！")

    def toggle_thumbnail_panel(self, checked):
        self.thumb_panel.setVisible(bool(checked))

    def _apply_color_btn_style(self, color: QColor):
        luminance = 0.299 * color.red() + 0.587 * color.green() + 0.114 * color.blue()
        text_col = "white" if luminance < 140 else "black"
        self.color_btn.setStyleSheet(
            f"background-color: {color.name()}; color: {text_col};"
            "border: 1px solid #94a3b8; border-radius: 5px; padding: 3px 6px;"
        )

    def update_page_total_label(self):
        total = len(self.pdf_doc) if self.pdf_doc else 0
        self.page_total_label.setText(f"/ {total} ")
        self._update_status_page_indicator()

    def _update_status_page_indicator(self):
        if not self.pdf_doc:
            self.status_page_label.setText("未読込")
            return
        pct = int(round(self.view.transform().m11() * 100))
        self.status_page_label.setText(
            f"{self.current_page + 1} / {len(self.pdf_doc)} ページ  |  {pct}%"
        )

    def _require_pdf(self):
        if not self.pdf_doc:
            self.statusBar().showMessage("先に「PDFを開く」でファイルを開いてな")
            return False
        return True

    # ---------- ページ座標マッピング（全ページ縦連続表示の要） ----------
    def page_rect(self, page_idx: int) -> QRectF:
        if 0 <= page_idx < len(self.page_entries):
            return QRectF(self.page_entries[page_idx]["scene_rect"])
        return QRectF()

    def is_pos_on_any_page(self, scene_pos: QPointF) -> bool:
        for entry in self.page_entries:
            if entry["scene_rect"].contains(scene_pos):
                return True
        return False

    def page_index_at_scene_pos(self, scene_pos: QPointF) -> int:
        if not self.page_entries:
            return 0
        for entry in self.page_entries:
            if entry["scene_rect"].contains(scene_pos):
                return entry["index"]
        # ページ間の余白の場合は縦距離が一番近いページを返す
        y = scene_pos.y()
        best_idx = 0
        best_dist = float("inf")
        for entry in self.page_entries:
            r = entry["scene_rect"]
            if y < r.top():
                dist = r.top() - y
            elif y > r.bottom():
                dist = y - r.bottom()
            else:
                dist = 0.0
            if dist < best_dist:
                best_dist = dist
                best_idx = entry["index"]
        return best_idx

    def page_index_for_rect(self, scene_rect: QRectF) -> int:
        if not self.page_entries:
            return 0
        best_idx = None
        best_area = 0.0
        for entry in self.page_entries:
            inter = scene_rect.intersected(entry["scene_rect"])
            if not inter.isEmpty():
                area = inter.width() * inter.height()
                if area > best_area:
                    best_area = area
                    best_idx = entry["index"]
        if best_idx is not None:
            return best_idx
        return self.page_index_at_scene_pos(scene_rect.center())

    def scene_to_page_local(self, page_idx: int, scene_pos: QPointF) -> QPointF:
        r = self.page_rect(page_idx)
        return QPointF(scene_pos.x() - r.left(), scene_pos.y() - r.top())

    def page_local_to_scene(self, page_idx: int, local_pos: QPointF) -> QPointF:
        r = self.page_rect(page_idx)
        return QPointF(r.left() + local_pos.x(), r.top() + local_pos.y())

    def record_paste_target(self, scene_pos: QPointF):
        """ユーザーが余白をクリックした位置を、次の「貼り付け」先として覚える。"""
        self._last_click_scene_pos = QPointF(scene_pos)
        idx = self.page_index_at_scene_pos(scene_pos)
        if idx != self.current_page and 0 <= idx < len(self.page_entries):
            self._sync_current_page_ui(idx)

    def _sync_current_page_ui(self, page_idx: int):
        """ページ番号欄・左側サムネイル・ステータスバーの現在ページ表示を同期する。"""
        if not self.pdf_doc or not (0 <= page_idx < len(self.pdf_doc)):
            return
        self.current_page = page_idx
        self.page_spin.blockSignals(True)
        self.page_spin.setValue(page_idx + 1)
        self.page_spin.blockSignals(False)
        if self.thumb_list.count() > page_idx and self.thumb_list.currentRow() != page_idx:
            self.thumb_list.blockSignals(True)
            self.thumb_list.setCurrentRow(page_idx)
            it = self.thumb_list.item(page_idx)
            if it is not None:
                self.thumb_list.scrollToItem(it, QAbstractItemView.EnsureVisible)
            self.thumb_list.blockSignals(False)
        self._update_status_page_indicator()

    # ---------- ズーム・スクロール・ページ移動 ----------
    def zoom(self, factor):
        if not self._require_pdf():
            return
        cur = self.view.transform().m11()
        new_scale = cur * factor
        if new_scale < 0.2 or new_scale > 4.0:
            return
        self._view_mode = "custom"
        self._user_zoomed = True
        self.view.scale(factor, factor)
        self._update_status_page_indicator()
        pct = int(round(self.view.transform().m11() * 100))
        self.statusBar().showMessage(f"拡大率: {pct}%（ホイールで縦に連続スクロールできるで）")

    def _apply_fit_width(self):
        if not self.page_entries:
            return
        vw = self.view.viewport().width()
        if vw <= 40:
            vw = max(self.width() - 220, 700)
        ref_rect = self.page_rect(self.current_page)
        pw = max(ref_rect.width(), 1.0)
        scale = max(0.2, min(4.0, (vw - 36) / pw))
        self.view.resetTransform()
        self.view.scale(scale, scale)
        hbar = self.view.horizontalScrollBar()
        hbar.setValue((hbar.minimum() + hbar.maximum()) // 2)
        self._update_status_page_indicator()

    def fit_to_width(self):
        if not self._require_pdf():
            return
        self._view_mode = "fit_width"
        self._user_zoomed = False
        self._apply_fit_width()
        self.scroll_to_page(self.current_page)
        pct = int(round(self.view.transform().m11() * 100))
        self.statusBar().showMessage(
            f"画面の幅に合わせたで（拡大率: {pct}% ／ ホイールで全ページを連続スクロールできるよ）"
        )

    def reset_zoom(self):
        if not self._require_pdf() or not self.page_entries:
            return
        self._view_mode = "fit_page"
        self._user_zoomed = False
        r = self.page_rect(self.current_page).adjusted(-16, -16, 16, 16)
        self._scrolling_programmatically = True
        try:
            self.view.fitInView(r, Qt.KeepAspectRatio)
        finally:
            self._scrolling_programmatically = False
        self._update_status_page_indicator()
        self.statusBar().showMessage("現在のページ全体が見える大きさに合わせたで")

    def scroll_to_page(self, page_idx: int):
        """指定ページの上端へスムーズにスクロールして移動する（倍率維持）。"""
        if not self.page_entries:
            return
        page_idx = max(0, min(len(self.page_entries) - 1, int(page_idx)))
        self._sync_current_page_ui(page_idx)
        r = self.page_rect(page_idx)
        scale = self.view.transform().m22()
        scene_top = self.scene.sceneRect().top()
        target_y = int(round((r.top() - scene_top - 12.0) * scale))
        vbar = self.view.verticalScrollBar()
        self._scrolling_programmatically = True
        try:
            vbar.setValue(max(vbar.minimum(), min(vbar.maximum(), target_y)))
        finally:
            self._scrolling_programmatically = False
        self._update_status_page_indicator()

    def _on_view_scrolled(self, _value=None):
        """メインビューの縦スクロールに合わせて現在ページ番号と左側サムネイルを自動連動する。"""
        if self._loading or self._scrolling_programmatically or not self.page_entries:
            return
        vh = max(1, self.view.viewport().height())
        probe_scene = self.view.mapToScene(QPoint(self.view.viewport().width() // 2, int(vh * 0.35)))
        new_page = self.page_index_at_scene_pos(probe_scene)
        if new_page != self.current_page:
            self._sync_current_page_ui(new_page)

    # ---------- 色・書式・ツール切り替え ----------
    def choose_color(self):
        color = QColorDialog.getColor(self.current_color, self, "文字の色")
        if color.isValid():
            self.current_color = color
            self._apply_color_btn_style(color)
            self.update_selected_format()

    def _selected_fillable(self):
        return [t for t in self.selected_targets() if isinstance(t, (TextBoxGroup, ShapeItem))]

    def _selection_label(self, items):
        if len(items) > 1:
            return f"選択中の{len(items)}個のアイテム"
        return f"選択中の{self._item_name(items[0])}"

    def change_fill_color(self):
        initial = self.current_fill_color if self.current_fill_color is not None else DEFAULT_FILL_COLOR
        color = QColorDialog.getColor(initial, self, "枠の塗りつぶし色")
        if color.isValid():
            self.current_fill_color = color
            targets = self._selected_fillable()
            if targets:
                for t in targets:
                    t.set_fill_color(color)
                self.statusBar().showMessage(f"{self._selection_label(targets)}の塗りつぶし色を変えたで")
            else:
                self.statusBar().showMessage("次に置くテキストボックスや図形の塗りつぶし色を変えたで")

    def clear_fill_color(self):
        self.current_fill_color = None
        targets = self._selected_fillable()
        if targets:
            for t in targets:
                t.set_fill_color(None)
            self.statusBar().showMessage(f"{self._selection_label(targets)}を「塗りつぶしなし（透明）」にしたで")
        else:
            self.statusBar().showMessage("次に置くテキストボックスや図形を「塗りつぶしなし（透明）」にしたで")

    def change_border_color(self):
        initial = self.current_border_color if self.current_border_color is not None else DEFAULT_BORDER_COLOR
        color = QColorDialog.getColor(initial, self, "枠線の色")
        if color.isValid():
            self.current_border_color = color
            targets = self._selected_fillable()
            if targets:
                for t in targets:
                    t.set_border_color(color)
                self.statusBar().showMessage(f"{self._selection_label(targets)}の枠線の色を変えたで")
            else:
                self.statusBar().showMessage("次に置くテキストボックスや図形の枠線の色を変えたで")

    def _load_stamp_prefs(self):
        prefs = {
            "hanko_name": "中尾",
            "hanko_color": DEFAULT_STAMP_COLOR.name(),
            "hanko_mm": 16.0,
            "date_dept": "営業部",
            "date_name": "中尾",
            "date_color": DEFAULT_STAMP_COLOR.name(),
            "date_mm": 24.0,
        }
        try:
            st = QSettings("PDFEditor", "PDFTextAdder")
            for k, v in list(prefs.items()):
                val = st.value(f"stamp/{k}", v)
                if isinstance(v, float):
                    prefs[k] = float(val)
                else:
                    prefs[k] = str(val)
        except Exception:
            pass
        return prefs

    def _save_stamp_prefs(self):
        try:
            st = QSettings("PDFEditor", "PDFTextAdder")
            for k, v in self._stamp_prefs.items():
                st.setValue(f"stamp/{k}", v)
        except Exception:
            pass

    def _snapshot_pages(self):
        raw = self.collect_all_pages_items()
        snap = {}
        for p_idx, items in raw.items():
            snap[p_idx] = [self._clone_item_data(d) for d in items]
        return snap

    def update_undo_redo_buttons(self):
        """元に戻す／やり直すボタンを、履歴の有無に合わせて有効・無効（グレー）にする。"""
        btn_undo = getattr(self, "btn_undo", None)
        btn_redo = getattr(self, "btn_redo", None)
        if btn_undo is None or btn_redo is None:
            return
        doc_open = self._doc_is_open()
        btn_undo.setEnabled(bool(doc_open and self._undo_stack))
        btn_redo.setEnabled(bool(doc_open and self._redo_stack))

    def _push_undo_state(self):
        if self._restoring_undo or self._loading or not self.pdf_doc:
            return
        self._undo_stack.append(self._snapshot_pages())
        if len(self._undo_stack) > 40:
            self._undo_stack.pop(0)
        self._redo_stack.clear()
        self.update_undo_redo_buttons()

    def _restore_snapshot(self, snap):
        if not self.pdf_doc:
            return
        self._restoring_undo = True
        try:
            self.page_texts = {p: [self._clone_item_data(d) for d in items] for p, items in snap.items()}
            self.render_all_pages(save_first=False, target_page=self.current_page)
        finally:
            self._restoring_undo = False

    def undo(self):
        if not self._undo_stack or not self.pdf_doc:
            self.statusBar().showMessage("これ以上元に戻せる操作がないで")
            self.update_undo_redo_buttons()
            return
        self._redo_stack.append(self._snapshot_pages())
        snap = self._undo_stack.pop()
        self._restore_snapshot(snap)
        self.refresh_dirty_state()
        self.update_undo_redo_buttons()
        self.statusBar().showMessage("1つ前の状態に戻したで（Ctrl+Yでやり直し）")

    def redo(self):
        if not self._redo_stack or not self.pdf_doc:
            self.statusBar().showMessage("やり直せる操作がないで")
            self.update_undo_redo_buttons()
            return
        self._undo_stack.append(self._snapshot_pages())
        snap = self._redo_stack.pop()
        self._restore_snapshot(snap)
        self.refresh_dirty_state()
        self.update_undo_redo_buttons()
        self.statusBar().showMessage("操作をやり直したで")

    def change_stroke_color(self):
        targets = self.selected_targets()
        arrows = [t for t in targets if isinstance(t, ArrowItem)]
        fillables = [t for t in targets if isinstance(t, (TextBoxGroup, ShapeItem))]
        if arrows and not fillables:
            initial = self.current_arrow_color
        else:
            initial = self.current_border_color if self.current_border_color is not None else DEFAULT_BORDER_COLOR
        color = QColorDialog.getColor(initial, self, "線の色")
        if color.isValid():
            if arrows or fillables:
                self._push_undo_state()
                for a in arrows:
                    a.set_color(color)
                for f in fillables:
                    f.set_border_color(color)
                if arrows:
                    self.current_arrow_color = QColor(color)
                if fillables:
                    self.current_border_color = QColor(color)
                self.statusBar().showMessage("選択中の図形・矢印の線の色を変えたで")
            else:
                self.current_border_color = QColor(color)
                self.current_arrow_color = QColor(color)
                self.statusBar().showMessage("次に置く図形や矢印の線の色を変えたで")

    def change_line_thickness(self, value):
        val = max(MIN_LINE_THICKNESS, min(MAX_LINE_THICKNESS, float(value)))
        self.current_line_width = val
        self.current_arrow_thickness = val
        if self._syncing_ui:
            return
        targets = self.selected_targets()
        changed = []
        for t in targets:
            if isinstance(t, ArrowItem):
                cur = t.thickness
            elif isinstance(t, ShapeItem):
                cur = t.line_width
            elif isinstance(t, TextBoxGroup):
                cur = t.border_width
            else:
                continue
            if abs(float(cur) - val) > 1e-6:
                changed.append(t)
        if changed and self.pdf_doc is not None:
            # 元に戻す（Ctrl+Z）で変更前の太さに戻せるように、変更前の状態を記録する
            self._push_undo_state()
        updated = []
        for t in changed:
            if isinstance(t, ArrowItem):
                t.set_thickness(val)
            elif isinstance(t, ShapeItem):
                t.set_line_width(val)
            elif isinstance(t, TextBoxGroup):
                t.set_border_width(val)
            updated.append(t)
        if updated:
            self.statusBar().showMessage(f"選択中の図形・矢印の線の太さを {val:g}pt にしたで")

    def start_add_hanko(self):
        if not self._require_pdf():
            return
        dlg = HankoDialog(
            initial_name=self._stamp_prefs.get("hanko_name", "中尾"),
            initial_color=QColor(self._stamp_prefs.get("hanko_color", DEFAULT_STAMP_COLOR.name())),
            initial_mm=self._stamp_prefs.get("hanko_mm", 16.0),
            parent=self,
        )
        if dlg.exec() != QDialog.Accepted:
            return
        vals = dlg.result_values()
        self._stamp_prefs["hanko_name"] = vals["name"]
        self._stamp_prefs["hanko_color"] = vals["color"].name()
        self._stamp_prefs["hanko_mm"] = vals["size_mm"]
        self._save_stamp_prefs()
        size_scene = vals["size_mm"] * MM_TO_PT * self.render_scale
        self._stop_range_select()
        self._cancel_add_modes()
        self.adding_stamp_mode = {
            "png_bytes": vals["png_bytes"],
            "width_scene": size_scene,
            "height_scene": size_scene,
            "stamp_kind": "hanko",
            "stamp_meta": {"name": vals["name"], "color": vals["color"].name(), "size_mm": vals["size_mm"]},
        }
        self._update_view_drag_mode()
        self.view.setCursor(Qt.CrossCursor)
        self.statusBar().showMessage("PDFの上で印鑑を押したい場所をクリックしてな（Escでキャンセル）")

    def start_add_date_stamp(self):
        if not self._require_pdf():
            return
        dlg = DateStampDialog(
            initial_dept=self._stamp_prefs.get("date_dept", "営業部"),
            initial_date=None,
            initial_name=self._stamp_prefs.get("date_name", "中尾"),
            initial_color=QColor(self._stamp_prefs.get("date_color", DEFAULT_STAMP_COLOR.name())),
            initial_mm=self._stamp_prefs.get("date_mm", 24.0),
            parent=self,
        )
        if dlg.exec() != QDialog.Accepted:
            return
        vals = dlg.result_values()
        self._stamp_prefs["date_dept"] = vals["dept"]
        self._stamp_prefs["date_name"] = vals["name"]
        self._stamp_prefs["date_color"] = vals["color"].name()
        self._stamp_prefs["date_mm"] = vals["size_mm"]
        self._save_stamp_prefs()
        size_scene = vals["size_mm"] * MM_TO_PT * self.render_scale
        self._stop_range_select()
        self._cancel_add_modes()
        self.adding_stamp_mode = {
            "png_bytes": vals["png_bytes"],
            "width_scene": size_scene,
            "height_scene": size_scene,
            "stamp_kind": "date_stamp",
            "stamp_meta": {
                "dept": vals["dept"], "date": vals["date"], "name": vals["name"],
                "color": vals["color"].name(), "size_mm": vals["size_mm"],
            },
        }
        self._update_view_drag_mode()
        self.view.setCursor(Qt.CrossCursor)
        self.statusBar().showMessage("PDFの上で日付印を押したい場所をクリックしてな（Escでキャンセル）")

    @staticmethod
    def _item_name(item):
        if isinstance(item, TextBoxGroup):
            return "テキストボックス"
        if isinstance(item, ShapeItem):
            return item.shape_name()
        if isinstance(item, ArrowItem):
            return "矢印"
        if isinstance(item, ImageStampItem):
            if item.stamp_kind == "hanko":
                return "印鑑"
            if item.stamp_kind == "date_stamp":
                return "日付印"
            return "貼り付け画像"
        return "文字"

    def _update_view_drag_mode(self):
        if (self.adding_mode or self.adding_box_mode or self.adding_shape_mode
                or self.adding_arrow_mode or self.adding_stamp_mode or self.range_select_mode):
            self.view.setDragMode(QGraphicsView.NoDrag)
        else:
            self.view.setDragMode(QGraphicsView.RubberBandDrag)

    def _cancel_add_modes(self):
        self.adding_mode = False
        self.adding_box_mode = False
        self.adding_shape_mode = None
        self.adding_arrow_mode = False
        self.adding_stamp_mode = None
        if hasattr(self, "view"):
            self.view.cancel_arrow_placement()
        self._update_view_drag_mode()

    def _stop_range_select(self):
        if self.range_select_mode:
            self.set_range_select_mode(False)
        else:
            self.clear_pdf_selection()

    def start_add_shape(self, shape_type):
        if not self._require_pdf():
            return
        self._stop_range_select()
        self._cancel_add_modes()
        self.adding_shape_mode = shape_type
        self._update_view_drag_mode()
        self.view.setCursor(Qt.CrossCursor)
        name = "四角形" if shape_type == "rect" else "楕円"
        self.statusBar().showMessage(f"PDFの上で{name}を置きたい場所をクリックしてな（Escでキャンセル）")

    def clamp_to_page_of(self, start_scene, pos_scene):
        """start_scene があるページの範囲内に pos_scene を収める。"""
        idx = self.page_index_at_scene_pos(start_scene)
        r = self.page_rect(idx)
        if r.isEmpty():
            return QPointF(pos_scene)
        return QPointF(
            max(r.left(), min(pos_scene.x(), r.right())),
            max(r.top(), min(pos_scene.y(), r.bottom())),
        )

    def start_add_arrow(self):
        if not self._require_pdf():
            return
        self._stop_range_select()
        self._cancel_add_modes()
        self.adding_arrow_mode = True
        self._update_view_drag_mode()
        self.view.setCursor(Qt.CrossCursor)
        self.statusBar().showMessage(
            "矢印を置きたい場所をクリック（右向きの矢印）するか、矢印の根元から先っぽへ向かってドラッグしてな（Escでキャンセル）"
        )

    def finish_arrow_placement(self, start, end):
        """クリックなら既定の右向き矢印、ドラッグなら始点→終点の向きの矢印を置く。"""
        if not self.adding_arrow_mode:
            return
        if end is None or math.hypot(end.x() - start.x(), end.y() - start.y()) < 6.0:
            page = self.page_rect(self.page_index_at_scene_pos(start))
            length = DEFAULT_ARROW_LENGTH
            if not page.isEmpty() and start.x() + length > page.right():
                if start.x() - length >= page.left():
                    end = QPointF(start.x() - length, start.y())
                else:
                    end = QPointF(page.right(), start.y())
            else:
                end = QPointF(start.x() + length, start.y())
        self._push_undo_state()
        # アイテムの位置＝始点（ページ相対座標で正しく保存されるようにする）
        arrow = ArrowItem(QPointF(0.0, 0.0), QPointF(end.x() - start.x(), end.y() - start.y()),
                          self.current_arrow_color, self.current_arrow_thickness)
        arrow.setPos(start)
        self.scene.addItem(arrow)
        self.scene.clearSelection()
        arrow.setSelected(True)
        self.adding_arrow_mode = False
        self._update_view_drag_mode()
        self.view.setCursor(Qt.ArrowCursor)
        self._sync_current_page_ui(self.page_index_at_scene_pos(start))
        self.statusBar().showMessage(
            "矢印を置いたで！線をドラッグで移動、両端の青いつまみをドラッグすると長さと向きを変えられるよ。"
            "「矢印の色」「矢印の太さ」で見た目も変えられるで"
        )

    def _selected_arrows(self):
        return [t for t in self.selected_targets() if isinstance(t, ArrowItem)]

    def change_arrow_color(self):
        color = QColorDialog.getColor(self.current_arrow_color, self, "矢印の色")
        if color.isValid():
            self.current_arrow_color = QColor(color)
            targets = self._selected_arrows()
            if targets:
                for t in targets:
                    t.set_color(color)
                self.statusBar().showMessage("選択中の矢印の色を変えたで")
            else:
                self.statusBar().showMessage("次に置く矢印の色を変えたで")

    def change_arrow_thickness(self, value):
        self.current_arrow_thickness = float(value)
        targets = self._selected_arrows()
        if targets:
            for t in targets:
                t.set_thickness(value)
            self.statusBar().showMessage(f"選択中の矢印の太さを {value:g} にしたで")

    def start_add_box(self):
        if not self._require_pdf():
            return
        self._stop_range_select()
        self._cancel_add_modes()
        self.adding_box_mode = True
        self._update_view_drag_mode()
        self.view.setCursor(Qt.CrossCursor)
        self.statusBar().showMessage("PDFの上でテキストボックスを置きたい場所をクリックしてな（Escでキャンセル）")

    # ---------- PDF読み込み・全ページ縦連続レンダリング・サムネイル更新 ----------
    def open_pdf(self):
        path, _ = QFileDialog.getOpenFileName(self, "PDFを開く", "", "PDF (*.pdf)")
        if not path:
            return
        self.load_pdf_file(path)

    def load_pdf_file(self, path):
        """指定パスのPDFを読み込み、全ページを縦連続表示＋左サムネイル一覧を構築する。"""
        if self.pdf_doc is not None and not self._confirm_unsaved_changes("別のPDFを開く"):
            return False
        try:
            doc = fitz.open(path)
            if getattr(doc, "needs_pass", False):
                # パスワード付きPDF：入力してもらい、開けなければ今開いているPDFはそのまま残す
                pw, ok_pw = QInputDialog.getText(
                    self,
                    "パスワード付きPDF",
                    "このPDFにはパスワードが設定されています。\nパスワードを入力してください：",
                    QLineEdit.Password,
                )
                if not ok_pw:
                    doc.close()
                    QMessageBox.warning(
                        self, "パスワード付きPDF",
                        "パスワードの入力がキャンセルされたので、このPDFは開かへんかったよ。\nいま開いているPDFはそのままやで。",
                    )
                    return False
                if not doc.authenticate(pw or ""):
                    doc.close()
                    QMessageBox.warning(
                        self, "パスワードが違います",
                        "パスワードが正しくないので、このPDFは開けへんかったよ。\nいま開いているPDFはそのままやで。",
                    )
                    return False
            if len(doc) == 0:
                doc.close()
                QMessageBox.warning(self, "エラー", "ページが1枚もないPDFやったよ。")
                return
            if self.pdf_doc:
                self.pdf_doc.close()
            self.pdf_doc = doc
            self.source_path = path
            self.page_texts = {}
            self.current_page = 0
            self.clipboard_items = []
            self.clipboard_page = None
            self._paste_count = 0
            self._last_click_scene_pos = None
            self._view_mode = "fit_width"
            self._user_zoomed = False
            self.clear_pdf_selection()
            self.page_spin.blockSignals(True)
            self.page_spin.setMaximum(len(self.pdf_doc))
            self.page_spin.setValue(1)
            self.page_spin.blockSignals(False)
            self.update_page_total_label()
            self.act_save.setEnabled(True)
            self.act_overwrite.setEnabled(True)
            self.act_print.setEnabled(True)
            self._undo_stack.clear()
            self._redo_stack.clear()
            self.update_undo_redo_buttons()
            self.render_all_pages(save_first=False, reset_view=True, target_page=0)
            self._doc_sig_cache = None
            self.mark_clean()
            self.statusBar().showMessage(
                f"開いたで: {os.path.basename(path)}（全{len(self.pdf_doc)}ページ ／ ホイールで下に連続スクロールできるよ）"
            )
        except Exception as e:
            QMessageBox.critical(self, "エラー", f"PDFを開けへんかったよ。\n{e}")

    def _serialize_item(self, item, page_idx=None):
        """アイテムをページ相対座標の辞書データに変換する。"""
        if page_idx is None:
            page_idx = self.page_index_for_rect(item.sceneBoundingRect())
        local_pos = self.scene_to_page_local(page_idx, item.pos())
        if isinstance(item, TextBoxGroup):
            f = item.text_item.font()
            return {
                "type": "box",
                "text": item.get_text(),
                "pos": local_pos,
                "width": item.width,
                "height": item.height,
                "fill": QColor(item.fill_color) if item.fill_color is not None else None,
                "border_color": QColor(item.border_color),
                "font_family": f.family(),
                "font_size": f.pointSize(),
                "bold": f.bold(),
                "color": QColor(item.text_item.defaultTextColor()),
                "alignment": item.alignment,
                "v_alignment": item.v_alignment,
                "border_width": item.border_width,
            }
        if isinstance(item, ShapeItem):
            return {
                "type": "shape",
                "shape_type": item.shape_type,
                "pos": local_pos,
                "width": item.width,
                "height": item.height,
                "fill": QColor(item.fill_color) if item.fill_color is not None else None,
                "border_color": QColor(item.border_color),
                "line_width": item.line_width,
            }
        if isinstance(item, ArrowItem):
            return {
                "type": "arrow",
                "pos": local_pos,
                "p1": QPointF(item.start_pt),
                "p2": QPointF(item.end_pt),
                "color": QColor(item.color),
                "thickness": item.thickness,
            }
        if isinstance(item, ImageStampItem):
            return {
                "type": "image",
                "png_bytes": bytes(item.png_bytes),
                "pos": local_pos,
                "width": item.width,
                "height": item.height,
                "keep_aspect": item.keep_aspect,
                "stamp_kind": item.stamp_kind,
                "stamp_meta": dict(item.stamp_meta) if isinstance(item.stamp_meta, dict) else None,
            }
        if isinstance(item, WhiteoutItem):
            return {
                "type": "whiteout",
                "pos": local_pos,
                "width": item.width,
                "height": item.height,
            }
        if isinstance(item, DraggableTextItem):
            return {
                "type": "text",
                "text": item.toPlainText(),
                "pos": local_pos,
                "font_family": item.font().family(),
                "font_size": item.font().pointSize(),
                "bold": item.font().bold(),
                "color": QColor(item.defaultTextColor()),
                "alignment": item.alignment,
            }
        return None

    def collect_all_pages_items(self):
        """シーン上の全アイテムをページごとに振り分け、各ページ相対座標で収集する。"""
        per_page = {}
        if not self.pdf_doc:
            return per_page
        for i in range(len(self.pdf_doc)):
            per_page[i] = []
        for item in self.scene.items():
            if isinstance(item, (TextBoxGroup, ShapeItem, ArrowItem, ImageStampItem, WhiteoutItem, DraggableTextItem)):
                p_idx = self.page_index_for_rect(item.sceneBoundingRect())
                data = self._serialize_item(item, page_idx=p_idx)
                if data is not None and p_idx in per_page:
                    per_page[p_idx].append(data)
        return per_page

    def collect_scene_items(self):
        """現在ページのアイテム一覧をページ相対座標で返す（互換用）。"""
        return self.collect_all_pages_items().get(self.current_page, [])

    def save_all_page_items(self):
        if self._loading or not self.pdf_doc or not self.page_entries:
            return
        self.page_texts = self.collect_all_pages_items()

    def save_current_page_texts(self):
        self.save_all_page_items()

    def refresh_thumbnails(self):
        """左側のページサムネイル一覧を現在のPDFに合わせて更新する。"""
        self.thumb_list._rebuilding = True
        self.thumb_list.blockSignals(True)
        try:
            self.thumb_list.clear()
            if not self.pdf_doc:
                return
            self.thumb_list.setIconSize(QSize(THUMB_WIDTH + 16, THUMB_HEIGHT + 24))
            for i in range(len(self.pdf_doc)):
                page = self.pdf_doc[i]
                rect = page.rect
                scale = min(THUMB_WIDTH / max(rect.width, 1.0), THUMB_HEIGHT / max(rect.height, 1.0))
                pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False)
                img = QImage(pix.samples, pix.width, pix.height, pix.stride, QImage.Format_RGB888).copy()
                pixmap = QPixmap.fromImage(img)

                label = f"{i + 1} ページ"
                if page.rotation:
                    label += f" ({page.rotation}°)"

                card_w = THUMB_WIDTH + 16
                card_h = pixmap.height() + 24
                card = QPixmap(card_w, card_h)
                card.fill(Qt.transparent)
                p = QPainter(card)
                p.setRenderHint(QPainter.Antialiasing)
                px = (card_w - pixmap.width()) // 2
                p.fillRect(px - 1, 1, pixmap.width() + 2, pixmap.height() + 2, QColor(180, 188, 200))
                p.drawPixmap(px, 2, pixmap)
                p.setPen(QColor(51, 65, 85))
                lbl_font = QFont("Yu Gothic", 9)
                p.setFont(lbl_font)
                p.drawText(QRect(0, pixmap.height() + 5, card_w, 18), Qt.AlignCenter, label)
                p.end()

                item = QListWidgetItem(QIcon(card), "")
                item.setToolTip(f"{label}（クリックで移動／ドラッグで並べ替え／右クリックで回転・削除）")
                item.setData(Qt.UserRole, i)
                item.setSizeHint(QSize(card_w + 8, card_h + 10))
                self.thumb_list.addItem(item)
            if 0 <= self.current_page < self.thumb_list.count():
                self.thumb_list.setCurrentRow(self.current_page)
        finally:
            self.thumb_list.blockSignals(False)
            self.thumb_list._rebuilding = False

    def render_all_pages(self, save_first=True, reset_view=False, target_page=None):
        """全ページを縦に連続配置してシーンを構築し、各ページの編集アイテムを復元する。"""
        if save_first:
            self.save_all_page_items()
        self.selected_pdf_rect = None
        self.selected_pdf_page = None
        self._pdf_selection_item = None
        self._loading = True
        self.scene.clear()
        self.page_entries = []
        self.selected_item = None

        try:
            if not self.pdf_doc or len(self.pdf_doc) == 0:
                self.refresh_thumbnails()
                return

            if target_page is not None:
                self.current_page = max(0, min(len(self.pdf_doc) - 1, int(target_page)))
            else:
                self.current_page = max(0, min(len(self.pdf_doc) - 1, self.current_page))

            # 全ページを先にラスタライズして最大横幅を求め、中央揃えで縦に並べる
            mat = fitz.Matrix(self.render_scale, self.render_scale)
            pixmaps = []
            max_w = 0.0
            for i in range(len(self.pdf_doc)):
                page = self.pdf_doc[i]
                pix = page.get_pixmap(matrix=mat, alpha=False)
                img = QImage(pix.samples, pix.width, pix.height, pix.stride, QImage.Format_RGB888).copy()
                pm = QPixmap.fromImage(img)
                pixmaps.append(pm)
                if pm.width() > max_w:
                    max_w = float(pm.width())

            total_w = max_w + SCENE_MARGIN * 2
            cur_y = SCENE_MARGIN

            for i, pm in enumerate(pixmaps):
                w = float(pm.width())
                h = float(pm.height())
                offset_x = SCENE_MARGIN + (max_w - w) / 2.0
                s_rect = QRectF(offset_x, cur_y, w, h)

                # ページを際立たせる薄い影と枠線
                shadow = QGraphicsRectItem(s_rect.translated(4.0, 5.0))
                shadow.setPen(QPen(Qt.NoPen))
                shadow.setBrush(QBrush(QColor(15, 23, 42, 30)))
                shadow.setZValue(-2)
                shadow.setFlag(QGraphicsItem.ItemIsSelectable, False)
                shadow.setFlag(QGraphicsItem.ItemIsMovable, False)
                self.scene.addItem(shadow)

                frame = QGraphicsRectItem(s_rect.adjusted(-1.0, -1.0, 1.0, 1.0))
                frame_pen = QPen(QColor(175, 184, 198), 1.0)
                frame_pen.setCosmetic(True)
                frame.setPen(frame_pen)
                frame.setBrush(QBrush(QColor(255, 255, 255)))
                frame.setZValue(-1)
                frame.setFlag(QGraphicsItem.ItemIsSelectable, False)
                frame.setFlag(QGraphicsItem.ItemIsMovable, False)
                self.scene.addItem(frame)

                pm_item = QGraphicsPixmapItem(pm)
                pm_item.setPos(offset_x, cur_y)
                pm_item.setZValue(0)
                self.scene.addItem(pm_item)

                self.page_entries.append({
                    "index": i,
                    "pixmap_item": pm_item,
                    "frame_item": frame,
                    "shadow_item": shadow,
                    "scene_rect": s_rect,
                })

                # このページの編集済みアイテムをシーン座標に変換して復元
                for data in self.page_texts.get(i, []):
                    item = self.create_item_from_data(data)
                    item.setPos(self.page_local_to_scene(i, data["pos"]))
                    self.scene.addItem(item)

                cur_y += h + PAGE_GAP

            total_h = cur_y - PAGE_GAP + SCENE_MARGIN
            self.scene.setSceneRect(QRectF(0.0, 0.0, total_w, total_h))

            if reset_view:
                self._view_mode = "fit_width"
                self._user_zoomed = False
                self._apply_fit_width()
            elif self._view_mode == "fit_width":
                self._apply_fit_width()
            elif self._view_mode == "fit_page":
                r = self.page_rect(self.current_page).adjusted(-16, -16, 16, 16)
                self.view.fitInView(r, Qt.KeepAspectRatio)
        finally:
            self._loading = False

        self.refresh_thumbnails()
        self.scroll_to_page(self.current_page)
        self.statusBar().showMessage(f"{self.current_page + 1} / {len(self.pdf_doc)} ページ")

    def render_current_page(self, save_first=True, reset_view=False):
        """既存呼び出し互換用ラッパー。全ページ縦連続表示を再構築する。"""
        self.render_all_pages(save_first=save_first, reset_view=reset_view, target_page=self.current_page)

    def on_page_changed(self, value):
        if self.pdf_doc and 1 <= value <= len(self.pdf_doc):
            if value - 1 == self.current_page:
                return
            self._paste_count = 0
            self.scroll_to_page(value - 1)

    def get_alignment(self):
        return [Qt.AlignLeft, Qt.AlignCenter, Qt.AlignRight][self.align_combo.currentIndex()]

    def get_v_alignment(self):
        return ["top", "center", "bottom"][self.valign_combo.currentIndex()]

    def start_add(self):
        if not self._require_pdf():
            return
        self._stop_range_select()
        self._cancel_add_modes()
        self.adding_mode = True
        self._update_view_drag_mode()
        self.view.setCursor(Qt.CrossCursor)
        self.statusBar().showMessage("PDFの上で文字を置きたい場所をクリックしてな（Escでキャンセル）")

    def handle_view_click(self, event):
        """追加モードのとき、クリックした場所（どのページでもOK）に文字・テキストボックス・図形・印鑑を置く。"""
        if not (self.adding_mode or self.adding_box_mode or self.adding_shape_mode or self.adding_stamp_mode) or not self.page_entries:
            return False
        if event.button() != Qt.LeftButton:
            return False
        scene_pos = self.view.mapToScene(event.position().toPoint())
        if not self.is_pos_on_any_page(scene_pos):
            self.statusBar().showMessage("PDFのページの上をクリックしてな")
            return True
        clicked_page = self.page_index_at_scene_pos(scene_pos)
        self._sync_current_page_ui(clicked_page)
        self._push_undo_state()

        if self.adding_stamp_mode:
            info = self.adding_stamp_mode
            w = info["width_scene"]
            h = info["height_scene"]
            stamp = ImageStampItem(
                info["png_bytes"], w, h,
                keep_aspect=True,
                stamp_kind=info.get("stamp_kind"),
                stamp_meta=info.get("stamp_meta"),
            )
            stamp.setPos(scene_pos.x() - w / 2.0, scene_pos.y() - h / 2.0)
            self.scene.addItem(stamp)
            self.scene.clearSelection()
            stamp.setSelected(True)
            self.adding_stamp_mode = None
            self._update_view_drag_mode()
            self.view.setCursor(Qt.ArrowCursor)
            kind_name = "日付印" if stamp.stamp_kind == "date_stamp" else "印鑑"
            self.statusBar().showMessage(
                f"{kind_name}を押したで！ドラッグで位置調整、青い四角を引っ張ると丸いままサイズ変更できるよ（Deleteで削除・Ctrl+Zで元に戻す）"
            )
        elif self.adding_shape_mode:
            shape_type = self.adding_shape_mode
            shape = ShapeItem(
                shape_type, DEFAULT_SHAPE_WIDTH, DEFAULT_SHAPE_HEIGHT,
                self.current_fill_color, self.current_border_color,
                line_width=self.current_line_width,
            )
            shape.setPos(scene_pos)
            self.scene.addItem(shape)
            self.scene.clearSelection()
            shape.setSelected(True)
            self.adding_shape_mode = None
            self._update_view_drag_mode()
            self.view.setCursor(Qt.ArrowCursor)
            self.statusBar().showMessage(
                f"{shape.shape_name()}を置いたで！ドラッグで移動、青い四角でサイズ変更、"
                "ツールバーで塗り色・線の色・線の太さを変えられるよ"
            )
        elif self.adding_box_mode:
            text = self.text_input.text().strip() or "テキスト"
            font = QFont(self.font_combo.currentText(), self.size_spin.value())
            font.setBold(self.bold_check.isChecked())
            box = TextBoxGroup(
                text, 180, 60, self.current_fill_color,
                font=font, text_color=self.current_color, alignment=self.get_alignment(),
                owner=self, border_color=self.current_border_color,
                v_alignment=self.get_v_alignment(),
                border_width=self.current_line_width,
            )
            box.setPos(scene_pos)
            self.scene.addItem(box)
            self.scene.clearSelection()
            box.setSelected(True)
            self.adding_box_mode = False
            self._update_view_drag_mode()
            self.view.setCursor(Qt.ArrowCursor)
            box.text_item.setFocus()
            cursor = box.text_item.textCursor()
            cursor.select(cursor.SelectionType.Document)
            box.text_item.setTextCursor(cursor)
            self.statusBar().showMessage(
                "テキストボックスを置いたで！そのまま文字を打てるよ（Enterで改行・Escで終了／青い四角で大きさ変更）"
            )
        else:
            text = "テキスト"  # 入力欄をなくしたので、いつも既定の文字で置いてダブルクリックで書き換える
            font = QFont(self.font_combo.currentText(), self.size_spin.value())
            font.setBold(self.bold_check.isChecked())
            item = DraggableTextItem(text, font, self.current_color, self.get_alignment(), owner=self)
            item.setPos(scene_pos)
            self.scene.addItem(item)
            self.scene.clearSelection()
            item.setSelected(True)
            self.adding_mode = False
            self._update_view_drag_mode()
            self.view.setCursor(Qt.ArrowCursor)
            self.statusBar().showMessage("文字を置いたで！ドラッグで移動、ダブルクリックで文字を直接書き換えられるよ")
        return True

    # ---------- 選択と編集 ----------
    def current_target(self):
        item = self.selected_item
        if item is not None and item.scene() is None:
            self.selected_item = None
            return None
        return item

    def on_box_editing_changed(self, box, editing):
        if self._loading:
            return
        if editing:
            self.selected_item = box
            self.statusBar().showMessage(
                "文字を直接編集中やで（Enterで改行・Escキーで編集終了／Backspaceは1文字削除）"
            )
        elif self.selected_item is box:
            self.statusBar().showMessage(
                "テキストボックスを選択中。中をクリックして文字を編集、青い四角をドラッグしてサイズ変更できるで"
            )

    def sync_text_input_from_box(self, box):
        if self._syncing_ui or self._loading or self.selected_item is not box:
            return
        self._syncing_ui = True
        self.text_input.blockSignals(True)
        box_text = box.get_text()
        self.text_input.setText(box_text.replace("\n", " ") if "\n" in box_text else box_text)
        self.text_input.blockSignals(False)
        self._syncing_ui = False

    def on_selection_changed(self):
        if self._loading:
            return
        targets = self.selected_targets()
        if len(targets) > 1:
            self.selected_item = targets[0]
            self._sync_ui_for_target(targets[0])
            self.statusBar().showMessage(
                f"{len(targets)}個のアイテムを選択中。まとめてドラッグ移動、Ctrl+Cでコピー、Ctrl+Xで切り取り、Deleteで削除できるで"
            )
            return
        target = targets[0] if targets else None
        self.selected_item = target
        if isinstance(target, ImageStampItem):
            nm = self._item_name(target)
            self.statusBar().showMessage(
                f"{nm}を選択中。ドラッグで移動、周りの青い四角でサイズ変更、"
                "Ctrl+Cでコピー・Deleteで削除・Ctrl+Zで元に戻せるで"
            )
        elif isinstance(target, ArrowItem):
            self._syncing_ui = True
            self.line_width_spin.blockSignals(True)
            self.line_width_spin.setValue(target.thickness)
            self.line_width_spin.blockSignals(False)
            self._syncing_ui = False
            self.statusBar().showMessage(
                "矢印を選択中。線をドラッグで移動、両端の青いつまみをドラッグで長さと向きを変更、"
                "「線の色」「線の太さ」で見た目を変えられるで（Deleteで削除・Ctrl+Cでコピー）"
            )
        elif isinstance(target, ShapeItem):
            self._syncing_ui = True
            self.line_width_spin.blockSignals(True)
            self.line_width_spin.setValue(target.line_width)
            self.line_width_spin.blockSignals(False)
            self._syncing_ui = False
            self.statusBar().showMessage(
                f"{target.shape_name()}を選択中。ドラッグで移動、青い四角でサイズ変更、"
                "ツールバーの「塗り色」「塗りなし」「線の色」「線の太さ」で見た目を変えられるで（Deleteで削除）"
            )
        elif target is not None:
            self._sync_ui_for_target(target)
            if isinstance(target, TextBoxGroup):
                if self.editing_text():
                    self.statusBar().showMessage(
                        "文字を直接編集中やで（Enterで改行・Escキーで編集終了／Backspaceは1文字削除）"
                    )
                else:
                    self.statusBar().showMessage(
                        "テキストボックスを選択中。中をクリックして文字を編集、青い四角をドラッグしてサイズ変更できるで"
                    )
            else:
                self.statusBar().showMessage("文字を選択中 → 上の「文字」欄や書式ボタンで変更できるで")
        elif self.pdf_doc and not self._loading:
            self._update_status_page_indicator()

    def update_selected_text(self, text=None):
        if self._syncing_ui:
            return
        target = self.current_target()
        new_text = self.text_input.text() if text is None else text
        self._syncing_ui = True
        try:
            if isinstance(target, TextBoxGroup):
                target.set_text(new_text)
            elif isinstance(target, DraggableTextItem):
                target.setPlainText(new_text)
        finally:
            self._syncing_ui = False

    def update_selected_format(self):
        if self._syncing_ui:
            return
        targets = [t for t in self.selected_targets() if isinstance(t, (TextBoxGroup, DraggableTextItem))]
        if not targets:
            target = self.current_target()
            if target is None or not isinstance(target, (TextBoxGroup, DraggableTextItem)):
                return
            targets = [target]
        font = QFont(self.font_combo.currentText(), self.size_spin.value())
        font.setBold(self.bold_check.isChecked())
        for target in targets:
            if isinstance(target, TextBoxGroup):
                target.text_item.setFont(font)
                target.text_item.setDefaultTextColor(self.current_color)
                target.alignment = self.get_alignment()
                target.v_alignment = self.get_v_alignment()
                target.apply_alignment()
                target.fit_height_to_text()
                target.apply_vertical_alignment()
            elif isinstance(target, DraggableTextItem):
                target.setFont(font)
                target.setDefaultTextColor(self.current_color)
                target.alignment = self.get_alignment()
                target.apply_alignment()

    def delete_selected(self):
        targets = self.selected_targets()
        if targets:
            self._push_undo_state()
            for target in targets:
                if target.scene() is self.scene:
                    self.scene.removeItem(target)
            self.selected_item = None
            if len(targets) > 1:
                self.statusBar().showMessage(f"選択していた{len(targets)}個のアイテムを削除したで")
            else:
                self.statusBar().showMessage("選択していた項目を削除したで")
        else:
            self.statusBar().showMessage("削除したい文字・テキストボックス・図形を先にクリックして選んでな")

    def editing_text(self):
        focus = self.scene.focusItem()
        return isinstance(focus, QGraphicsTextItem) and bool(focus.textInteractionFlags() & Qt.TextEditorInteraction)

    def _is_spinbox_focus(self, widget):
        if widget is None:
            return False
        if isinstance(widget, (QSpinBox, QDoubleSpinBox, QAbstractSpinBox)):
            return True
        return isinstance(widget.parent(), (QSpinBox, QDoubleSpinBox, QAbstractSpinBox))

    def _should_intercept_key(self, event, target_widget):
        """どのウィジェットにフォーカスがあっても、PDF編集のショートカットを確実に拾う判定。"""
        if self.editing_text():
            return False
        key = event.key()
        mods = event.modifiers()
        ctrl = bool(mods & Qt.ControlModifier) and not bool(mods & Qt.AltModifier)

        # 上の「文字」入力欄にフォーカスがあるときは、PDF範囲選択中の Ctrl+C/X/Esc だけ優先
        if target_widget is self.text_input:
            if self.selected_pdf_rect is not None:
                if ctrl and key in (Qt.Key_C, Qt.Key_X):
                    return True
                if key == Qt.Key_Escape:
                    return True
            return False

        # スピンボックスやボタン、サムネイル一覧にフォーカスがあっても Ctrl+C/X/V はPDF編集で確実に効かせる
        if ctrl and key in (Qt.Key_C, Qt.Key_X, Qt.Key_V, Qt.Key_Z, Qt.Key_Y, Qt.Key_P, Qt.Key_S):
            return True
        if ctrl and key == Qt.Key_A and self.pdf_doc and not self._is_spinbox_focus(target_widget):
            return True
        if key == Qt.Key_Escape and (
            self.range_select_mode
            or self.selected_pdf_rect is not None
            or self.adding_mode
            or self.adding_box_mode
            or self.adding_shape_mode
            or self.adding_arrow_mode
            or self.adding_stamp_mode
        ):
            return True
        if key in (Qt.Key_Delete, Qt.Key_Backspace) and not self._is_spinbox_focus(target_widget):
            if not isinstance(target_widget, QLineEdit) and self.selected_targets():
                return True
        return False

    def _handle_shortcut_key(self, event):
        key = event.key()
        mods = event.modifiers()
        if key in (Qt.Key_Delete, Qt.Key_Backspace) and self.selected_targets():
            self.delete_selected()
            return True
        if (mods & Qt.ControlModifier) and not (mods & Qt.AltModifier):
            if key == Qt.Key_C:
                self.copy_selected(from_toolbar=True)
                return True
            if key == Qt.Key_X:
                self.cut_selected(from_toolbar=True)
                return True
            if key == Qt.Key_V:
                self.paste_items(from_toolbar=True)
                return True
            if key == Qt.Key_A and self.pdf_doc:
                self.select_all_items()
                return True
            if key == Qt.Key_Z and self.pdf_doc:
                self.undo()
                return True
            if key == Qt.Key_Y and self.pdf_doc:
                self.redo()
                return True
            if key == Qt.Key_P and self.pdf_doc:
                self.print_pdf()
                return True
            if key == Qt.Key_S and self.pdf_doc:
                if mods & Qt.ShiftModifier:
                    self.save_pdf()
                else:
                    self.save_overwrite()
                return True
        if key == Qt.Key_Escape and (self.range_select_mode or self.selected_pdf_rect is not None):
            self.clear_pdf_selection()
            if self.range_select_mode:
                self.set_range_select_mode(False)
            self.statusBar().showMessage("範囲選択を終了したで")
            return True
        if key == Qt.Key_Escape and (
            self.adding_mode or self.adding_box_mode or self.adding_shape_mode or self.adding_arrow_mode or self.adding_stamp_mode
        ):
            self._cancel_add_modes()
            self.view.setCursor(Qt.ArrowCursor)
            self.statusBar().showMessage("追加をやめたで")
            return True
        return False

    def eventFilter(self, obj, event):
        etype = event.type()
        if etype in (QEvent.KeyPress, QEvent.ShortcutOverride) and self.pdf_doc:
            if isinstance(obj, QWidget) and (obj is self or self.isAncestorOf(obj)):
                if self._should_intercept_key(event, obj):
                    if etype == QEvent.ShortcutOverride:
                        event.accept()
                        return True
                    if self._handle_shortcut_key(event):
                        event.accept()
                        return True
        return super().eventFilter(obj, event)

    def keyPressEvent(self, event):
        if self.editing_text():
            super().keyPressEvent(event)
            return
        if self._handle_shortcut_key(event):
            event.accept()
            return
        super().keyPressEvent(event)

    # ---------- ページ操作 ----------
    def rotate_page(self, angle, page_idx=None):
        if not self._require_pdf():
            return
        target = self.current_page if page_idx is None else int(page_idx)
        if not (0 <= target < len(self.pdf_doc)):
            return
        self.save_all_page_items()
        page = self.pdf_doc[target]
        page.set_rotation((page.rotation + angle) % 360)
        self.render_all_pages(save_first=False, target_page=target)
        self._doc_sig_cache = None
        self.refresh_dirty_state()
        self.statusBar().showMessage(f"{target + 1}ページ目を回転したで（現在 {page.rotation}°）")

    def delete_page(self, page_idx=None):
        if not self._require_pdf():
            return
        if len(self.pdf_doc) <= 1:
            QMessageBox.information(self, "確認", "最後の1ページは削除できへんで。")
            return
        target = self.current_page if page_idx is None else int(page_idx)
        if not (0 <= target < len(self.pdf_doc)):
            return
        reply = QMessageBox.question(
            self, "ページ削除の確認",
            f"{target + 1} ページ目を削除してもええ？",
            QMessageBox.Yes | QMessageBox.No,
        )
        if reply != QMessageBox.Yes:
            return
        self.save_all_page_items()
        self.pdf_doc.delete_page(target)
        new_texts = {}
        for idx, items in self.page_texts.items():
            if idx < target:
                new_texts[idx] = items
            elif idx > target:
                new_texts[idx - 1] = items
        self.page_texts = new_texts
        if self.current_page >= len(self.pdf_doc):
            self.current_page = len(self.pdf_doc) - 1
        elif target < self.current_page:
            self.current_page -= 1
        self.page_spin.blockSignals(True)
        self.page_spin.setMaximum(len(self.pdf_doc))
        self.page_spin.setValue(self.current_page + 1)
        self.page_spin.blockSignals(False)
        self.update_page_total_label()
        self.render_all_pages(save_first=False, target_page=self.current_page)
        self._doc_sig_cache = None
        self.refresh_dirty_state()
        self.statusBar().showMessage(f"ページを削除したで（残り {len(self.pdf_doc)} ページ）")

    def move_page(self, direction):
        if not self._require_pdf():
            return
        target = self.current_page + direction
        if target < 0 or target >= len(self.pdf_doc):
            self.statusBar().showMessage("これ以上そっちには動かせへんで")
            return
        order = list(range(len(self.pdf_doc)))
        order[self.current_page], order[target] = order[target], order[self.current_page]
        self.apply_page_order(order)

    def merge_pdf(self, initial_right_pdf=None):
        dlg = PdfMergeDialog(self, initial_right_pdf=initial_right_pdf, parent=self)
        if dlg.exec() == QDialog.Accepted and dlg.applied_merged_doc is not None:
            new_doc = dlg.applied_merged_doc
            if self.pdf_doc is not None:
                self.pdf_doc.close()
            self.pdf_doc = new_doc
            self.page_texts = {}
            self.current_page = 0
            self.clipboard_items = []
            self.clipboard_page = None
            self._undo_stack.clear()
            self._redo_stack.clear()
            self.update_undo_redo_buttons()
            self.page_spin.blockSignals(True)
            self.page_spin.setMaximum(len(self.pdf_doc))
            self.page_spin.setValue(1)
            self.page_spin.blockSignals(False)
            self.update_page_total_label()
            self.act_save.setEnabled(True)
            self.act_overwrite.setEnabled(True)
            self.act_print.setEnabled(True)
            self.render_all_pages(save_first=False, reset_view=True, target_page=0)
            self._doc_sig_cache = None
            self.set_dirty(True)
            self.statusBar().showMessage(f"PDFを結合して編集画面に反映したで！（全 {len(self.pdf_doc)} ページ）")
        elif dlg.saved_path:
            self.statusBar().showMessage(f"結合PDFを保存したで: {os.path.basename(dlg.saved_path)}")

    # ---------- 2つのウィンドウを並べて開く・ウィンドウ間のページドラッグ結合 ----------
    @classmethod
    def live_windows(cls):
        return [w for w in cls._open_windows]

    def open_second_window(self, ask_open=True):
        """2つ目の編集ウィンドウを右隣に並べて開く。ask_open=True なら続けて開くPDFを選んでもらう。"""
        win = PDFTextAdder()
        self._second_windows.append(win)
        win.show()
        self.tile_side_by_side(self, win)
        win.statusBar().showMessage(
            "2つ目のウィンドウやで！PDFを開いたら、左のページ一覧のサムネイルをもう片方のウィンドウへドラッグすると結合できるよ"
        )
        if ask_open:
            path, _ = QFileDialog.getOpenFileName(win, "2つ目のウィンドウで開くPDFを選んでな", "", "PDF Files (*.pdf);;All Files (*)")
            if path:
                win.load_pdf_file(path)
        return win

    @staticmethod
    def tile_side_by_side(left_win, right_win):
        """2つのウィンドウを画面の左半分・右半分に並べる。"""
        screen = left_win.screen() or QGuiApplication.primaryScreen()
        if screen is None:
            return
        avail = screen.availableGeometry()
        for w in (left_win, right_win):
            if w.isMaximized() or w.isFullScreen():
                w.showNormal()
        half = avail.width() // 2
        # ウィンドウ枠（タイトルバーなど）の分だけ内側に寄せる
        def frame_margins(w):
            fg = w.frameGeometry()
            g = w.geometry()
            return (max(0, g.left() - fg.left()), max(0, g.top() - fg.top()),
                    max(0, fg.right() - g.right()), max(0, fg.bottom() - g.bottom()))
        ml, mt, mr, mb = frame_margins(left_win)
        top = avail.top() + mt
        height = max(300, avail.height() - mt - mb)
        left_win.setGeometry(avail.left() + ml, top, max(300, half - ml - mr), height)
        right_win.setGeometry(avail.left() + half + ml, top, max(300, avail.width() - half - ml - mr), height)
        right_win.raise_()
        right_win.activateWindow()

    def is_own_window_drag(self, info):
        return bool(info) and info.get("window_id") == self.window_drag_id and info.get("pid") in (None, os.getpid())

    def build_window_page_drag_payload(self, rows):
        """ドラッグするページ（編集内容を焼き込み済み）をPDFデータにして、ドラッグ用の情報を作る。"""
        if not self._doc_is_open():
            return None
        rows = sorted({int(r) for r in rows if 0 <= int(r) < len(self.pdf_doc)})
        if not rows:
            return None
        edited = self.build_edited_pdf_doc()
        out = fitz.open()
        try:
            for r in rows:
                out.insert_pdf(edited, from_page=r, to_page=r)
            pdf_bytes = out.tobytes(garbage=3, deflate=True)
        finally:
            out.close()
            edited.close()
        name = os.path.basename(self.source_path) if self.source_path else "無題.pdf"
        payload = {
            "version": 1,
            "window_id": self.window_drag_id,
            "pid": os.getpid(),
            "filename": name,
            "pages": rows,
        }
        if len(pdf_bytes) <= WINDOW_PAGE_DRAG_MAX_BYTES:
            payload["pdf_b64"] = base64.b64encode(pdf_bytes).decode("ascii")
        return payload

    def receive_window_pages(self, info, drop_index=None):
        """別ウィンドウからページがドロップされたとき、プレビュー画面を出して確認後に結合する。"""
        src_doc = info.get("doc") if info else None
        if src_doc is None:
            return False
        try:
            if self._doc_is_open():
                n = len(self.pdf_doc)
                if drop_index is None:
                    drop_index = max(0, min(self.current_page + 1, n))
                drop_index = max(0, min(int(drop_index), n))
                target_doc = self.build_edited_pdf_doc()
            else:
                drop_index = 0
                target_doc = None
            target_name = os.path.basename(self.source_path) if self.source_path else "このPDF"
            dlg = MergePreviewDialog(
                target_doc, src_doc, info.get("filename", "別のPDF"), info.get("pages", []),
                drop_index, target_filename=target_name, parent=self,
            )
            self.raise_()
            self.activateWindow()
            result = dlg.exec()
            insert_index = dlg.insert_index
            dlg.deleteLater()
            if target_doc is not None:
                target_doc.close()
            if result != QDialog.Accepted:
                self.statusBar().showMessage("ページの結合をキャンセルしたで（このPDFは変わってへんで）")
                return False
            return self.apply_window_pages_merge(src_doc, insert_index, info.get("filename", "別のPDF"))
        except Exception as e:
            QMessageBox.critical(self, "エラー", f"ページを結合できへんかったよ。\n{e}")
            return False
        finally:
            try:
                src_doc.close()
            except Exception:
                pass

    def apply_window_pages_merge(self, src_doc, insert_index, source_filename="別のPDF"):
        """src_doc の全ページを insert_index の位置に挿入し、既存の追加アイテムのページ番号をずらす。"""
        k = len(src_doc)
        if k == 0:
            return False
        if not self._doc_is_open():
            new_doc = fitz.open()
            new_doc.insert_pdf(src_doc)
            self.pdf_doc = new_doc
            self.source_path = None
            self.page_texts = {}
            self.current_page = 0
            insert_index = 0
        else:
            self.save_all_page_items()
            n = len(self.pdf_doc)
            insert_index = max(0, min(int(insert_index), n))
            new_doc = fitz.open()
            if insert_index > 0:
                new_doc.insert_pdf(self.pdf_doc, from_page=0, to_page=insert_index - 1)
            new_doc.insert_pdf(src_doc)
            if insert_index < n:
                new_doc.insert_pdf(self.pdf_doc, from_page=insert_index, to_page=n - 1)
            old_doc = self.pdf_doc
            self.pdf_doc = new_doc
            try:
                old_doc.close()
            except Exception:
                pass
            new_texts = {}
            for old_idx, items in self.page_texts.items():
                new_texts[old_idx + k if old_idx >= insert_index else old_idx] = items
            self.page_texts = new_texts
            self.current_page = insert_index
        self.clipboard_items = []
        self.clipboard_page = None
        self._paste_count = 0
        self.clear_pdf_selection()
        self._undo_stack.clear()
        self._redo_stack.clear()
        self.update_undo_redo_buttons()
        self.page_spin.blockSignals(True)
        self.page_spin.setMaximum(len(self.pdf_doc))
        self.page_spin.setValue(self.current_page + 1)
        self.page_spin.blockSignals(False)
        self.update_page_total_label()
        self.act_save.setEnabled(True)
        self.act_overwrite.setEnabled(True)
        self.act_print.setEnabled(True)
        self.render_all_pages(save_first=False, target_page=self.current_page)
        self.refresh_thumbnails()
        self._doc_sig_cache = None
        self.set_dirty(True)
        self.statusBar().showMessage(
            f"「{source_filename}」から {k} ページを {insert_index + 1} ページ目の位置に結合したで！"
            f"（全 {len(self.pdf_doc)} ページ・保存はまだやで）"
        )
        return True

    # ---------- ペイント風の範囲選択・切り取り・コピー・貼り付け ----------
    def clear_pdf_selection(self):
        """PDF上の青い破線選択枠を消す。"""
        if self._pdf_selection_item is not None:
            try:
                if self._pdf_selection_item.scene() is self.scene:
                    self.scene.removeItem(self._pdf_selection_item)
            except RuntimeError:
                pass
        self._pdf_selection_item = None
        self.selected_pdf_rect = None
        self.selected_pdf_page = None

    def set_pdf_selection(self, scene_rect, preferred_page=None):
        """ペイントのようにPDFページ上の矩形範囲を選択し、青い破線枠を表示する。"""
        self.clear_pdf_selection()
        if not self.page_entries:
            return
        page_idx = preferred_page if (preferred_page is not None and 0 <= preferred_page < len(self.page_entries)) else self.page_index_for_rect(scene_rect)
        p_rect = self.page_rect(page_idx)
        clamped = scene_rect.intersected(p_rect)
        if clamped.width() < 4.0 or clamped.height() < 4.0:
            self.statusBar().showMessage("選択した範囲が小さすぎるで。もう少し大きくドラッグして囲んでな")
            return
        self.scene.clearSelection()
        self.selected_pdf_rect = QRectF(clamped)
        self.selected_pdf_page = page_idx
        self._sync_current_page_ui(page_idx)
        overlay = QGraphicsRectItem(clamped)
        pen = QPen(QColor(0, 120, 215), 2.0, Qt.DashLine)
        pen.setCosmetic(True)
        overlay.setPen(pen)
        overlay.setBrush(QBrush(QColor(0, 120, 215, 32)))
        overlay.setZValue(10)
        overlay.setFlag(QGraphicsItem.ItemIsSelectable, False)
        overlay.setFlag(QGraphicsItem.ItemIsMovable, False)
        self.scene.addItem(overlay)
        self._pdf_selection_item = overlay
        self.view.setFocus()
        self.statusBar().showMessage(
            "範囲を選択したで！切り取り(Ctrl+X)／コピー(Ctrl+C)／右クリック、または青い枠の中をドラッグして移動できるよ（Escで解除）"
        )

    def start_direct_move_pdf_selection(self):
        """ペイントのように、青い破線枠の内側をドラッグしたときに切り取って移動可能な画像にする。"""
        if self.selected_pdf_rect is None:
            return None
        rect = QRectF(self.selected_pdf_rect)
        page_idx = self.selected_pdf_page if self.selected_pdf_page is not None else self.page_index_for_rect(rect)
        png_bytes = self._capture_scene_rect_png(rect)
        local_pos = self.scene_to_page_local(page_idx, rect.topLeft())
        self.clipboard_items = [{
            "type": "image",
            "png_bytes": png_bytes,
            "pos": local_pos,
            "width": rect.width(),
            "height": rect.height(),
        }]
        self.clipboard_page = page_idx
        self._paste_count = 0
        self._last_click_scene_pos = None
        # 元の場所を白で塗りつぶす
        mask = WhiteoutItem(rect.width(), rect.height())
        mask.setPos(rect.topLeft())
        self.scene.addItem(mask)
        # そのまま動かせる画像アイテムを作って選択状態にする
        stamp = ImageStampItem(png_bytes, rect.width(), rect.height())
        stamp.setPos(rect.topLeft())
        self.scene.addItem(stamp)
        # ドラッグ継続中に _move_sel_pending を消さないよう、選択枠だけ消して通常モードへ戻す
        self.clear_pdf_selection()
        self.range_select_mode = False
        self.act_select_area.blockSignals(True)
        self.act_select_area.setChecked(False)
        self.act_select_area.blockSignals(False)
        self._update_view_drag_mode()
        self.view.setCursor(Qt.ArrowCursor)
        self.view.viewport().setCursor(Qt.SizeAllCursor)
        self.scene.clearSelection()
        stamp.setSelected(True)
        self.view.setFocus()
        return stamp

    def _capture_scene_rect_png(self, rect: QRectF) -> bytes:
        """PDFページの指定矩形をそのままPNG画像として切り出す（選択枠や青いハンドルは写さない）。"""
        overlay = self._pdf_selection_item
        overlay_was_visible = False
        if overlay is not None:
            try:
                overlay_was_visible = overlay.isVisible()
                overlay.setVisible(False)
            except RuntimeError:
                overlay = None
        prev_selected = list(self.scene.selectedItems())
        self._loading = True
        try:
            if prev_selected:
                self.scene.clearSelection()
            w = max(1, int(round(rect.width())))
            h = max(1, int(round(rect.height())))
            img = QImage(w, h, QImage.Format_ARGB32)
            img.fill(QColor(255, 255, 255))
            painter = QPainter(img)
            painter.setRenderHint(QPainter.Antialiasing)
            painter.setRenderHint(QPainter.SmoothPixmapTransform)
            self.scene.render(painter, QRectF(0, 0, w, h), rect)
            painter.end()
        finally:
            for item in prev_selected:
                try:
                    if item.scene() is self.scene:
                        item.setSelected(True)
                except RuntimeError:
                    pass
            if overlay is not None:
                try:
                    overlay.setVisible(overlay_was_visible)
                except RuntimeError:
                    pass
            self._loading = False
        ba = QByteArray()
        buf = QBuffer(ba)
        buf.open(QIODevice.WriteOnly)
        img.save(buf, "PNG")
        buf.close()
        return bytes(ba)

    def toggle_range_select(self, checked):
        if checked and not self._require_pdf():
            self.act_select_area.blockSignals(True)
            self.act_select_area.setChecked(False)
            self.act_select_area.blockSignals(False)
            return
        self.set_range_select_mode(checked)
        if checked:
            self.statusBar().showMessage(
                "範囲選択モードON！PDF上をドラッグして青い枠で囲んでな（切り取り／コピー／枠内ドラッグ移動ができるよ）"
            )
        else:
            self.statusBar().showMessage("範囲選択モードを終了したで")

    def set_range_select_mode(self, on):
        on = bool(on)
        self.range_select_mode = on
        if on:
            self._cancel_add_modes()
        else:
            self.clear_pdf_selection()
        self.view.cancel_rubber_band()
        self.act_select_area.blockSignals(True)
        self.act_select_area.setChecked(on)
        self.act_select_area.blockSignals(False)
        self._update_view_drag_mode()
        self.view.setCursor(Qt.CrossCursor if on else Qt.ArrowCursor)
        self.view.viewport().setCursor(Qt.CrossCursor if on else Qt.ArrowCursor)

    def selected_targets(self):
        targets = []
        seen = set()
        for item in self.scene.selectedItems():
            if isinstance(item, BoxTextItem):
                item = item.parent_box
            if isinstance(item, (TextBoxGroup, ShapeItem, ArrowItem, ImageStampItem, DraggableTextItem)):
                if id(item) not in seen:
                    seen.add(id(item))
                    targets.append(item)
        return targets

    def select_items_in_rect(self, scene_rect, additive=False):
        if not additive:
            self.scene.clearSelection()
        matched = []
        for item in self.scene.items():
            if isinstance(item, (TextBoxGroup, ShapeItem, ArrowItem, ImageStampItem, DraggableTextItem)):
                if item.sceneBoundingRect().intersects(scene_rect):
                    item.setSelected(True)
                    matched.append(item)
        if matched:
            self.statusBar().showMessage(
                f"{len(matched)}個のアイテムを選択したで！まとめて移動・コピー・切り取り・削除ができるよ"
            )
        else:
            self.statusBar().showMessage("囲んだ範囲に編集できるアイテムがなかったで")

    def select_all_items(self):
        self.scene.clearSelection()
        count = 0
        for item in self.scene.items():
            if isinstance(item, (TextBoxGroup, ShapeItem, ArrowItem, ImageStampItem, DraggableTextItem)):
                item.setSelected(True)
                count += 1
        self.statusBar().showMessage(f"すべての追加アイテム（{count}個）を選択したで")

    def _sync_ui_for_target(self, target):
        if not isinstance(target, (TextBoxGroup, DraggableTextItem)):
            return
        self._syncing_ui = True
        self.text_input.blockSignals(True)
        if isinstance(target, TextBoxGroup):
            box_text = target.get_text()
            self.text_input.setText(box_text.replace("\n", " ") if "\n" in box_text else box_text)
            font = target.text_item.font()
            text_color = target.text_item.defaultTextColor()
            alignment = target.alignment
        else:
            self.text_input.setText(target.toPlainText())
            font = target.font()
            text_color = target.defaultTextColor()
            alignment = target.alignment
        self.text_input.blockSignals(False)

        widgets = [self.font_combo, self.size_spin, self.bold_check, self.align_combo, self.valign_combo, self.line_width_spin]
        for widget in widgets:
            widget.blockSignals(True)
        idx = self.font_combo.findText(font.family())
        if idx >= 0:
            self.font_combo.setCurrentIndex(idx)
        if font.pointSize() > 0:
            self.size_spin.setValue(font.pointSize())
        self.bold_check.setChecked(font.bold())
        align_index = {Qt.AlignLeft: 0, Qt.AlignCenter: 1, Qt.AlignRight: 2}.get(alignment, 0)
        self.align_combo.setCurrentIndex(align_index)
        if isinstance(target, TextBoxGroup):
            valign_index = {"top": 0, "center": 1, "bottom": 2}.get(target.v_alignment, 0)
            self.valign_combo.setCurrentIndex(valign_index)
            self.line_width_spin.setValue(target.border_width)
        self.current_color = QColor(text_color)
        self._apply_color_btn_style(self.current_color)
        for widget in widgets:
            widget.blockSignals(False)
        self._syncing_ui = False

    @staticmethod
    def _clone_item_data(data):
        d = dict(data)
        d["pos"] = QPointF(data["pos"])
        for key in ("p1", "p2"):
            if key in d and isinstance(d[key], QPointF):
                d[key] = QPointF(d[key])
        for key in ("fill", "border_color", "color"):
            if key in d and isinstance(d[key], QColor):
                d[key] = QColor(d[key])
        if "png_bytes" in d and d["png_bytes"] is not None:
            d["png_bytes"] = bytes(d["png_bytes"])
        return d

    def create_item_from_data(self, data):
        item_type = data.get("type")
        if item_type == "box":
            font = QFont(data.get("font_family", "Yu Gothic"), data.get("font_size", 11))
            font.setBold(data.get("bold", False))
            fill = data["fill"] if "fill" in data else DEFAULT_FILL_COLOR
            item = TextBoxGroup(
                data["text"], data.get("width", 180), data.get("height", 50),
                fill_color=fill, font=font,
                text_color=data.get("color", QColor(0, 0, 0)),
                alignment=data.get("alignment", Qt.AlignLeft),
                owner=self,
                border_color=data.get("border_color", DEFAULT_BORDER_COLOR),
                v_alignment=data.get("v_alignment", "top"),
                border_width=data.get("border_width", DEFAULT_BOX_BORDER_WIDTH),
            )
            item.setPos(data["pos"])
            return item
        if item_type == "shape":
            item = ShapeItem(
                data.get("shape_type", "rect"),
                data.get("width", DEFAULT_SHAPE_WIDTH),
                data.get("height", DEFAULT_SHAPE_HEIGHT),
                fill_color=data["fill"] if "fill" in data else DEFAULT_FILL_COLOR,
                border_color=data.get("border_color", DEFAULT_BORDER_COLOR),
                line_width=data.get("line_width", DEFAULT_SHAPE_LINE_WIDTH),
            )
            item.setPos(data["pos"])
            return item
        if item_type == "arrow":
            item = ArrowItem(
                data.get("p1", QPointF(0, 0)), data.get("p2", QPointF(DEFAULT_ARROW_LENGTH, 0)),
                data.get("color", DEFAULT_ARROW_COLOR), data.get("thickness", DEFAULT_ARROW_THICKNESS),
            )
            item.setPos(data["pos"])
            return item
        if item_type == "image":
            item = ImageStampItem(
                data["png_bytes"], data.get("width"), data.get("height"),
                keep_aspect=data.get("keep_aspect", False),
                stamp_kind=data.get("stamp_kind"),
                stamp_meta=data.get("stamp_meta"),
            )
            item.setPos(data["pos"])
            return item
        if item_type == "whiteout":
            item = WhiteoutItem(data.get("width", 10.0), data.get("height", 10.0))
            item.setPos(data["pos"])
            return item
        font = QFont(data.get("font_family", "Yu Gothic"), data.get("font_size", 14))
        font.setBold(data.get("bold", False))
        item = DraggableTextItem(
            data["text"], font, data.get("color", QColor(0, 0, 0)),
            data.get("alignment", Qt.AlignLeft), owner=self,
        )
        item.setPos(data["pos"])
        return item

    def _text_editing_now(self):
        return self.editing_text() or isinstance(QApplication.focusWidget(), QLineEdit)

    def copy_selected(self, from_toolbar=False):
        if not self._require_pdf():
            return
        if self.selected_pdf_rect is None and not from_toolbar and self._text_editing_now():
            return
        if self.selected_pdf_rect is not None:
            rect = QRectF(self.selected_pdf_rect)
            page_idx = self.selected_pdf_page if self.selected_pdf_page is not None else self.page_index_for_rect(rect)
            png_bytes = self._capture_scene_rect_png(rect)
            local_pos = self.scene_to_page_local(page_idx, rect.topLeft())
            self.clipboard_items = [{
                "type": "image",
                "png_bytes": png_bytes,
                "pos": local_pos,
                "width": rect.width(),
                "height": rect.height(),
            }]
            self.clipboard_page = page_idx
            self._paste_count = 0
            self._last_click_scene_pos = None
            self.statusBar().showMessage(
                "選択した範囲の画像をコピーしたで！貼り付けたい場所をクリックして「貼り付け」（Ctrl+V）を押してな"
            )
            return
        targets = self.selected_targets()
        if not targets:
            self.statusBar().showMessage("コピーしたい範囲を「範囲選択」で囲むか、アイテムをクリックして選んでな")
            return
        order = list(reversed(self.scene.items()))
        targets = sorted(targets, key=lambda t: order.index(t) if t in order else 0)
        first_page = self.page_index_for_rect(targets[0].sceneBoundingRect())
        self.clipboard_items = [self._serialize_item(t, page_idx=first_page) for t in targets]
        self.clipboard_page = first_page
        self._paste_count = 0
        self._last_click_scene_pos = None
        self.statusBar().showMessage(
            f"{len(targets)}個のアイテムをコピーしたで。「貼り付け」（Ctrl+V）で同じページや別のページに貼れるよ"
        )

    def cut_selected(self, from_toolbar=False):
        if not self._require_pdf():
            return
        if self.selected_pdf_rect is None and not from_toolbar and self._text_editing_now():
            return
        if self.selected_pdf_rect is not None:
            rect = QRectF(self.selected_pdf_rect)
            page_idx = self.selected_pdf_page if self.selected_pdf_page is not None else self.page_index_for_rect(rect)
            png_bytes = self._capture_scene_rect_png(rect)
            local_pos = self.scene_to_page_local(page_idx, rect.topLeft())
            self.clipboard_items = [{
                "type": "image",
                "png_bytes": png_bytes,
                "pos": local_pos,
                "width": rect.width(),
                "height": rect.height(),
            }]
            self.clipboard_page = page_idx
            self._paste_count = 0
            self._last_click_scene_pos = None
            # ペイントと同じく、切り取った元の場所を白で塗りつぶす
            mask = WhiteoutItem(rect.width(), rect.height())
            mask.setPos(rect.topLeft())
            self.scene.addItem(mask)
            # 切り取り後はすぐ余白クリック→貼り付け→移動ができるよう選択枠を消して通常モードへ
            self.clear_pdf_selection()
            if self.range_select_mode:
                self.set_range_select_mode(False)
            self.view.setFocus()
            self.statusBar().showMessage(
                "選択した範囲を切り取って白抜きにしたで！貼り付けたい場所をクリックして「貼り付け」（Ctrl+V）を押してな"
            )
            return
        targets = self.selected_targets()
        if not targets:
            self.statusBar().showMessage("切り取りたい範囲を「範囲選択」で囲むか、アイテムをクリックして選んでな")
            return
        self.copy_selected(from_toolbar=from_toolbar)
        n = len(targets)
        for t in targets:
            if t.scene() is self.scene:
                self.scene.removeItem(t)
        self.selected_item = None
        self.statusBar().showMessage(
            f"{n}個のアイテムを切り取ったで。貼り付けたい場所をクリックして「貼り付け」（Ctrl+V）を押してな"
        )

    def paste_items(self, from_toolbar=False):
        if not self._require_pdf():
            return
        if not from_toolbar and self._text_editing_now():
            return
        if not self.clipboard_items:
            self.statusBar().showMessage("貼り付ける内容がないで。先に「コピー」か「切り取り」をしてな")
            return
        if not self.page_entries:
            return
        # 貼り付けたらすぐドラッグ移動・サイズ変更できるよう、範囲選択モードは自動でオフにする
        if self.range_select_mode:
            self.set_range_select_mode(False)
        else:
            self.clear_pdf_selection()

        # 貼り付け先のページと基準位置を決める
        clicked_pos = self._last_click_scene_pos
        self._last_click_scene_pos = None
        if clicked_pos is not None:
            target_page = self.page_index_at_scene_pos(clicked_pos)
            self._sync_current_page_ui(target_page)
            bounds = self.page_rect(target_page)
            self._paste_count = 0
        else:
            target_page = self.current_page
            bounds = self.page_rect(target_page)
            self._paste_count += 1

        # コピー元のグループ左端・上端を基準にして、複数アイテムの相対配置を保つ
        min_x = min(d["pos"].x() for d in self.clipboard_items)
        min_y = min(d["pos"].y() for d in self.clipboard_items)
        vp_scene = self.view.mapToScene(self.view.viewport().rect()).boundingRect()
        visible_on_page = bounds.intersected(vp_scene)

        self.scene.clearSelection()
        pasted = []
        for data in self.clipboard_items:
            cloned = self._clone_item_data(data)
            item = self.create_item_from_data(cloned)
            self.scene.addItem(item)
            br = item.sceneBoundingRect()
            iw = br.width()
            ih = br.height()

            if clicked_pos is not None:
                # ユーザーが余白をクリックした位置をそのまま貼り付け基準にする
                rel_x = cloned["pos"].x() - min_x
                rel_y = cloned["pos"].y() - min_y
                x = clicked_pos.x() + rel_x
                y = clicked_pos.y() + rel_y
            else:
                # 位置未指定のときは、元座標＋少しずつずらす（画面外なら見えている範囲の中央へ）
                step = self._paste_count if self.clipboard_page == target_page else self._paste_count - 1
                offset = 20.0 * step
                base_scene = self.page_local_to_scene(target_page, cloned["pos"])
                x = base_scene.x() + offset
                y = base_scene.y() + offset
                trial = QRectF(x, y, iw, ih)
                if not visible_on_page.isEmpty() and not visible_on_page.intersects(trial):
                    rel_x = cloned["pos"].x() - min_x
                    rel_y = cloned["pos"].y() - min_y
                    x = visible_on_page.center().x() - iw / 2.0 + rel_x + offset
                    y = visible_on_page.center().y() - ih / 2.0 + rel_y + offset

            # ページの外にはみ出さないように収める
            max_x = max(bounds.left(), bounds.right() - iw)
            max_y = max(bounds.top(), bounds.bottom() - ih)
            x = max(bounds.left(), min(x, max_x))
            y = max(bounds.top(), min(y, max_y))
            item.setPos(x, y)
            pasted.append(item)

        for item in pasted:
            item.setSelected(True)
        if pasted:
            self.view.ensureVisible(pasted[0], 40, 40)
            self.view.setFocus()
        if len(pasted) == 1 and isinstance(pasted[0], ImageStampItem):
            self.statusBar().showMessage(
                f"画像を{target_page + 1}ページ目に貼り付けたで！ドラッグで移動、周りの青い四角でサイズ変更できるよ"
            )
        else:
            self.statusBar().showMessage(
                f"{len(pasted)}個のアイテムを{target_page + 1}ページ目に貼り付けたで"
            )

    # ---------- ページ並べ替え ----------
    def open_reorder_dialog(self):
        if not self._require_pdf():
            return
        if len(self.pdf_doc) <= 1:
            self.statusBar().showMessage("ページが1枚しかないから並べ替えはできへんで")
            return
        self.save_all_page_items()
        dialog = PageReorderDialog(self)
        if dialog.exec() == QDialog.Accepted:
            self.apply_page_order(dialog.get_order())
        else:
            self.statusBar().showMessage("ページの並べ替えをやめたで")

    def apply_page_order(self, new_order):
        """new_order[新しい位置] = 元のページ番号（0始まり）のリストどおりに並べ替える。"""
        if not self.pdf_doc:
            return False
        new_order = [int(i) for i in new_order]
        n = len(self.pdf_doc)
        if sorted(new_order) != list(range(n)):
            self.statusBar().showMessage("並べ替えの指定が正しくないで")
            return False
        if new_order == list(range(n)):
            self.statusBar().showMessage("ページの順番は変わってへんで")
            return False
        self.save_all_page_items()
        old_current = self.current_page
        self.pdf_doc.select(new_order)
        new_texts = {}
        for new_idx, old_idx in enumerate(new_order):
            if old_idx in self.page_texts:
                new_texts[new_idx] = self.page_texts[old_idx]
        self.page_texts = new_texts
        self.current_page = new_order.index(old_current) if old_current in new_order else 0
        self._paste_count = 0
        self.page_spin.blockSignals(True)
        self.page_spin.setMaximum(max(1, n))
        self.page_spin.setValue(self.current_page + 1)
        self.page_spin.blockSignals(False)
        self.update_page_total_label()
        self.render_all_pages(save_first=False, target_page=self.current_page)
        self._doc_sig_cache = None
        self.refresh_dirty_state()
        self.statusBar().showMessage(
            f"ページの順番を入れ替えたで（表示中のページは {self.current_page + 1} / {n} ページ目に移動したよ）"
        )
        return True

    # ---------- 保存 ----------
    def font_for_pdf(self, page, family, bold, text, cache):
        has_japanese = any(ord(ch) > 127 for ch in text)
        fontfile = find_font_file(family, bold)
        if has_japanese and (not fontfile or family in ("Arial", "Times New Roman", "Courier New", "Calibri", "Verdana")):
            fontfile = japanese_fallback_font(bold) or fontfile
        if fontfile and os.path.exists(fontfile):
            key = (fontfile, bold)
            if key not in cache:
                tag = f"F{len(cache)}"
                try:
                    page.insert_font(fontname=tag, fontfile=fontfile)
                    cache[key] = tag
                except Exception:
                    cache[key] = None
            if cache[key]:
                return {"fontname": cache[key], "fontfile": fontfile}
        if has_japanese:
            return {"fontname": "japan"}
        return {"fontname": "hebo" if bold else "helv"}

    @staticmethod
    def align_value(alignment):
        if alignment == Qt.AlignCenter:
            return fitz.TEXT_ALIGN_CENTER
        if alignment == Qt.AlignRight:
            return fitz.TEXT_ALIGN_RIGHT
        return fitz.TEXT_ALIGN_LEFT

    def write_items(self, out_doc):
        for page_idx, items_data in self.page_texts.items():
            if page_idx >= len(out_doc) or not items_data:
                continue
            page = out_doc[page_idx]
            cache = {}
            derot = page.derotation_matrix if page.rotation else None
            s = self.render_scale
            z_order = {"whiteout": 0, "shape": 1, "arrow": 1, "image": 2, "box": 3, "text": 3}
            items_data = sorted(items_data, key=lambda d: z_order.get(d.get("type"), 3))
            for data in items_data:
                x = data["pos"].x() / s
                y = data["pos"].y() / s
                if data.get("type") == "whiteout":
                    w = data.get("width", 0.0) / s
                    h = data.get("height", 0.0) / s
                    rect = fitz.Rect(x, y, x + w, y + h)
                    if derot is not None:
                        rect = rect * derot
                    rect.normalize()
                    page.draw_rect(rect, color=None, fill=(1, 1, 1))
                    continue
                if data.get("type") == "shape":
                    self.draw_shape(page, data, x, y, s, derot)
                    continue
                if data.get("type") == "arrow":
                    self.draw_arrow(page, data, x, y, s, derot)
                    continue
                if data.get("type") == "image":
                    w = data.get("width", MIN_IMAGE_WIDTH) / s
                    h = data.get("height", MIN_IMAGE_HEIGHT) / s
                    rect = fitz.Rect(x, y, x + w, y + h)
                    if derot is not None:
                        rect = rect * derot
                    rect.normalize()
                    page.insert_image(
                        rect,
                        stream=data["png_bytes"],
                        keep_proportion=bool(data.get("keep_aspect", False)),
                        rotate=page.rotation,
                    )
                    continue
                text = data["text"]
                color = data.get("color", QColor(0, 0, 0))
                rgb = (color.redF(), color.greenF(), color.blueF())
                font_args = self.font_for_pdf(
                    page, data.get("font_family", ""), data.get("bold", False), text, cache
                )
                if data.get("type") == "box":
                    w = data.get("width", 180) / s
                    h = data.get("height", 50) / s
                    fill = data["fill"] if "fill" in data else DEFAULT_FILL_COLOR
                    if fill is None or not isinstance(fill, QColor) or not fill.isValid() or fill.alpha() == 0:
                        fill_rgb = None
                    else:
                        fill_rgb = (fill.redF(), fill.greenF(), fill.blueF())
                    rect = fitz.Rect(x, y, x + w, y + h)
                    if derot is not None:
                        rect = rect * derot
                    rect.normalize()
                    bw = float(data.get("border_width", DEFAULT_BOX_BORDER_WIDTH) or DEFAULT_BOX_BORDER_WIDTH)
                    page.draw_rect(
                        rect,
                        color=self._rgb(data.get("border_color"), DEFAULT_BORDER_COLOR),
                        fill=fill_rgb,
                        width=bw,
                    )
                    fontsize = self.pdf_font_size(data.get("font_size") or 11)
                    pad_x = 8 / s
                    pad_y = 6 / s
                    self.draw_wrapped_text(
                        page, text, x + pad_x, y + pad_y, max(10, w - pad_x * 2),
                        fontsize, rgb, data.get("alignment", Qt.AlignLeft), font_args,
                        avail_h=max(0.0, h - pad_y * 2),
                        v_alignment=data.get("v_alignment", "top"),
                    )
                else:
                    fontsize = self.pdf_font_size(data.get("font_size") or 14)
                    alignment = data.get("alignment", Qt.AlignLeft)
                    self.draw_wrapped_text(
                        page, text, x, y, 300 / s,
                        fontsize, rgb, alignment, font_args,
                    )

    @staticmethod
    def _rgb(color, default):
        if color is None or not isinstance(color, QColor) or not color.isValid():
            color = default
        return (color.redF(), color.greenF(), color.blueF())

    @staticmethod
    def _fill_rgb(fill):
        if fill is None or not isinstance(fill, QColor) or not fill.isValid() or fill.alpha() == 0:
            return None
        return (fill.redF(), fill.greenF(), fill.blueF())

    def draw_shape(self, page, data, x, y, s, derot):
        w = data.get("width", DEFAULT_SHAPE_WIDTH) / s
        h = data.get("height", DEFAULT_SHAPE_HEIGHT) / s
        rect = fitz.Rect(x, y, x + w, y + h)
        if derot is not None:
            rect = rect * derot
        rect.normalize()
        border_rgb = self._rgb(data.get("border_color"), DEFAULT_BORDER_COLOR)
        fill_rgb = self._fill_rgb(data["fill"] if "fill" in data else DEFAULT_FILL_COLOR)
        lw = float(data.get("line_width", DEFAULT_SHAPE_LINE_WIDTH) or DEFAULT_SHAPE_LINE_WIDTH)
        if data.get("shape_type") == "ellipse":
            page.draw_oval(rect, color=border_rgb, fill=fill_rgb, width=lw)
        else:
            page.draw_rect(rect, color=border_rgb, fill=fill_rgb, width=lw)

    def draw_arrow(self, page, data, x, y, s, derot):
        """矢印をPDFにベクターで描く（線＋塗りつぶしの矢じり）。x, y はページ表示座標（pt）。"""
        p1 = data.get("p1", QPointF(0, 0))
        p2 = data.get("p2", QPointF(DEFAULT_ARROW_LENGTH, 0))
        ax, ay = x + p1.x() / s, y + p1.y() / s
        bx, by = x + p2.x() / s, y + p2.y() / s
        thick = float(data.get("thickness", DEFAULT_ARROW_THICKNESS) or DEFAULT_ARROW_THICKNESS)
        lw = thick * s  # 画面上の線幅（シーン座標）に合わせて矢じりの大きさを決める
        dx, dy = (p2.x() - p1.x()), (p2.y() - p1.y())
        length_scene = math.hypot(dx, dy)
        if length_scene < 1e-6:
            return
        ux, uy = dx / length_scene, dy / length_scene
        head_len = min(max(10.0, lw * 4.0), length_scene)
        head_w = max(8.0, lw * 3.2)
        base_x = p2.x() - ux * head_len
        base_y = p2.y() - uy * head_len
        px, py = -uy, ux
        left = (base_x + px * head_w / 2, base_y + py * head_w / 2)
        right = (base_x - px * head_w / 2, base_y - py * head_w / 2)

        def conv(sx, sy):
            pt = fitz.Point(x + sx / s, y + sy / s)
            if derot is not None:
                pt = pt * derot
            return pt

        rgb = self._rgb(data.get("color"), DEFAULT_ARROW_COLOR)
        start = conv(p1.x(), p1.y())
        base = conv(base_x, base_y)
        tip = conv(p2.x(), p2.y())
        lpt = conv(*left)
        rpt = conv(*right)
        shape = page.new_shape()
        shape.draw_line(start, base)
        shape.finish(color=rgb, width=thick, lineCap=1, closePath=False)
        shape.draw_polyline([tip, lpt, rpt, tip])
        shape.finish(color=rgb, fill=rgb, width=0.3, closePath=True)
        shape.commit()

    def pdf_font_size(self, point_size):
        screen = QApplication.primaryScreen()
        dpi = screen.logicalDotsPerInchY() if screen else 96.0
        if dpi <= 0:
            dpi = 96.0
        return max(4.0, point_size * (dpi / 72.0) / self.render_scale)

    def draw_wrapped_text(self, page, text, x, y, width, fontsize, rgb, alignment, font_args,
                          avail_h=None, v_alignment="top"):
        fontfile = font_args.get("fontfile")
        try:
            font = fitz.Font(fontfile=fontfile) if fontfile else fitz.Font("japan" if any(ord(c) > 127 for c in text) else "helv")
        except Exception:
            font = fitz.Font("japan" if any(ord(c) > 127 for c in text) else "helv")

        lines = []
        for paragraph in text.split("\n"):
            current = ""
            for ch in paragraph:
                trial = current + ch
                if current and font.text_length(trial, fontsize=fontsize) > width:
                    lines.append(current)
                    current = ch
                else:
                    current = trial
            lines.append(current)

        line_height = fontsize * 1.35
        total_text_h = (len(lines) - 1) * line_height + fontsize * 1.15 if lines else 0.0
        y_offset = 0.0
        if avail_h is not None and avail_h > total_text_h:
            if v_alignment == "center":
                y_offset = (avail_h - total_text_h) / 2.0
            elif v_alignment == "bottom":
                y_offset = avail_h - total_text_h
        baseline = y + y_offset + fontsize * 1.0
        rotation = page.rotation
        for line in lines:
            if line:
                line_w = font.text_length(line, fontsize=fontsize)
                lx = x
                if alignment == Qt.AlignCenter:
                    lx = x + max(0, (width - line_w) / 2)
                elif alignment == Qt.AlignRight:
                    lx = x + max(0, width - line_w)
                point = fitz.Point(lx, baseline)
                if rotation:
                    point = point * page.derotation_matrix
                page.insert_text(
                    point, line, fontsize=fontsize, color=rgb,
                    rotate=rotation, **font_args
                )
            baseline += line_height

    def build_edited_pdf_doc(self):
        """現在の編集内容をすべて反映したメモリ上の fitz.Document を返す（保存・印刷・結合で共用）。"""
        self.save_all_page_items()
        out_doc = fitz.open()
        out_doc.insert_pdf(self.pdf_doc)
        self.write_items(out_doc)
        return out_doc

    def print_pdf(self, printer=None, show_dialog=True):
        """編集内容を反映したPDFをプリンターへ300DPIで高精細印刷する（Ctrl+P）。"""
        if not self._require_pdf():
            return False
        if QPrinter is None or QPrintDialog is None:
            QMessageBox.critical(self, "エラー", "この環境では印刷機能（QtPrintSupport）が利用できへんで。")
            return False
        if printer is None:
            printer = QPrinter(QPrinter.HighResolution)
            printer.setResolution(300)
            if self.source_path:
                printer.setDocName(os.path.basename(self.source_path))
        if show_dialog:
            dlg = QPrintDialog(printer, self)
            dlg.setWindowTitle("PDFを印刷")
            dlg.setMinMax(1, len(self.pdf_doc))
            dlg.setFromTo(1, len(self.pdf_doc))
            if dlg.exec() != QDialog.Accepted:
                return False
        out_doc = None
        painter = QPainter()
        try:
            out_doc = self.build_edited_pdf_doc()
            total = len(out_doc)
            if printer.printRange() == QPrinter.PageRange:
                start_p = max(1, printer.fromPage() or 1)
                end_p = min(total, printer.toPage() or total)
            else:
                start_p, end_p = 1, total
            if start_p > end_p:
                start_p, end_p = 1, total

            first_page = out_doc[start_p - 1]
            orient = QPageLayout.Landscape if first_page.rect.width > first_page.rect.height else QPageLayout.Portrait
            printer.setPageOrientation(orient)

            if not painter.begin(printer):
                QMessageBox.critical(self, "エラー", "プリンターへの出力を開始できへんかったよ。")
                return False

            dpi = max(150, min(600, printer.resolution() or 300))
            zoom = dpi / 72.0
            for idx in range(start_p - 1, end_p):
                page = out_doc[idx]
                if idx > start_p - 1:
                    orient = QPageLayout.Landscape if page.rect.width > page.rect.height else QPageLayout.Portrait
                    printer.setPageOrientation(orient)
                    printer.newPage()
                pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
                img = QImage(pix.samples, pix.width, pix.height, pix.stride, QImage.Format_RGB888).copy()
                vp = painter.viewport()
                scale = min(vp.width() / max(img.width(), 1), vp.height() / max(img.height(), 1))
                draw_w = img.width() * scale
                draw_h = img.height() * scale
                dx = (vp.width() - draw_w) / 2.0
                dy = (vp.height() - draw_h) / 2.0
                painter.setRenderHint(QPainter.SmoothPixmapTransform, True)
                painter.drawImage(QRectF(dx, dy, draw_w, draw_h), img)
            painter.end()
            self.statusBar().showMessage(f"印刷データを送信したで！（{start_p}〜{end_p}ページ）")
            return True
        except Exception as e:
            if painter.isActive():
                painter.end()
            QMessageBox.critical(self, "エラー", f"印刷中にエラーが起きたよ。\n{e}")
            return False
        finally:
            if out_doc is not None:
                out_doc.close()

    # ---------- 未保存（dirty）管理 ----------
    def _document_signature(self):
        """ページ構成（枚数・回転・中身）の指紋。回転・削除・並べ替え・結合を検知するため。"""
        if self._doc_sig_cache is not None:
            return self._doc_sig_cache
        if not self._doc_is_open():
            return None
        h = hashlib.sha1()
        try:
            h.update(f"n={len(self.pdf_doc)};".encode())
            for i in range(len(self.pdf_doc)):
                page = self.pdf_doc[i]
                r = page.rect
                h.update(f"{i}:{page.rotation}:{r.width:.2f}x{r.height:.2f}:".encode())
                for xref in page.get_contents():
                    try:
                        h.update(self.pdf_doc.xref_stream_raw(xref) or b"")
                    except Exception:
                        h.update(str(xref).encode())
                h.update(b";")
        except Exception:
            return None
        self._doc_sig_cache = h.hexdigest()
        return self._doc_sig_cache

    @staticmethod
    def _norm_sig_value(v):
        if isinstance(v, QPointF):
            return (round(v.x(), 1), round(v.y(), 1))
        if isinstance(v, QColor):
            return v.name(QColor.HexArgb) if v.isValid() else None
        if isinstance(v, (bytes, bytearray)):
            return hashlib.sha1(bytes(v)).hexdigest()
        if isinstance(v, dict):
            return {str(k): PDFTextAdder._norm_sig_value(x) for k, x in sorted(v.items(), key=lambda kv: str(kv[0]))}
        if isinstance(v, (list, tuple)):
            return [PDFTextAdder._norm_sig_value(x) for x in v]
        if isinstance(v, float):
            return round(v, 1)
        if isinstance(v, (int, str, bool)) or v is None:
            return v
        try:
            return int(v)
        except Exception:
            return str(v)

    def _items_signature(self):
        per_page = self.collect_all_pages_items()
        out = []
        for p in sorted(per_page):
            items = [self._norm_sig_value(d) for d in per_page[p]]
            items = sorted(items, key=lambda d: json.dumps(d, sort_keys=True, ensure_ascii=False, default=str))
            out.append([p, items])
        return json.dumps(out, sort_keys=True, ensure_ascii=False, default=str)

    def _current_signature(self):
        return (self._document_signature(), self._items_signature())

    def set_dirty(self, dirty: bool):
        self.is_dirty = bool(dirty) and self._doc_is_open()
        self.update_window_title()

    def mark_clean(self):
        self._doc_sig_cache = None
        self._clean_signature = self._current_signature() if self.pdf_doc else None
        self.set_dirty(False)

    def _doc_is_open(self):
        """PDFが開かれていて、まだ閉じられていないか（閉じた文書の len() は例外になるので注意）。"""
        doc = self.pdf_doc
        return doc is not None and not getattr(doc, "is_closed", False)

    def refresh_dirty_state(self):
        """いまの編集状態を最後に保存（または開いた）状態と比べて、未保存マーク * を更新する。"""
        self._dirty_check_pending = False
        if not self._doc_is_open() or self._clean_signature is None:
            return
        if self._loading:
            self.schedule_dirty_check()
            return
        try:
            dirty = self._current_signature() != self._clean_signature
        except Exception:
            dirty = True
        self.set_dirty(dirty)

    def schedule_dirty_check(self):
        if self._dirty_check_pending or not self._doc_is_open():
            return
        self._dirty_check_pending = True
        QTimer.singleShot(0, self.refresh_dirty_state)

    def _on_scene_changed_for_dirty(self, _regions=None):
        if self._loading or not self._doc_is_open():
            return
        self.schedule_dirty_check()

    def update_window_title(self):
        base = "PDFテキスト追加＆編集ツール"
        if not self._doc_is_open():
            self.setWindowTitle(base)
            return
        name = os.path.basename(self.source_path) if self.source_path else "無題.pdf"
        star = " *" if self.is_dirty else ""
        self.setWindowTitle(f"{name}{star} - {base}")

    def _confirm_unsaved_changes(self, action_label="閉じる"):
        """未保存の変更があれば確認ダイアログを出す。続行してよければ True。"""
        if self.pdf_doc is None:
            return True
        self.refresh_dirty_state()
        if not self.is_dirty:
            return True
        box = QMessageBox(self)
        box.setIcon(QMessageBox.Question)
        box.setWindowTitle("未保存の変更があります")
        name = os.path.basename(self.source_path) if self.source_path else "このPDF"
        box.setText(f"未保存の変更があります。保存しますか？")
        box.setInformativeText(f"「{name}」の編集内容がまだ保存されていません。")
        btn_save = box.addButton("保存する", QMessageBox.AcceptRole)
        btn_discard = box.addButton("保存しない", QMessageBox.DestructiveRole)
        btn_cancel = box.addButton("キャンセル", QMessageBox.RejectRole)
        box.setDefaultButton(btn_save)
        box.setEscapeButton(btn_cancel)
        box.exec()
        clicked = box.clickedButton()
        if clicked is btn_save:
            return bool(self.save_overwrite())
        if clicked is btn_discard:
            return True
        return False

    # ---------- 保存 ----------
    @staticmethod
    def _norm_path(p):
        if not p:
            return None
        try:
            return os.path.normcase(os.path.abspath(p))
        except Exception:
            return None

    def _open_doc_paths(self):
        """いま開いているPDFのファイルパス候補（正規化済み）。"""
        paths = set()
        for p in (self.source_path, getattr(self.pdf_doc, "name", None) if self.pdf_doc is not None else None):
            n = self._norm_path(p)
            if n:
                paths.add(n)
        return paths

    def _reopen_saved_pdf(self, path):
        """保存したPDFを開き直して編集状態をリセットする（焼き込み済みアイテムの二重化・Undo復活を防ぐ）。"""
        old_doc = self.pdf_doc
        new_doc = fitz.open(path)
        self.pdf_doc = new_doc
        if old_doc is not None and old_doc is not new_doc:
            try:
                old_doc.close()
            except Exception:
                pass
        self.source_path = os.path.abspath(path)
        self.page_texts.clear()
        self._undo_stack.clear()
        self._redo_stack.clear()
        self.update_undo_redo_buttons()
        target = max(0, min(len(self.pdf_doc) - 1, self.current_page)) if len(self.pdf_doc) else 0
        self.page_spin.blockSignals(True)
        self.page_spin.setMaximum(max(1, len(self.pdf_doc)))
        self.page_spin.setValue(target + 1)
        self.page_spin.blockSignals(False)
        self.update_page_total_label()
        self.render_all_pages(save_first=False, target_page=target)

    def _write_edited_pdf_safely(self, path):
        """編集結果を一時ファイルへ書き出してから置き換える安全な保存。成功で True。"""
        path = os.path.abspath(path)
        tmp_path = None
        out_doc = None
        # 保存先が「いま開いているPDFファイル」と同じなら、置き換え前に閉じてロックを外す必要がある
        same_as_open = self.pdf_doc is not None and self._norm_path(path) in self._open_doc_paths()
        closed_open_doc = False
        reopen_source = None
        if self.pdf_doc is not None:
            reopen_source = getattr(self.pdf_doc, "name", None) or self.source_path
        try:
            out_doc = self.build_edited_pdf_doc()
            folder = os.path.dirname(path)
            fd, tmp_path = tempfile.mkstemp(suffix=".pdf", dir=folder)
            os.close(fd)
            out_doc.save(tmp_path, garbage=4, deflate=True)
            out_doc.close()
            out_doc = None
            # 書き出した一時ファイルが正しいPDFか確認してから置き換える
            check = fitz.open(tmp_path)
            if len(check) == 0:
                check.close()
                raise RuntimeError("保存データの確認に失敗しました")
            check.close()

            if same_as_open and self.pdf_doc is not None:
                self.pdf_doc.close()
                self.pdf_doc = None
                closed_open_doc = True
            os.replace(tmp_path, path)
            tmp_path = None

            if same_as_open:
                self.pdf_doc = fitz.open(path)
                self.page_texts.clear()
                # 保存で焼き込まれたアイテムが Ctrl+Z で復活して二重にならないよう履歴も消す
                self._undo_stack.clear()
                self._redo_stack.clear()
                self.update_undo_redo_buttons()
                self.render_all_pages(save_first=False, target_page=self.current_page)
            return True
        except Exception as e:
            if closed_open_doc and self.pdf_doc is None:
                try:
                    self.pdf_doc = fitz.open(reopen_source or self.source_path)
                except Exception:
                    pass
            QMessageBox.critical(self, "エラー", f"保存できへんかったよ。\n{e}")
            return False
        finally:
            if out_doc is not None:
                try:
                    out_doc.close()
                except Exception:
                    pass
            if tmp_path and os.path.exists(tmp_path):
                try:
                    os.remove(tmp_path)
                except Exception:
                    pass

    def save_overwrite(self):
        """上書き保存（Ctrl+S）。ダイアログなしで現在のPDFへ保存する。保存できたら True。"""
        if not self._require_pdf():
            return False
        if not self.source_path:
            return bool(self.save_pdf())
        self.save_all_page_items()
        if not os.path.isdir(os.path.dirname(os.path.abspath(self.source_path))):
            return bool(self.save_pdf())
        ok = self._write_edited_pdf_safely(self.source_path)
        if ok:
            self.mark_clean()
            self.statusBar().showMessage(f"上書き保存したで！ {os.path.basename(self.source_path)}")
        return ok

    def save_pdf(self):
        """名前を付けて保存（Ctrl+Shift+S）。保存できたら True。"""
        if not self._require_pdf():
            return False
        self.save_all_page_items()
        default_name = ""
        if self.source_path:
            base, ext = os.path.splitext(self.source_path)
            default_name = base + "_編集済み.pdf"
        path, _ = QFileDialog.getSaveFileName(self, "名前を付けて保存", default_name, "PDF (*.pdf)")
        if not path:
            return False
        if not path.lower().endswith(".pdf"):
            path += ".pdf"
        ok = self._write_edited_pdf_safely(path)
        if not ok:
            return False
        new_path = os.path.abspath(path)
        opened_name = self._norm_path(getattr(self.pdf_doc, "name", None)) if self.pdf_doc is not None else None
        if self.pdf_doc is None or opened_name != self._norm_path(new_path):
            # 別のファイルに保存した場合：保存した新しいファイルを開き直し、元のPDFのロックを外す
            # （上書き保存と同じ状態にそろえる）
            try:
                self._reopen_saved_pdf(new_path)
            except Exception as e:
                self.source_path = new_path
                QMessageBox.warning(self, "注意", f"保存はできたけど、保存したファイルを開き直せへんかったよ。\n{e}")
        else:
            self.source_path = new_path
            self.page_texts.clear()
            self._undo_stack.clear()
            self._redo_stack.clear()
            self.update_undo_redo_buttons()
        self.mark_clean()
        self.update_window_title()
        QMessageBox.information(self, "完了", f"保存したで！\n{path}")
        self.statusBar().showMessage(f"保存完了: {os.path.basename(path)}")
        return True

    def dragEnterEvent(self, event):
        mime = event.mimeData()
        if mime.hasFormat(WINDOW_PAGE_DRAG_MIME):
            info = decode_window_page_drag_payload(mime, load_pdf=False)
            if info is not None and not self.is_own_window_drag(info):
                event.setDropAction(Qt.CopyAction)
                event.accept()
            else:
                event.ignore()
            return
        if mime.hasUrls():
            for url in mime.urls():
                if url.isLocalFile() and url.toLocalFile().lower().endswith(".pdf"):
                    event.acceptProposedAction()
                    return
        super().dragEnterEvent(event)

    def dropEvent(self, event):
        mime = event.mimeData()
        if mime.hasFormat(WINDOW_PAGE_DRAG_MIME):
            info = decode_window_page_drag_payload(mime, load_pdf=False)
            if info is not None and not self.is_own_window_drag(info):
                full = decode_window_page_drag_payload(mime, load_pdf=True)
                event.setDropAction(Qt.CopyAction)
                event.accept()
                if full is not None:
                    QTimer.singleShot(0, lambda i=full: self.receive_window_pages(i, None))
                return
            event.ignore()
            return
        if mime.hasUrls():
            for url in mime.urls():
                if url.isLocalFile() and url.toLocalFile().lower().endswith(".pdf"):
                    dropped_path = url.toLocalFile()
                    if self.pdf_doc is not None:
                        box = QMessageBox(self)
                        box.setWindowTitle("PDFファイルがドロップされました")
                        box.setText(
                            f"すでにPDFが開かれています。\n"
                            f"ドロップした「{os.path.basename(dropped_path)}」をどうする？"
                        )
                        btn_merge = box.addButton("結合画面で開く（PDF 2）", QMessageBox.AcceptRole)
                        btn_open = box.addButton("新しく開く（今のPDFを閉じる）", QMessageBox.ActionRole)
                        box.addButton("キャンセル", QMessageBox.RejectRole)
                        box.exec()
                        if box.clickedButton() is btn_merge:
                            self.merge_pdf(initial_right_pdf=dropped_path)
                        elif box.clickedButton() is btn_open:
                            self.load_pdf_file(dropped_path)
                    else:
                        self.load_pdf_file(dropped_path)
                    event.acceptProposedAction()
                    return
        super().dropEvent(event)

    def open_startup_pdf(self, path):
        """起動時に引数で渡されたPDFを安全に開く。"""
        if not path:
            return
        if not os.path.isfile(path):
            QMessageBox.warning(
                self,
                "ファイルが見つかりません",
                f"指定されたPDFファイルが見つからへんかったよ。\n{path}",
            )
            return
        self.load_pdf_file(path)

    def closeEvent(self, event):
        if not self._confirm_unsaved_changes("閉じる"):
            event.ignore()
            return
        if getattr(self, "_event_filter_installed", False):
            app_inst = QApplication.instance()
            if app_inst is not None:
                try:
                    app_inst.removeEventFilter(self)
                except RuntimeError:
                    pass
            self._event_filter_installed = False
        try:
            self.scene.selectionChanged.disconnect(self.on_selection_changed)
        except (RuntimeError, TypeError):
            pass
        try:
            self.scene.changed.disconnect(self._on_scene_changed_for_dirty)
        except (RuntimeError, TypeError):
            pass
        if self.pdf_doc is not None:
            try:
                self.pdf_doc.close()
            except Exception:
                pass
            self.pdf_doc = None
        self._clean_signature = None
        self.update_undo_redo_buttons()
        super().closeEvent(event)
        if event.isAccepted():
            try:
                PDFTextAdder._open_windows.remove(self)
            except ValueError:
                pass
            self._second_windows = []


if __name__ == "__main__":
    if platform.system() == "Windows":
        try:
            import ctypes
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("PDFTextAdder.PDFEditor.1")
        except Exception:
            pass
    app = QApplication(sys.argv)
    _app_icon = load_app_icon()
    if not _app_icon.isNull():
        app.setWindowIcon(_app_icon)
    _startup_pdf = extract_startup_pdf_arg(sys.argv)
    window = PDFTextAdder(initial_pdf=_startup_pdf)
    window.show()
    if _startup_pdf:
        QTimer.singleShot(0, lambda p=_startup_pdf: window.open_startup_pdf(p))
    sys.exit(app.exec())
