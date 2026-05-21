import atexit
import csv
import json
import os
import re
import sys
import traceback
from dataclasses import dataclass
from datetime import datetime
from functools import lru_cache
from pathlib import Path
from typing import Dict, List, Optional


STARTUP_LOG_PATH = Path(os.getenv("LOCALAPPDATA") or Path.home()) / "MailPrintTool" / "startup_debug.log"


def _append_startup_log(message: str) -> None:
    try:
        timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S.%f")
        STARTUP_LOG_PATH.parent.mkdir(parents=True, exist_ok=True)
        with STARTUP_LOG_PATH.open("a", encoding="utf-8") as handle:
            handle.write(f"[{timestamp}] {message}\n")
    except Exception:
        pass


def _install_startup_exception_logging() -> None:
    def _log_exception(exc_type, exc_value, exc_traceback) -> None:
        _append_startup_log("unhandled exception")
        formatted = "".join(traceback.format_exception(exc_type, exc_value, exc_traceback)).rstrip()
        if formatted:
            _append_startup_log(formatted)
        sys.__excepthook__(exc_type, exc_value, exc_traceback)

    sys.excepthook = _log_exception


_install_startup_exception_logging()
_append_startup_log(f"bootstrap: pid={os.getpid()} executable={sys.executable}")


def _resolve_path(path: Path) -> Path:
    try:
        return path.resolve()
    except OSError:
        return path


def _prefer_project_venv() -> None:
    project_root = Path(__file__).resolve().parent
    venv_python = project_root / ".venv" / "Scripts" / "python.exe"
    _append_startup_log(f"prefer_venv: project_root={project_root}")
    if not venv_python.exists():
        _append_startup_log("prefer_venv: project venv missing")
        return
    current_python = _resolve_path(Path(sys.executable))
    resolved_venv_python = _resolve_path(venv_python)
    if current_python == resolved_venv_python:
        _append_startup_log("prefer_venv: already running in project venv")
        return
    _append_startup_log(f"prefer_venv: re-exec into {resolved_venv_python}")
    os.execv(str(venv_python), [str(venv_python), str(Path(__file__).resolve()), *sys.argv[1:]])


_prefer_project_venv()
_append_startup_log("prefer_venv: bootstrap complete")


from openpyxl import load_workbook
import qrcode

from PySide6.QtCore import Qt, QSizeF, QMarginsF, QRectF
from PySide6.QtGui import QColor, QFont, QFontDatabase, QFontMetricsF, QPainter, QPageLayout, QPageSize
from PySide6.QtPrintSupport import QPrinter, QPrintDialog
from PySide6.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QDialog,
    QDoubleSpinBox,
    QFileDialog,
    QFontComboBox,
    QGridLayout,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMessageBox,
    QMenu,
    QPushButton,
    QScrollArea,
    QSpinBox,
    QSizePolicy,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
    QComboBox,
    QCheckBox,
    QTabWidget,
    QSplitter,
)


@dataclass
class Recipient:
    postal_code: str
    address: str
    name: str


@dataclass
class PaperPreset:
    name: str
    width_mm: float
    height_mm: float


@dataclass
class DropParseError:
    line_no: int
    line_text: str
    reason: str


PRESETS = [
    PaperPreset("長3封筒 (120 x 235mm)", 120.0, 235.0),
    PaperPreset("角2封筒 / A4封筒 (240 x 332mm)", 240.0, 332.0),
    PaperPreset("はがき (100 x 148mm)", 100.0, 148.0),
    PaperPreset("洋形2号 (114 x 162mm)", 114.0, 162.0),
    PaperPreset("カスタムサイズ", 120.0, 235.0),
]


POSTAL_RE = re.compile(r"^\d{3}[-\u2212\u30fc\uff0d]?\d{4}$")
POINT_TO_MM = 25.4 / 72.0
GLOBAL_TEXT_OFFSET_X_MM = 20.0 * POINT_TO_MM
GLOBAL_TEXT_OFFSET_Y_MM = -20.0 * POINT_TO_MM
DEFAULT_ADDRESS_FONT_PT = 12
ADDRESS_LINE_GAP_REDUCTION_PT = 5.0
ADDRESS_SPACE_BREAK_LIMIT = 25
NAME_HONORIFICS = ("様", "さま", "御中")


@dataclass(frozen=True)
class AddressLayout:
    lines: List[str]
    font_size: float
    line_gap_mm: float


@dataclass(frozen=True)
class Chou3StoreMarkerOption:
    key: str
    label: str
    x_mm: float
    y_mm_values: tuple[float, ...]
    point_size: float


@dataclass(frozen=True)
class EnvelopeStampColorOption:
    key: str
    label: str
    rgb: tuple[int, int, int]


@dataclass(frozen=True)
class Chou3SenderGroup:
    x_mm: float
    title_y_mm: float
    body_y_mm: float
    title_lines: tuple[str, ...]
    body_lines: tuple[str, ...]
    title_point_size: float
    title_line_gap_mm: float
    body_point_size: float
    body_line_gap_mm: float
    title_weight: int = QFont.Bold


@dataclass(frozen=True)
class Chou3SenderListLayoutOptions:
    font_scale: float
    offset_x_mm: float
    offset_y_mm: float


@dataclass(frozen=True)
class Chou3BrandLayoutOptions:
    logo_font_family: str
    logo_font_size_pt: float
    logo_offset_x_mm: float
    logo_offset_y_mm: float
    underline_offset_x_mm: float
    underline_offset_y_mm: float
    qr_offset_x_mm: float
    qr_offset_y_mm: float
    official_hp_offset_x_mm: float
    official_hp_offset_y_mm: float


@dataclass(frozen=True)
class Chou3PostageStampLayoutOptions:
    font_size_pt: float
    offset_x_mm: float
    offset_y_mm: float


CHOU3_REFERENCE_WIDTH_MM = 235.0
CHOU3_REFERENCE_HEIGHT_MM = 120.0
CHOU3_STAMP_LEFT_MM = 197.0
CHOU3_STAMP_TOP_MM = 6.0
CHOU3_STAMP_SIZE_MM = 26.0
CHOU3_OFFICIAL_HP_URL = "https://p-base.co.jp/"
CHOU3_OFFICIAL_HP_QR_LEFT_MM = 18.0
CHOU3_OFFICIAL_HP_QR_TOP_MM = 87
CHOU3_OFFICIAL_HP_QR_SIZE_MM = 28.8
CHOU3_BRAND_BLOCK_OFFSET_Y_MM = -10.0
CHOU3_BRAND_LOGO_VERTICAL_SCALE = 1.3
CHOU3_OFFICIAL_HP_LABEL_LEFT_MM = 25.5
CHOU3_OFFICIAL_HP_LABEL_TOP_MM = 114.5
CHOU3_OFFICIAL_HP_LABEL_POINT_SIZE = 6.0
CHOU3_OFFICIAL_HP_OFFSET_Y_MM = CHOU3_BRAND_BLOCK_OFFSET_Y_MM + 3.0
PBASE_LOGO_DEFAULT_FONT_SIZE_PT = 17.2
CHOU3_POSTAGE_STAMP_DEFAULT_FONT_SIZE_PT = 11.0
# Keep the hand-drawn permit frame aligned with the established layout.
CHOU3_STAMP_VISIBLE_SIZE_MM = CHOU3_STAMP_SIZE_MM * (158.0 / 170.0)
CHOU3_STAMP_VISIBLE_INSET_MM = (CHOU3_STAMP_SIZE_MM - CHOU3_STAMP_VISIBLE_SIZE_MM) / 2.0
CHOU3_STAMP_DIVIDER_OFFSET_MM = CHOU3_STAMP_SIZE_MM * (48.5 / 170.0)
CHOU3_STAMP_TEXT = "料金後納\n郵便"
CHOU3_SENDER_LIST_SCALE = 1.2
CHOU3_SENDER_LIST_FONT_SCALE = 1.3
CHOU3_SENDER_LIST_OFFSET_X_MM = 0.0
CHOU3_SENDER_LIST_OFFSET_Y_MM = -5.0
CHOU3_ENVELOPE_STAMP_CLEARANCE_MM = 4.0
CHOU3_TFACE_BUILDING_LABEL = "P-BASE 豊田 T-FACE店"
CHOU3_TFACE_ADDRESS = "〒471-0026 愛知県豊田市若宮町1丁目57-1 T-FACE A館7階"
CHOU3_SHIMIZU_DAY_SERVICE_KEY = "shimizu_day_service"
CHOU3_SHIMIZU_VISITING_NURSING_KEY = "shimizu_visiting_nursing"
CHOU3_SHIMIZU_CARE_SUPPORT_KEY = "shimizu_care_support"
CHOU3_LAB_KEY = "lab"
PBASE_LOGO_FONT_FAMILY = "DIN Condensed"
PBASE_LOGO_FONT_FALLBACK_FAMILY = "Bahnschrift SemiCondensed"
PBASE_LOGO_FONT_RESOURCE_CANDIDATES = (
    ("assets", "fonts", "DIN Condensed.ttf"),
    ("assets", "fonts", "DINCondensed.ttf"),
    ("assets", "fonts", "DINCondensed-Regular.ttf"),
)
CHOU3_SENDER_TITLE_POINT_SIZE = 6.5
CHOU3_SENDER_TITLE_LINE_GAP_MM = 4.0
CHOU3_SENDER_BODY_POINT_SIZE = 4.15
CHOU3_SENDER_BODY_LINE_GAP_MM = 2.5
CHOU3_LEGACY_STORE_KEY_ALIASES = {
    "shimizu": (
        CHOU3_SHIMIZU_DAY_SERVICE_KEY,
        CHOU3_SHIMIZU_VISITING_NURSING_KEY,
        CHOU3_SHIMIZU_CARE_SUPPORT_KEY,
    ),
}
CHOU3_STORE_MARKER_OPTIONS = [
    Chou3StoreMarkerOption("kotobuki", "P-BASE 寿店", 62.0, (82.0,), 4.9),
    Chou3StoreMarkerOption(CHOU3_SHIMIZU_DAY_SERVICE_KEY, "P-BASE 清水店 デイサービス", 62.0, (98.75,), 4.8),
    Chou3StoreMarkerOption(CHOU3_SHIMIZU_VISITING_NURSING_KEY, "P-BASE 清水店 訪問看護", 62.0, (105.25,), 4.8),
    Chou3StoreMarkerOption(CHOU3_SHIMIZU_CARE_SUPPORT_KEY, "P-BASE 居宅介護支援", 62.0, (110.6,), 4.6),
    Chou3StoreMarkerOption("takahashi", "P-BASE 高橋店", 121.0, (85.4,), 4.8),
    Chou3StoreMarkerOption("travel", "トラベル with じぇぶと", 121.0, (105.15,), 4.8),
    Chou3StoreMarkerOption(CHOU3_LAB_KEY, "P-BASE LAB ATHLETE", 121.0, (110.6,), 4.6),
    Chou3StoreMarkerOption("kurashi", "P-BASE くらしデザインプラス", 176.8, (82.0,), 4.7),
    Chou3StoreMarkerOption("yottoiden", "ほっとほーむよっといでん", 177.8, (106.3,), 4.7),
]
ENVELOPE_STAMP_MAX_COUNT = 2
ENVELOPE_STAMP_DEFAULT_COLOR_KEY = "red"
ENVELOPE_STAMP_HEIGHT_RATIO = 0.30
ENVELOPE_STAMP_MIN_HEIGHT_MM = 11.0
ENVELOPE_STAMP_MAX_HEIGHT_MM = 15.0
ENVELOPE_STAMP_COLOR_OPTIONS = [
    EnvelopeStampColorOption("red", "赤", (187, 33, 49)),
    EnvelopeStampColorOption("black", "黒", (32, 32, 32)),
    EnvelopeStampColorOption("blue", "青", (30, 78, 168)),
]
ENVELOPE_STAMP_COLOR_MAP = {option.key: option for option in ENVELOPE_STAMP_COLOR_OPTIONS}


def get_resource_path(*parts: str) -> Path:
    base_path = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
    return base_path.joinpath(*parts)


@lru_cache(maxsize=1)
def get_pbase_logo_font_family() -> str:
    available_families = set(QFontDatabase().families())
    if PBASE_LOGO_FONT_FAMILY in available_families:
        return PBASE_LOGO_FONT_FAMILY

    for parts in PBASE_LOGO_FONT_RESOURCE_CANDIDATES:
        font_path = get_resource_path(*parts)
        if not font_path.exists():
            continue
        font_id = QFontDatabase.addApplicationFont(str(font_path))
        if font_id < 0:
            continue
        loaded_families = QFontDatabase.applicationFontFamilies(font_id)
        if loaded_families:
            return loaded_families[0]

    return PBASE_LOGO_FONT_FALLBACK_FAMILY


def default_chou3_sender_list_layout_options() -> Chou3SenderListLayoutOptions:
    return Chou3SenderListLayoutOptions(
        font_scale=CHOU3_SENDER_LIST_FONT_SCALE,
        offset_x_mm=CHOU3_SENDER_LIST_OFFSET_X_MM,
        offset_y_mm=CHOU3_SENDER_LIST_OFFSET_Y_MM,
    )


def default_chou3_brand_layout_options() -> Chou3BrandLayoutOptions:
    return Chou3BrandLayoutOptions(
        logo_font_family=get_pbase_logo_font_family(),
        logo_font_size_pt=PBASE_LOGO_DEFAULT_FONT_SIZE_PT,
        logo_offset_x_mm=4.0,
        logo_offset_y_mm=CHOU3_BRAND_BLOCK_OFFSET_Y_MM,
        underline_offset_x_mm=4.0,
        underline_offset_y_mm=CHOU3_BRAND_BLOCK_OFFSET_Y_MM,
        qr_offset_x_mm=0.0,
        qr_offset_y_mm=CHOU3_BRAND_BLOCK_OFFSET_Y_MM,
        official_hp_offset_x_mm=0.0,
        official_hp_offset_y_mm=CHOU3_OFFICIAL_HP_OFFSET_Y_MM,
    )


def default_chou3_postage_stamp_layout_options() -> Chou3PostageStampLayoutOptions:
    return Chou3PostageStampLayoutOptions(
        font_size_pt=CHOU3_POSTAGE_STAMP_DEFAULT_FONT_SIZE_PT,
        offset_x_mm=0.0,
        offset_y_mm=0.0,
    )


def normalize_postal(text: str) -> str:
    value = (text or "").strip()
    digits = "".join(ch for ch in value if ch.isdigit())
    if len(digits) == 7:
        return f"{digits[:3]}-{digits[3:]}"
    return value


def get_text_anchor_mm(preset_name: str, offset_x: float, offset_y: float) -> tuple[float, float, float, float]:
    x_offset = GLOBAL_TEXT_OFFSET_X_MM + offset_x
    y_offset = GLOBAL_TEXT_OFFSET_Y_MM + offset_y
    if "長3" in preset_name:
        return 54.0 + x_offset, 31.0 + y_offset, 42.0 + y_offset, 58.0 + y_offset
    if "はがき" in preset_name:
        return 16.0 + x_offset, 22.0 + y_offset, 38.0 + y_offset, 70.0 + y_offset
    if "角2" in preset_name or "A4" in preset_name:
        return 25.0 + x_offset, 30.0 + y_offset, 52.0 + y_offset, 110.0 + y_offset
    if "洋形" in preset_name:
        return 16.0 + x_offset, 22.0 + y_offset, 40.0 + y_offset, 70.0 + y_offset
    return 20.0 + x_offset, 25.0 + y_offset, 45.0 + y_offset, 90.0 + y_offset


def get_text_positions_mm(
    preset_name: str,
    offset_x: float,
    offset_y: float,
    postal_offset_x: float = 0.0,
    postal_offset_y: float = 0.0,
    address_offset_x: float = 0.0,
    address_offset_y: float = 0.0,
    name_offset_x: float = 0.0,
    name_offset_y: float = 0.0,
) -> tuple[tuple[float, float], tuple[float, float], tuple[float, float]]:
    x_base, y_postal, y_address, y_name = get_text_anchor_mm(preset_name, offset_x, offset_y)
    return (
        (x_base + postal_offset_x, y_postal + postal_offset_y),
        (x_base + address_offset_x, y_address + address_offset_y),
        (x_base + name_offset_x, y_name + name_offset_y),
    )


def get_display_paper_size_mm(
    preset_name: str,
    paper_width_mm: float,
    paper_height_mm: float,
) -> tuple[float, float]:
    # Keep the established landscape coordinate system for Chou-3 only.
    if "長3" in preset_name and paper_height_mm > paper_width_mm:
        return paper_height_mm, paper_width_mm
    return paper_width_mm, paper_height_mm


def supports_envelope_stamps(preset_name: str) -> bool:
    return "はがき" not in preset_name


def sanitize_envelope_stamp_texts(texts: List[str]) -> List[str]:
    return [text.strip() for text in texts if (text or "").strip()][:ENVELOPE_STAMP_MAX_COUNT]


def normalize_envelope_stamp_color_key(color_key: str) -> str:
    return color_key if color_key in ENVELOPE_STAMP_COLOR_MAP else ENVELOPE_STAMP_DEFAULT_COLOR_KEY


def get_envelope_stamp_color(color_key: str) -> QColor:
    option = ENVELOPE_STAMP_COLOR_MAP[normalize_envelope_stamp_color_key(color_key)]
    return QColor(*option.rgb)


def get_address_lines(address: str) -> List[str]:
    lines = [line.strip() for line in (address or "").splitlines() if line.strip()]
    return lines or [""]


def normalize_address_for_single_line(address: str) -> str:
    return " ".join(get_address_lines(address)).strip()


def split_address_for_display(address: str) -> List[str]:
    text = normalize_address_for_single_line(address)
    if not text:
        return [""]

    break_positions = [
        match.start()
        for match in re.finditer(r"[\s\u3000]+", text)
        if 0 < match.start() < ADDRESS_SPACE_BREAK_LIMIT
    ]
    if not break_positions:
        return [text]

    split_at = break_positions[-1]
    first_line = text[:split_at].rstrip()
    second_line = text[split_at:].lstrip()
    if not first_line or not second_line:
        return [text]
    return [first_line, second_line]


def build_font(
    font_family: str,
    point_size: float,
    weight: int = QFont.Normal,
    font_px_per_mm: Optional[float] = None,
) -> QFont:
    font = QFont(font_family)
    if font_px_per_mm is not None and font_px_per_mm > 0:
        font.setPixelSize(max(1, int(round(point_size * POINT_TO_MM * font_px_per_mm))))
    else:
        font.setPointSizeF(point_size)
    font.setWeight(weight)
    return font


def draw_chou3_reference_lines(
    painter: QPainter,
    origin_x: float,
    origin_y: float,
    scale: float,
    x_mm: float,
    y_mm: float,
    lines: List[str],
    point_size: float,
    line_gap_mm: float,
    weight: int = QFont.Normal,
    color: Optional[QColor] = None,
    font_px_per_mm: Optional[float] = None,
) -> None:
    if not lines:
        return

    ink = color or QColor(79, 67, 57, 155)
    painter.save()
    painter.setPen(ink)
    painter.setFont(build_font("Yu Gothic UI", point_size, weight, font_px_per_mm))
    for i, line in enumerate(lines):
        painter.drawText(
            origin_x + x_mm * scale,
            origin_y + (y_mm + (line_gap_mm * i)) * scale,
            line,
        )
    painter.restore()


def get_chou3_marker_line(text: str, store_key: str, filled_store_keys: set[str]) -> str:
    return f"{'■' if store_key in filled_store_keys else '□'}{text}"


@lru_cache(maxsize=4)
def build_qr_matrix(data: str) -> tuple[tuple[bool, ...], ...]:
    qr = qrcode.QRCode(
        version=None,
        error_correction=qrcode.constants.ERROR_CORRECT_M,
        box_size=1,
        border=1,
    )
    qr.add_data(data)
    qr.make(fit=True)
    return tuple(tuple(row) for row in qr.get_matrix())


def draw_qr_code(
    painter: QPainter,
    left: float,
    top: float,
    size: float,
    data: str,
    dark_color: QColor,
) -> None:
    matrix = build_qr_matrix(data)
    if not matrix:
        return

    module_count = len(matrix)
    module_size = size / module_count
    painter.save()
    painter.setRenderHint(QPainter.Antialiasing, False)
    painter.setPen(Qt.NoPen)
    painter.fillRect(QRectF(left, top, size, size), QColor(255, 255, 255))
    for row_index, row in enumerate(matrix):
        module_top = top + (row_index * module_size)
        for column_index, enabled in enumerate(row):
            if not enabled:
                continue
            module_left = left + (column_index * module_size)
            painter.fillRect(QRectF(module_left, module_top, module_size, module_size), dark_color)
    painter.restore()


def get_chou3_stamp_image_rect(
    origin_x: float,
    origin_y: float,
    scale: float,
    offset_x_mm: float = 0.0,
    offset_y_mm: float = 0.0,
) -> QRectF:
    return QRectF(
        origin_x + (CHOU3_STAMP_LEFT_MM + offset_x_mm) * scale,
        origin_y + (CHOU3_STAMP_TOP_MM + offset_y_mm) * scale,
        CHOU3_STAMP_SIZE_MM * scale,
        CHOU3_STAMP_SIZE_MM * scale,
    )


def get_chou3_stamp_circle_rect(
    origin_x: float,
    origin_y: float,
    scale: float,
    offset_x_mm: float = 0.0,
    offset_y_mm: float = 0.0,
) -> QRectF:
    return QRectF(
        origin_x + (CHOU3_STAMP_LEFT_MM + CHOU3_STAMP_VISIBLE_INSET_MM + offset_x_mm) * scale,
        origin_y + (CHOU3_STAMP_TOP_MM + CHOU3_STAMP_VISIBLE_INSET_MM + offset_y_mm) * scale,
        CHOU3_STAMP_VISIBLE_SIZE_MM * scale,
        CHOU3_STAMP_VISIBLE_SIZE_MM * scale,
    )


def draw_chou3_store_markers(
    painter: QPainter,
    origin_x: float,
    origin_y: float,
    scale: float,
    filled_store_keys: set[str],
    color: QColor,
) -> None:
    if not filled_store_keys:
        return

    painter.save()
    painter.setPen(color)
    for option in CHOU3_STORE_MARKER_OPTIONS:
        if option.key not in filled_store_keys:
            continue
        painter.setFont(build_font("Yu Gothic UI", option.point_size, QFont.DemiBold))
        for y_mm in option.y_mm_values:
            painter.drawText(origin_x + option.x_mm * scale, origin_y + y_mm * scale, "■")
    painter.restore()


def draw_chou3_postage_stamp(
    painter: QPainter,
    origin_x: float,
    origin_y: float,
    scale: float,
    color: QColor,
    layout_options: Optional[Chou3PostageStampLayoutOptions] = None,
    font_px_per_mm: Optional[float] = None,
) -> None:
    options = layout_options or default_chou3_postage_stamp_layout_options()
    stamp_image_rect = get_chou3_stamp_image_rect(origin_x, origin_y, scale, options.offset_x_mm, options.offset_y_mm)
    stamp_circle_rect = get_chou3_stamp_circle_rect(origin_x, origin_y, scale, options.offset_x_mm, options.offset_y_mm)
    stamp_left = stamp_circle_rect.left()
    stamp_top = stamp_image_rect.top()
    stamp_size = stamp_circle_rect.width()
    divider_y = stamp_top + CHOU3_STAMP_DIVIDER_OFFSET_MM * scale

    painter.save()
    pen = painter.pen()
    pen.setColor(color)
    pen.setWidthF(max(0.8, scale * 0.12))
    painter.setPen(pen)
    painter.drawEllipse(stamp_circle_rect)
    painter.drawLine(
        stamp_left + (1.0 * scale),
        divider_y,
        stamp_left + stamp_size - (1.0 * scale),
        divider_y,
    )

    painter.setFont(build_font("Yu Gothic UI", options.font_size_pt, QFont.DemiBold, font_px_per_mm))
    text_rect = QRectF(
        stamp_circle_rect.left() + (1.4 * scale),
        divider_y + (0.8 * scale),
        stamp_circle_rect.width() - (2.8 * scale),
        stamp_circle_rect.bottom() - divider_y - (1.5 * scale),
    )
    painter.drawText(text_rect, Qt.AlignHCenter | Qt.AlignVCenter, CHOU3_STAMP_TEXT)
    painter.restore()


def draw_single_envelope_stamp(
    painter: QPainter,
    rect: QRectF,
    text: str,
    color: QColor,
    font_px_per_mm: Optional[float] = None,
) -> None:
    value = (text or "").strip()
    if not value:
        return

    painter.save()
    pen = painter.pen()
    pen.setColor(color)
    pen.setWidthF(max(1.0, rect.height() * 0.04))
    painter.setPen(pen)
    painter.setBrush(Qt.NoBrush)
    corner_radius = rect.height() * 0.18
    painter.drawRoundedRect(rect, corner_radius, corner_radius)

    text_rect = rect.adjusted(rect.width() * 0.08, rect.height() * 0.12, -rect.width() * 0.08, -rect.height() * 0.12)
    font_size = 14.0
    min_font_size = 6.0
    font = build_font("Yu Gothic UI", font_size, QFont.Bold, font_px_per_mm)
    metrics = QFontMetricsF(font, painter.device())
    char_widths = [metrics.horizontalAdvance(char) for char in value]
    while font_size > min_font_size and sum(char_widths) > text_rect.width():
        font_size -= 0.5
        font = build_font("Yu Gothic UI", font_size, QFont.Bold, font_px_per_mm)
        metrics = QFontMetricsF(font, painter.device())
        char_widths = [metrics.horizontalAdvance(char) for char in value]

    painter.setFont(font)
    metrics = QFontMetricsF(font, painter.device())
    char_widths = [metrics.horizontalAdvance(char) for char in value]
    text_bbox = metrics.tightBoundingRect(value)
    baseline_y = text_rect.top() + ((text_rect.height() - text_bbox.height()) / 2.0) - text_bbox.top()

    if len(value) == 1:
        current_x = text_rect.left() + ((text_rect.width() - char_widths[0]) / 2.0)
        painter.drawText(current_x, baseline_y, value)
        painter.restore()
        return

    total_char_width = sum(char_widths)
    gap = max(0.0, (text_rect.width() - total_char_width) / (len(value) - 1))
    current_x = text_rect.left()
    for index, char in enumerate(value):
        painter.drawText(current_x, baseline_y, char)
        current_x += char_widths[index] + gap
    painter.restore()


def draw_envelope_stamps(
    painter: QPainter,
    origin_x: float,
    origin_y: float,
    scale: float,
    preset_name: str,
    paper_width_mm: float,
    paper_height_mm: float,
    stamp_texts: List[str],
    color_key: str,
    font_px_per_mm: Optional[float] = None,
) -> None:
    texts = sanitize_envelope_stamp_texts(stamp_texts)
    if not texts or not supports_envelope_stamps(preset_name):
        return

    page_width_mm, page_height_mm = get_display_paper_size_mm(preset_name, paper_width_mm, paper_height_mm)
    stamp_width_mm = max(36.0, min(46.0, page_width_mm * 0.18))
    stamp_height_mm = max(ENVELOPE_STAMP_MIN_HEIGHT_MM, min(ENVELOPE_STAMP_MAX_HEIGHT_MM, stamp_width_mm * ENVELOPE_STAMP_HEIGHT_RATIO))
    stamp_gap_mm = max(3.0, stamp_height_mm * 0.24)
    right_margin_mm = max(7.0, min(11.0, page_width_mm * 0.04))
    total_height_mm = (stamp_height_mm * len(texts)) + (stamp_gap_mm * (len(texts) - 1))
    left_mm = page_width_mm - right_margin_mm - stamp_width_mm
    top_mm = get_envelope_stamp_top_mm(preset_name, page_height_mm, len(texts), total_height_mm)
    color = get_envelope_stamp_color(color_key)

    for index, text in enumerate(texts):
        rect = QRectF(
            origin_x + left_mm * scale,
            origin_y + (top_mm + ((stamp_height_mm + stamp_gap_mm) * index)) * scale,
            stamp_width_mm * scale,
            stamp_height_mm * scale,
        )
        draw_single_envelope_stamp(painter, rect, text, color, font_px_per_mm)


def draw_chou3_sender_group(
    painter: QPainter,
    origin_x: float,
    origin_y: float,
    scale: float,
    group: Chou3SenderGroup,
    text_color: QColor,
    title_color: QColor,
    font_px_per_mm: Optional[float] = None,
) -> None:
    draw_chou3_reference_lines(
        painter,
        origin_x,
        origin_y,
        scale,
        group.x_mm,
        group.title_y_mm,
        list(group.title_lines),
        group.title_point_size,
        group.title_line_gap_mm,
        group.title_weight,
        title_color,
        font_px_per_mm,
    )
    draw_chou3_reference_lines(
        painter,
        origin_x,
        origin_y,
        scale,
        group.x_mm,
        group.body_y_mm,
        list(group.body_lines),
        group.body_point_size,
        group.body_line_gap_mm,
        color=text_color,
        font_px_per_mm=font_px_per_mm,
    )


@lru_cache(maxsize=1)
def get_chou3_right_sender_title_top_mm() -> float:
    groups = build_chou3_sender_groups(set())
    right_x_mm = max(group.x_mm for group in groups)
    return min(group.title_y_mm for group in groups if group.x_mm == right_x_mm) + CHOU3_SENDER_LIST_OFFSET_Y_MM


def get_envelope_stamp_top_mm(
    preset_name: str,
    page_height_mm: float,
    stamp_count: int,
    total_height_mm: float,
) -> float:
    default_top_mm = max(6.0, (page_height_mm - total_height_mm) / 2.0)
    if "長3" not in preset_name or stamp_count != 2:
        return default_top_mm

    stack_top_mm = CHOU3_STAMP_TOP_MM + CHOU3_STAMP_SIZE_MM + CHOU3_ENVELOPE_STAMP_CLEARANCE_MM
    stack_bottom_mm = get_chou3_right_sender_title_top_mm() - CHOU3_ENVELOPE_STAMP_CLEARANCE_MM
    available_height_mm = max(0.0, stack_bottom_mm - stack_top_mm)
    if total_height_mm >= available_height_mm:
        return stack_top_mm
    return stack_top_mm + ((available_height_mm - total_height_mm) / 2.0)


def scale_chou3_sender_group(
    group: Chou3SenderGroup,
    scale_factor: float,
    font_scale_factor: float,
    anchor_x_mm: float,
    anchor_y_mm: float,
) -> Chou3SenderGroup:
    return Chou3SenderGroup(
        x_mm=anchor_x_mm + ((group.x_mm - anchor_x_mm) * scale_factor),
        title_y_mm=anchor_y_mm + ((group.title_y_mm - anchor_y_mm) * scale_factor),
        body_y_mm=anchor_y_mm + ((group.body_y_mm - anchor_y_mm) * scale_factor),
        title_lines=group.title_lines,
        body_lines=group.body_lines,
        title_point_size=group.title_point_size * scale_factor * font_scale_factor,
        title_line_gap_mm=group.title_line_gap_mm * scale_factor * font_scale_factor,
        body_point_size=group.body_point_size * scale_factor * font_scale_factor,
        body_line_gap_mm=group.body_line_gap_mm * scale_factor * font_scale_factor,
        title_weight=group.title_weight,
    )


def build_chou3_sender_groups(filled_store_keys: set[str]) -> List[Chou3SenderGroup]:
    left_x = 54.0
    center_x = 104.0
    right_x = 154.0
    return [
        Chou3SenderGroup(
            x_mm=left_x,
            title_y_mm=73.0,
            body_y_mm=77.5,
            title_lines=("P-BASE 寿店",),
            body_lines=(
                "〒471-0834 愛知県豊田市寿町 7-7-5",
                get_chou3_marker_line("デイサービス", "kotobuki", filled_store_keys),
                "TEL:0565 41 6290  FAX:0565 41 6390",
            ),
            title_point_size=CHOU3_SENDER_TITLE_POINT_SIZE,
            title_line_gap_mm=CHOU3_SENDER_TITLE_LINE_GAP_MM,
            body_point_size=CHOU3_SENDER_BODY_POINT_SIZE,
            body_line_gap_mm=CHOU3_SENDER_BODY_LINE_GAP_MM,
        ),
        Chou3SenderGroup(
            x_mm=left_x,
            title_y_mm=89.5,
            body_y_mm=94.0,
            title_lines=("P-BASE 清水店",),
            body_lines=(
                "〒471-0843 愛知県豊田市清水町 7-4-1",
                get_chou3_marker_line("デイサービス", CHOU3_SHIMIZU_DAY_SERVICE_KEY, filled_store_keys),
                "TEL:080 2617 9589  FAX:0565 41 8302",
                get_chou3_marker_line("訪問看護", CHOU3_SHIMIZU_VISITING_NURSING_KEY, filled_store_keys),
                "TEL:0565 41 8301  FAX:0565 41 8302",
            ),
            title_point_size=CHOU3_SENDER_TITLE_POINT_SIZE,
            title_line_gap_mm=CHOU3_SENDER_TITLE_LINE_GAP_MM,
            body_point_size=CHOU3_SENDER_BODY_POINT_SIZE,
            body_line_gap_mm=CHOU3_SENDER_BODY_LINE_GAP_MM,
        ),
        Chou3SenderGroup(
            x_mm=center_x,
            title_y_mm=73.0,
            body_y_mm=77.5,
            title_lines=("P-BASE 高橋店",),
            body_lines=(
                "〒471-0014 愛知県豊田市東山町 1-5-1",
                "グリーンシティ イオン高橋店 3F",
                get_chou3_marker_line("デイサービス、生活支援デイサービス", "takahashi", filled_store_keys),
                "TEL:0565 41 3340  FAX:0565 41 3341",
            ),
            title_point_size=CHOU3_SENDER_TITLE_POINT_SIZE,
            title_line_gap_mm=CHOU3_SENDER_TITLE_LINE_GAP_MM,
            body_point_size=CHOU3_SENDER_BODY_POINT_SIZE,
            body_line_gap_mm=CHOU3_SENDER_BODY_LINE_GAP_MM,
        ),
        Chou3SenderGroup(
            x_mm=center_x,
            title_y_mm=92.0,
            body_y_mm=96.2,
            title_lines=("ほっとほーむよっといでん",),
            body_lines=(
                "特定非営利活動法人",
                "〒471-0062 愛知県豊田市西山町 2-38-1",
                get_chou3_marker_line("デイサービス", "yottoiden", filled_store_keys),
                "TEL:0565 41 6801  FAX:0565 41 6802",
            ),
            title_point_size=CHOU3_SENDER_TITLE_POINT_SIZE,
            title_line_gap_mm=CHOU3_SENDER_TITLE_LINE_GAP_MM,
            body_point_size=CHOU3_SENDER_BODY_POINT_SIZE,
            body_line_gap_mm=CHOU3_SENDER_BODY_LINE_GAP_MM,
        ),
        Chou3SenderGroup(
            x_mm=right_x,
            title_y_mm=73.0,
            body_y_mm=79.2,
            title_lines=(CHOU3_TFACE_BUILDING_LABEL,),
            body_lines=(
                "〒471-0026 愛知県豊田市若宮町1-57-1",
                "T-FACE A館7階",
                get_chou3_marker_line("P-BASE LAB ATHLETE", CHOU3_LAB_KEY, filled_store_keys),
                "TEL:0565 41 7810  FAX:0565 41 8302",
                get_chou3_marker_line("居宅介護支援", CHOU3_SHIMIZU_CARE_SUPPORT_KEY, filled_store_keys),
                "TEL:0565 41 8303  FAX:0565 41 8302",
                get_chou3_marker_line("くらしデザインプラス", "kurashi", filled_store_keys),
                "TEL:0565 41 8304  FAX:0565 41 8305",
                get_chou3_marker_line("トラベル with じぇぶと", "travel", filled_store_keys),
                "TEL:0565 41 6290  FAX:050 3588 7680",
            ),
            title_point_size=CHOU3_SENDER_TITLE_POINT_SIZE,
            title_line_gap_mm=CHOU3_SENDER_TITLE_LINE_GAP_MM,
            body_point_size=CHOU3_SENDER_BODY_POINT_SIZE,
            body_line_gap_mm=CHOU3_SENDER_BODY_LINE_GAP_MM,
        ),
    ]


def draw_chou3_sender_text_overlay(
    painter: QPainter,
    origin_x: float,
    origin_y: float,
    scale: float,
    filled_store_keys: set[str],
    text_color: QColor,
    title_color: QColor,
    sender_layout: Optional[Chou3SenderListLayoutOptions] = None,
    brand_layout: Optional[Chou3BrandLayoutOptions] = None,
    font_px_per_mm: Optional[float] = None,
) -> None:
    sender_options = sender_layout or default_chou3_sender_list_layout_options()
    brand_options = brand_layout or default_chou3_brand_layout_options()
    painter.save()
    logo_text = "P - B A S E"
    logo_left_mm = 8.8 + brand_options.logo_offset_x_mm
    logo_baseline_y_mm = 80.8 + brand_options.logo_offset_y_mm
    underline_left_mm = 8.8 + brand_options.underline_offset_x_mm
    underline_y_mm = 84.2 + brand_options.underline_offset_y_mm
    logo_font = build_font(
        brand_options.logo_font_family,
        brand_options.logo_font_size_pt,
        QFont.DemiBold,
        font_px_per_mm,
    )
    logo_font.setLetterSpacing(QFont.AbsoluteSpacing, 1.7)
    logo_pen = painter.pen()
    logo_pen.setColor(QColor(34, 29, 24, max(175, text_color.alpha())))
    painter.setPen(logo_pen)
    painter.setFont(logo_font)

    logo_x = origin_x + logo_left_mm * scale
    logo_y = origin_y + logo_baseline_y_mm * scale
    painter.save()
    painter.translate(logo_x, logo_y)
    painter.scale(1.0, CHOU3_BRAND_LOGO_VERTICAL_SCALE)
    painter.drawText(0.0, 0.0, logo_text)
    painter.restore()

    underline_pen = painter.pen()
    underline_pen.setWidthF(max(2.0, underline_pen.widthF() * 2.0))
    painter.setPen(underline_pen)
    logo_width_px = QFontMetricsF(logo_font, painter.device()).horizontalAdvance(logo_text)
    underline_x = origin_x + underline_left_mm * scale
    painter.drawLine(
        underline_x,
        origin_y + underline_y_mm * scale,
        underline_x + logo_width_px,
        origin_y + underline_y_mm * scale,
    )
    painter.restore()

    qr_size_px = CHOU3_OFFICIAL_HP_QR_SIZE_MM * scale
    qr_left = logo_x + ((logo_width_px - qr_size_px) / 2.0) + (brand_options.qr_offset_x_mm * scale)

    draw_qr_code(
        painter,
        qr_left,
        origin_y + (CHOU3_OFFICIAL_HP_QR_TOP_MM + brand_options.qr_offset_y_mm) * scale,
        qr_size_px,
        CHOU3_OFFICIAL_HP_URL,
        QColor(34, 29, 24),
    )

    draw_chou3_reference_lines(
        painter,
        origin_x,
        origin_y,
        scale,
        CHOU3_OFFICIAL_HP_LABEL_LEFT_MM + brand_options.official_hp_offset_x_mm,
        CHOU3_OFFICIAL_HP_LABEL_TOP_MM + brand_options.official_hp_offset_y_mm,
        ["公式HP"],
        CHOU3_OFFICIAL_HP_LABEL_POINT_SIZE,
        3.8,
        QFont.DemiBold,
        text_color,
        font_px_per_mm,
    )

    groups = build_chou3_sender_groups(filled_store_keys)
    if not groups:
        return

    anchor_x_mm = min(group.x_mm for group in groups)
    anchor_y_mm = min(group.title_y_mm for group in groups)
    sender_origin_x = origin_x + (sender_options.offset_x_mm * scale)
    sender_origin_y = origin_y + (sender_options.offset_y_mm * scale)
    for group in groups:
        draw_chou3_sender_group(
            painter,
            sender_origin_x,
            sender_origin_y,
            scale,
            scale_chou3_sender_group(
                group,
                CHOU3_SENDER_LIST_SCALE,
                sender_options.font_scale,
                anchor_x_mm,
                anchor_y_mm,
            ),
            text_color,
            title_color,
            font_px_per_mm,
        )


def get_address_font_point_size(font_size: int) -> float:
    return float(font_size)


def get_text_line_gap_mm(
    font_family: str,
    font_size: float,
    px_per_mm_y: float,
    paint_device,
    font_px_per_mm: Optional[float] = None,
) -> float:
    if px_per_mm_y <= 0:
        return font_size * POINT_TO_MM * 1.6

    font = build_font(font_family, font_size, font_px_per_mm=font_px_per_mm)
    line_spacing_px = QFontMetricsF(font, paint_device).lineSpacing()
    # Add a small buffer so adjacent lines remain visually separated.
    return (line_spacing_px / px_per_mm_y) + 0.6


def get_text_baseline_offset_mm(
    font_family: str,
    font_size: float,
    px_per_mm_y: float,
    paint_device,
    font_px_per_mm: Optional[float] = None,
) -> float:
    if px_per_mm_y <= 0:
        return font_size * POINT_TO_MM

    font = build_font(font_family, font_size, font_px_per_mm=font_px_per_mm)
    return QFontMetricsF(font, paint_device).ascent() / px_per_mm_y


def format_recipient_name(name: str) -> str:
    value = (name or "").strip()
    if not value:
        return ""
    if value.endswith(NAME_HONORIFICS):
        return value
    return f"{value} 様"


def get_name_baseline_y_mm(
    address_start_y_mm: float,
    address_line_count: int,
    address_line_gap_mm: float,
    name_gap_mm: float,
    preferred_name_y_mm: float,
    font_family: str,
    font_size: float,
    px_per_mm_y: float,
    paint_device,
    font_px_per_mm: Optional[float] = None,
) -> float:
    minimum_name_baseline = (
        address_start_y_mm
        + (address_line_gap_mm * max(0, address_line_count - 1))
        + name_gap_mm
    )
    preferred_name_baseline = preferred_name_y_mm + get_text_baseline_offset_mm(
        font_family,
        font_size,
        px_per_mm_y,
        paint_device,
        font_px_per_mm,
    )
    return max(minimum_name_baseline, preferred_name_baseline)


def build_address_layout(
    address: str,
    preset_name: str,
    paper_width_mm: float,
    x_address_mm: float,
    font_family: str,
    base_font_size: int,
    px_per_mm_x: float,
    px_per_mm_y: float,
    paint_device,
    font_px_per_mm: Optional[float] = None,
) -> AddressLayout:
    del preset_name, paper_width_mm, x_address_mm, px_per_mm_x
    font_size = get_address_font_point_size(base_font_size)
    line_gap_mm = max(
        0.0,
        get_text_line_gap_mm(font_family, font_size, px_per_mm_y, paint_device, font_px_per_mm)
        - (ADDRESS_LINE_GAP_REDUCTION_PT * POINT_TO_MM),
    )
    return AddressLayout(
        lines=split_address_for_display(address),
        font_size=font_size,
        line_gap_mm=line_gap_mm,
    )




def build_app_stylesheet() -> str:
    return """
    QWidget {
        color: #c6d0f5;
        font-family: "Segoe UI", "Yu Gothic UI";
        font-size: 9.5pt;
        background: transparent;
    }
    QWidget#appRoot {
        background-color: #232634;
    }
    QGroupBox {
        background-color: #303446;
        border: 1px solid #414559;
        border-radius: 6px;
        margin-top: 12px;
        padding: 10px 8px 8px 8px;
        font-weight: 600;
    }
    QGroupBox::title {
        subcontrol-origin: margin;
        left: 10px;
        padding: 0 4px;
        color: #c6d0f5;
        background-color: #303446;
    }
    QLabel#guideLabel {
        background-color: #292c3c;
        color: #c6d0f5;
        border: 1px solid #414559;
        border-radius: 4px;
        padding: 8px 10px;
        font-size: 10pt;
        font-weight: 600;
    }
    QLabel#statusLabel {
        background-color: #292c3c;
        color: #c6d0f5;
        border: 1px solid #414559;
        border-radius: 4px;
        padding: 6px 8px;
        font-weight: 600;
    }
    QLabel#fileBadge {
        background-color: #292c3c;
        color: #b5bfe2;
        border: 1px solid #414559;
        border-radius: 4px;
        padding: 6px 8px;
    }
    QLabel#softHint {
        color: #a5adce;
    }
    QWidget#actionBar {
        background-color: #292c3c;
        border: 1px solid #414559;
        border-radius: 6px;
    }
    QScrollArea {
        border: none;
        background: transparent;
    }
    QPushButton {
        background-color: #414559;
        color: #c6d0f5;
        border: 1px solid #51576d;
        border-radius: 4px;
        padding: 6px 10px;
        font-weight: 500;
        min-height: 14px;
    }
    QPushButton:hover {
        background-color: #51576d;
        border-color: #626880;
    }
    QPushButton:pressed {
        background-color: #3b3f52;
    }
    QPushButton#accentButton {
        background-color: #8caaee;
        color: #232634;
        border-color: #8caaee;
    }
    QPushButton#accentButton:hover {
        background-color: #9db7f0;
        border-color: #9db7f0;
    }
    QPushButton#accentButton:pressed {
        background-color: #7a97d8;
        border-color: #7a97d8;
    }
    QPushButton:disabled {
        background-color: #3a3f53;
        color: #737994;
        border-color: #414559;
    }
    QWidget#actionBar QPushButton {
        background-color: #303446;
        border-color: #414559;
        min-height: 12px;
        padding: 6px 10px;
    }
    QWidget#actionBar QPushButton:hover {
        background-color: #414559;
        border-color: #51576d;
    }
    QWidget#actionBar QPushButton:pressed {
        background-color: #3b3f52;
    }
    QWidget#actionBar QPushButton#accentButton {
        background-color: #8caaee;
        color: #232634;
        border-color: #8caaee;
    }
    QWidget#actionBar QPushButton#accentButton:hover {
        background-color: #9db7f0;
        border-color: #9db7f0;
    }
    QWidget#actionBar QPushButton#accentButton:pressed {
        background-color: #7a97d8;
        border-color: #7a97d8;
    }
    QSpinBox, QComboBox, QAbstractSpinBox, QTableWidget {
        background-color: #292c3c;
        border: 1px solid #414559;
        border-radius: 4px;
        padding: 4px 8px;
        selection-background-color: #51576d;
        selection-color: #c6d0f5;
    }
    QComboBox, QSpinBox, QAbstractSpinBox {
        color: #c6d0f5;
    }
    QComboBox::drop-down {
        border: none;
        width: 24px;
    }
    QComboBox QAbstractItemView {
        background-color: #303446;
        color: #c6d0f5;
        selection-background-color: #414559;
        selection-color: #c6d0f5;
        border: 1px solid #414559;
    }
    QAbstractSpinBox::up-button, QAbstractSpinBox::down-button {
        border: none;
        width: 18px;
    }
    QTabWidget::pane {
        border: 1px solid #414559;
        border-radius: 6px;
        top: -1px;
        background-color: #292c3c;
        padding: 6px;
    }
    QTabBar::tab {
        background-color: #292c3c;
        color: #a5adce;
        border: 1px solid #414559;
        border-bottom: none;
        border-top-left-radius: 4px;
        border-top-right-radius: 4px;
        padding: 6px 10px;
        margin-right: 2px;
        font-weight: 500;
    }
    QTabBar::tab:selected {
        background-color: #303446;
        color: #c6d0f5;
        border-color: #51576d;
    }
    QTabBar::tab:!selected:hover {
        background-color: #34384a;
    }
    QHeaderView::section {
        background-color: #292c3c;
        color: #c6d0f5;
        border: none;
        border-right: 1px solid #414559;
        border-bottom: 1px solid #414559;
        padding: 5px 8px;
        font-weight: 600;
    }
    QTableWidget {
        gridline-color: #414559;
        alternate-background-color: #303446;
        color: #c6d0f5;
    }
    QTableWidget::item {
        padding: 4px;
        border-bottom: 1px solid #3b3f52;
    }
    QTableWidget::item:selected {
        background-color: #51576d;
        color: #c6d0f5;
    }
    QCheckBox {
        spacing: 6px;
        color: #b5bfe2;
        font-weight: 500;
    }
    QCheckBox::indicator {
        width: 14px;
        height: 14px;
        border: 1px solid #626880;
        border-radius: 3px;
        background-color: #292c3c;
    }
    QCheckBox::indicator:checked {
        background-color: #8caaee;
        border-color: #8caaee;
    }
    QSplitter::handle {
        background-color: #414559;
        margin: 4px 0;
        border-radius: 2px;
    }
    QMenu {
        background-color: #292c3c;
        border: 1px solid #414559;
        border-radius: 6px;
        padding: 4px;
    }
    QMenu::item {
        padding: 5px 10px;
        border-radius: 4px;
    }
    QMenu::item:selected {
        background-color: #414559;
    }
    QScrollBar:vertical {
        background-color: #232634;
        width: 10px;
        margin: 0;
    }
    QScrollBar::handle:vertical {
        background-color: #51576d;
        min-height: 24px;
        border-radius: 4px;
    }
    QScrollBar::handle:vertical:hover {
        background-color: #626880;
    }
    QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {
        height: 0px;
        background: none;
        border: none;
    }
    QScrollBar::add-page:vertical, QScrollBar::sub-page:vertical {
        background: none;
    }
    """


class DropTableWidget(QTableWidget):
    def __init__(self, on_text_drop, parent: Optional[QWidget] = None) -> None:
        super().__init__(parent)
        self.on_text_drop = on_text_drop
        self.setAcceptDrops(True)
        self.setDragDropMode(QAbstractItemView.DropOnly)

    def dragEnterEvent(self, event) -> None:  # type: ignore[override]
        if event.mimeData().hasText():
            event.acceptProposedAction()
            return
        super().dragEnterEvent(event)

    def dragMoveEvent(self, event) -> None:  # type: ignore[override]
        if event.mimeData().hasText():
            event.acceptProposedAction()
            return
        super().dragMoveEvent(event)

    def dropEvent(self, event) -> None:  # type: ignore[override]
        text = event.mimeData().text()
        if text and self.on_text_drop:
            self.on_text_drop(text)
            event.acceptProposedAction()
            return
        super().dropEvent(event)

    def contextMenuEvent(self, event) -> None:  # type: ignore[override]
        menu = QMenu(self)
        action_paste = menu.addAction("貼り付け")
        action = menu.exec(event.globalPos())
        if action is action_paste:
            self.paste_from_clipboard()

    def paste_from_clipboard(self) -> None:
        text = QApplication.clipboard().text().strip()
        if text and self.on_text_drop:
            self.on_text_drop(text)


class PreviewWidget(QWidget):
    def __init__(self, parent: Optional[QWidget] = None, allow_zoom_dialog: bool = True) -> None:
        super().__init__(parent)
        self.setMinimumSize(360, 240)
        self.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
        self.setToolTip("ダブルクリックで拡大プレビューを開きます。")
        self.recipient: Optional[Recipient] = None
        self.paper_width = 120.0
        self.paper_height = 235.0
        self.offset_x = 0.0
        self.offset_y = 0.0
        self.postal_offset_x = 0.0
        self.postal_offset_y = 0.0
        self.address_offset_x = 0.0
        self.address_offset_y = 0.0
        self.name_offset_x = 0.0
        self.name_offset_y = 0.0
        self.font_postal = 14
        self.font_address = DEFAULT_ADDRESS_FONT_PT
        self.font_name = 18
        self.preset_name = "長3封筒 (120 x 235mm)"
        self.show_postage_stamp = True
        self.show_sender_list = True
        self.filled_sender_stores: set[str] = set()
        self.envelope_stamp_texts: List[str] = []
        self.envelope_stamp_color_key = ENVELOPE_STAMP_DEFAULT_COLOR_KEY
        self.sender_list_layout = default_chou3_sender_list_layout_options()
        self.brand_layout = default_chou3_brand_layout_options()
        self.postage_stamp_layout = default_chou3_postage_stamp_layout_options()
        self.allow_zoom_dialog = allow_zoom_dialog
        self._zoom_dialog: Optional[QDialog] = None
        self._zoom_preview: Optional[PreviewWidget] = None

    def _state_snapshot(self) -> Dict[str, object]:
        return {
            "recipient": self.recipient,
            "paper_width": self.paper_width,
            "paper_height": self.paper_height,
            "offset_x": self.offset_x,
            "offset_y": self.offset_y,
            "postal_offset_x": self.postal_offset_x,
            "postal_offset_y": self.postal_offset_y,
            "address_offset_x": self.address_offset_x,
            "address_offset_y": self.address_offset_y,
            "name_offset_x": self.name_offset_x,
            "name_offset_y": self.name_offset_y,
            "font_postal": self.font_postal,
            "font_address": self.font_address,
            "font_name": self.font_name,
            "preset_name": self.preset_name,
            "show_postage_stamp": self.show_postage_stamp,
            "show_sender_list": self.show_sender_list,
            "filled_sender_stores": sorted(self.filled_sender_stores),
            "envelope_stamp_texts": list(self.envelope_stamp_texts),
            "envelope_stamp_color_key": self.envelope_stamp_color_key,
            "sender_list_layout": self.sender_list_layout,
            "brand_layout": self.brand_layout,
            "postage_stamp_layout": self.postage_stamp_layout,
        }

    def _sync_zoom_preview(self) -> None:
        if self._zoom_preview is None:
            return
        self._zoom_preview.set_state(**self._state_snapshot())

    def _clear_zoom_dialog(self) -> None:
        self._zoom_dialog = None
        self._zoom_preview = None

    def _open_zoom_dialog(self) -> None:
        if self._zoom_dialog is not None:
            self._zoom_dialog.raise_()
            self._zoom_dialog.activateWindow()
            return

        dialog = QDialog(self)
        dialog.setWindowTitle("拡大プレビュー")
        dialog_layout = QVBoxLayout(dialog)
        dialog_layout.setContentsMargins(10, 10, 10, 10)
        dialog_layout.setSpacing(8)

        zoom_preview = PreviewWidget(dialog, allow_zoom_dialog=False)
        zoom_preview.setMinimumSize(720, 420)
        dialog_layout.addWidget(zoom_preview, 1)

        hint = QLabel("Esc または右上の閉じるで閉じられます。")
        hint.setObjectName("softHint")
        dialog_layout.addWidget(hint)

        screen = QApplication.primaryScreen()
        if screen is not None:
            available = screen.availableGeometry()
            dialog.resize(max(820, int(available.width() * 0.78)), max(520, int(available.height() * 0.82)))
        else:
            dialog.resize(980, 620)

        self._zoom_dialog = dialog
        self._zoom_preview = zoom_preview
        self._sync_zoom_preview()
        dialog.finished.connect(self._clear_zoom_dialog)
        dialog.show()

    def mouseDoubleClickEvent(self, event) -> None:  # type: ignore[override]
        if self.allow_zoom_dialog and event.button() == Qt.LeftButton:
            self._open_zoom_dialog()
            event.accept()
            return
        super().mouseDoubleClickEvent(event)

    def _draw_reference_lines(
        self,
        painter: QPainter,
        origin_x: float,
        origin_y: float,
        scale: float,
        x_mm: float,
        y_mm: float,
        lines: List[str],
        point_size: float,
        line_gap_mm: float,
        weight: int = QFont.Normal,
        color: Optional[QColor] = None,
    ) -> None:
        draw_chou3_reference_lines(
            painter,
            origin_x,
            origin_y,
            scale,
            x_mm,
            y_mm,
            lines,
            point_size,
            line_gap_mm,
            weight,
            color,
        )

    def _draw_chou3_reference_overlay(
        self,
        painter: QPainter,
        origin_x: float,
        origin_y: float,
        scale: float,
    ) -> None:
        text_color = QColor(61, 51, 43, 150)
        title_color = QColor(45, 36, 30, 165)
        stamp_color = QColor(73, 63, 55, 160)

        if self.show_sender_list:
            draw_chou3_sender_text_overlay(
                painter,
                origin_x,
                origin_y,
                scale,
                self.filled_sender_stores,
                text_color,
                title_color,
                self.sender_list_layout,
                self.brand_layout,
                scale,
            )

        if self.show_postage_stamp:
            draw_chou3_postage_stamp(
                painter,
                origin_x,
                origin_y,
                scale,
                stamp_color,
                self.postage_stamp_layout,
                scale,
            )

    def _display_paper_size_mm(self) -> tuple[float, float]:
        return get_display_paper_size_mm(self.preset_name, self.paper_width, self.paper_height)

    def set_state(
        self,
        recipient: Optional[Recipient],
        paper_width: float,
        paper_height: float,
        offset_x: float,
        offset_y: float,
        postal_offset_x: float,
        postal_offset_y: float,
        address_offset_x: float,
        address_offset_y: float,
        name_offset_x: float,
        name_offset_y: float,
        font_postal: int,
        font_address: int,
        font_name: int,
        preset_name: str,
        show_postage_stamp: bool,
        show_sender_list: bool,
        filled_sender_stores: List[str],
        envelope_stamp_texts: List[str],
        envelope_stamp_color_key: str,
        sender_list_layout: Chou3SenderListLayoutOptions,
        brand_layout: Chou3BrandLayoutOptions,
        postage_stamp_layout: Chou3PostageStampLayoutOptions,
    ) -> None:
        self.recipient = recipient
        self.paper_width = paper_width
        self.paper_height = paper_height
        self.offset_x = offset_x
        self.offset_y = offset_y
        self.postal_offset_x = postal_offset_x
        self.postal_offset_y = postal_offset_y
        self.address_offset_x = address_offset_x
        self.address_offset_y = address_offset_y
        self.name_offset_x = name_offset_x
        self.name_offset_y = name_offset_y
        self.font_postal = font_postal
        self.font_address = font_address
        self.font_name = font_name
        self.preset_name = preset_name
        self.show_postage_stamp = show_postage_stamp
        self.show_sender_list = show_sender_list
        self.filled_sender_stores = set(filled_sender_stores)
        self.envelope_stamp_texts = sanitize_envelope_stamp_texts(envelope_stamp_texts)
        self.envelope_stamp_color_key = normalize_envelope_stamp_color_key(envelope_stamp_color_key)
        self.sender_list_layout = sender_list_layout
        self.brand_layout = brand_layout
        self.postage_stamp_layout = postage_stamp_layout
        self._sync_zoom_preview()
        self.update()

    def _guide_margin_mm(self) -> float:
        if "はがき" in self.preset_name:
            return 8.0
        if "角2" in self.preset_name or "A4" in self.preset_name:
            return 15.0
        if "洋形" in self.preset_name:
            return 10.0
        return 12.0

    def _guide_fill_ratio(self) -> float:
        if "はがき" in self.preset_name:
            return 0.9
        if "角2" in self.preset_name or "A4" in self.preset_name:
            return 0.94
        if "洋形" in self.preset_name:
            return 0.92
        return 0.93

    def _text_positions_mm(self) -> tuple[tuple[float, float], tuple[float, float], tuple[float, float]]:
        return get_text_positions_mm(
            self.preset_name,
            self.offset_x,
            self.offset_y,
            self.postal_offset_x,
            self.postal_offset_y,
            self.address_offset_x,
            self.address_offset_y,
            self.name_offset_x,
            self.name_offset_y,
        )

    def paintEvent(self, event) -> None:  # type: ignore[override]
        del event
        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing)
        painter.fillRect(self.rect(), QColor("#232634"))

        margin = 16
        display_w_mm, display_h_mm = self._display_paper_size_mm()
        scale_x = (self.width() - margin * 2) / display_w_mm
        scale_y = (self.height() - margin * 2) / display_h_mm
        scale = min(scale_x, scale_y)

        page_w = display_w_mm * scale
        page_h = display_h_mm * scale
        origin_x = (self.width() - page_w) / 2
        origin_y = (self.height() - page_h) / 2

        painter.fillRect(
            int(origin_x + 8),
            int(origin_y + 10),
            int(page_w),
            int(page_h),
            QColor(17, 17, 27, 110),
        )
        painter.fillRect(
            int(origin_x),
            int(origin_y),
            int(page_w),
            int(page_h),
            QColor("#eff1f5"),
        )

        # Outer page frame
        painter.setPen(QColor("#626880"))
        painter.drawRect(origin_x, origin_y, page_w, page_h)

        # Blue guide frame keeps exactly the same aspect ratio as the selected paper.
        fill_ratio = self._guide_fill_ratio()
        target_w = page_w * fill_ratio
        target_h = page_h * fill_ratio
        paper_ratio = display_w_mm / display_h_mm if display_h_mm else 1.0

        if target_w / max(target_h, 1e-6) > paper_ratio:
            gh = target_h
            gw = gh * paper_ratio
        else:
            gw = target_w
            gh = gw / max(paper_ratio, 1e-6)

        gx = origin_x + (page_w - gw) / 2.0
        gy = origin_y + (page_h - gh) / 2.0
        painter.setPen(QColor("#8caaee"))
        painter.drawRect(gx, gy, gw, gh)

        painter.setPen(QColor("#a5adce"))
        painter.setFont(QFont("Segoe UI", 9))

        if "長3" in self.preset_name:
            # Show the stock envelope printing as a faint reference for alignment.
            self._draw_chou3_reference_overlay(painter, origin_x, origin_y, scale)

        draw_envelope_stamps(
            painter,
            origin_x,
            origin_y,
            scale,
            self.preset_name,
            self.paper_width,
            self.paper_height,
            self.envelope_stamp_texts,
            self.envelope_stamp_color_key,
            scale,
        )

        if not self.recipient:
            painter.drawText(self.rect(), Qt.AlignCenter, "宛先を追加するとここにプレビューが表示されます")
            return

        def mm_to_px_x(mm: float) -> float:
            return origin_x + mm * scale

        def mm_to_px_y(mm: float) -> float:
            return origin_y + mm * scale

        postal_pos, address_pos, name_pos = self._text_positions_mm()
        x_postal, y_postal = postal_pos
        x_address, y_address = address_pos
        x_name, y_name = name_pos

        painter.setPen(QColor("#303446"))
        painter.setFont(build_font("Yu Gothic UI", self.font_postal, font_px_per_mm=scale))
        painter.drawText(mm_to_px_x(x_postal), mm_to_px_y(y_postal), self.recipient.postal_code)

        address_layout = build_address_layout(
            self.recipient.address,
            self.preset_name,
            self.paper_width,
            x_address,
            "Yu Gothic UI",
            self.font_address,
            scale,
            scale,
            self,
            scale,
        )
        name_line_gap_mm = get_text_line_gap_mm("Yu Gothic UI", float(self.font_name), scale, self, scale)
        name_gap_mm = max(address_layout.line_gap_mm, name_line_gap_mm)
        painter.setFont(build_font("Yu Gothic UI", address_layout.font_size, font_px_per_mm=scale))
        for i, line in enumerate(address_layout.lines):
            painter.drawText(
                mm_to_px_x(x_address),
                mm_to_px_y(y_address + i * address_layout.line_gap_mm),
                line,
            )

        name_baseline_y_mm = get_name_baseline_y_mm(
            y_address,
            len(address_layout.lines),
            address_layout.line_gap_mm,
            name_gap_mm,
            y_name,
            "Yu Gothic UI",
            float(self.font_name),
            scale,
            self,
            scale,
        )
        painter.setFont(build_font("Yu Gothic UI", self.font_name, QFont.Bold, scale))
        painter.drawText(
            mm_to_px_x(x_name),
            mm_to_px_y(name_baseline_y_mm),
            format_recipient_name(self.recipient.name),
        )

        painter.setPen(QColor("#a5adce"))
        painter.setFont(QFont("Segoe UI", 8))
        painter.drawText(
            8,
            self.height() - 8,
            "長3の固定印字は選択内容に応じてプレビューと印刷へ反映されます。ガイド枠は位置合わせの目安です。",
        )


class MainWindow(QMainWindow):
    def __init__(self) -> None:
        super().__init__()
        self.setWindowTitle("かんたん封筒・はがき一括印刷")
        self._resize_to_available_screen()
        self.recipients: List[Recipient] = []
        self._is_refreshing_table = False

        root = QWidget()
        root.setObjectName("appRoot")
        self.setCentralWidget(root)
        main_layout = QHBoxLayout(root)
        left_panel_host = QWidget()
        main_layout.setSpacing(10)

        left_panel = QVBoxLayout(left_panel_host)
        left_panel.setContentsMargins(0, 0, 0, 0)
        left_panel.setSpacing(10)
        left_scroll = QScrollArea()
        left_scroll.setWidgetResizable(True)
        left_scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        left_scroll.setWidget(left_panel_host)
        main_layout.addWidget(left_scroll, 1)

        right_panel_host = QWidget()
        right_panel = QVBoxLayout(right_panel_host)
        right_panel.setContentsMargins(0, 0, 0, 0)
        right_panel.setSpacing(10)
        main_layout.addWidget(right_panel_host, 1)

        self._build_paper_section(left_panel)
        self._build_table_section(left_panel)
        self._build_print_section(left_panel)
        left_panel.addStretch(1)

        review_box = QGroupBox("プレビュー")
        review_layout = QVBoxLayout(review_box)
        review_layout.setContentsMargins(10, 12, 10, 10)
        review_layout.setSpacing(8)
        self.preview = PreviewWidget()
        review_layout.addWidget(self.preview, 1)

        self.status_label = QLabel("宛先一覧へデータを取り込んでください")
        self.status_label.setObjectName("statusLabel")
        review_layout.addWidget(self.status_label)

        nav_bar, nav_layout = self._create_action_bar()
        self.btn_prev = QPushButton("前へ")
        self.btn_next = QPushButton("次へ")
        self.btn_print_one = QPushButton("この1枚を印刷")
        self.btn_print_one.setObjectName("accentButton")
        nav_layout.addWidget(self.btn_prev)
        nav_layout.addWidget(self.btn_next)
        nav_layout.addWidget(self.btn_print_one)
        review_layout.addWidget(nav_bar)

        review_container = QWidget()
        review_container_layout = QVBoxLayout(review_container)
        review_container_layout.setContentsMargins(0, 0, 0, 0)
        review_container_layout.addWidget(review_box)

        position_container = QWidget()
        position_container_layout = QVBoxLayout(position_container)
        position_container_layout.setContentsMargins(0, 0, 0, 0)
        self._build_position_section(position_container_layout)

        right_splitter = QSplitter(Qt.Vertical)
        right_splitter.addWidget(review_container)
        right_splitter.addWidget(position_container)
        right_splitter.setStretchFactor(0, 3)
        right_splitter.setStretchFactor(1, 2)
        right_splitter.setChildrenCollapsible(False)
        right_splitter.setSizes([440, 260])
        right_panel.addWidget(right_splitter, 1)

        self.btn_prev.clicked.connect(self.move_prev)
        self.btn_next.clicked.connect(self.move_next)
        self.btn_print_one.clicked.connect(self.print_current_only)

        self._apply_default_values()
        self.update_preview()

    def _resize_to_available_screen(self) -> None:
        screen = QApplication.primaryScreen()
        if screen is None:
            self.resize(1020, 680)
            return

        available = screen.availableGeometry()
        width = min(1080, max(820, available.width() - 96))
        height = min(700, max(600, available.height() - 96))
        self.resize(min(width, available.width()), min(height, available.height()))

    def _create_action_bar(self) -> tuple[QWidget, QHBoxLayout]:
        container = QWidget()
        container.setObjectName("actionBar")
        layout = QHBoxLayout(container)
        layout.setContentsMargins(8, 8, 8, 8)
        layout.setSpacing(6)
        return container, layout

    def _build_paper_section(self, layout: QVBoxLayout) -> None:
        box = QGroupBox("1. 用紙サイズ")
        grid = QGridLayout(box)
        grid.setContentsMargins(4, 8, 4, 2)
        grid.setHorizontalSpacing(10)
        grid.setVerticalSpacing(8)

        self.preset_combo = QComboBox()
        for preset in PRESETS:
            self.preset_combo.addItem(preset.name)
        self.paper_w_spin = QSpinBox()
        self.paper_w_spin.setRange(50, 400)
        self.paper_w_spin.setSuffix(" mm")
        self.paper_h_spin = QSpinBox()
        self.paper_h_spin.setRange(50, 500)
        self.paper_h_spin.setSuffix(" mm")

        grid.addWidget(QLabel("サイズ"), 0, 0)
        grid.addWidget(self.preset_combo, 0, 1, 1, 3)
        grid.addWidget(QLabel("幅"), 1, 0)
        grid.addWidget(self.paper_w_spin, 1, 1)
        grid.addWidget(QLabel("高さ"), 1, 2)
        grid.addWidget(self.paper_h_spin, 1, 3)
        grid.setColumnStretch(1, 1)
        grid.setColumnStretch(3, 1)
        layout.addWidget(box)

        self.preset_combo.currentIndexChanged.connect(self.on_preset_changed)
        self.paper_w_spin.valueChanged.connect(self.update_preview)
        self.paper_h_spin.valueChanged.connect(self.update_preview)

    def _build_position_section(self, layout: QVBoxLayout) -> None:
        box = QGroupBox("3. 印刷レイアウト設定")
        outer = QVBoxLayout(box)
        outer.setContentsMargins(4, 8, 4, 2)
        outer.setSpacing(8)
        tabs = QTabWidget()

        address_tab = QWidget()
        grid = QGridLayout(address_tab)
        grid.setContentsMargins(4, 4, 4, 4)
        grid.setHorizontalSpacing(8)
        grid.setVerticalSpacing(8)

        self.offset_x_spin = QSpinBox()
        self.offset_x_spin.setRange(-50, 50)
        self.offset_x_spin.setSuffix(" mm")
        self.offset_y_spin = QSpinBox()
        self.offset_y_spin.setRange(-50, 50)
        self.offset_y_spin.setSuffix(" mm")

        self.font_postal_spin = QSpinBox()
        self.font_postal_spin.setRange(8, 36)
        self.font_address_spin = QSpinBox()
        self.font_address_spin.setRange(8, 36)
        self.font_address_spin.setSuffix(" pt")
        self.font_address_spin.setToolTip("住所の文字サイズは pt 単位で調整できます。")
        self.font_name_spin = QSpinBox()
        self.font_name_spin.setRange(8, 48)

        grid.addWidget(QLabel("X方向ずらし"), 0, 0)
        grid.addWidget(self.offset_x_spin, 0, 1)
        grid.addWidget(QLabel("Y方向ずらし"), 0, 2)
        grid.addWidget(self.offset_y_spin, 0, 3)

        grid.addWidget(QLabel("郵便番号 文字サイズ"), 1, 0)
        grid.addWidget(self.font_postal_spin, 1, 1)
        grid.addWidget(QLabel("住所 文字サイズ"), 1, 2)
        grid.addWidget(self.font_address_spin, 1, 3)
        grid.addWidget(QLabel("氏名 文字サイズ"), 2, 0)
        grid.addWidget(self.font_name_spin, 2, 1)
        individual_hint = QLabel("各項目の位置は、全体位置に加算して調整されます。")
        individual_hint.setWordWrap(True)
        grid.addWidget(individual_hint, 3, 0, 1, 4)
        grid.addWidget(QLabel("項目"), 4, 0)
        grid.addWidget(QLabel("X"), 4, 1)
        grid.addWidget(QLabel("Y"), 4, 2)

        self.postal_x_spin = QSpinBox()
        self.postal_x_spin.setRange(-50, 50)
        self.postal_x_spin.setSuffix(" mm")
        self.postal_y_spin = QSpinBox()
        self.postal_y_spin.setRange(-50, 50)
        self.postal_y_spin.setSuffix(" mm")
        self.address_x_spin = QSpinBox()
        self.address_x_spin.setRange(-50, 50)
        self.address_x_spin.setSuffix(" mm")
        self.address_y_spin = QSpinBox()
        self.address_y_spin.setRange(-50, 50)
        self.address_y_spin.setSuffix(" mm")
        self.name_x_spin = QSpinBox()
        self.name_x_spin.setRange(-50, 50)
        self.name_x_spin.setSuffix(" mm")
        self.name_y_spin = QSpinBox()
        self.name_y_spin.setRange(-50, 50)
        self.name_y_spin.setSuffix(" mm")

        grid.addWidget(QLabel("郵便番号"), 5, 0)
        grid.addWidget(self.postal_x_spin, 5, 1)
        grid.addWidget(self.postal_y_spin, 5, 2)
        grid.addWidget(QLabel("住所"), 6, 0)
        grid.addWidget(self.address_x_spin, 6, 1)
        grid.addWidget(self.address_y_spin, 6, 2)
        grid.addWidget(QLabel("氏名"), 7, 0)
        grid.addWidget(self.name_x_spin, 7, 1)
        grid.addWidget(self.name_y_spin, 7, 2)
        grid.setColumnStretch(1, 1)
        grid.setColumnStretch(3, 1)

        tabs.addTab(address_tab, "宛名レイアウト")

        store_tab = QWidget()
        store_tab_layout = QVBoxLayout(store_tab)
        store_tab_layout.setContentsMargins(4, 4, 4, 4)
        store_tab_layout.setSpacing(8)
        store_tab_layout.addWidget(self.reference_print_box)
        store_tab_layout.addStretch(1)

        stamp_tab = QWidget()
        stamp_tab_layout = QVBoxLayout(stamp_tab)
        stamp_tab_layout.setContentsMargins(4, 4, 4, 4)
        stamp_tab_layout.setSpacing(8)
        stamp_tab_layout.addWidget(self.postage_stamp_options_box)
        stamp_tab_layout.addWidget(self.envelope_stamp_box)
        stamp_tab_layout.addStretch(1)

        fixed_layout_tab = QWidget()
        fixed_layout_tab_layout = QVBoxLayout(fixed_layout_tab)
        fixed_layout_tab_layout.setContentsMargins(4, 4, 4, 4)
        fixed_layout_tab_layout.setSpacing(8)
        fixed_layout_tab_layout.addWidget(self.fixed_layout_options_box)
        fixed_layout_tab_layout.addStretch(1)

        tabs.addTab(store_tab, "店舗")
        tabs.addTab(stamp_tab, "スタンプ")
        tabs.addTab(fixed_layout_tab, "固定印字レイアウト")
        tabs.setCurrentWidget(store_tab)
        outer.addWidget(tabs)
        layout.addWidget(box)

        for widget in [
            self.offset_x_spin,
            self.offset_y_spin,
            self.postal_x_spin,
            self.postal_y_spin,
            self.address_x_spin,
            self.address_y_spin,
            self.name_x_spin,
            self.name_y_spin,
            self.font_postal_spin,
            self.font_address_spin,
            self.font_name_spin,
        ]:
            widget.valueChanged.connect(self.update_preview)

    def _build_table_section(self, layout: QVBoxLayout) -> None:
        box = QGroupBox("2. 宛先一覧")
        box.setMinimumHeight(562)
        inner = QVBoxLayout(box)
        inner.setContentsMargins(4, 8, 4, 2)
        inner.setSpacing(8)

        hint = QLabel("この枠にテキストをドラッグ&ドロップすると取り込めます（郵便番号, 住所, 氏名）")
        hint.setObjectName("softHint")
        hint.setWordWrap(True)
        inner.addWidget(hint)

        import_bar, import_row = self._create_action_bar()
        self.btn_load_csv = QPushButton("CSV読込")
        self.btn_load_excel = QPushButton("Excel読込")
        self.btn_save_sample_csv = QPushButton("CSV見本を保存")
        self.btn_delete_checked = QPushButton("チェック行を削除")
        self.btn_load_csv.setObjectName("accentButton")
        self.btn_load_excel.setObjectName("accentButton")
        import_row.addWidget(self.btn_load_csv)
        import_row.addWidget(self.btn_load_excel)
        import_row.addWidget(self.btn_save_sample_csv)
        import_row.addWidget(self.btn_delete_checked)
        inner.addWidget(import_bar)

        self.table = DropTableWidget(self.import_dropped_text)
        self.table.setRowCount(0)
        self.table.setColumnCount(4)
        self.table.setHorizontalHeaderLabels(["削除", "郵便番号", "住所", "氏名"])
        self.table.setAlternatingRowColors(True)
        self.table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table.verticalHeader().setVisible(False)
        self.table.horizontalHeader().setStretchLastSection(True)
        self.table.setMinimumHeight(220)
        self.table.itemSelectionChanged.connect(self.update_preview)
        self.table.itemChanged.connect(self.on_table_item_changed)
        inner.addWidget(self.table)

        self.btn_load_csv.clicked.connect(self.load_csv)
        self.btn_load_excel.clicked.connect(self.load_excel)
        self.btn_save_sample_csv.clicked.connect(self.save_sample_csv)
        self.btn_delete_checked.clicked.connect(self.delete_checked_recipients)

        layout.addWidget(box, 2)

    def _build_print_section(self, layout: QVBoxLayout) -> None:
        box = QGroupBox("4. 印刷")
        inner = QVBoxLayout(box)
        inner.setContentsMargins(4, 8, 4, 2)
        inner.setSpacing(8)

        self.chk_manual_feed = QCheckBox("印刷前に手差し確認を表示")
        self.chk_manual_feed.setChecked(True)

        self.reference_print_box = QWidget()
        reference_grid = QGridLayout(self.reference_print_box)
        reference_grid.setContentsMargins(0, 0, 0, 0)
        reference_grid.setHorizontalSpacing(8)
        reference_grid.setVerticalSpacing(6)

        self.envelope_stamp_box = QGroupBox("封筒スタンプ")
        envelope_grid = QGridLayout(self.envelope_stamp_box)
        envelope_grid.setContentsMargins(6, 8, 6, 6)
        envelope_grid.setHorizontalSpacing(8)
        envelope_grid.setVerticalSpacing(6)

        self.envelope_stamp_text1_edit = QLineEdit()
        self.envelope_stamp_text1_edit.setPlaceholderText("例: 重要書類在中")
        self.envelope_stamp_text2_edit = QLineEdit()
        self.envelope_stamp_text2_edit.setPlaceholderText("例: 折曲厳禁")
        self.envelope_stamp_color_combo = QComboBox()
        for option in ENVELOPE_STAMP_COLOR_OPTIONS:
            self.envelope_stamp_color_combo.addItem(option.label, option.key)

        envelope_grid.addWidget(QLabel("スタンプ1"), 0, 0)
        envelope_grid.addWidget(self.envelope_stamp_text1_edit, 0, 1)
        envelope_grid.addWidget(QLabel("スタンプ2"), 0, 2)
        envelope_grid.addWidget(self.envelope_stamp_text2_edit, 0, 3)
        envelope_grid.addWidget(QLabel("色"), 0, 4)
        envelope_grid.addWidget(self.envelope_stamp_color_combo, 0, 5)
        envelope_grid.setColumnStretch(1, 1)
        envelope_grid.setColumnStretch(3, 1)

        envelope_hint = QLabel("右中央に配置します。2つ目も入力すると上下2段で印刷します。")
        envelope_hint.setObjectName("softHint")
        envelope_hint.setWordWrap(True)
        envelope_grid.addWidget(envelope_hint, 1, 0, 1, 6)

        self.postage_stamp_combo = QComboBox()
        self.postage_stamp_combo.addItem("あり", True)
        self.postage_stamp_combo.addItem("なし", False)
        self.sender_list_combo = QComboBox()
        self.sender_list_combo.addItem("あり", True)
        self.sender_list_combo.addItem("なし", False)

        self.postage_stamp_options_box = QGroupBox("料金後納")
        postage_options_grid = QGridLayout(self.postage_stamp_options_box)
        postage_options_grid.setContentsMargins(6, 8, 6, 6)
        postage_options_grid.setHorizontalSpacing(8)
        postage_options_grid.setVerticalSpacing(6)
        postage_options_grid.addWidget(QLabel("表示"), 0, 0)
        postage_options_grid.addWidget(self.postage_stamp_combo, 0, 1)
        postage_options_grid.setColumnStretch(1, 1)

        self.fixed_layout_options_box = QGroupBox("固定印字レイアウト")
        fixed_layout_grid = QGridLayout(self.fixed_layout_options_box)
        fixed_layout_grid.setContentsMargins(6, 8, 6, 6)
        fixed_layout_grid.setHorizontalSpacing(8)
        fixed_layout_grid.setVerticalSpacing(6)

        self.sender_list_font_scale_spin = QSpinBox()
        self.sender_list_font_scale_spin.setRange(50, 200)
        self.sender_list_font_scale_spin.setSuffix(" %")

        self.pbase_font_combo = QFontComboBox()
        self.pbase_font_combo.setCurrentFont(QFont(get_pbase_logo_font_family()))
        self.pbase_font_size_spin = QDoubleSpinBox()
        self.pbase_font_size_spin.setRange(6.0, 48.0)
        self.pbase_font_size_spin.setDecimals(1)
        self.pbase_font_size_spin.setSingleStep(0.5)
        self.pbase_font_size_spin.setSuffix(" pt")
        self.pbase_offset_x_spin = QSpinBox()
        self.pbase_offset_x_spin.setRange(-50, 50)
        self.pbase_offset_x_spin.setSuffix(" mm")
        self.pbase_offset_y_spin = QSpinBox()
        self.pbase_offset_y_spin.setRange(-50, 50)
        self.pbase_offset_y_spin.setSuffix(" mm")

        self.qr_offset_x_spin = QSpinBox()
        self.qr_offset_x_spin.setRange(-50, 50)
        self.qr_offset_x_spin.setSuffix(" mm")
        self.qr_offset_y_spin = QSpinBox()
        self.qr_offset_y_spin.setRange(-50, 50)
        self.qr_offset_y_spin.setSuffix(" mm")

        self.official_hp_offset_x_spin = QSpinBox()
        self.official_hp_offset_x_spin.setRange(-50, 50)
        self.official_hp_offset_x_spin.setSuffix(" mm")
        self.official_hp_offset_y_spin = QSpinBox()
        self.official_hp_offset_y_spin.setRange(-50, 50)
        self.official_hp_offset_y_spin.setSuffix(" mm")

        self.bar_offset_x_spin = QSpinBox()
        self.bar_offset_x_spin.setRange(-50, 50)
        self.bar_offset_x_spin.setSuffix(" mm")
        self.bar_offset_y_spin = QSpinBox()
        self.bar_offset_y_spin.setRange(-50, 50)
        self.bar_offset_y_spin.setSuffix(" mm")

        self.postage_font_size_spin = QDoubleSpinBox()
        self.postage_font_size_spin.setRange(6.0, 24.0)
        self.postage_font_size_spin.setDecimals(1)
        self.postage_font_size_spin.setSingleStep(0.5)
        self.postage_font_size_spin.setSuffix(" pt")
        self.postage_offset_x_spin = QSpinBox()
        self.postage_offset_x_spin.setRange(-50, 50)
        self.postage_offset_x_spin.setSuffix(" mm")
        self.postage_offset_y_spin = QSpinBox()
        self.postage_offset_y_spin.setRange(-50, 50)
        self.postage_offset_y_spin.setSuffix(" mm")

        fixed_layout_grid.addWidget(QLabel("店舗一覧 文字倍率"), 0, 0)
        fixed_layout_grid.addWidget(self.sender_list_font_scale_spin, 0, 1)
        fixed_layout_grid.addWidget(QLabel("P-BASE フォント"), 1, 0)
        fixed_layout_grid.addWidget(self.pbase_font_combo, 1, 1, 1, 2)
        fixed_layout_grid.addWidget(QLabel("サイズ"), 1, 3)
        fixed_layout_grid.addWidget(self.pbase_font_size_spin, 1, 4)
        fixed_layout_grid.addWidget(QLabel("X"), 1, 5)
        fixed_layout_grid.addWidget(self.pbase_offset_x_spin, 1, 6)
        fixed_layout_grid.addWidget(QLabel("Y"), 1, 7)
        fixed_layout_grid.addWidget(self.pbase_offset_y_spin, 1, 8)
        fixed_layout_grid.addWidget(QLabel("QR X"), 2, 0)
        fixed_layout_grid.addWidget(self.qr_offset_x_spin, 2, 1)
        fixed_layout_grid.addWidget(QLabel("Y"), 2, 2)
        fixed_layout_grid.addWidget(self.qr_offset_y_spin, 2, 3)
        fixed_layout_grid.addWidget(QLabel("公式HP X"), 3, 0)
        fixed_layout_grid.addWidget(self.official_hp_offset_x_spin, 3, 1)
        fixed_layout_grid.addWidget(QLabel("Y"), 3, 2)
        fixed_layout_grid.addWidget(self.official_hp_offset_y_spin, 3, 3)
        fixed_layout_grid.addWidget(QLabel("バー X"), 4, 0)
        fixed_layout_grid.addWidget(self.bar_offset_x_spin, 4, 1)
        fixed_layout_grid.addWidget(QLabel("Y"), 4, 2)
        fixed_layout_grid.addWidget(self.bar_offset_y_spin, 4, 3)
        fixed_layout_grid.addWidget(QLabel("料金後納 サイズ"), 5, 0)
        fixed_layout_grid.addWidget(self.postage_font_size_spin, 5, 1)
        fixed_layout_grid.addWidget(QLabel("X"), 5, 2)
        fixed_layout_grid.addWidget(self.postage_offset_x_spin, 5, 3)
        fixed_layout_grid.addWidget(QLabel("Y"), 5, 4)
        fixed_layout_grid.addWidget(self.postage_offset_y_spin, 5, 5)
        fixed_layout_grid.setColumnStretch(1, 1)
        fixed_layout_grid.setColumnStretch(4, 1)

        reference_grid.addWidget(QLabel("差出人一覧"), 0, 0)
        reference_grid.addWidget(self.sender_list_combo, 0, 1)
        reference_grid.setColumnStretch(1, 1)

        reference_hint = QLabel("チェックを付けた店舗は、差出人一覧の □ を ■ で表示します。")
        reference_hint.setObjectName("softHint")
        reference_hint.setWordWrap(True)
        reference_grid.addWidget(reference_hint, 1, 0, 1, 6)

        reference_grid.addWidget(QLabel("■にする店舗"), 2, 0, 1, 6)
        self.sender_store_checks: Dict[str, QCheckBox] = {}
        for index, option in enumerate(CHOU3_STORE_MARKER_OPTIONS):
            checkbox = QCheckBox(option.label)
            self.sender_store_checks[option.key] = checkbox
            reference_grid.addWidget(checkbox, 3 + (index // 3), (index % 3) * 2, 1, 2)

        button_bar, button_row = self._create_action_bar()
        self.btn_print_all = QPushButton("一括印刷")
        self.btn_print_review = QPushButton("レビュー表示で1枚ずつ印刷")
        self.btn_print_all.setObjectName("accentButton")
        self.btn_print_review.setObjectName("accentButton")
        button_row.addWidget(self.btn_print_all)
        button_row.addWidget(self.btn_print_review)

        inner.addWidget(self.chk_manual_feed)
        inner.addWidget(button_bar)
        layout.addWidget(box)

        self.btn_print_all.clicked.connect(self.print_all)
        self.btn_print_review.clicked.connect(self.print_review_mode)
        self.postage_stamp_combo.currentIndexChanged.connect(self._on_fixed_print_options_changed)
        self.sender_list_combo.currentIndexChanged.connect(self._on_fixed_print_options_changed)
        self.envelope_stamp_text1_edit.textChanged.connect(self.update_preview)
        self.envelope_stamp_text2_edit.textChanged.connect(self.update_preview)
        self.envelope_stamp_color_combo.currentIndexChanged.connect(self.update_preview)
        for checkbox in self.sender_store_checks.values():
            checkbox.stateChanged.connect(self.update_preview)
        self.sender_list_font_scale_spin.valueChanged.connect(self.update_preview)
        self.pbase_font_combo.currentFontChanged.connect(lambda _font: self.update_preview())
        self.pbase_font_size_spin.valueChanged.connect(self.update_preview)
        self.pbase_offset_x_spin.valueChanged.connect(self.update_preview)
        self.pbase_offset_y_spin.valueChanged.connect(self.update_preview)
        self.qr_offset_x_spin.valueChanged.connect(self.update_preview)
        self.qr_offset_y_spin.valueChanged.connect(self.update_preview)
        self.official_hp_offset_x_spin.valueChanged.connect(self.update_preview)
        self.official_hp_offset_y_spin.valueChanged.connect(self.update_preview)
        self.bar_offset_x_spin.valueChanged.connect(self.update_preview)
        self.bar_offset_y_spin.valueChanged.connect(self.update_preview)
        self.postage_font_size_spin.valueChanged.connect(self.update_preview)
        self.postage_offset_x_spin.valueChanged.connect(self.update_preview)
        self.postage_offset_y_spin.valueChanged.connect(self.update_preview)

        settings_box = QGroupBox("設定ファイル")
        settings_outer = QVBoxLayout(settings_box)
        settings_outer.setContentsMargins(4, 8, 4, 2)
        settings_outer.setSpacing(8)
        settings_bar, settings_inner = self._create_action_bar()
        self.btn_save_settings = QPushButton("設定を保存")
        self.btn_load_settings = QPushButton("設定を読込")
        settings_inner.addWidget(self.btn_save_settings)
        settings_inner.addWidget(self.btn_load_settings)
        settings_outer.addWidget(settings_bar)
        layout.addWidget(settings_box)

        self.btn_save_settings.clicked.connect(self.save_settings)
        self.btn_load_settings.clicked.connect(self.load_settings)
        self._sync_fixed_print_controls()

    def _apply_default_values(self) -> None:
        self.preset_combo.setCurrentIndex(0)
        self.offset_x_spin.setValue(0)
        self.offset_y_spin.setValue(0)
        self.postal_x_spin.setValue(0)
        self.postal_y_spin.setValue(0)
        self.address_x_spin.setValue(0)
        self.address_y_spin.setValue(0)
        self.name_x_spin.setValue(0)
        self.name_y_spin.setValue(-15)
        self.font_postal_spin.setValue(14)
        self.font_address_spin.setValue(DEFAULT_ADDRESS_FONT_PT)
        self.font_name_spin.setValue(18)
        self.sender_list_font_scale_spin.setValue(int(round(CHOU3_SENDER_LIST_FONT_SCALE * 100)))
        self.pbase_font_combo.setCurrentFont(QFont(get_pbase_logo_font_family()))
        self.pbase_font_size_spin.setValue(PBASE_LOGO_DEFAULT_FONT_SIZE_PT)
        self.pbase_offset_x_spin.setValue(4)
        self.pbase_offset_y_spin.setValue(int(CHOU3_BRAND_BLOCK_OFFSET_Y_MM))
        self.qr_offset_x_spin.setValue(0)
        self.qr_offset_y_spin.setValue(int(CHOU3_BRAND_BLOCK_OFFSET_Y_MM))
        self.official_hp_offset_x_spin.setValue(0)
        self.official_hp_offset_y_spin.setValue(int(CHOU3_OFFICIAL_HP_OFFSET_Y_MM))
        self.bar_offset_x_spin.setValue(4)
        self.bar_offset_y_spin.setValue(int(CHOU3_BRAND_BLOCK_OFFSET_Y_MM))
        self.postage_font_size_spin.setValue(CHOU3_POSTAGE_STAMP_DEFAULT_FONT_SIZE_PT)
        self.postage_offset_x_spin.setValue(0)
        self.postage_offset_y_spin.setValue(0)
        self.postage_stamp_combo.setCurrentIndex(0)
        self.sender_list_combo.setCurrentIndex(0)
        self.envelope_stamp_text1_edit.clear()
        self.envelope_stamp_text2_edit.clear()
        self.envelope_stamp_color_combo.setCurrentIndex(0)
        for checkbox in self.sender_store_checks.values():
            checkbox.setChecked(False)
        self.on_preset_changed()

    def on_preset_changed(self) -> None:
        idx = self.preset_combo.currentIndex()
        preset = PRESETS[idx]
        is_custom = idx == len(PRESETS) - 1
        self.paper_w_spin.setEnabled(is_custom)
        self.paper_h_spin.setEnabled(is_custom)

        if not is_custom:
            self.paper_w_spin.blockSignals(True)
            self.paper_h_spin.blockSignals(True)
            try:
                self.paper_w_spin.setValue(int(preset.width_mm))
                self.paper_h_spin.setValue(int(preset.height_mm))
            finally:
                self.paper_w_spin.blockSignals(False)
                self.paper_h_spin.blockSignals(False)

        self._sync_fixed_print_controls()
        self.update_preview()

    def selected_index(self) -> int:
        if self.table.rowCount() == 0:
            return -1
        selected = self.table.currentRow()
        return selected if selected >= 0 else 0

    def current_recipient(self) -> Optional[Recipient]:
        idx = self.selected_index()
        if idx < 0 or idx >= len(self.recipients):
            return None
        return self.recipients[idx]

    def _postage_stamp_enabled(self) -> bool:
        return bool(self.postage_stamp_combo.currentData())

    def _sender_list_enabled(self) -> bool:
        return bool(self.sender_list_combo.currentData())

    def _selected_sender_store_keys(self) -> List[str]:
        return [key for key, checkbox in self.sender_store_checks.items() if checkbox.isChecked()]

    def _sender_list_layout_options(self) -> Chou3SenderListLayoutOptions:
        return Chou3SenderListLayoutOptions(
            font_scale=float(self.sender_list_font_scale_spin.value()) / 100.0,
            offset_x_mm=CHOU3_SENDER_LIST_OFFSET_X_MM,
            offset_y_mm=CHOU3_SENDER_LIST_OFFSET_Y_MM,
        )

    def _brand_layout_options(self) -> Chou3BrandLayoutOptions:
        return Chou3BrandLayoutOptions(
            logo_font_family=self.pbase_font_combo.currentFont().family(),
            logo_font_size_pt=float(self.pbase_font_size_spin.value()),
            logo_offset_x_mm=float(self.pbase_offset_x_spin.value()),
            logo_offset_y_mm=float(self.pbase_offset_y_spin.value()),
            underline_offset_x_mm=float(self.bar_offset_x_spin.value()),
            underline_offset_y_mm=float(self.bar_offset_y_spin.value()),
            qr_offset_x_mm=float(self.qr_offset_x_spin.value()),
            qr_offset_y_mm=float(self.qr_offset_y_spin.value()),
            official_hp_offset_x_mm=float(self.official_hp_offset_x_spin.value()),
            official_hp_offset_y_mm=float(self.official_hp_offset_y_spin.value()),
        )

    def _postage_stamp_layout_options(self) -> Chou3PostageStampLayoutOptions:
        return Chou3PostageStampLayoutOptions(
            font_size_pt=float(self.postage_font_size_spin.value()),
            offset_x_mm=float(self.postage_offset_x_spin.value()),
            offset_y_mm=float(self.postage_offset_y_spin.value()),
        )

    def _envelope_stamp_texts(self) -> List[str]:
        return sanitize_envelope_stamp_texts(
            [
                self.envelope_stamp_text1_edit.text(),
                self.envelope_stamp_text2_edit.text(),
            ]
        )

    def _envelope_stamp_color_key(self) -> str:
        return normalize_envelope_stamp_color_key(str(self.envelope_stamp_color_combo.currentData()))

    def _sync_fixed_print_controls(self) -> None:
        is_long3 = "長3" in self.preset_combo.currentText()
        self.reference_print_box.setEnabled(is_long3)
        self.fixed_layout_options_box.setEnabled(is_long3)
        self.postage_stamp_options_box.setEnabled(is_long3)
        self.envelope_stamp_box.setEnabled(supports_envelope_stamps(self.preset_combo.currentText()))
        sender_list_enabled = is_long3 and self._sender_list_enabled()
        for checkbox in self.sender_store_checks.values():
            checkbox.setEnabled(sender_list_enabled)

    def _on_fixed_print_options_changed(self) -> None:
        self._sync_fixed_print_controls()
        self.update_preview()

    def update_preview(self) -> None:
        recipient = self.current_recipient()

        self.preview.set_state(
            recipient=recipient,
            paper_width=float(self.paper_w_spin.value()),
            paper_height=float(self.paper_h_spin.value()),
            offset_x=float(self.offset_x_spin.value()),
            offset_y=float(self.offset_y_spin.value()),
            postal_offset_x=float(self.postal_x_spin.value()),
            postal_offset_y=float(self.postal_y_spin.value()),
            address_offset_x=float(self.address_x_spin.value()),
            address_offset_y=float(self.address_y_spin.value()),
            name_offset_x=float(self.name_x_spin.value()),
            name_offset_y=float(self.name_y_spin.value()),
            font_postal=self.font_postal_spin.value(),
            font_address=self.font_address_spin.value(),
            font_name=self.font_name_spin.value(),
            preset_name=self.preset_combo.currentText(),
            show_postage_stamp=self._postage_stamp_enabled(),
            show_sender_list=self._sender_list_enabled(),
            filled_sender_stores=self._selected_sender_store_keys(),
            envelope_stamp_texts=self._envelope_stamp_texts(),
            envelope_stamp_color_key=self._envelope_stamp_color_key(),
            sender_list_layout=self._sender_list_layout_options(),
            brand_layout=self._brand_layout_options(),
            postage_stamp_layout=self._postage_stamp_layout_options(),
        )

        idx = self.selected_index()
        if recipient is None:
            self.status_label.setText("宛先一覧へデータを取り込んでください")
        else:
            self.status_label.setText(f"プレビュー: {idx + 1} / {len(self.recipients)}")

    def load_csv(self) -> None:
        path, _ = QFileDialog.getOpenFileName(self, "CSVを選択", "", "CSV Files (*.csv)")
        if not path:
            return

        try:
            rows = self._read_csv_fallback(Path(path))
        except Exception as exc:
            QMessageBox.critical(self, "読込エラー", f"CSVの読み込みに失敗しました\n{exc}")
            return

        recipients = self._convert_rows(rows)
        if not recipients:
            QMessageBox.warning(
                self,
                "データなし",
                "読み込める宛先がありません。列名は『郵便番号,住所,氏名』か『postal_code,address,name』を推奨します。",
            )
            return

        self.recipients = recipients
        self.refresh_table()
        self.table.selectRow(0)
        self.update_preview()

    def load_excel(self) -> None:
        path, _ = QFileDialog.getOpenFileName(
            self,
            "Excelを選択",
            "",
            "Excel Files (*.xlsx *.xlsm)",
        )
        if not path:
            return

        try:
            rows = self._read_excel_rows(Path(path))
        except Exception as exc:
            QMessageBox.critical(self, "読込エラー", f"Excelの読み込みに失敗しました\n{exc}")
            return

        recipients = self._convert_rows(rows)
        if not recipients:
            QMessageBox.warning(
                self,
                "データなし",
                "読み込める宛先がありません。1行目に『郵便番号,住所,氏名』を推奨します。",
            )
            return

        self.recipients = recipients
        self.refresh_table()
        self.table.selectRow(0)
        self.update_preview()

    def _read_csv_fallback(self, path: Path) -> List[dict]:
        last_error: Optional[Exception] = None
        for encoding in ("utf-8-sig", "cp932", "utf-8"):
            try:
                with path.open("r", encoding=encoding, newline="") as f:
                    return list(csv.DictReader(f))
            except Exception as exc:
                last_error = exc
        if last_error:
            raise last_error
        raise RuntimeError("CSV読込に失敗しました")

    def _convert_rows(self, rows: List[dict]) -> List[Recipient]:
        out: List[Recipient] = []
        for row in rows:
            postal = (row.get("郵便番号") or row.get("postal_code") or "").strip()
            address = (row.get("住所") or row.get("address") or "").strip()
            name = (row.get("氏名") or row.get("name") or "").strip()

            # Fallback: if no named columns exist, use first three values.
            if not any([postal, address, name]) and row:
                vals = list(row.values())
                while len(vals) < 3:
                    vals.append("")
                postal, address, name = [str(v).strip() for v in vals[:3]]

            if not any([postal, address, name]):
                continue
            out.append(Recipient(postal_code=postal, address=address, name=name))
        return out

    def _read_excel_rows(self, path: Path) -> List[dict]:
        wb = load_workbook(path, read_only=True, data_only=True)
        try:
            ws = wb.active
            all_rows = list(ws.iter_rows(values_only=True))
            if not all_rows:
                return []

            headers = [str(v).strip() if v is not None else "" for v in all_rows[0]]
            header_map: Dict[str, int] = {h: i for i, h in enumerate(headers) if h}

            postal_idx = header_map.get("郵便番号", header_map.get("postal_code"))
            address_idx = header_map.get("住所", header_map.get("address"))
            name_idx = header_map.get("氏名", header_map.get("name"))
            has_header = postal_idx is not None or address_idx is not None or name_idx is not None

            data_rows = all_rows[1:] if has_header else all_rows
            out: List[dict] = []
            for row in data_rows:
                values = ["" if v is None else str(v).strip() for v in row]
                if has_header:
                    record = {
                        "郵便番号": values[postal_idx] if postal_idx is not None and postal_idx < len(values) else "",
                        "住所": values[address_idx] if address_idx is not None and address_idx < len(values) else "",
                        "氏名": values[name_idx] if name_idx is not None and name_idx < len(values) else "",
                    }
                else:
                    while len(values) < 3:
                        values.append("")
                    record = {"郵便番号": values[0], "住所": values[1], "氏名": values[2]}
                out.append(record)
            return out
        finally:
            wb.close()

    def refresh_table(self) -> None:
        self._is_refreshing_table = True
        self.table.blockSignals(True)
        try:
            self.table.setRowCount(len(self.recipients))
            for r, rec in enumerate(self.recipients):
                checked_item = QTableWidgetItem()
                checked_item.setFlags(Qt.ItemIsUserCheckable | Qt.ItemIsEnabled | Qt.ItemIsSelectable)
                checked_item.setCheckState(Qt.Unchecked)
                self.table.setItem(r, 0, checked_item)
                self.table.setItem(r, 1, QTableWidgetItem(rec.postal_code))
                self.table.setItem(r, 2, QTableWidgetItem(rec.address))
                self.table.setItem(r, 3, QTableWidgetItem(rec.name))

            self.table.resizeColumnsToContents()
            self.table.setColumnWidth(0, 52)
        finally:
            self.table.blockSignals(False)
            self._is_refreshing_table = False

    def on_table_item_changed(self, item: QTableWidgetItem) -> None:
        if self._is_refreshing_table:
            return

        if item.column() == 0:
            return

        row = item.row()
        if row < 0 or row >= len(self.recipients):
            return

        postal_item = self.table.item(row, 1)
        address_item = self.table.item(row, 2)
        name_item = self.table.item(row, 3)

        postal = normalize_postal(postal_item.text()) if postal_item else ""
        address = address_item.text().strip() if address_item else ""
        name = name_item.text().strip() if name_item else ""

        if postal_item and postal_item.text() != postal:
            self.table.blockSignals(True)
            try:
                postal_item.setText(postal)
            finally:
                self.table.blockSignals(False)

        self.recipients[row] = Recipient(postal_code=postal, address=address, name=name)
        self.update_preview()

    def delete_checked_recipients(self) -> None:
        checked_rows = [
            row
            for row in range(self.table.rowCount())
            if self.table.item(row, 0) is not None and self.table.item(row, 0).checkState() == Qt.Checked
        ]
        if not checked_rows:
            QMessageBox.information(self, "情報", "削除する行にチェックを付けてください。")
            return

        result = QMessageBox.question(
            self,
            "チェック行を削除",
            f"{len(checked_rows)} 件の宛先を削除します。よろしいですか？",
            QMessageBox.Yes | QMessageBox.Cancel,
            QMessageBox.Yes,
        )
        if result != QMessageBox.Yes:
            return

        checked_row_set = set(checked_rows)
        self.recipients = [rec for index, rec in enumerate(self.recipients) if index not in checked_row_set]
        self.refresh_table()
        if self.recipients:
            self.table.selectRow(min(checked_rows[0], len(self.recipients) - 1))
        else:
            self.table.clearSelection()
        self.update_preview()

    def import_dropped_text(self, text: str) -> None:
        new_items, errors = self._parse_dropped_text(text)
        if not new_items:
            msg = QMessageBox(self)
            msg.setIcon(QMessageBox.Warning)
            msg.setWindowTitle("取込できませんでした")
            msg.setText("ドロップ文字列から宛先を読み取れませんでした。")
            msg.setInformativeText("郵便番号・住所・氏名の順で並んでいるか確認してください。")
            if errors:
                msg.setDetailedText(self._format_drop_errors(errors))
            msg.exec()
            return

        mode = self._ask_drop_import_mode()
        if mode == "cancel":
            return

        if not self._confirm_drop_import(mode, len(new_items), errors):
            return

        if mode == "replace":
            self.recipients = list(new_items)
        else:
            self.recipients.extend(new_items)

        self.refresh_table()
        row_to_select = 0 if mode == "replace" else max(0, len(self.recipients) - len(new_items))
        self.table.selectRow(row_to_select)
        self.update_preview()

        result_title = "取込完了"
        result_text = (
            f"{len(new_items)} 件を取り込みました。\n"
            f"方式: {'置換' if mode == 'replace' else '追記'}"
        )
        if errors:
            result_text += f"\n読み取り不可: {len(errors)} 行"

        done = QMessageBox(self)
        done.setIcon(QMessageBox.Information)
        done.setWindowTitle(result_title)
        done.setText(result_text)
        if errors:
            done.setInformativeText("詳細は「詳細の表示」を開いて確認できます。")
            done.setDetailedText(self._format_drop_errors(errors))
        done.exec()

    def _ask_drop_import_mode(self) -> str:
        msg = QMessageBox(self)
        msg.setWindowTitle("取り込み方法")
        msg.setText("宛先一覧への反映方法を選んでください。")
        btn_replace = msg.addButton("一覧を置換", QMessageBox.AcceptRole)
        btn_append = msg.addButton("一覧に追記", QMessageBox.ActionRole)
        msg.addButton("キャンセル", QMessageBox.RejectRole)
        msg.exec()

        clicked = msg.clickedButton()
        if clicked is btn_replace:
            return "replace"
        if clicked is btn_append:
            return "append"
        return "cancel"

    def _confirm_drop_import(self, mode: str, success_count: int, errors: List[DropParseError]) -> bool:
        mode_label = "一覧を置換" if mode == "replace" else "一覧に追記"
        msg = QMessageBox(self)
        msg.setIcon(QMessageBox.Question)
        msg.setWindowTitle("取り込み前レビュー")
        msg.setText(
            f"この内容で取り込みますか？\n"
            f"成功見込み: {success_count} 件\n"
            f"読み取り不可: {len(errors)} 行\n"
            f"反映方式: {mode_label}"
        )
        msg.setInformativeText("問題なければ「取り込む」を押してください。")
        btn_import = msg.addButton("取り込む", QMessageBox.AcceptRole)
        msg.addButton("戻る", QMessageBox.RejectRole)
        if errors:
            msg.setDetailedText(self._format_drop_errors(errors))
        msg.exec()
        return msg.clickedButton() is btn_import

    def _format_drop_errors(self, errors: List[DropParseError]) -> str:
        lines: List[str] = []
        for err in errors:
            lines.append(f"{err.line_no}行目: {err.reason}")
            lines.append(f"  元データ: {err.line_text}")
        lines.append("")
        lines.append("修正のコツ:")
        lines.append("  郵便番号<TAB>住所<TAB>氏名 の順にすると安定して読み取れます。")
        return "\n".join(lines)

    def _parse_dropped_text(self, text: str) -> tuple[List[Recipient], List[DropParseError]]:
        out: List[Recipient] = []
        errors: List[DropParseError] = []
        lines = [line.strip() for line in text.replace("\r\n", "\n").split("\n") if line.strip()]
        for i, line in enumerate(lines, start=1):
            rec, reason = self._parse_single_dropped_line(line)
            if rec:
                out.append(rec)
            else:
                errors.append(DropParseError(line_no=i, line_text=line, reason=reason or "形式不明"))
        return out, errors

    def _parse_single_dropped_line(self, line: str) -> tuple[Optional[Recipient], Optional[str]]:
        cols: List[str]

        if "\t" in line:
            cols = [c.strip() for c in line.split("\t") if c.strip()]
        elif "," in line:
            try:
                cols = [c.strip() for c in next(csv.reader([line])) if c.strip()]
            except Exception:
                cols = [c.strip() for c in line.split(",") if c.strip()]
        else:
            m = re.match(r"^(\d{3}[-\u2212\u30fc\uff0d]?\d{4})\s+(.+)$", line)
            if not m:
                return None, "先頭の郵便番号を判定できませんでした"
            postal = normalize_postal(m.group(1))
            rest = m.group(2).strip()
            tokens = [t for t in re.split(r"[\s\u3000]+", rest) if t]
            if len(tokens) >= 2:
                name = " ".join(tokens[-2:])
                address = " ".join(tokens[:-2])
            else:
                address = rest
                name = ""
            return Recipient(postal_code=postal, address=address, name=name), None

        if not cols:
            return None, "列が見つかりませんでした"

        if cols[0] in {"郵便番号", "postal_code"}:
            return None, "ヘッダー行です"

        postal = normalize_postal(cols[0])
        if not POSTAL_RE.match(postal):
            # First column is not postal code-like; skip noisy lines.
            return None, "1列目が郵便番号形式ではありません"

        if len(cols) == 1:
            return Recipient(postal_code=postal, address="", name=""), None
        if len(cols) == 2:
            return Recipient(postal_code=postal, address=cols[1], name=""), None

        address = " ".join(cols[1:-1]).strip()
        name = cols[-1].strip()
        return Recipient(postal_code=postal, address=address, name=name), None

    def save_sample_csv(self) -> None:
        out_path, _ = QFileDialog.getSaveFileName(
            self,
            "CSV見本を保存",
            "sample_addresses.csv",
            "CSV Files (*.csv)",
        )
        if not out_path:
            return

        try:
            with Path(out_path).open("w", encoding="utf-8-sig", newline="") as f:
                writer = csv.writer(f)
                writer.writerow(["郵便番号", "住所", "氏名"])
                writer.writerow(["100-0001", "東京都千代田区千代田1-1", "山田 太郎 様"])
                writer.writerow(["460-0008", "愛知県名古屋市中区栄3-1-1", "鈴木 花子 様"])
        except Exception as exc:
            QMessageBox.critical(self, "保存エラー", f"CSV見本の保存に失敗しました\n{exc}")
            return

        QMessageBox.information(self, "保存完了", "CSV見本を保存しました。")

    def move_prev(self) -> None:
        idx = self.selected_index()
        if idx > 0:
            self.table.selectRow(idx - 1)
            self.update_preview()

    def move_next(self) -> None:
        idx = self.selected_index()
        if idx < len(self.recipients) - 1:
            self.table.selectRow(idx + 1)
            self.update_preview()

    def _setup_printer_layout(self, printer: QPrinter) -> None:
        page_size = QPageSize(
            QSizeF(float(self.paper_w_spin.value()), float(self.paper_h_spin.value())),
            QPageSize.Millimeter,
            "custom-mail-size",
        )
        layout = QPageLayout(
            page_size,
            QPageLayout.Portrait,
            QMarginsF(0, 0, 0, 0),
            QPageLayout.Millimeter,
        )
        printer.setPageLayout(layout)

    def _draw_chou3_fixed_print_overlay(self, painter: QPainter, printer: QPrinter) -> None:
        if "長3" not in self.preset_combo.currentText():
            return

        show_postage_stamp = self._postage_stamp_enabled()
        show_sender_list = self._sender_list_enabled()
        if not show_postage_stamp and not show_sender_list:
            return

        scale = printer.logicalDpiY() / 25.4

        if show_sender_list:
            draw_chou3_sender_text_overlay(
                painter,
                0.0,
                0.0,
                scale,
                set(self._selected_sender_store_keys()),
                QColor(24, 24, 24),
                QColor(24, 24, 24),
                self._sender_list_layout_options(),
                self._brand_layout_options(),
            )

        if show_postage_stamp:
            draw_chou3_postage_stamp(
                painter,
                0.0,
                0.0,
                scale,
                QColor(24, 24, 24),
                self._postage_stamp_layout_options(),
            )

    def _draw_envelope_stamp_overlay(self, painter: QPainter, printer: QPrinter) -> None:
        draw_envelope_stamps(
            painter,
            0.0,
            0.0,
            printer.logicalDpiY() / 25.4,
            self.preset_combo.currentText(),
            float(self.paper_w_spin.value()),
            float(self.paper_h_spin.value()),
            self._envelope_stamp_texts(),
            self._envelope_stamp_color_key(),
        )

    def _draw_recipient(self, painter: QPainter, recipient: Recipient, printer: QPrinter) -> None:
        dpi_x = printer.logicalDpiX()
        dpi_y = printer.logicalDpiY()
        is_long3 = "長3" in self.preset_combo.currentText()

        def mm_to_px_x(mm: float) -> float:
            return mm * dpi_x / 25.4

        def mm_to_px_y(mm: float) -> float:
            return mm * dpi_y / 25.4

        postal_pos, address_pos, name_pos = get_text_positions_mm(
            self.preset_combo.currentText(),
            float(self.offset_x_spin.value()),
            float(self.offset_y_spin.value()),
            float(self.postal_x_spin.value()),
            float(self.postal_y_spin.value()),
            float(self.address_x_spin.value()),
            float(self.address_y_spin.value()),
            float(self.name_x_spin.value()),
            float(self.name_y_spin.value()),
        )
        x_postal, y_postal = postal_pos
        x_address, y_address = address_pos
        x_name, y_name = name_pos

        painter.save()
        if is_long3:
            painter.translate(0.0, float(self.paper_h_spin.value()) * (dpi_y / 25.4))
            painter.rotate(-90)

        self._draw_chou3_fixed_print_overlay(painter, printer)
        self._draw_envelope_stamp_overlay(painter, printer)

        painter.setPen(Qt.black)

        painter.setFont(QFont("Yu Gothic UI", self.font_postal_spin.value()))
        painter.drawText(mm_to_px_x(x_postal), mm_to_px_y(y_postal), recipient.postal_code)

        address_layout = build_address_layout(
            recipient.address,
            self.preset_combo.currentText(),
            float(self.paper_w_spin.value()),
            x_address,
            "Yu Gothic UI",
            self.font_address_spin.value(),
            dpi_x / 25.4,
            dpi_y / 25.4,
            printer,
        )
        name_line_gap_mm = get_text_line_gap_mm(
            "Yu Gothic UI",
            float(self.font_name_spin.value()),
            dpi_y / 25.4,
            printer,
        )
        name_gap_mm = max(address_layout.line_gap_mm, name_line_gap_mm)
        painter.setFont(build_font("Yu Gothic UI", address_layout.font_size))
        for i, line in enumerate(address_layout.lines):
            painter.drawText(
                mm_to_px_x(x_address),
                mm_to_px_y(y_address + i * address_layout.line_gap_mm),
                line,
            )

        name_baseline_y_mm = get_name_baseline_y_mm(
            y_address,
            len(address_layout.lines),
            address_layout.line_gap_mm,
            name_gap_mm,
            y_name,
            "Yu Gothic UI",
            float(self.font_name_spin.value()),
            dpi_y / 25.4,
            printer,
        )
        painter.setFont(build_font("Yu Gothic UI", self.font_name_spin.value(), QFont.Bold))
        painter.drawText(
            mm_to_px_x(x_name),
            mm_to_px_y(name_baseline_y_mm),
            format_recipient_name(recipient.name),
        )
        painter.restore()

    def _confirm_manual_feed(self, index: int, total: int) -> bool:
        if not self.chk_manual_feed.isChecked():
            return True

        result = QMessageBox.question(
            self,
            "手差し確認",
            f"{index} / {total} 枚目を印刷します。\n手差しトレイに用紙を1枚セットしたら『はい』を押してください。",
            QMessageBox.Yes | QMessageBox.Cancel,
            QMessageBox.Yes,
        )
        return result == QMessageBox.Yes

    def _confirm_batch_manual_feed(self, total: int) -> bool:
        if not self.chk_manual_feed.isChecked():
            return True

        result = QMessageBox.question(
            self,
            "手差し確認",
            f"{total} 枚を一括印刷します。\n必要枚数の用紙をセットしたら『はい』を押してください。",
            QMessageBox.Yes | QMessageBox.Cancel,
            QMessageBox.Yes,
        )
        return result == QMessageBox.Yes

    def print_current_only(self) -> None:
        recipient = self.current_recipient()
        if not recipient:
            QMessageBox.information(self, "情報", "印刷するデータがありません")
            return

        printer = QPrinter(QPrinter.HighResolution)
        self._setup_printer_layout(printer)

        dialog = QPrintDialog(printer, self)
        if dialog.exec() != QPrintDialog.Accepted:
            return

        if not self._confirm_manual_feed(self.selected_index() + 1, len(self.recipients)):
            return

        painter = QPainter()
        if not painter.begin(printer):
            QMessageBox.critical(self, "印刷エラー", "プリンタに接続できませんでした")
            return

        self._draw_recipient(painter, recipient, printer)
        painter.end()
        QMessageBox.information(self, "完了", "1枚の印刷が完了しました。")

    def print_all(self) -> None:
        if not self.recipients:
            QMessageBox.information(self, "情報", "印刷するデータがありません")
            return

        if not self._confirm_batch_manual_feed(len(self.recipients)):
            return

        printer = QPrinter(QPrinter.HighResolution)
        self._setup_printer_layout(printer)

        dialog = QPrintDialog(printer, self)
        if dialog.exec() != QPrintDialog.Accepted:
            return

        painter = QPainter()
        if not painter.begin(printer):
            QMessageBox.critical(self, "印刷エラー", "プリンタに接続できませんでした")
            return

        cancelled = False
        error_message: Optional[str] = None
        printed_count = 0
        for i, rec in enumerate(self.recipients, start=1):
            if i > 1:
                if not printer.newPage():
                    error_message = f"{i} 枚目のページ作成に失敗しました。"
                    break
            self._draw_recipient(painter, rec, printer)
            printed_count += 1

        if cancelled or error_message:
            printer.abort()
        painter.end()

        if error_message:
            QMessageBox.critical(self, "印刷エラー", error_message)
        elif cancelled:
            QMessageBox.information(self, "中止", f"一括印刷を中止しました。印刷済み: {printed_count} 枚")
        else:
            QMessageBox.information(self, "完了", f"一括印刷を終了しました。印刷枚数: {printed_count} 枚")

    def print_review_mode(self) -> None:
        if not self.recipients:
            QMessageBox.information(self, "情報", "印刷するデータがありません")
            return

        printer = QPrinter(QPrinter.HighResolution)
        self._setup_printer_layout(printer)

        dialog = QPrintDialog(printer, self)
        if dialog.exec() != QPrintDialog.Accepted:
            return

        painter = QPainter()
        if not painter.begin(printer):
            QMessageBox.critical(self, "印刷エラー", "プリンタに接続できませんでした")
            return

        first_page = True
        cancelled = False
        error_message: Optional[str] = None
        printed_count = 0
        for i, rec in enumerate(self.recipients, start=1):
            self.table.selectRow(i - 1)
            self.update_preview()

            msg = QMessageBox(self)
            msg.setWindowTitle("レビューしながら印刷")
            msg.setText(f"{i} / {len(self.recipients)}\n内容を確認して操作を選んでください")
            btn_print = msg.addButton("印刷", QMessageBox.AcceptRole)
            btn_skip = msg.addButton("スキップ", QMessageBox.DestructiveRole)
            msg.addButton("中止", QMessageBox.RejectRole)
            msg.exec()

            clicked = msg.clickedButton()
            if clicked is btn_skip:
                continue
            if clicked is not btn_print:
                cancelled = True
                break

            if not self._confirm_manual_feed(i, len(self.recipients)):
                cancelled = True
                break

            if not first_page:
                if not printer.newPage():
                    error_message = f"{i} 枚目のページ作成に失敗しました。"
                    break
            first_page = False
            self._draw_recipient(painter, rec, printer)
            printed_count += 1

        if cancelled or error_message:
            printer.abort()
        painter.end()

        if error_message:
            QMessageBox.critical(self, "印刷エラー", error_message)
        elif cancelled:
            QMessageBox.information(self, "中止", f"レビュー印刷を中止しました。印刷済み: {printed_count} 枚")
        elif printed_count == 0:
            QMessageBox.information(self, "情報", "印刷された宛先はありませんでした。")
        else:
            QMessageBox.information(self, "完了", f"レビュー印刷を終了しました。印刷枚数: {printed_count} 枚")

    def save_settings(self) -> None:
        out_path, _ = QFileDialog.getSaveFileName(
            self,
            "設定を保存",
            "print_settings.json",
            "JSON Files (*.json)",
        )
        if not out_path:
            return

        data = {
            "preset_index": self.preset_combo.currentIndex(),
            "paper_width_mm": self.paper_w_spin.value(),
            "paper_height_mm": self.paper_h_spin.value(),
            "offset_x_mm": self.offset_x_spin.value(),
            "offset_y_mm": self.offset_y_spin.value(),
            "postal_offset_x_mm": self.postal_x_spin.value(),
            "postal_offset_y_mm": self.postal_y_spin.value(),
            "address_offset_x_mm": self.address_x_spin.value(),
            "address_offset_y_mm": self.address_y_spin.value(),
            "name_offset_x_mm": self.name_x_spin.value(),
            "name_offset_y_mm": self.name_y_spin.value(),
            "font_postal": self.font_postal_spin.value(),
            "font_address": self.font_address_spin.value(),
            "font_name": self.font_name_spin.value(),
            "manual_feed_confirm": self.chk_manual_feed.isChecked(),
            "postage_stamp_enabled": self._postage_stamp_enabled(),
            "sender_list_enabled": self._sender_list_enabled(),
            "filled_sender_stores": self._selected_sender_store_keys(),
            "envelope_stamp_texts": self._envelope_stamp_texts(),
            "envelope_stamp_color": self._envelope_stamp_color_key(),
            "sender_list_font_scale_percent": self.sender_list_font_scale_spin.value(),
            "pbase_logo_font_family": self.pbase_font_combo.currentFont().family(),
            "pbase_logo_font_size_pt": self.pbase_font_size_spin.value(),
            "pbase_logo_offset_x_mm": self.pbase_offset_x_spin.value(),
            "pbase_logo_offset_y_mm": self.pbase_offset_y_spin.value(),
            "qr_offset_x_mm": self.qr_offset_x_spin.value(),
            "qr_offset_y_mm": self.qr_offset_y_spin.value(),
            "official_hp_offset_x_mm": self.official_hp_offset_x_spin.value(),
            "official_hp_offset_y_mm": self.official_hp_offset_y_spin.value(),
            "underline_offset_x_mm": self.bar_offset_x_spin.value(),
            "underline_offset_y_mm": self.bar_offset_y_spin.value(),
            "postage_stamp_font_size_pt": self.postage_font_size_spin.value(),
            "postage_stamp_offset_x_mm": self.postage_offset_x_spin.value(),
            "postage_stamp_offset_y_mm": self.postage_offset_y_spin.value(),
        }

        try:
            Path(out_path).write_text(
                json.dumps(data, ensure_ascii=False, indent=2),
                encoding="utf-8",
            )
        except Exception as exc:
            QMessageBox.critical(self, "保存エラー", f"設定保存に失敗しました\n{exc}")
            return

        QMessageBox.information(self, "保存完了", "設定を保存しました。")

    def load_settings(self) -> None:
        path, _ = QFileDialog.getOpenFileName(
            self,
            "設定を読込",
            "",
            "JSON Files (*.json)",
        )
        if not path:
            return

        try:
            data = json.loads(Path(path).read_text(encoding="utf-8"))
            self._apply_settings(data)
        except Exception as exc:
            QMessageBox.critical(self, "読込エラー", f"設定読込に失敗しました\n{exc}")
            return

        QMessageBox.information(self, "読込完了", "設定を読み込みました。")

    def _apply_settings(self, data: Dict) -> None:
        preset_index = int(data.get("preset_index", self.preset_combo.currentIndex()))
        preset_index = max(0, min(preset_index, self.preset_combo.count() - 1))
        self.preset_combo.setCurrentIndex(preset_index)

        self.paper_w_spin.setValue(int(data.get("paper_width_mm", self.paper_w_spin.value())))
        self.paper_h_spin.setValue(int(data.get("paper_height_mm", self.paper_h_spin.value())))
        self.offset_x_spin.setValue(int(data.get("offset_x_mm", self.offset_x_spin.value())))
        self.offset_y_spin.setValue(int(data.get("offset_y_mm", self.offset_y_spin.value())))
        self.postal_x_spin.setValue(int(data.get("postal_offset_x_mm", self.postal_x_spin.value())))
        self.postal_y_spin.setValue(int(data.get("postal_offset_y_mm", self.postal_y_spin.value())))
        self.address_x_spin.setValue(int(data.get("address_offset_x_mm", self.address_x_spin.value())))
        self.address_y_spin.setValue(int(data.get("address_offset_y_mm", self.address_y_spin.value())))
        self.name_x_spin.setValue(int(data.get("name_offset_x_mm", self.name_x_spin.value())))
        self.name_y_spin.setValue(int(data.get("name_offset_y_mm", self.name_y_spin.value())))
        self.font_postal_spin.setValue(int(data.get("font_postal", self.font_postal_spin.value())))
        self.font_address_spin.setValue(int(data.get("font_address", self.font_address_spin.value())))
        self.font_name_spin.setValue(int(data.get("font_name", self.font_name_spin.value())))
        self.sender_list_font_scale_spin.setValue(
            int(data.get("sender_list_font_scale_percent", self.sender_list_font_scale_spin.value()))
        )
        self.pbase_font_combo.setCurrentFont(QFont(str(data.get("pbase_logo_font_family", self.pbase_font_combo.currentFont().family()))))
        self.pbase_font_size_spin.setValue(float(data.get("pbase_logo_font_size_pt", self.pbase_font_size_spin.value())))
        self.pbase_offset_x_spin.setValue(int(data.get("pbase_logo_offset_x_mm", self.pbase_offset_x_spin.value())))
        self.pbase_offset_y_spin.setValue(int(data.get("pbase_logo_offset_y_mm", self.pbase_offset_y_spin.value())))
        legacy_brand_detail_offset_x = int(data.get("brand_detail_offset_x_mm", 0))
        legacy_brand_detail_offset_y = int(data.get("brand_detail_offset_y_mm", int(CHOU3_BRAND_BLOCK_OFFSET_Y_MM)))
        official_hp_default_offset_y = int(data.get("brand_detail_offset_y_mm", int(CHOU3_OFFICIAL_HP_OFFSET_Y_MM)))
        self.qr_offset_x_spin.setValue(int(data.get("qr_offset_x_mm", legacy_brand_detail_offset_x)))
        self.qr_offset_y_spin.setValue(int(data.get("qr_offset_y_mm", legacy_brand_detail_offset_y)))
        self.official_hp_offset_x_spin.setValue(int(data.get("official_hp_offset_x_mm", legacy_brand_detail_offset_x)))
        self.official_hp_offset_y_spin.setValue(int(data.get("official_hp_offset_y_mm", official_hp_default_offset_y)))
        self.bar_offset_x_spin.setValue(int(data.get("underline_offset_x_mm", legacy_brand_detail_offset_x)))
        self.bar_offset_y_spin.setValue(int(data.get("underline_offset_y_mm", legacy_brand_detail_offset_y)))
        self.postage_font_size_spin.setValue(
            float(data.get("postage_stamp_font_size_pt", self.postage_font_size_spin.value()))
        )
        self.postage_offset_x_spin.setValue(int(data.get("postage_stamp_offset_x_mm", self.postage_offset_x_spin.value())))
        self.postage_offset_y_spin.setValue(int(data.get("postage_stamp_offset_y_mm", self.postage_offset_y_spin.value())))

        self.chk_manual_feed.setChecked(bool(data.get("manual_feed_confirm", self.chk_manual_feed.isChecked())))
        self.postage_stamp_combo.setCurrentIndex(0 if bool(data.get("postage_stamp_enabled", True)) else 1)
        self.sender_list_combo.setCurrentIndex(0 if bool(data.get("sender_list_enabled", True)) else 1)
        envelope_stamp_texts = sanitize_envelope_stamp_texts(data.get("envelope_stamp_texts", []))
        self.envelope_stamp_text1_edit.setText(envelope_stamp_texts[0] if envelope_stamp_texts else "")
        self.envelope_stamp_text2_edit.setText(envelope_stamp_texts[1] if len(envelope_stamp_texts) > 1 else "")
        envelope_stamp_color = normalize_envelope_stamp_color_key(
            str(data.get("envelope_stamp_color", ENVELOPE_STAMP_DEFAULT_COLOR_KEY))
        )
        color_index = self.envelope_stamp_color_combo.findData(envelope_stamp_color)
        self.envelope_stamp_color_combo.setCurrentIndex(0 if color_index < 0 else color_index)
        selected_store_keys = set(data.get("filled_sender_stores", []))
        for legacy_key, expanded_keys in CHOU3_LEGACY_STORE_KEY_ALIASES.items():
            if legacy_key in selected_store_keys:
                selected_store_keys.discard(legacy_key)
                selected_store_keys.update(expanded_keys)
        for key, checkbox in self.sender_store_checks.items():
            checkbox.setChecked(key in selected_store_keys)
        self._sync_fixed_print_controls()
        self.update_preview()


def main() -> None:
    atexit.register(lambda: _append_startup_log("process exit"))
    _append_startup_log("main: enter")
    _append_startup_log("main: creating QApplication")
    app = QApplication(sys.argv)
    _append_startup_log("main: QApplication created")
    app.setStyle("Fusion")
    _append_startup_log("main: style set")
    app.setStyleSheet(build_app_stylesheet())
    _append_startup_log("main: stylesheet set")
    _append_startup_log("main: creating MainWindow")
    window = MainWindow()
    _append_startup_log("main: MainWindow created")
    window.show()
    _append_startup_log("main: window show called")
    exit_code = app.exec()
    _append_startup_log(f"main: app.exec returned exit_code={exit_code}")
    sys.exit(exit_code)


if __name__ == "__main__":
    main()
