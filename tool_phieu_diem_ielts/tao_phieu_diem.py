#!/usr/bin/env python3
"""
Công cụ tạo ảnh phiếu thông báo kết quả IELTS hàng loạt từ file Excel (.xlsx).

Hỗ trợ 3 chế độ:
1. Chạy hàng loạt từ Excel (--excel)
2. Tạo nhanh cho 1 học sinh (--name --listening --reading --writing --speaking)
3. Chế độ hỏi đáp tương tác (chạy không kèm tham số)
"""

from __future__ import annotations

import argparse
from dataclasses import dataclass
from datetime import date, datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
import re
import sys
import unicodedata
from typing import Any

from openpyxl import load_workbook
from PIL import Image, ImageDraw, ImageFont


# ==============================================================================
# CẤU HÌNH GIAO DIỆN & MÀU SẮC (tỉ lệ chuẩn 1080 x 1510 px)
# ==============================================================================
CANVAS_WIDTH = 1080
CANVAS_HEIGHT = 1510

COLOR_NAVY = (10, 41, 88)         # #0A2958 - nền header
COLOR_CREAM = (254, 247, 231)     # #FEF7E7 - nền thân phiếu
COLOR_WHITE = (255, 255, 255)     # #FFFFFF
COLOR_BLACK = (15, 15, 15)        # #0F0F0F - chữ tên & nhãn
COLOR_RED = (158, 8, 8)           # #9E0808 - chữ điểm số
COLOR_DIVIDER = (108, 138, 140)   # #6C8A8C - đường hoa văn trang trí
COLOR_CARD_BORDER = (60, 60, 60)  # #3C3C3C - viền 2 lớp của ô điểm

HEADER_HEIGHT = 298

DEFAULT_EVENT_NAME = "IELTS DAY"
DEFAULT_TITLE = "THÔNG BÁO KẾT QUẢ"
DEFAULT_OUTPUT_DIR = "output"

FONT_CANDIDATES = [
    # macOS
    "/System/Library/Fonts/Supplemental/Times New Roman Bold.ttf",
    "/Library/Fonts/Times New Roman Bold.ttf",
    "/System/Library/Fonts/Supplemental/Georgia Bold.ttf",
    "/System/Library/Fonts/Supplemental/PTSerif.ttc",
    # Windows
    r"C:\Windows\Fonts\timesbd.ttf",
    r"C:\Windows\Fonts\georgiab.ttf",
    # Linux
    "/usr/share/fonts/truetype/liberation/LiberationSerif-Bold.ttf",
    "/usr/share/fonts/truetype/dejavu/DejaVuSerif-Bold.ttf",
    "/usr/share/fonts/truetype/noto/NotoSerif-Bold.ttf",
]

HEADER_ALIASES: dict[str, set[str]] = {
    "stt": {"stt", "no", "so thu tu", "tt", "#"},
    "name": {
        "ho va ten",
        "ho ten",
        "ten hoc sinh",
        "hoc sinh",
        "ten",
        "full name",
        "fullname",
        "name",
        "student",
        "student name",
    },
    "listening": {"listening", "nghe", "l"},
    "reading": {"reading", "doc", "r"},
    "writing": {"writing", "viet", "w"},
    "speaking": {"speaking", "noi", "s"},
    "overall": {"overall", "tong", "diem tong", "band", "oa", "overall band"},
    "exam_date": {"ngay thi", "ngay", "date", "exam date"},
}

MISSING_TOKENS = {"", "-", "--", "n/a", "na", "none", "null", "vang", "vang thi", "absent"}


@dataclass
class StudentRecord:
    """Thông tin điểm số của một học sinh để xuất phiếu."""

    stt: int
    name: str
    listening: str
    reading: str
    writing: str
    speaking: str
    overall: str
    exam_date: str | None = None


# ==============================================================================
# XỬ LÝ VĂN BẢN, SỐ ĐIỂM & TÊN FILE
# ==============================================================================
def strip_vietnamese_accents(text: str) -> str:
    """Loại bỏ dấu tiếng Việt (kể cả Đ/đ) để chuẩn hóa chuỗi và tên file."""
    replaced = text.replace("đ", "d").replace("Đ", "D")
    normalized = unicodedata.normalize("NFD", replaced)
    return "".join(ch for ch in normalized if unicodedata.category(ch) != "Mn")


def normalize_header(value: Any) -> str:
    """Chuẩn hóa tên cột Excel về chữ thường, không dấu, một khoảng trắng."""
    if value is None:
        return ""
    cleaned = strip_vietnamese_accents(str(value)).lower().strip()
    return re.sub(r"\s+", " ", cleaned)


def parse_score_decimal(raw_value: Any) -> Decimal | None:
    """
    Chuyển đổi giá trị ô điểm sang Decimal.
    Trả về None nếu ô trống hoặc biểu thị vắng thi ('-', 'N/A', 'Vắng', ...).
    """
    if raw_value is None:
        return None
    if isinstance(raw_value, bool):
        return None
    if isinstance(raw_value, (int, float)):
        return Decimal(str(raw_value))

    text = str(raw_value).strip()
    if normalize_header(text) in MISSING_TOKENS:
        return None

    normalized = text.replace(",", ".")
    try:
        return Decimal(normalized)
    except InvalidOperation:
        return None


def format_score(raw_value: Any) -> str:
    """Định dạng điểm số thành 1 chữ số thập phân (vd: 4.0, 4.5) hoặc '-'."""
    dec = parse_score_decimal(raw_value)
    if dec is None:
        if raw_value is None:
            return "-"
        text = str(raw_value).strip()
        if normalize_header(text) in MISSING_TOKENS:
            return "-"
        return text
    quantized = dec.quantize(Decimal("0.1"), rounding=ROUND_HALF_UP)
    return f"{quantized:.1f}"


def compute_ielts_overall(
    listening: Decimal | None,
    reading: Decimal | None,
    writing: Decimal | None,
    speaking: Decimal | None,
) -> str:
    """
    Tính điểm Overall chuẩn IELTS: trung bình cộng 4 kỹ năng làm tròn về bội số 0.5 gần nhất
    (.25 lên .5; .75 lên 1.0). Nếu thiếu bất kỳ kỹ năng nào thì trả về '-'.
    """
    if None in (listening, reading, writing, speaking):
        return "-"
    avg = (listening + reading + writing + speaking) / Decimal("4")
    rounded_half = (avg * Decimal("2")).quantize(Decimal("1"), rounding=ROUND_HALF_UP) / Decimal("2")
    return f"{rounded_half:.1f}"


def format_exam_date(raw_value: Any) -> str | None:
    """Chuyển giá trị ngày trong Excel (datetime/date/chuỗi) sang dd/mm/yyyy."""
    if raw_value is None:
        return None
    if isinstance(raw_value, datetime):
        return raw_value.strftime("%d/%m/%Y")
    if isinstance(raw_value, date):
        return raw_value.strftime("%d/%m/%Y")
    text = str(raw_value).strip()
    return text or None


def sanitize_filename_part(name: str) -> str:
    """Chuyển họ tên tiếng Việt thành dạng Khong_Dau_Viet_Hoa_Chu_Cai_Dau an toàn cho tên file."""
    ascii_name = strip_vietnamese_accents(name)
    words = re.findall(r"[A-Za-z0-9]+", ascii_name)
    if not words:
        return "Hoc_Sinh"
    return "_".join(word.capitalize() for word in words)


def build_output_filename(stt: int, name: str, pad_width: int = 2) -> str:
    """Tạo tên file đầu ra theo quy tắc STT_HoTen.png."""
    safe_name = sanitize_filename_part(name)
    return f"{stt:0{pad_width}d}_{safe_name}.png"


# ==============================================================================
# TÌM TÀI NGUYÊN (FONT & LOGO)
# ==============================================================================
def resolve_font_path(custom_font: str | None = None) -> Path:
    """Tìm đường dẫn file font serif đậm hỗ trợ tiếng Việt."""
    if custom_font:
        path = Path(custom_font).expanduser()
        if path.is_file():
            return path
        raise FileNotFoundError(f"Không tìm thấy file font chỉ định: {path}")

    script_dir = Path(__file__).resolve().parent
    local_fonts = sorted(script_dir.glob("fonts/*.*tf")) + sorted(script_dir.glob("*.ttf"))
    for path in local_fonts:
        if path.is_file():
            return path

    for candidate in FONT_CANDIDATES:
        path = Path(candidate)
        if path.is_file():
            return path

    raise FileNotFoundError(
        "Không tìm thấy font serif đậm phù hợp trên máy. "
        "Vui lòng truyền tham số --font /duong/dan/font.ttf."
    )


def resolve_logo_path(custom_logo: str | None = None) -> Path | None:
    """Tự động tìm file logo Scots English ở thư mục hiện tại hoặc thư mục cha."""
    if custom_logo:
        path = Path(custom_logo).expanduser()
        if path.is_file():
            return path
        raise FileNotFoundError(f"Không tìm thấy file logo chỉ định: {path}")

    script_dir = Path(__file__).resolve().parent
    search_dirs = [script_dir, script_dir.parent, Path.cwd()]
    exact_names = ["LogoScotsEnglish (1)-01.png", "logo.png", "scots_logo.png"]

    for directory in search_dirs:
        for filename in exact_names:
            candidate = directory / filename
            if candidate.is_file():
                return candidate
        for pattern in ("*Logo*Scots*.png", "*scots*logo*.png"):
            matches = sorted(directory.glob(pattern))
            if matches:
                return matches[0]
    return None


def prepare_white_logo(logo_path: Path, target_width: int, max_height: int) -> Image.Image:
    """Cắt sát viền trong suốt của logo, đổi màu sang trắng tinh và thu phóng sắc nét."""
    logo = Image.open(logo_path).convert("RGBA")
    bbox = logo.getbbox()
    if bbox:
        logo = logo.crop(bbox)

    w, h = logo.size
    scale = min(target_width / w, max_height / h)
    new_size = (max(1, round(w * scale)), max(1, round(h * scale)))
    resized = logo.resize(new_size, Image.Resampling.LANCZOS)

    alpha = resized.getchannel("A")
    white_rgb = Image.new("L", new_size, 255)
    return Image.merge("RGBA", (white_rgb, white_rgb, white_rgb, alpha))


# ==============================================================================
# VẼ ĐỒ HỌA & CHỮ (PILLOW)
# ==============================================================================
def draw_text_centered(
    draw: ImageDraw.ImageDraw,
    center_x: float,
    center_y: float,
    text: str,
    font: ImageFont.FreeTypeFont,
    fill: tuple[int, int, int],
) -> None:
    """Vẽ chữ căn giữa chính xác theo bounding box trực quan."""
    bbox = draw.textbbox((0, 0), text, font=font)
    text_w = bbox[2] - bbox[0]
    text_h = bbox[3] - bbox[1]
    x = center_x - text_w / 2 - bbox[0]
    y = center_y - text_h / 2 - bbox[1]
    draw.text((x, y), text, font=font, fill=fill)


def fit_single_line_font(
    draw: ImageDraw.ImageDraw,
    text: str,
    font_path: Path,
    max_width: int,
    start_size: int = 66,
    min_size: int = 28,
) -> ImageFont.FreeTypeFont:
    """Tự động giảm cỡ chữ theo bước 2px để tên học sinh dài luôn vừa 1 dòng."""
    for size in range(start_size, min_size - 1, -2):
        font = ImageFont.truetype(str(font_path), size)
        bbox = draw.textbbox((0, 0), text, font=font)
        if (bbox[2] - bbox[0]) <= max_width:
            return font
    return ImageFont.truetype(str(font_path), min_size)


def cubic_bezier(
    p0: tuple[float, float],
    p1: tuple[float, float],
    p2: tuple[float, float],
    p3: tuple[float, float],
    steps: int = 40,
) -> list[tuple[float, float]]:
    """Sinh các điểm mượt dọc theo đường cong Bezier bậc 3."""
    pts: list[tuple[float, float]] = []
    for i in range(steps + 1):
        t = i / steps
        mt = 1.0 - t
        x = (mt**3) * p0[0] + 3 * (mt**2) * t * p1[0] + 3 * mt * (t**2) * p2[0] + (t**3) * p3[0]
        y = (mt**3) * p0[1] + 3 * (mt**2) * t * p1[1] + 3 * mt * (t**2) * p2[1] + (t**3) * p3[1]
        pts.append((x, y))
    return pts


def create_ornamental_divider(width: int, height: int, color: tuple[int, int, int]) -> Image.Image:
    """
    Vẽ đường kẻ hoa văn cổ điển đối xứng hai đầu bằng kỹ thuật supersampling 4x
    để nét cong mượt và sắc nét.
    """
    ss = 4
    cw, ch = width * ss, height * ss
    layer = Image.new("RGBA", (cw, ch), (0, 0, 0, 0))
    draw = ImageDraw.Draw(layer)
    cy = ch / 2.0
    stroke = (*color, 255)

    def draw_half(sign: int) -> None:
        """Vẽ nửa hoa văn bên trái (sign = -1) hoặc bên phải (sign = +1)."""
        cx = cw / 2.0

        def px(dist_from_center: float, dy: float) -> tuple[float, float]:
            return (cx + sign * dist_from_center * ss, cy + dy * ss)

        # Thanh ngang nối từ tâm ra gần hoa văn
        bar_end = 365.0
        draw.line([px(0, 0), px(bar_end, 0)], fill=stroke, width=3 * ss)

        # Vòng cổ nhỏ ngăn giữa thanh ngang và cụm xoắn
        draw.ellipse(
            [
                min(px(bar_end - 8, -7)[0], px(bar_end + 8, 7)[0]),
                cy - 7 * ss,
                max(px(bar_end - 8, -7)[0], px(bar_end + 8, 7)[0]),
                cy + 7 * ss,
            ],
            outline=stroke,
            width=3 * ss,
        )

        # Vòng xoắn lớn phía trên
        upper_outer = cubic_bezier(
            px(bar_end + 8, 0),
            px(415, -36),
            px(485, -38),
            px(495, -14),
        ) + cubic_bezier(
            px(495, -14),
            px(500, 4),
            px(460, 12),
            px(445, -4),
        )
        draw.line(upper_outer, fill=stroke, width=4 * ss, joint="curve")

        # Vòng xoắn lớn phía dưới (đối xứng qua trục ngang)
        lower_outer = cubic_bezier(
            px(bar_end + 8, 0),
            px(415, 36),
            px(485, 38),
            px(495, 14),
        ) + cubic_bezier(
            px(495, 14),
            px(500, -4),
            px(460, -12),
            px(445, 4),
        )
        draw.line(lower_outer, fill=stroke, width=4 * ss, joint="curve")

        # Đường uốn lồng trong trên & dưới
        inner_top = cubic_bezier(
            px(bar_end + 10, 0),
            px(410, -18),
            px(452, -20),
            px(468, -6),
        )
        inner_bot = cubic_bezier(
            px(bar_end + 10, 0),
            px(410, 18),
            px(452, 20),
            px(468, 6),
        )
        draw.line(inner_top, fill=stroke, width=3 * ss, joint="curve")
        draw.line(inner_bot, fill=stroke, width=3 * ss, joint="curve")

        # Mũi lá nhọn ngoài cùng
        tip_pts = [
            px(496, 0),
            px(510, -6),
            px(526, 0),
            px(510, 6),
        ]
        draw.polygon(tip_pts, outline=stroke, fill=stroke)

        # Hai chấm nhấn phía ngoài cùng
        for dx_dot, dy_dot in ((518, -11), (518, 11)):
            rx, ry = px(dx_dot, dy_dot)
            r = 3 * ss
            draw.ellipse((rx - r, ry - r, rx + r, ry + r), fill=stroke)

    draw_half(-1)
    draw_half(1)

    return layer.resize((width, height), Image.Resampling.LANCZOS)


def draw_double_card(
    draw: ImageDraw.ImageDraw,
    front_box: tuple[int, int, int, int],
    label: str,
    score: str,
    label_font: ImageFont.FreeTypeFont,
    score_font: ImageFont.FreeTypeFont,
) -> None:
    """Vẽ một ô điểm kỹ năng với khung viền 2 lớp lệch nhẹ giống mẫu."""
    x0, y0, x1, y1 = front_box
    dx, dy = 14, 12

    # Khung nền phía sau lệch lên trên - sang trái
    back_box = (x0 - dx, y0 - dy, x1 - dx, y1 - dy)
    draw.rectangle(back_box, fill=COLOR_WHITE, outline=COLOR_CARD_BORDER, width=2)

    # Khung chính phía trước
    draw.rectangle(front_box, fill=COLOR_WHITE, outline=COLOR_CARD_BORDER, width=2)

    card_cx = (x0 + x1) / 2.0
    label_cy = y0 + (y1 - y0) * 0.23
    score_cy = y0 + (y1 - y0) * 0.65

    draw_text_centered(draw, card_cx, label_cy, label, label_font, COLOR_BLACK)
    draw_text_centered(draw, card_cx, score_cy, score, score_font, COLOR_RED)


def render_score_card(
    record: StudentRecord,
    event_name: str,
    default_exam_date: str,
    font_path: Path,
    logo_path: Path | None,
    output_path: Path,
) -> None:
    """Tạo và lưu file ảnh PNG phiếu điểm cho một học sinh."""
    img = Image.new("RGBA", (CANVAS_WIDTH, CANVAS_HEIGHT), (*COLOR_CREAM, 255))
    draw = ImageDraw.Draw(img)

    # 1. Thanh header màu xanh navy
    draw.rectangle((0, 0, CANVAS_WIDTH, HEADER_HEIGHT), fill=(*COLOR_NAVY, 255))

    # Góc trên trái: tên sự kiện & ngày thi
    event_font = ImageFont.truetype(str(font_path), 40)
    event_text = event_name.strip().upper()
    date_text = (record.exam_date or default_exam_date).strip()
    draw.text((44, 42), event_text, font=event_font, fill=COLOR_WHITE)
    draw.text((44, 88), date_text, font=event_font, fill=COLOR_WHITE)

    # Góc trên phải: logo Scots English màu trắng
    if logo_path is not None:
        white_logo = prepare_white_logo(logo_path, target_width=272, max_height=88)
        logo_x = CANVAS_WIDTH - 46 - white_logo.width
        logo_y = 44
        img.alpha_composite(white_logo, dest=(logo_x, logo_y))

    # Tiêu đề chính trong header
    title_font = fit_single_line_font(
        draw, DEFAULT_TITLE, font_path, max_width=CANVAS_WIDTH - 140, start_size=74, min_size=44
    )
    draw_text_centered(draw, CANVAS_WIDTH / 2.0, 212, DEFAULT_TITLE, title_font, COLOR_WHITE)

    # 2. Tên học sinh (in hoa, tự thu nhỏ vừa 1 dòng)
    student_name = record.name.strip().upper()
    name_font = fit_single_line_font(
        draw, student_name, font_path, max_width=CANVAS_WIDTH - 88, start_size=64, min_size=28
    )
    draw_text_centered(draw, CANVAS_WIDTH / 2.0, 405, student_name, name_font, COLOR_BLACK)

    # 3. Đường kẻ hoa văn trang trí
    divider_w, divider_h = 1056, 80
    divider_img = create_ornamental_divider(divider_w, divider_h, COLOR_DIVIDER)
    img.alpha_composite(divider_img, dest=((CANVAS_WIDTH - divider_w) // 2, 470))

    # 4. Hàng điểm OVERALL
    overall_label_font = ImageFont.truetype(str(font_path), 54)
    overall_score_font = ImageFont.truetype(str(font_path), 148)
    draw_text_centered(draw, 392, 636, "OVERALL", overall_label_font, COLOR_BLACK)
    overall_score_cy = 636 if record.overall == "-" else 622
    draw_text_centered(draw, 772, overall_score_cy, record.overall, overall_score_font, COLOR_RED)

    # 5. Lưới 2x2 thẻ điểm kỹ năng
    card_w = 355
    card_h = 343
    left_x = 139
    right_x = 600
    top_y = 740
    bottom_y = 1137

    skill_label_font = ImageFont.truetype(str(font_path), 40)
    skill_score_font = ImageFont.truetype(str(font_path), 116)

    cards = [
        ((left_x, top_y, left_x + card_w, top_y + card_h), "LISTENING", record.listening),
        ((right_x, top_y, right_x + card_w, top_y + card_h), "READING", record.reading),
        ((left_x, bottom_y, left_x + card_w, bottom_y + card_h), "WRITING", record.writing),
        ((right_x, bottom_y, right_x + card_w, bottom_y + card_h), "SPEAKING", record.speaking),
    ]
    for box, label, score in cards:
        draw_double_card(draw, box, label, score, skill_label_font, skill_score_font)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    img.convert("RGB").save(output_path, format="PNG", optimize=True)


# ==============================================================================
# ĐỌC FILE EXCEL
# ==============================================================================
def map_excel_columns(header_row: tuple[Any, ...]) -> dict[str, int]:
    """Ánh xạ tên cột Excel sang chỉ số cột chuẩn hóa."""
    col_map: dict[str, int] = {}
    for idx, raw_header in enumerate(header_row):
        norm = normalize_header(raw_header)
        if not norm:
            continue
        for canonical, aliases in HEADER_ALIASES.items():
            if norm in aliases and canonical not in col_map:
                col_map[canonical] = idx
                break
    return col_map


def read_students_from_excel(excel_path: Path, sheet_name: str | None = None) -> list[StudentRecord]:
    """Đọc danh sách học sinh và điểm từ file Excel (.xlsx)."""
    if not excel_path.is_file():
        raise FileNotFoundError(f"Không tìm thấy file Excel: {excel_path}")

    wb = load_workbook(excel_path, data_only=True)
    if sheet_name:
        if sheet_name not in wb.sheetnames:
            raise ValueError(
                f"Không tìm thấy sheet '{sheet_name}'. Các sheet hiện có: {', '.join(wb.sheetnames)}"
            )
        ws = wb[sheet_name]
    else:
        ws = wb.active

    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        raise ValueError("File Excel trống, không có dữ liệu.")

    # Tìm dòng tiêu đề đầu tiên có chứa cột tên học sinh
    header_idx = None
    col_map: dict[str, int] = {}
    for idx, row in enumerate(rows[:10]):
        candidate_map = map_excel_columns(row)
        if "name" in candidate_map:
            header_idx = idx
            col_map = candidate_map
            break

    if header_idx is None:
        raise ValueError(
            "Không tìm thấy cột 'Họ và tên' trong 10 dòng đầu tiên của file Excel. "
            "Vui lòng kiểm tra lại dòng tiêu đề."
        )

    students: list[StudentRecord] = []
    auto_stt = 1

    for row in rows[header_idx + 1 :]:
        if all(cell is None or str(cell).strip() == "" for cell in row):
            continue

        def get_cell(key: str) -> Any:
            idx = col_map.get(key)
            if idx is None or idx >= len(row):
                return None
            return row[idx]

        raw_name = get_cell("name")
        if raw_name is None or str(raw_name).strip() == "":
            continue

        raw_stt = get_cell("stt")
        try:
            stt = int(float(str(raw_stt).strip())) if raw_stt is not None and str(raw_stt).strip() != "" else auto_stt
        except ValueError:
            stt = auto_stt
        auto_stt = max(auto_stt + 1, stt + 1)

        l_dec = parse_score_decimal(get_cell("listening"))
        r_dec = parse_score_decimal(get_cell("reading"))
        w_dec = parse_score_decimal(get_cell("writing"))
        s_dec = parse_score_decimal(get_cell("speaking"))

        raw_overall = get_cell("overall")
        overall_dec = parse_score_decimal(raw_overall)
        if overall_dec is not None:
            overall_str = format_score(overall_dec)
        elif raw_overall is not None and normalize_header(raw_overall) not in MISSING_TOKENS:
            overall_str = str(raw_overall).strip()
        else:
            overall_str = compute_ielts_overall(l_dec, r_dec, w_dec, s_dec)

        students.append(
            StudentRecord(
                stt=stt,
                name=str(raw_name).strip(),
                listening=format_score(get_cell("listening")),
                reading=format_score(get_cell("reading")),
                writing=format_score(get_cell("writing")),
                speaking=format_score(get_cell("speaking")),
                overall=overall_str,
                exam_date=format_exam_date(get_cell("exam_date")),
            )
        )

    return students


# ==============================================================================
# GIAO DIỆN DÒNG LỆNH & TƯƠNG TÁC
# ==============================================================================
def build_arg_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Tạo ảnh phiếu thông báo kết quả IELTS hàng loạt từ file Excel.",
    )
    parser.add_argument("--excel", help="Đường dẫn file Excel (.xlsx) chứa danh sách điểm")
    parser.add_argument("--sheet", help="Tên sheet cần đọc (mặc định: sheet đang mở đầu tiên)")
    parser.add_argument("--date", help="Ngày thi chung cho cả đợt (vd: 28/11/2026)")
    parser.add_argument("--event", default=DEFAULT_EVENT_NAME, help="Tên sự kiện góc trên trái (mặc định: IELTS DAY)")
    parser.add_argument("--out", default=DEFAULT_OUTPUT_DIR, help="Thư mục lưu ảnh xuất ra (mặc định: output)")
    parser.add_argument("--logo", help="Đường dẫn file logo Scots English (.png)")
    parser.add_argument("--font", help="Đường dẫn file font chữ (.ttf/.otf)")

    # Chế độ tạo nhanh cho 1 học sinh
    parser.add_argument("--name", help="Họ tên 1 học sinh (dùng khi không chạy từ Excel)")
    parser.add_argument("--stt", type=int, default=1, help="Số thứ tự cho học sinh lẻ (mặc định: 1)")
    parser.add_argument("--listening", help="Điểm Listening")
    parser.add_argument("--reading", help="Điểm Reading")
    parser.add_argument("--writing", help="Điểm Writing")
    parser.add_argument("--speaking", help="Điểm Speaking")
    parser.add_argument("--overall", help="Điểm Overall (bỏ trống sẽ tự tính chuẩn IELTS)")
    return parser


def prompt_with_default(label: str, default: str = "") -> str:
    """Hỏi người dùng trên terminal, hỗ trợ Enter để chọn giá trị mặc định."""
    suffix = f" [{default}]" if default else ""
    value = input(f"{label}{suffix}: ").strip()
    return value if value else default


def run_interactive() -> int:
    """Chế độ hỏi đáp từng bước khi người dùng chạy trực tiếp không kèm tham số."""
    print("=== CÔNG CỤ TẠO PHIẾU THÔNG BÁO KẾT QUẢ IELTS ===")
    script_dir = Path(__file__).resolve().parent
    default_excel = str(script_dir / "danh_sach_mau.xlsx") if (script_dir / "danh_sach_mau.xlsx").is_file() else ""

    excel_input = prompt_with_default("1. Đường dẫn file Excel (.xlsx)", default_excel)
    if not excel_input:
        print("Lỗi: Chưa nhập đường dẫn file Excel.")
        return 1

    event_name = prompt_with_default("2. Tên sự kiện góc trên trái", DEFAULT_EVENT_NAME)
    default_today = datetime.now().strftime("%d/%m/%Y")
    exam_date = prompt_with_default("3. Ngày thi chung (dd/mm/yyyy)", default_today)
    out_dir = prompt_with_default("4. Thư mục lưu ảnh đầu ra", DEFAULT_OUTPUT_DIR)

    args = argparse.Namespace(
        excel=excel_input,
        sheet=None,
        date=exam_date,
        event=event_name,
        out=out_dir,
        logo=None,
        font=None,
        name=None,
        stt=1,
        listening=None,
        reading=None,
        writing=None,
        speaking=None,
        overall=None,
    )
    return execute_generation(args)


def execute_generation(args: argparse.Namespace) -> int:
    """Thực thi quy trình tạo ảnh cho 1 học sinh hoặc hàng loạt từ Excel."""
    font_path = resolve_font_path(args.font)
    logo_path = resolve_logo_path(args.logo)
    exam_date = (args.date or datetime.now().strftime("%d/%m/%Y")).strip()
    out_dir = Path(args.out).expanduser()

    if logo_path is None:
        print("Cảnh báo: Không tìm thấy file logo Scots English, ảnh xuất ra sẽ không có logo.")

    if args.name:
        l_dec = parse_score_decimal(args.listening)
        r_dec = parse_score_decimal(args.reading)
        w_dec = parse_score_decimal(args.writing)
        s_dec = parse_score_decimal(args.speaking)
        overall_dec = parse_score_decimal(args.overall)
        overall_str = (
            format_score(overall_dec)
            if overall_dec is not None
            else compute_ielts_overall(l_dec, r_dec, w_dec, s_dec)
        )
        students = [
            StudentRecord(
                stt=args.stt,
                name=args.name.strip(),
                listening=format_score(args.listening),
                reading=format_score(args.reading),
                writing=format_score(args.writing),
                speaking=format_score(args.speaking),
                overall=overall_str,
            )
        ]
    elif args.excel:
        students = read_students_from_excel(Path(args.excel).expanduser(), sheet_name=args.sheet)
    else:
        print("Lỗi: Vui lòng truyền --excel <file.xlsx> hoặc --name <tên học sinh>.")
        return 1

    if not students:
        print("Không có học sinh nào hợp lệ để xuất ảnh.")
        return 1

    max_stt = max(s.stt for s in students)
    pad_width = max(2, len(str(max_stt)))

    print(f"Đang tạo {len(students)} phiếu điểm bằng font: {font_path.name}")
    for student in students:
        filename = build_output_filename(student.stt, student.name, pad_width=pad_width)
        target_path = out_dir / filename
        render_score_card(
            record=student,
            event_name=args.event,
            default_exam_date=exam_date,
            font_path=font_path,
            logo_path=logo_path,
            output_path=target_path,
        )
        print(
            f"  [OK] {filename:<42} | {student.name} "
            f"(L:{student.listening} R:{student.reading} W:{student.writing} S:{student.speaking} -> OA:{student.overall})"
        )

    print(f"\nHoàn tất! Đã lưu {len(students)} ảnh tại: {out_dir.resolve()}")
    return 0


def main() -> int:
    if len(sys.argv) == 1:
        return run_interactive()
    parser = build_arg_parser()
    args = parser.parse_args()
    try:
        return execute_generation(args)
    except Exception as exc:
        print(f"Lỗi: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
