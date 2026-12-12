"""Carton Prepress Automation Engine
2D Parametric Geometric Layout Solver (src/layout_solver.py)

Bộ giải thuật hình học và giải quyết xung đột không gian (Collision Resolution):
1. Tính toán ma trận tọa độ 2D của toàn bộ các phần tử trên 4 mặt thùng và nắp gập:
   - Mặt 1 & Mặt 3: Cụm thông tin xuất khẩu, căn giữa 2 chiều (nếu không có Customer Name),
     Mã cảng (Port Code) cách trên 30mm x phải 25mm, kèm 2 biểu tượng ISO (Keep Dry & This Way Up).
   - Mặt 2 & Mặt 4: Bố cục mặt hông, khung Sample Code tại nắp trên Mặt 2,
     ô vuông Asort 110x110mm (nếu thỏa mãn điều kiện), lề trái 10/25mm, lề phải dán tem 80/77mm (hoặc 100mm).
2. Thuật toán định vị cụm thể tích M3 (Cây quyết định 3 cấp ưu tiên):
   - Hàng SOLID:
     + Case 1: M3 ngang dòng với Tên sản phẩm, M3 cách trái 25mm, Tên hàng cách phải 80/77mm,
       khoảng cách >= 8mm. Cho phép co chữ (Horizontal Text Scaling) xuống tối thiểu 60% (0.60).
     + Case 2: Đẩy M3 lên dòng trên Tên hàng (ngang dòng [XX PCS]), căn trái theo Tên hàng,
       cách [XX PCS] >= 1 ký tự.
     + Case 3: Đẩy M3 xuống dưới dòng Tên hàng, căn trái theo Tên hàng.
   - Hàng ASORT:
     + Case 1: Đặt M3 dưới dòng Tên hàng, cách bảng Size >= 8mm, cách khung vuông >= 8mm.
     + Case 2: Đẩy M3 lên dòng trên Tên hàng (ngang dòng [XX PCS]), cách [XX PCS] >= 1 ký tự.
     + Case 3: Đẩy M3 xuống dưới khung bảng Size, căn trái theo Tên hàng.
3. Cập nhật toàn bộ thông số tọa độ đã tính vào trường 'computed_layout' của CartonPlateOrder.
"""

from __future__ import annotations

import math
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Dict, List, Literal, Optional, Tuple, Union

from reportlab.pdfbase import pdfmetrics

from src.models import BoxType, CartonPlateOrder, ComputedLayout, FaceCoordinates
from src.rule_engine import ConvertedDimensions, RuleEngine


# ==============================================================================
# 1. HỖ TRỢ ĐO ĐẠC TYPOGRAPHY CHÍNH XÁC (FONT METRICS)
# ==============================================================================

# Hằng số quy đổi chuẩn
MM_TO_PT = 72.0 / 25.4      # 1 mm ≈ 2.834646 pt
PT_TO_MM = 25.4 / 72.0      # 1 pt ≈ 0.352778 mm
CAP_HEIGHT_RATIO = 0.72     # Tỷ lệ chiều cao chữ in hoa so với font size pt


def get_font_size_pt(letter_height_mm: float) -> float:
    """Quy đổi từ chiều cao chữ in hoa thực tế (mm) sang cỡ font (pt)."""
    return (letter_height_mm * MM_TO_PT) / CAP_HEIGHT_RATIO


def get_text_width_mm(
    text: str,
    font_size_pt: float,
    font_name: str = "Helvetica-Bold",
    horizontal_scale: float = 1.0
) -> float:
    """Tính chính xác chiều rộng của chuỗi văn bản (mm) theo engine ReportLab."""
    if not text:
        return 0.0
    try:
        width_pt = pdfmetrics.stringWidth(text, font_name, font_size_pt)
    except Exception:
        # Fallback tính toán xấp xỉ nếu ReportLab gặp vấn đề ký tự
        width_pt = len(text) * font_size_pt * 0.55

    return (width_pt * PT_TO_MM) * horizontal_scale


def get_char_width_mm(
    font_size_pt: float,
    font_name: str = "Helvetica-Bold"
) -> float:
    """Tính chiều rộng trung bình của 1 ký tự (mm)."""
    return get_text_width_mm("M", font_size_pt, font_name)


# ==============================================================================
# 2. CẤU TRÚC DỮ LIỆU BỐ CỤC 2D CHI TIẾT
# ==============================================================================

@dataclass
class TextElement:
    """Một dòng chữ trên bản vẽ kỹ thuật."""
    text: str
    x_mm: float                  # Tọa độ X cục bộ trên mặt (mm)
    y_mm: float                  # Tọa độ Y cục bộ trên mặt (mm)
    font_size_pt: float          # Cỡ chữ (pt)
    font_name: str = "Helvetica-Bold"
    scale_x: float = 1.0         # Tỷ lệ co dãn ngang (0.60 - 1.0)
    align: str = "left"          # "left", "center", "right"
    width_mm: float = 0.0
    height_mm: float = 0.0


@dataclass
class BoxElement:
    """Một khung chữ nhật / đường viền trên bản vẽ."""
    x_mm: float
    y_mm: float
    width_mm: float
    height_mm: float
    line_width_pt: float = 1.0
    dash_pattern: Optional[Tuple[float, float]] = None
    label: Optional[str] = None


@dataclass
class IconElement:
    """Biểu tượng ISO (Keep Dry, This Way Up...)."""
    icon_type: str               # "keep_dry", "this_way_up"
    x_mm: float
    y_mm: float
    width_mm: float
    height_mm: float


@dataclass
class SizeGridElement:
    """Bảng kê ma trận size và số lượng hàng Asort."""
    x_mm: float
    y_mm: float
    color_code: Optional[str]
    sizes: List[str]
    quantities: List[int]
    cell_w_mm: float
    cell_h_mm: float
    total_w_mm: float
    total_h_mm: float


@dataclass
class FaceLayout:
    """Toàn bộ các phần tử đồ họa được xếp đặt trên 1 mặt thùng."""
    face_index: int              # 1, 2, 3, 4
    face_name: str               # "Mặt 1", "Mặt 2", "Mặt 3", "Mặt 4"
    width_mm: float
    height_mm: float
    x_global_offset_mm: float    # Tọa độ X trên toàn bộ phôi CAD
    y_global_offset_mm: float    # Tọa độ Y trên toàn bộ phôi CAD
    text_elements: List[TextElement] = field(default_factory=list)
    box_elements: List[BoxElement] = field(default_factory=list)
    icon_elements: List[IconElement] = field(default_factory=list)
    size_grids: List[SizeGridElement] = field(default_factory=list)


@dataclass
class PlateLayoutPlan:
    """Bản kế hoạch bố cục 2D tổng thể cho 1 bản in thùng carton."""
    order_code: str
    plate_no: str
    dimensions: ConvertedDimensions
    computed_layout: ComputedLayout
    faces: Dict[int, FaceLayout] = field(default_factory=dict)
    top_flaps: Dict[int, FaceLayout] = field(default_factory=dict)


# ==============================================================================
# 3. THUẬT TOÁN GIẢI XUNG ĐỘT KHÔNG GIAN M3 (M3 COLLISION RESOLUTION)
# ==============================================================================

@dataclass
class M3ResolutionResult:
    """Kết quả giải thuật định vị khối M3 và co chữ tên hàng."""
    m3_case: str                 # "CASE_1", "CASE_2", "CASE_3"
    text_scale: float            # 0.60 đến 1.0
    m3_x_mm: float
    m3_y_mm: float
    item_x_mm: float
    item_y_mm: float
    item_width_mm: float
    pcs_x_mm: float
    pcs_y_mm: float
    gap_mm: float


def solve_m3_collision_solid(
    face_w: float,
    body_h: float,
    cluster_h: float,
    letter_h: float,
    m3_pt: float,
    item_name: str,
    item_pcs: int,
    m3_display: str,
    margin_left: float = 25.0,
    margin_right: float = 80.0,
    min_gap_mm: float = 8.0,
    min_scale: float = 0.60,
    forced_case: Optional[str] = None,
    forced_text_scale: Optional[float] = None
) -> M3ResolutionResult:
    """
    Cây quyết định 3 cấp ưu tiên cho hàng SOLID:
    - Case 1: M3 ngang dòng với Tên sản phẩm (lề trái 25mm, lề phải 80/77mm, khoảng cách >= 8mm).
              Thu nhỏ độ rộng chữ tên sản phẩm xuống tối thiểu 60% (0.60).
    - Case 2: Đẩy M3 lên dòng trên Tên hàng (ngang dòng [XX PCS]), căn trái theo Tên hàng (25mm),
              cách [XX PCS] >= 1 ký tự.
    - Case 3: Đẩy M3 xuống dưới dòng Tên hàng, căn trái theo Tên hàng (25mm).
    Hỗ trợ forced_case ('CASE_1', 'CASE_2', 'CASE_3') khi người dùng sửa thủ công từ file JSON.
    """
    letter_font_pt = get_font_size_pt(letter_h)
    w_m3 = get_text_width_mm(m3_display, m3_pt, font_name="Helvetica-Bold")
    w_item_full = get_text_width_mm(item_name, letter_font_pt, font_name="Helvetica-Bold")
    pcs_str = f"{item_pcs} PCS"
    w_pcs = get_text_width_mm(pcs_str, letter_font_pt, font_name="Helvetica-Bold")
    char_w = get_char_width_mm(letter_font_pt)

    # Chiều cao một dòng chữ (bao gồm khoảng giãn dòng)
    line_h = letter_h * 1.35
    bottom_base_y = max(20.0, (body_h - cluster_h) / 2.0)

    # Nếu ép CASE_2
    if forced_case and str(forced_case).upper() in ("CASE_2", "CASE 2", "2"):
        c2_scale = forced_text_scale or 1.0
        allowed_item_w_c2 = (face_w - margin_right) - margin_left
        scaled_item_w_c2 = min(allowed_item_w_c2, w_item_full * c2_scale)
        pcs_x = face_w - margin_right - w_pcs
        gap_pcs = pcs_x - (margin_left + w_m3)
        return M3ResolutionResult(
            m3_case="CASE_2",
            text_scale=c2_scale,
            m3_x_mm=margin_left,
            m3_y_mm=bottom_base_y + line_h,
            item_x_mm=margin_left,
            item_y_mm=bottom_base_y,
            item_width_mm=scaled_item_w_c2,
            pcs_x_mm=pcs_x,
            pcs_y_mm=bottom_base_y + line_h,
            gap_mm=round(gap_pcs, 1)
        )

    # Nếu ép CASE_3
    if forced_case and str(forced_case).upper() in ("CASE_3", "CASE 3", "3"):
        c3_scale = forced_text_scale or 1.0
        allowed_item_w_c3 = (face_w - margin_right) - margin_left
        scaled_item_w_c3 = min(allowed_item_w_c3, w_item_full * c3_scale)
        pcs_x = face_w - margin_right - w_pcs
        return M3ResolutionResult(
            m3_case="CASE_3",
            text_scale=c3_scale,
            m3_x_mm=margin_left,
            m3_y_mm=max(5.0, bottom_base_y - line_h),
            item_x_mm=margin_left,
            item_y_mm=bottom_base_y,
            item_width_mm=scaled_item_w_c3,
            pcs_x_mm=pcs_x,
            pcs_y_mm=bottom_base_y + line_h,
            gap_mm=0.0
        )

    # --------------------------------------------------------------------------
    # THỬ NGHIỆM CASE 1 (ƯU TIÊN 1: NGANG DÒNG TÊN HÀNG)
    # --------------------------------------------------------------------------
    # M3 đặt tại x = 25mm
    # Tên hàng căn phải tại (face_w - margin_right)
    # Khoảng cách giữa M3 và Tên hàng: gap = (face_w - margin_right - w_item_scaled) - (margin_left + w_m3)
    # Điều kiện: gap >= 8mm  <=>  w_item_scaled <= (face_w - margin_right) - (margin_left + w_m3 + 8mm)
    max_allowed_item_w = (face_w - margin_right) - (margin_left + w_m3 + min_gap_mm)

    if max_allowed_item_w > 0:
        if w_item_full <= max_allowed_item_w:
            # Vừa vặn 100% không cần co chữ
            actual_gap = max_allowed_item_w - w_item_full + min_gap_mm
            item_x = (face_w - margin_right) - w_item_full
            return M3ResolutionResult(
                m3_case="CASE_1",
                text_scale=1.0,
                m3_x_mm=margin_left,
                m3_y_mm=bottom_base_y,
                item_x_mm=item_x,
                item_y_mm=bottom_base_y,
                item_width_mm=w_item_full,
                pcs_x_mm=face_w - margin_right - w_pcs,
                pcs_y_mm=bottom_base_y + line_h,
                gap_mm=round(actual_gap, 1)
            )
        else:
            # Thử co chữ
            needed_scale = max_allowed_item_w / w_item_full
            if needed_scale >= min_scale:
                chosen_scale = math.floor(needed_scale * 100) / 100.0  # Làm tròn xuống an toàn
                scaled_item_w = w_item_full * chosen_scale
                item_x = (face_w - margin_right) - scaled_item_w
                actual_gap = item_x - (margin_left + w_m3)
                return M3ResolutionResult(
                    m3_case="CASE_1",
                    text_scale=chosen_scale,
                    m3_x_mm=margin_left,
                    m3_y_mm=bottom_base_y,
                    item_x_mm=item_x,
                    item_y_mm=bottom_base_y,
                    item_width_mm=scaled_item_w,
                    pcs_x_mm=face_w - margin_right - w_pcs,
                    pcs_y_mm=bottom_base_y + line_h,
                    gap_mm=round(actual_gap, 1)
                )

    # --------------------------------------------------------------------------
    # THỬ NGHIỆM CASE 2 (ƯU TIÊN 2: ĐẨY LÊN TRÊN DÒNG TÊN HÀNG, BÊN TRÁI [XX PCS])
    # --------------------------------------------------------------------------
    # M3 đặt tại dòng trên (cùng hàng với PCS), căn trái tại margin_left (25mm)
    # [XX PCS] đặt căn phải tại (face_w - margin_right)
    # Khoảng cách giữa M3 và PCS: gap_pcs = (face_w - margin_right - w_pcs) - (margin_left + w_m3)
    # Điều kiện: gap_pcs >= 1 ký tự (char_w)
    pcs_x = face_w - margin_right - w_pcs
    gap_pcs = pcs_x - (margin_left + w_m3)

    # Tên hàng ở Case 2 đặt trên dòng riêng, căn lề trái 25mm, lề phải 80/77mm
    allowed_item_w_c2 = face_w - margin_right - margin_left
    c2_scale = 1.0
    if w_item_full > allowed_item_w_c2:
        c2_scale = max(min_scale, round(allowed_item_w_c2 / w_item_full, 2))

    scaled_item_w_c2 = min(allowed_item_w_c2, w_item_full * c2_scale)

    if gap_pcs >= char_w:
        return M3ResolutionResult(
            m3_case="CASE_2",
            text_scale=c2_scale,
            m3_x_mm=margin_left,
            m3_y_mm=bottom_base_y + line_h,
            item_x_mm=margin_left,
            item_y_mm=bottom_base_y,
            item_width_mm=scaled_item_w_c2,
            pcs_x_mm=pcs_x,
            pcs_y_mm=bottom_base_y + line_h,
            gap_mm=round(gap_pcs, 1)
        )

    # --------------------------------------------------------------------------
    # CASE 3 (ƯU TIÊN 3: ĐẨY XUỐNG DƯỚI DÒNG TÊN HÀNG)
    # --------------------------------------------------------------------------
    return M3ResolutionResult(
        m3_case="CASE_3",
        text_scale=c2_scale,
        m3_x_mm=margin_left,
        m3_y_mm=max(5.0, bottom_base_y - line_h),
        item_x_mm=margin_left,
        item_y_mm=bottom_base_y,
        item_width_mm=scaled_item_w_c2,
        pcs_x_mm=pcs_x,
        pcs_y_mm=bottom_base_y + line_h,
        gap_mm=round(gap_pcs, 1)
    )


def solve_m3_collision_asort(
    face_w: float,
    body_h: float,
    cluster_h: float,
    letter_h: float,
    m3_pt: float,
    item_name: str,
    item_pcs: int,
    m3_display: str,
    has_asort_square: bool,
    size_grid_w: float,
    margin_left: float = 25.0,
    margin_right: float = 80.0,
    min_gap_mm: float = 8.0,
    min_scale: float = 0.60
) -> M3ResolutionResult:
    """
    Cây quyết định 3 cấp ưu tiên cho hàng ASORT:
    - Case 1: Đặt M3 dưới dòng Tên sản phẩm, cách khung bảng Size bên phải >= 8mm
              và cách khung vuông 110x110mm (nếu có) >= 8mm (hoặc lề trái >= 25mm nếu không có khung vuông).
    - Case 2: Đẩy M3 lên phía trên dòng Tên sản phẩm (bên trái [XX PCS]), cách [XX PCS] >= 1 ký tự.
    - Case 3: Đẩy M3 xuống dưới khung bảng Size, căn trái theo Tên sản phẩm.
    """
    letter_font_pt = get_font_size_pt(letter_h)
    w_m3 = get_text_width_mm(m3_display, m3_pt, font_name="Helvetica-Bold")
    w_item_full = get_text_width_mm(item_name, letter_font_pt, font_name="Helvetica-Bold")
    pcs_str = f"{item_pcs} PCS"
    w_pcs = get_text_width_mm(pcs_str, letter_font_pt, font_name="Helvetica-Bold")
    char_w = get_char_width_mm(letter_font_pt)

    line_h = letter_h * 1.35
    bottom_base_y = max(20.0, (body_h - cluster_h) / 2.0)

    # Xác định điểm bắt đầu của M3 bên trái
    if has_asort_square:
        # Cách khung vuông (10 + 110 = 120mm) tối thiểu 8mm
        m3_start_x = 120.0 + min_gap_mm  # 128 mm
    else:
        m3_start_x = max(25.0, margin_left)

    # Điểm kết thúc bên phải của M3: Trước bảng size tối thiểu 8mm
    size_grid_start_x = face_w - margin_right - size_grid_w
    available_m3_w = size_grid_start_x - m3_start_x - min_gap_mm

    allowed_item_w = face_w - margin_right - margin_left
    item_scale = 1.0
    if w_item_full > allowed_item_w:
        item_scale = max(min_scale, round(allowed_item_w / w_item_full, 2))

    # Case 1: Đặt M3 bên dưới dòng tên hàng
    if available_m3_w >= w_m3:
        return M3ResolutionResult(
            m3_case="CASE_1",
            text_scale=item_scale,
            m3_x_mm=m3_start_x,
            m3_y_mm=bottom_base_y,
            item_x_mm=m3_start_x,
            item_y_mm=bottom_base_y + line_h,
            item_width_mm=min(allowed_item_w, w_item_full * item_scale),
            pcs_x_mm=face_w - margin_right - w_pcs,
            pcs_y_mm=bottom_base_y + line_h,
            gap_mm=round(available_m3_w - w_m3, 1)
        )

    # Case 2: Đẩy M3 lên phía trên dòng tên hàng (ngang dòng PCS)
    pcs_x = face_w - margin_right - w_pcs
    gap_pcs = pcs_x - (m3_start_x + w_m3)
    if gap_pcs >= char_w:
        return M3ResolutionResult(
            m3_case="CASE_2",
            text_scale=item_scale,
            m3_x_mm=m3_start_x,
            m3_y_mm=bottom_base_y + line_h * 2,
            item_x_mm=m3_start_x,
            item_y_mm=bottom_base_y + line_h,
            item_width_mm=min(allowed_item_w, w_item_full * item_scale),
            pcs_x_mm=pcs_x,
            pcs_y_mm=bottom_base_y + line_h * 2,
            gap_mm=round(gap_pcs, 1)
        )

    # Case 3: Đẩy M3 xuống dưới khung bảng Size
    return M3ResolutionResult(
        m3_case="CASE_3",
        text_scale=item_scale,
        m3_x_mm=m3_start_x,
        m3_y_mm=max(5.0, bottom_base_y - line_h),
        item_x_mm=m3_start_x,
        item_y_mm=bottom_base_y + line_h,
        item_width_mm=min(allowed_item_w, w_item_full * item_scale),
        pcs_x_mm=pcs_x,
        pcs_y_mm=bottom_base_y + line_h,
        gap_mm=round(gap_pcs, 1)
    )


# ==============================================================================
# 4. BỐ CỤC MẶT 1 & MẶT 3 (XUẤT KHẨU, PORT CODE & ISO ICONS)
# ==============================================================================

def solve_face1_face3_layout(
    order: CartonPlateOrder,
    face_idx: int,
    face_w: float,
    body_h: float,
    x_offset: float,
    y_offset: float,
    cluster_h: float,
    letter_h: float,
    port_top_margin: float = 30.0,
    port_right_margin: float = 25.0
) -> FaceLayout:
    """
    Tính toán bố cục 2D cho Mặt 1 và Mặt 3:
      - Mã cảng (Port Code) cách trên 30mm, cách phải 25mm.
      - 2 icon ISO (Keep Dry & This Way Up) đặt ngay dưới mã cảng.
      - Cụm nội dung xuất khẩu chính căn giữa 2 chiều (nếu Customer Name trống).
    """
    face_name = f"Mặt {face_idx}"
    layout = FaceLayout(
        face_index=face_idx,
        face_name=face_name,
        width_mm=face_w,
        height_mm=body_h,
        x_global_offset_mm=x_offset,
        y_global_offset_mm=y_offset
    )

    letter_font_pt = get_font_size_pt(letter_h)

    # 1. Mã cảng (Port Code, VD: 8465/FR)
    port_code_str = order.port_country_display
    if port_code_str:
        w_port = get_text_width_mm(port_code_str, letter_font_pt)
        port_x = face_w - port_right_margin - w_port
        port_y = body_h - port_top_margin

        layout.text_elements.append(TextElement(
            text=port_code_str,
            x_mm=port_x,
            y_mm=port_y,
            font_size_pt=letter_font_pt,
            width_mm=w_port,
            height_mm=letter_h
        ))

        # 2. Hai biểu tượng ISO đặt ngay dưới mã cảng
        icon_w = 22.0
        icon_h = 26.0
        icon_y = port_y - icon_h - 10.0
        icon1_x = face_w - port_right_margin - (icon_w * 2 + 8.0)
        icon2_x = icon1_x + icon_w + 8.0

        layout.icon_elements.append(IconElement(
            icon_type="keep_dry",
            x_mm=icon1_x,
            y_mm=icon_y,
            width_mm=icon_w,
            height_mm=icon_h
        ))
        layout.icon_elements.append(IconElement(
            icon_type="this_way_up",
            x_mm=icon2_x,
            y_mm=icon_y,
            width_mm=icon_w,
            height_mm=icon_h
        ))

    # 3. Cụm nội dung chính
    lines: List[str] = []
    has_customer = bool(order.customer_name and order.customer_name.strip())
    if has_customer:
        lines.append(order.customer_name.strip())

    if order.po_no:
        lines.append(f"PO NO. {order.po_no}")
    if order.gross_w is not None:
        lines.append(f"GROSS WEIGHT : {order.gross_w:.2f} KGS")
    if order.net_w is not None:
        lines.append(f"NET WEIGHT       : {order.net_w:.2f} KGS")

    # Kích thước cm
    if order.m_length_cm and order.m_width_cm and order.m_height_cm:
        l_c = int(round(order.m_length_cm))
        w_c = int(round(order.m_width_cm))
        h_c = int(round(order.m_height_cm))
        lines.append(f"MEASUREMENT  : {l_c} CM X {w_c} CM X {h_c} CM")
    else:
        lines.append("MEASUREMENT")

    lines.append(order.made_in or "MADE IN VIETNAM")

    line_spacing = letter_h * 1.55
    total_text_h = len(lines) * line_spacing

    # Căn giữa 2 chiều (trên-dưới và trái-phải)
    start_y = (body_h + total_text_h) / 2.0 - letter_h

    for idx_line, line_text in enumerate(lines):
        curr_y = start_y - (idx_line * line_spacing)
        line_w = get_text_width_mm(line_text, letter_font_pt)
        curr_x = (face_w - line_w) / 2.0  # Căn giữa chiều ngang

        layout.text_elements.append(TextElement(
            text=line_text,
            x_mm=curr_x,
            y_mm=curr_y,
            font_size_pt=letter_font_pt,
            width_mm=line_w,
            height_mm=letter_h,
            align="center"
        ))

    return layout


# ==============================================================================
# 5. BỐ CỤC MẶT 2 & MẶT 4 (MẶT HÔNG, ASORT MATRIX & M3)
# ==============================================================================

def solve_face2_face4_layout(
    order: CartonPlateOrder,
    face_idx: int,
    face_w: float,
    body_h: float,
    x_offset: float,
    y_offset: float,
    computed_layout: ComputedLayout
) -> Tuple[FaceLayout, M3ResolutionResult]:
    """
    Tính toán bố cục 2D cho Mặt 2 và Mặt 4:
      - Khung Sample Code đặt ở nắp trên Mặt 2 (không đặt ở Mặt 4).
      - Ô vuông 110x110 mm nếu đủ điều kiện (cách mép trái 10mm).
      - Bảng phân rã Size nếu là hàng Asort.
      - Giải thuật va chạm M3 (Case 1 -> Case 2 -> Case 3).
    """
    face_name = f"Mặt {face_idx}"
    layout = FaceLayout(
        face_index=face_idx,
        face_name=face_name,
        width_mm=face_w,
        height_mm=body_h,
        x_global_offset_mm=x_offset,
        y_global_offset_mm=y_offset
    )

    letter_h = computed_layout.letter_height_mm
    letter_font_pt = get_font_size_pt(letter_h)
    m3_pt = computed_layout.m3_pt

    margin_left = computed_layout.left_margin_mm
    margin_right = (
        computed_layout.shipping_label_clearance_face2_mm
        if face_idx == 2
        else computed_layout.shipping_label_clearance_face4_mm
    )

    # 1. Khung vuông Asort 110x110 mm (nếu có)
    if computed_layout.has_asort_square:
        sq_w = 110.0
        sq_h = 110.0
        sq_x = 10.0
        sq_y = (body_h - sq_h) / 2.0
        layout.box_elements.append(BoxElement(
            x_mm=sq_x,
            y_mm=sq_y,
            width_mm=sq_w,
            height_mm=sq_h,
            line_width_pt=1.5,
            label="Asort Square 110x110"
        ))

    # 2. Bảng kê ma trận size (hàng Asort)
    grid_w = 0.0
    if order.box_type == BoxType.ASORT.value and order.asort_matrix:
        sizes = [str(item.get("size", "")) for item in order.asort_matrix if item.get("size")]
        qtys = [int(item.get("qty", 0) or 0) for item in order.asort_matrix if item.get("size")]
        num_cells = len(sizes)
        cell_w = 16.0
        cell_h = 12.0
        grid_w = num_cells * cell_w
        grid_h = cell_h * 2  # Dòng size và dòng số lượng

        grid_x = face_w - margin_right - grid_w
        grid_y = (body_h - grid_h) / 2.0

        layout.size_grids.append(SizeGridElement(
            x_mm=grid_x,
            y_mm=grid_y,
            color_code=order.asort_matrix[0].get("color"),
            sizes=sizes,
            quantities=qtys,
            cell_w_mm=cell_w,
            cell_h_mm=cell_h,
            total_w_mm=grid_w,
            total_h_mm=grid_h
        ))

    # 3. Giải thuật vị trí M3
    item_name = order.item_name or "PRODUCT NAME"
    item_pcs = order.item_pcs or 24
    m3_str = order.volume_m3_display or "0.00 M3 (C)"

    # Kiểm tra xem có cấu hình ép vị trí M3 hoặc hệ số co chữ từ JSON không
    forced_case = getattr(order, "m3_selected_case", None)
    if not forced_case and hasattr(order, "computed_layout") and order.computed_layout:
        forced_case = getattr(order.computed_layout, "m3_case", None)

    forced_text_scale = None
    if hasattr(order, "computed_layout") and order.computed_layout:
        ts = getattr(order.computed_layout, "text_scale", 1.0)
        if ts and ts != 1.0:
            forced_text_scale = float(ts)

    if order.box_type == BoxType.SOLID.value:
        m3_res = solve_m3_collision_solid(
            face_w=face_w,
            body_h=body_h,
            cluster_h=computed_layout.cluster_height_mm,
            letter_h=letter_h,
            m3_pt=m3_pt,
            item_name=item_name,
            item_pcs=item_pcs,
            m3_display=m3_str,
            margin_left=margin_left,
            margin_right=margin_right,
            forced_case=forced_case,
            forced_text_scale=forced_text_scale
        )
    else:
        m3_res = solve_m3_collision_asort(
            face_w=face_w,
            body_h=body_h,
            cluster_h=computed_layout.cluster_height_mm,
            letter_h=letter_h,
            m3_pt=m3_pt,
            item_name=item_name,
            item_pcs=item_pcs,
            m3_display=m3_str,
            has_asort_square=computed_layout.has_asort_square,
            size_grid_w=grid_w,
            margin_left=margin_left,
            margin_right=margin_right
        )

    # 4. Thêm các phần tử văn bản theo kết quả M3 Resolution
    # a. Khối M3
    w_m3 = get_text_width_mm(m3_str, m3_pt)
    layout.text_elements.append(TextElement(
        text=m3_str,
        x_mm=m3_res.m3_x_mm,
        y_mm=m3_res.m3_y_mm,
        font_size_pt=m3_pt,
        width_mm=w_m3,
        height_mm=m3_pt * PT_TO_MM
    ))

    # b. Tên sản phẩm (có scale_x nếu cần co chữ)
    layout.text_elements.append(TextElement(
        text=item_name,
        x_mm=m3_res.item_x_mm,
        y_mm=m3_res.item_y_mm,
        font_size_pt=letter_font_pt,
        scale_x=m3_res.text_scale,
        width_mm=m3_res.item_width_mm,
        height_mm=letter_h
    ))

    # c. Số lượng [XX PCS]
    pcs_str = f"{item_pcs} PCS"
    w_pcs = get_text_width_mm(pcs_str, letter_font_pt)
    layout.text_elements.append(TextElement(
        text=pcs_str,
        x_mm=m3_res.pcs_x_mm,
        y_mm=m3_res.pcs_y_mm,
        font_size_pt=letter_font_pt,
        width_mm=w_pcs,
        height_mm=letter_h
    ))

    # d. Mã Item Code & Mã Size trên dòng trên cùng
    line_h = letter_h * 1.35
    top_line_y = m3_res.pcs_y_mm + line_h
    code_text_parts = []
    if order.item_code_01:
        code_text_parts.append(order.item_code_01)
    if order.item_code_02 and order.box_type == BoxType.SOLID.value:
        code_text_parts.append(f"-{order.item_code_02}")
    top_code_str = " ".join(code_text_parts)

    if top_code_str:
        w_top_code = get_text_width_mm(top_code_str, letter_font_pt)
        layout.text_elements.append(TextElement(
            text=top_code_str,
            x_mm=margin_left if not computed_layout.has_asort_square else 128.0,
            y_mm=top_line_y,
            font_size_pt=letter_font_pt,
            width_mm=w_top_code,
            height_mm=letter_h
        ))

    return layout, m3_res


# ==============================================================================
# 6. PIPELINE TỔNG THỂ: SOLVE COMPLETE PLATE LAYOUT
# ==============================================================================

class LayoutSolver:
    """Bộ giải thuật hình học tổng thể cho toàn bộ bản in carton."""

    def __init__(self, rule_engine: Optional[RuleEngine] = None) -> None:
        self.rule_engine = rule_engine or RuleEngine()

    def solve_layout(self, order: CartonPlateOrder) -> PlateLayoutPlan:
        """
        Tính toán toàn bộ hình học 2D, giải quyết va chạm M3, định vị ô vuông 110x110,
        và cập nhật trực tiếp vào order.computed_layout.
        """
        # 1. Chạy Rule Engine nạp các thông số chuẩn
        computed = self.rule_engine.apply_rules_to_order(order)
        dims = RuleEngine.convert_carton_dimensions(
            l_excel=float(order.m_length_mm),
            w_excel=float(order.m_width_mm),
            h_excel=float(order.m_height_mm)
        )

        plan = PlateLayoutPlan(
            order_code=order.code_str,
            plate_no=order.plate_no_str,
            dimensions=dims,
            computed_layout=computed
        )

        # 2. Xếp đặt Mặt 1 & Mặt 3
        f1_bounds = computed.face_bounds["face1"]
        f1_layout = solve_face1_face3_layout(
            order=order,
            face_idx=1,
            face_w=dims.face1_w,
            body_h=dims.body_h,
            x_offset=f1_bounds.x_start_mm,
            y_offset=f1_bounds.y_start_mm,
            cluster_h=computed.cluster_height_mm,
            letter_h=computed.letter_height_mm,
            port_top_margin=computed.port_code_top_margin_mm,
            port_right_margin=computed.port_code_right_margin_mm
        )
        plan.faces[1] = f1_layout

        f3_bounds = computed.face_bounds["face3"]
        f3_layout = solve_face1_face3_layout(
            order=order,
            face_idx=3,
            face_w=dims.face3_w,
            body_h=dims.body_h,
            x_offset=f3_bounds.x_start_mm,
            y_offset=f3_bounds.y_start_mm,
            cluster_h=computed.cluster_height_mm,
            letter_h=computed.letter_height_mm,
            port_top_margin=computed.port_code_top_margin_mm,
            port_right_margin=computed.port_code_right_margin_mm
        )
        plan.faces[3] = f3_layout

        # 3. Xếp đặt Mặt 2 & Mặt 4
        f2_bounds = computed.face_bounds["face2"]
        f2_layout, m3_res_f2 = solve_face2_face4_layout(
            order=order,
            face_idx=2,
            face_w=dims.face2_w,
            body_h=dims.body_h,
            x_offset=f2_bounds.x_start_mm,
            y_offset=f2_bounds.y_start_mm,
            computed_layout=computed
        )
        plan.faces[2] = f2_layout

        f4_bounds = computed.face_bounds["face4"]
        f4_layout, _ = solve_face2_face4_layout(
            order=order,
            face_idx=4,
            face_w=dims.face4_w,
            body_h=dims.body_h,
            x_offset=f4_bounds.x_start_mm,
            y_offset=f4_bounds.y_start_mm,
            computed_layout=computed
        )
        plan.faces[4] = f4_layout

        # 4. Cập nhật thông số M3 và tỷ lệ co chữ vào computed_layout
        computed.m3_case = m3_res_f2.m3_case
        computed.text_scale = m3_res_f2.text_scale
        computed.m3_x_mm = m3_res_f2.m3_x_mm
        computed.m3_y_mm = m3_res_f2.m3_y_mm
        computed.bottom_distance_mm = round(m3_res_f2.m3_y_mm, 1)

        # 5. Khung Sample Code tại nắp trên Mặt 2
        sample_code_str = order.sample_code or ""
        if sample_code_str:
            top_flap_w = dims.face2_w
            top_flap_h = dims.flap_h
            box_w = 95.0
            box_h = 22.0
            b_x = (top_flap_w - box_w) / 2.0
            b_y = (top_flap_h - box_h) / 2.0

            flap_layout = FaceLayout(
                face_index=2,
                face_name="Nắp trên Mặt 2",
                width_mm=top_flap_w,
                height_mm=top_flap_h,
                x_global_offset_mm=f2_bounds.x_start_mm,
                y_global_offset_mm=f2_bounds.y_end_mm
            )

            flap_layout.box_elements.append(BoxElement(
                x_mm=b_x,
                y_mm=b_y,
                width_mm=box_w,
                height_mm=box_h,
                line_width_pt=1.0,
                label="Sample Code Box"
            ))

            font_pt = get_font_size_pt(8.0)
            text_w = get_text_width_mm(sample_code_str, font_pt)
            t_x = (top_flap_w - text_w) / 2.0
            t_y = b_y + (box_h - 8.0) / 2.0

            flap_layout.text_elements.append(TextElement(
                text=sample_code_str,
                x_mm=t_x,
                y_mm=t_y,
                font_size_pt=font_pt,
                width_mm=text_w,
                height_mm=8.0,
                align="center"
            ))

            plan.top_flaps[2] = flap_layout

        order.computed_layout = computed
        return plan


def solve_and_update_orders(
    orders: List[CartonPlateOrder],
    rules: Optional[Dict[str, Any]] = None
) -> List[PlateLayoutPlan]:
    """
    Tính toán và giải thuật hình học cho toàn bộ danh sách bản in,
    cập nhật lại trường computed_layout trên từng đối tượng.
    """
    engine = RuleEngine(rules_data=rules)
    solver = LayoutSolver(rule_engine=engine)
    plans: List[PlateLayoutPlan] = []

    for order in orders:
        plan = solver.solve_layout(order)
        plans.append(plan)

    return plans
