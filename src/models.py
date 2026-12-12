# -*- coding: utf-8 -*-
"""
Carton Prepress Automation Engine
Data Models & Schema Contracts (src/models.py)

Khai báo toàn bộ cấu trúc dữ liệu chuẩn cho hệ thống tự động hóa bản in thùng carton:
- Sử dụng chuẩn thư viện chuẩn có sẵn của Python là dataclasses (không phụ thuộc pydantic).
- Tương thích 100% với schema bảng cơ sở dữ liệu TD_ORDER & TD_ORDER_LIST.
- Hỗ trợ đầy đủ ma trận Asort (asort_matrix: list[dict]) cho hàng Asort.
- Lưu trữ toàn bộ thông số tọa độ, dung sai và quy chuẩn tính toán (computed_layout: ComputedLayout).
- Hỗ trợ chuyển đổi qua lại giữa SQL Record, JSON Parameter và Object Python qua model_dump/model_validate.
"""

from __future__ import annotations

import json
from dataclasses import dataclass, field, asdict
from datetime import datetime
from enum import Enum, IntEnum
from pathlib import Path
from typing import Any, Dict, List, Optional, Union


# ==============================================================================
# ENUMS & CONSTANTS
# ==============================================================================

class BoxType(IntEnum):
    """Phân loại quy cách đóng gói thùng carton."""
    UNKNOWN = 0
    SOLID = 1  # Thùng đóng 1 mã màu / 1 size duy nhất (nhiều chiếc cùng loại)
    ASORT = 2  # Thùng phối hợp nhiều size (Asortment) có bảng phân rã tỷ lệ size


class FluteType(str, Enum):
    """Kết cấu sóng giấy thùng carton theo độ cao."""
    CF = "CF"      # Sóng đơn C250/S185/C250 (1 lớp sóng, H <= 110mm)
    CBF = "CBF"    # Sóng đôi C150/S115*3/C150 (2 lớp sóng, H > 110mm)


class TierLevel(IntEnum):
    """Phân cấp cụm in theo chiều cao thùng."""
    TIER_1 = 1  # 72mm <= H < 142mm -> Cụm in 50mm, chữ 6.0mm, M3 24pt
    TIER_2 = 2  # 142mm <= H < 327mm -> Cụm in 75mm, chữ 10.0mm, M3 32pt
    TIER_3 = 3  # H >= 327mm -> Cụm in 100mm, chữ 12.5mm, M3 39pt


class M3Case(str, Enum):
    """Cây quyết định ưu tiên 3 cấp định vị khối thể tích M3."""
    CASE_1 = "CASE_1"  # Ngang dòng với tên hàng (cách lề trái 25mm, cách tên hàng >= 8mm, co chữ >= 60%)
    CASE_2 = "CASE_2"  # Đẩy lên hàng trên tên hàng (ngang hàng [XX PCS], căn lề trái với tên hàng)
    CASE_3 = "CASE_3"  # Đẩy xuống dưới dòng tên hàng (Solid) hoặc dưới khung size (Asort)


# ==============================================================================
# SUB-MODELS (Bố cục, Kích thước, Dung sai, Tọa độ)
# ==============================================================================

@dataclass
class CartonAllowances:
    """Độ bù kích thước trải phẳng bản vẽ kỹ thuật thùng carton (mm)."""
    glue_flap: float = 32.0
    face1_add: float = 8.0
    face2_add: float = 8.0
    face3_add: float = 8.0
    face4_add: float = 5.0
    height_add: float = 16.0
    flap_add: float = 2.0

    def to_dict(self) -> Dict[str, float]:
        return asdict(self)

    @classmethod
    def from_dict(cls, data: Optional[Dict[str, Any]]) -> "CartonAllowances":
        if not data:
            return cls()
        return cls(
            glue_flap=float(data.get("glue_flap", 32.0)),
            face1_add=float(data.get("face1_add", 8.0)),
            face2_add=float(data.get("face2_add", 8.0)),
            face3_add=float(data.get("face3_add", 8.0)),
            face4_add=float(data.get("face4_add", 5.0)),
            height_add=float(data.get("height_add", 16.0)),
            flap_add=float(data.get("flap_add", 2.0)),
        )


@dataclass
class FaceCoordinates:
    """Tọa độ hình chữ nhật 2D của 1 mặt thùng trên bản vẽ trải phẳng (CAD Sheet)."""
    face_index: int = 1
    x_start_mm: float = 0.0
    x_end_mm: float = 0.0
    y_start_mm: float = 0.0
    y_end_mm: float = 0.0
    width_mm: float = 0.0
    height_mm: float = 0.0

    def to_dict(self) -> Dict[str, Any]:
        return asdict(self)

    @classmethod
    def from_dict(cls, data: Optional[Dict[str, Any]]) -> "FaceCoordinates":
        if not data:
            return cls()
        return cls(
            face_index=int(data.get("face_index", 1)),
            x_start_mm=float(data.get("x_start_mm", 0.0)),
            x_end_mm=float(data.get("x_end_mm", 0.0)),
            y_start_mm=float(data.get("y_start_mm", 0.0)),
            y_end_mm=float(data.get("y_end_mm", 0.0)),
            width_mm=float(data.get("width_mm", 0.0)),
            height_mm=float(data.get("height_mm", 0.0)),
        )


@dataclass
class AsortSizeEntry:
    """Cấu trúc một ô trong ma trận phân bổ size hàng Asort."""
    col: int = 1
    row: int = 1
    size: str = ""
    qty: Optional[int] = None
    raw_text: Optional[str] = None

    def to_dict(self) -> Dict[str, Any]:
        return asdict(self)

    @classmethod
    def from_dict(cls, data: Optional[Dict[str, Any]]) -> "AsortSizeEntry":
        if not data:
            return cls()
        return cls(
            col=int(data.get("col", 1)),
            row=int(data.get("row", 1)),
            size=str(data.get("size", "")),
            qty=int(data["qty"]) if data.get("qty") is not None else None,
            raw_text=data.get("raw_text"),
        )


@dataclass
class ComputedLayout:
    """Toàn bộ thông số bố cục, tọa độ và quy chuẩn kỹ thuật đã tính toán cho bản in."""
    tier: int = 2
    cluster_height_mm: float = 75.0
    letter_height_mm: float = 10.0
    m3_pt: float = 32.0

    # Sóng giấy & Vật liệu
    flute_type: str = "CBF"
    flute_material: str = "C150/S115*3/C150 (CBF)"

    # Quy tắc Khung vuông Asort 110x110mm
    has_asort_square: bool = False
    asort_square_w_mm: float = 110.0
    asort_square_h_mm: float = 110.0

    # Lề & Vùng an toàn
    left_margin_mm: float = 25.0
    shipping_label_clearance_face2_mm: float = 80.0
    shipping_label_clearance_face4_mm: float = 77.0
    port_code_top_margin_mm: float = 30.0
    port_code_right_margin_mm: float = 25.0

    # Dung sai & Kích thước trải phẳng (Draw dimensions)
    allowances: CartonAllowances = field(default_factory=CartonAllowances)
    face1_draw_mm: float = 0.0
    face2_draw_mm: float = 0.0
    face3_draw_mm: float = 0.0
    face4_draw_mm: float = 0.0
    height_draw_mm: float = 0.0
    top_flap_draw_mm: float = 0.0
    bottom_flap_draw_mm: float = 0.0
    total_blank_width_mm: float = 0.0
    total_blank_height_mm: float = 0.0

    # Thuật toán định vị M3 & Co chữ
    m3_case: str = "CASE_1"
    text_scale: float = 1.0
    m3_x_mm: float = 0.0
    m3_y_mm: float = 0.0
    bottom_distance_mm: float = 0.0

    # Tọa độ 4 mặt trên tấm phôi trải phẳng
    face_bounds: Dict[str, FaceCoordinates] = field(default_factory=dict)

    def to_dict(self) -> Dict[str, Any]:
        d = asdict(self)
        if isinstance(self.allowances, CartonAllowances):
            d["allowances"] = self.allowances.to_dict()
        if isinstance(self.face_bounds, dict):
            d["face_bounds"] = {
                k: (v.to_dict() if isinstance(v, FaceCoordinates) else v)
                for k, v in self.face_bounds.items()
            }
        return d

    @classmethod
    def from_dict(cls, data: Optional[Dict[str, Any]]) -> "ComputedLayout":
        if not data:
            return cls()

        allowances_data = data.get("allowances")
        allowances = (
            CartonAllowances.from_dict(allowances_data)
            if isinstance(allowances_data, dict)
            else (allowances_data if isinstance(allowances_data, CartonAllowances) else CartonAllowances())
        )

        face_bounds_data = data.get("face_bounds", {})
        face_bounds = {}
        if isinstance(face_bounds_data, dict):
            for k, v in face_bounds_data.items():
                if isinstance(v, dict):
                    face_bounds[k] = FaceCoordinates.from_dict(v)
                elif isinstance(v, FaceCoordinates):
                    face_bounds[k] = v

        return cls(
            tier=int(data.get("tier", 2)),
            cluster_height_mm=float(data.get("cluster_height_mm", 75.0)),
            letter_height_mm=float(data.get("letter_height_mm", 10.0)),
            m3_pt=float(data.get("m3_pt", 32.0)),
            flute_type=str(data.get("flute_type", "CBF")),
            flute_material=str(data.get("flute_material", "C150/S115*3/C150 (CBF)")),
            has_asort_square=bool(data.get("has_asort_square", False)),
            asort_square_w_mm=float(data.get("asort_square_w_mm", 110.0)),
            asort_square_h_mm=float(data.get("asort_square_h_mm", 110.0)),
            left_margin_mm=float(data.get("left_margin_mm", 25.0)),
            shipping_label_clearance_face2_mm=float(data.get("shipping_label_clearance_face2_mm", 80.0)),
            shipping_label_clearance_face4_mm=float(data.get("shipping_label_clearance_face4_mm", 77.0)),
            port_code_top_margin_mm=float(data.get("port_code_top_margin_mm", 30.0)),
            port_code_right_margin_mm=float(data.get("port_code_right_margin_mm", 25.0)),
            allowances=allowances,
            face1_draw_mm=float(data.get("face1_draw_mm", 0.0)),
            face2_draw_mm=float(data.get("face2_draw_mm", 0.0)),
            face3_draw_mm=float(data.get("face3_draw_mm", 0.0)),
            face4_draw_mm=float(data.get("face4_draw_mm", 0.0)),
            height_draw_mm=float(data.get("height_draw_mm", 0.0)),
            top_flap_draw_mm=float(data.get("top_flap_draw_mm", 0.0)),
            bottom_flap_draw_mm=float(data.get("bottom_flap_draw_mm", 0.0)),
            total_blank_width_mm=float(data.get("total_blank_width_mm", 0.0)),
            total_blank_height_mm=float(data.get("total_blank_height_mm", 0.0)),
            m3_case=str(data.get("m3_case", "CASE_1")),
            text_scale=float(data.get("text_scale", 1.0)),
            m3_x_mm=float(data.get("m3_x_mm", 0.0)),
            m3_y_mm=float(data.get("m3_y_mm", 0.0)),
            bottom_distance_mm=float(data.get("bottom_distance_mm", 0.0)),
            face_bounds=face_bounds,
        )


# ==============================================================================
# MAIN DATA CONTRACT: CartonPlateOrder (Pure Python Dataclass)
# ==============================================================================

# Bản đồ ánh xạ SQL Aliases hoa -> trường thuộc tính thường
SQL_ALIAS_MAP = {
    "SEQUENCE_NO": "sequence_no",
    "C_TIME": "c_time",
    "FILE_NM": "file_nm",
    "SHEET_NM": "sheet_nm",
    "PROC_FLG": "proc_flg",
    "BOX_TYPE": "box_type",
    "H_CUSTOMER": "h_customer",
    "H_ITEM": "h_item",
    "H_CONTROL_NO": "h_control_no",
    "H_COLOR_01": "h_color_01",
    "H_COLOR_02": "h_color_02",
    "H_COLOR_03": "h_color_03",
    "H_COLOR_04": "h_color_04",
    "SAMPLE_CODE": "sample_code",
    "CUSTOMER_NAME": "customer_name",
    "PO_NO": "po_no",
    "GROSS_W": "gross_w",
    "NET_W": "net_w",
    "M_LENGTH_CM": "m_length_cm",
    "M_WIDTH_CM": "m_width_cm",
    "M_HEIGHT_CM": "m_height_cm",
    "M_LENGTH_MM": "m_length_mm",
    "M_WIDTH_MM": "m_width_mm",
    "M_HEIGHT_MM": "m_height_mm",
    "MADE_IN": "made_in",
    "CUSTOMER_COUNTORY": "customer_countory",
    "ITEM_CODE_01": "item_code_01",
    "ITEM_CODE_02": "item_code_02",
    "ITEM_PCS": "item_pcs",
    "CONST_TEXT": "const_text",
    "ITEM_NAME": "item_name",
    "M3_DATA_01": "m3_data_01",
    "M3_DATA_02": "m3_data_02",
    "M3_DATA_03": "m3_data_03",
    "CUSTOMER_COUNTORY_2": "customer_countory_2",
}


@dataclass
class CartonPlateOrder:
    """
    Data Contract trung tâm cho từng bản in thùng carton (Pure Python Dataclass).
    Đảm bảo tương thích 100% với schema bảng cơ sở dữ liệu TD_ORDER và TD_ORDER_LIST.
    Hỗ trợ cả khởi tạo qua tên trường chữ thường và tên trường SQL chữ hoa (SEQUENCE_NO, M_LENGTH_MM...).
    """
    sequence_no: int = 0
    c_time: datetime = field(default_factory=datetime.now)
    file_nm: str = ""
    sheet_nm: str = ""
    proc_flg: int = 0
    box_type: int = 1

    h_customer: Optional[str] = None
    h_item: Optional[str] = None
    h_control_no: Optional[str] = None
    h_color_01: Optional[str] = None
    h_color_02: Optional[str] = None
    h_color_03: Optional[str] = None
    h_color_04: Optional[str] = None
    sample_code: Optional[str] = None

    customer_name: Optional[str] = None
    po_no: Optional[str] = None
    gross_w: Optional[float] = None
    net_w: Optional[float] = None

    m_length_cm: Optional[float] = None
    m_width_cm: Optional[float] = None
    m_height_cm: Optional[float] = None

    m_length_mm: int = 0
    m_width_mm: int = 0
    m_height_mm: int = 0

    made_in: Optional[str] = "MADE IN VIETNAM"
    customer_countory: Optional[str] = None
    item_code_01: Optional[str] = None
    item_code_02: Optional[str] = None
    item_pcs: Optional[int] = None
    const_text: Optional[str] = "PCS"
    item_name: Optional[str] = None

    m3_data_01: Optional[str] = None
    m3_data_02: Optional[str] = "M3"
    m3_data_03: Optional[str] = None
    customer_countory_2: Optional[str] = None

    asort_matrix: List[Dict[str, Any]] = field(default_factory=list)
    computed_layout: Optional[ComputedLayout] = None
    customer_tag: str = "MAY SAKURAI-TAKE"
    designer: Optional[str] = "T.ANH"
    special_mention: Optional[str] = "Nội dung chính bản (A)\ncăn giữa trên dưới"

    quantity: Optional[int] = None
    order_quantity: Optional[int] = None
    lot_code: Optional[str] = None
    m3_selected_case: Optional[str] = None
    model_extra: Dict[str, Any] = field(default_factory=dict)

    def __init__(self, **kwargs: Any) -> None:
        """
        Khởi tạo linh hoạt, tự động chuẩn hóa các tham số SQL chữ hoa
        (SEQUENCE_NO, M_LENGTH_MM, v.v.) và chuyển đổi kiểu dữ liệu an toàn.
        """
        self.model_extra = {}
        normalized: Dict[str, Any] = {}

        # 1. Ánh xạ các key chữ hoa sang chữ thường
        for k, v in kwargs.items():
            norm_k = SQL_ALIAS_MAP.get(k, k.lower())
            normalized[norm_k] = v

        # 2. Xử lý các trường số & float an toàn
        def to_float(val: Any) -> Optional[float]:
            if val is None or val == "":
                return None
            try:
                return round(float(val), 2)
            except (ValueError, TypeError):
                return None

        def to_int(val: Any, default: int = 0) -> int:
            if val is None or val == "":
                return default
            try:
                return int(round(float(val)))
            except (ValueError, TypeError):
                return default

        # 3. Gán các trường chính
        self.sequence_no = to_int(normalized.get("sequence_no", 0))

        c_time_val = normalized.get("c_time")
        if isinstance(c_time_val, datetime):
            self.c_time = c_time_val
        elif isinstance(c_time_val, str):
            try:
                self.c_time = datetime.fromisoformat(c_time_val)
            except Exception:
                self.c_time = datetime.now()
        else:
            self.c_time = datetime.now()

        self.file_nm = str(normalized.get("file_nm", ""))
        self.sheet_nm = str(normalized.get("sheet_nm", ""))
        self.proc_flg = to_int(normalized.get("proc_flg", 0))
        self.box_type = to_int(normalized.get("box_type", 1), default=1)

        self.h_customer = normalized.get("h_customer")
        self.h_item = normalized.get("h_item")
        self.h_control_no = normalized.get("h_control_no")
        self.h_color_01 = normalized.get("h_color_01")
        self.h_color_02 = normalized.get("h_color_02")
        self.h_color_03 = normalized.get("h_color_03")
        self.h_color_04 = normalized.get("h_color_04")
        self.sample_code = normalized.get("sample_code")

        self.customer_name = normalized.get("customer_name")
        self.po_no = normalized.get("po_no")
        self.gross_w = to_float(normalized.get("gross_w"))
        self.net_w = to_float(normalized.get("net_w"))

        self.m_length_cm = to_float(normalized.get("m_length_cm"))
        self.m_width_cm = to_float(normalized.get("m_width_cm"))
        self.m_height_cm = to_float(normalized.get("m_height_cm"))

        self.m_length_mm = to_int(normalized.get("m_length_mm", 0))
        self.m_width_mm = to_int(normalized.get("m_width_mm", 0))
        self.m_height_mm = to_int(normalized.get("m_height_mm", 0))

        self.made_in = normalized.get("made_in", "MADE IN VIETNAM")
        self.customer_countory = normalized.get("customer_countory")
        self.item_code_01 = normalized.get("item_code_01")
        self.item_code_02 = normalized.get("item_code_02")

        pcs_val = normalized.get("item_pcs")
        self.item_pcs = to_int(pcs_val) if pcs_val is not None and pcs_val != "" else None

        self.const_text = normalized.get("const_text", "PCS")
        self.item_name = normalized.get("item_name")

        self.m3_data_01 = normalized.get("m3_data_01")
        self.m3_data_02 = normalized.get("m3_data_02", "M3")
        self.m3_data_03 = normalized.get("m3_data_03")
        self.customer_countory_2 = normalized.get("customer_countory_2")

        self.asort_matrix = normalized.get("asort_matrix", [])

        # Xử lý computed_layout
        cl_val = normalized.get("computed_layout")
        if isinstance(cl_val, ComputedLayout):
            self.computed_layout = cl_val
        elif isinstance(cl_val, dict):
            self.computed_layout = ComputedLayout.from_dict(cl_val)
        else:
            self.computed_layout = None

        self.customer_tag = str(normalized.get("customer_tag", "MAY SAKURAI-TAKE"))
        self.designer = normalized.get("designer", "T.ANH")
        self.special_mention = normalized.get("special_mention", "Nội dung chính bản (A)\ncăn giữa trên dưới")

        qty_v = normalized.get("quantity") or normalized.get("order_quantity")
        self.quantity = to_int(qty_v) if qty_v is not None else None
        self.order_quantity = self.quantity
        self.lot_code = normalized.get("lot_code")
        self.m3_selected_case = normalized.get("m3_selected_case")

        # Lưu các trường mở rộng không thuộc schema chuẩn vào model_extra
        known_fields = {
            "sequence_no", "c_time", "file_nm", "sheet_nm", "proc_flg", "box_type",
            "h_customer", "h_item", "h_control_no", "h_color_01", "h_color_02", "h_color_03", "h_color_04",
            "sample_code", "customer_name", "po_no", "gross_w", "net_w",
            "m_length_cm", "m_width_cm", "m_height_cm", "m_length_mm", "m_width_mm", "m_height_mm",
            "made_in", "customer_countory", "item_code_01", "item_code_02", "item_pcs", "const_text",
            "item_name", "m3_data_01", "m3_data_02", "m3_data_03", "customer_countory_2",
            "asort_matrix", "computed_layout", "customer_tag", "designer", "special_mention",
            "quantity", "order_quantity", "lot_code", "m3_selected_case"
        }
        for k, v in normalized.items():
            if k not in known_fields:
                self.model_extra[k] = v

    # --------------------------------------------------------------------------
    # CONVENIENCE PROPERTIES
    # --------------------------------------------------------------------------
    @property
    def code_str(self) -> str:
        """Trả về mã Code bản in dạng chuỗi chuẩn."""
        return str(self.sequence_no)

    @property
    def plate_no_str(self) -> str:
        """Trả về mã khuôn in / Control No."""
        return self.h_control_no or ""

    @property
    def box_type_enum(self) -> BoxType:
        """Trả về Enum phân loại loại thùng (Solid hoặc Asort)."""
        try:
            return BoxType(self.box_type)
        except (ValueError, TypeError):
            return BoxType.UNKNOWN

    @property
    def port_country_display(self) -> str:
        """Trả về chuỗi hiển thị mã cảng / quốc gia xuất khẩu."""
        return self.customer_countory or ""

    @property
    def volume_m3_display(self) -> str:
        """Chuỗi hiển thị thể tích hoàn chỉnh kèm đơn vị và ký hiệu hạng mục."""
        parts = []
        if self.m3_data_01:
            parts.append(str(self.m3_data_01).strip())
        if self.m3_data_02:
            parts.append(str(self.m3_data_02).strip())
        if self.m3_data_03:
            parts.append(str(self.m3_data_03).strip())
        return " ".join(parts) if parts else "0.00 M3"

    def apply_rules_and_compute(self, rules: Optional[Dict[str, Any]] = None) -> Any:
        """
        Áp dụng quy chuẩn kỹ thuật và giải thuật bố cục hình học 2D cho bản in này,
        cập nhật trực tiếp kết quả vào trường computed_layout.
        """
        from src.layout_solver import LayoutSolver
        from src.rule_engine import RuleEngine
        engine = RuleEngine(rules_data=rules)
        solver = LayoutSolver(rule_engine=engine)
        return solver.solve_layout(self)

    # --------------------------------------------------------------------------
    # SERIALIZATION / DESERIALIZATION HELPERS (Tương thích Pydantic API)
    # --------------------------------------------------------------------------
    def model_dump(self, by_alias: bool = False, mode: str = "json") -> Dict[str, Any]:
        """
        Xuất toàn bộ đối tượng thành dictionary chuẩn JSON.
        Tương thích 100% với cú pháp .model_dump() cũ của pydantic.
        """
        d: Dict[str, Any] = {
            "sequence_no": self.sequence_no,
            "c_time": self.c_time.isoformat() if isinstance(self.c_time, datetime) else str(self.c_time),
            "file_nm": self.file_nm,
            "sheet_nm": self.sheet_nm,
            "proc_flg": self.proc_flg,
            "box_type": self.box_type,
            "h_customer": self.h_customer,
            "h_item": self.h_item,
            "h_control_no": self.h_control_no,
            "h_color_01": self.h_color_01,
            "h_color_02": self.h_color_02,
            "h_color_03": self.h_color_03,
            "h_color_04": self.h_color_04,
            "sample_code": self.sample_code,
            "customer_name": self.customer_name,
            "po_no": self.po_no,
            "gross_w": self.gross_w,
            "net_w": self.net_w,
            "m_length_cm": self.m_length_cm,
            "m_width_cm": self.m_width_cm,
            "m_height_cm": self.m_height_cm,
            "m_length_mm": self.m_length_mm,
            "m_width_mm": self.m_width_mm,
            "m_height_mm": self.m_height_mm,
            "made_in": self.made_in,
            "customer_countory": self.customer_countory,
            "item_code_01": self.item_code_01,
            "item_code_02": self.item_code_02,
            "item_pcs": self.item_pcs,
            "const_text": self.const_text,
            "item_name": self.item_name,
            "m3_data_01": self.m3_data_01,
            "m3_data_02": self.m3_data_02,
            "m3_data_03": self.m3_data_03,
            "customer_countory_2": self.customer_countory_2,
            "asort_matrix": self.asort_matrix,
            "computed_layout": self.computed_layout.to_dict() if isinstance(self.computed_layout, ComputedLayout) else None,
            "customer_tag": self.customer_tag,
            "designer": self.designer,
            "special_mention": self.special_mention,
        }

        if self.quantity is not None:
            d["quantity"] = self.quantity
        if self.lot_code is not None:
            d["lot_code"] = self.lot_code
        if self.m3_selected_case is not None:
            d["m3_selected_case"] = self.m3_selected_case

        # Thêm các trường mở rộng
        if self.model_extra:
            for ek, ev in self.model_extra.items():
                if ek not in d:
                    d[ek] = ev

        if by_alias:
            # Chuyển đổi tên trường sang SQL Aliases
            alias_d: Dict[str, Any] = {}
            rev_map = {v: k for k, v in SQL_ALIAS_MAP.items()}
            for k, val in d.items():
                alias_k = rev_map.get(k, k.upper())
                alias_d[alias_k] = val
            return alias_d

        return d

    def to_dict(self, by_alias: bool = False) -> Dict[str, Any]:
        """Bí danh cho model_dump."""
        return self.model_dump(by_alias=by_alias)

    @classmethod
    def model_validate(cls, data: Dict[str, Any]) -> "CartonPlateOrder":
        """
        Khởi tạo đối tượng từ dictionary.
        Tương thích 100% với cú pháp CartonPlateOrder.model_validate(dict) cũ của pydantic.
        """
        if not isinstance(data, dict):
            raise TypeError(f"Dữ liệu đầu vào phải là dict, nhận được: {type(data)}")
        return cls(**data)

    @classmethod
    def from_dict(cls, data: Dict[str, Any]) -> "CartonPlateOrder":
        """Bí danh cho model_validate."""
        return cls.model_validate(data)

    @classmethod
    def from_sql_record(
        cls,
        record: Dict[str, Any],
        asort_items: Optional[List[Dict[str, Any]]] = None
    ) -> "CartonPlateOrder":
        """
        Khởi tạo đối tượng CartonPlateOrder từ kết quả truy vấn bảng TD_ORDER và TD_ORDER_LIST.
        """
        raw = dict(record)
        if asort_items is not None:
            raw["asort_matrix"] = asort_items
        return cls.model_validate(raw)
