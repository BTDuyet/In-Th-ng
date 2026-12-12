"""Carton Prepress Automation Engine
Packaging Rule Engine (src/rule_engine.py)

Thực thi toàn bộ tập quy chuẩn kỹ thuật bao bì thùng carton (Ojitex - KDDI Standard):
1. Quy đổi kích thước thùng từ Excel (L_excel, W_excel, H_excel) sang kích thước bản vẽ CAD:
   - Tai dán biên: glue_flap = 32 mm
   - Chiều rộng Mặt 1: face1_w = L_excel + 8 mm
   - Chiều rộng Mặt 2: face2_w = W_excel + 8 mm
   - Chiều rộng Mặt 3: face3_w = L_excel + 8 mm
   - Chiều rộng Mặt 4: face4_w = W_excel + 5 mm (tức bằng Mặt 2 trừ 3 mm)
   - Chiều cao thân thùng: body_h = H_excel + 16 mm
   - Chiều cao nắp trên & nắp dưới: flap_h = int(face2_w / 2) + 2 mm
2. Phân cấp chiều cao cụm in & cỡ chữ:
   - Tier 1 (72 <= H < 142 mm): Cụm in 50 mm, chữ 6.0 mm, M3 24 pt
   - Tier 2 (142 <= H < 327 mm): Cụm in 75 mm, chữ 10.0 mm, M3 32 pt
   - Tier 3 (H >= 327 mm): Cụm in 100 mm, chữ 12.5 mm, M3 39 pt
3. Quy tắc kết cấu sóng giấy:
   - H <= 110 mm: sóng "CF" (C250/S185/C250)
   - H > 110 mm: sóng "CBF" (C150/S115*3/C150)
4. Quy tắc ô vuông 110x110 mm (Hàng Asort):
   - Kích hoạt khi: H_excel >= 142 mm VÀ W_excel >= 286 mm VÀ thuộc Tier 2 hoặc Tier 3
   - Có ô vuông: Lề trái = 10 mm
   - Không có ô vuông: Lề trái = 25 mm
5. Lề phải vùng dán tem nhãn (Shipping label clearance):
   - H_excel <= 122 mm: Mặt 2 & Mặt 4 = 100 mm
   - H_excel > 122 mm (hoặc có ô vuông): Mặt 2 = 80 mm, Mặt 4 = 77 mm
"""

from __future__ import annotations

import json
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Dict, Optional, Tuple, Union

from src.io_manager import load_rules
from src.models import (
    BoxType,
    CartonAllowances,
    CartonPlateOrder,
    ComputedLayout,
    FaceCoordinates,
)


@dataclass
class ConvertedDimensions:
    """Kích thước hình học trải phẳng tấm phôi carton (mm)."""
    glue_flap: float        # Tai dán biên: 32 mm
    face1_w: float          # Chiều rộng Mặt 1: L + 8 mm
    face2_w: float          # Chiều rộng Mặt 2: W + 8 mm
    face3_w: float          # Chiều rộng Mặt 3: L + 8 mm
    face4_w: float          # Chiều rộng Mặt 4: W + 5 mm (Mặt 2 trừ 3 mm)
    body_h: float           # Chiều cao thân thùng: H + 16 mm
    flap_h: float           # Chiều cao nắp trên & dưới: int(face2_w / 2) + 2 mm
    total_blank_w: float    # Tổng chiều rộng trải phẳng tấm phôi (mm)
    total_blank_h: float    # Tổng chiều cao trải phẳng tấm phôi (mm)


class RuleEngine:
    """Bộ xử lý quy chuẩn kỹ thuật đóng gói trung tâm."""

    def __init__(self, rules_data: Optional[Dict[str, Any]] = None) -> None:
        if rules_data is not None:
            self.rules = rules_data
        else:
            self.rules = load_rules()

    # --------------------------------------------------------------------------
    # 1. CÔNG THỨC QUY ĐỔI KÍCH THƯỚC THÙNG
    # --------------------------------------------------------------------------
    @staticmethod
    def convert_carton_dimensions(
        l_excel: float,
        w_excel: float,
        h_excel: float,
        glue_flap: float = 32.0,
        face1_add: float = 8.0,
        face2_add: float = 8.0,
        face3_add: float = 8.0,
        face4_add: float = 5.0,
        height_add: float = 16.0,
        flap_add: float = 2.0
    ) -> ConvertedDimensions:
        """
        Quy đổi kích thước lọt lòng trong Excel sang kích thước trải phẳng thực tế trên bản vẽ.

        Công thức chuẩn:
          - glue_flap = 32 mm
          - face1_w = L_excel + 8 mm
          - face2_w = W_excel + 8 mm
          - face3_w = L_excel + 8 mm
          - face4_w = W_excel + 5 mm (tương đương face2_w - 3 mm)
          - body_h = H_excel + 16 mm
          - flap_h = int(face2_w / 2) + 2 mm

        Kiểm chứng: Với Excel 466 x 446 x 252:
          - glue_flap = 32 mm
          - face1_w = 466 + 8 = 474 mm
          - face2_w = 446 + 8 = 454 mm
          - face3_w = 466 + 8 = 474 mm
          - face4_w = 446 + 5 = 451 mm
          - body_h = 252 + 16 = 268 mm
          - flap_h = int(454 / 2) + 2 = 227 + 2 = 229 mm
          - total_blank_w = 32 + 474 + 454 + 474 + 451 = 1885 mm
          - total_blank_h = 229 + 268 + 229 = 726 mm
        """
        f1_w = float(l_excel + face1_add)
        f2_w = float(w_excel + face2_add)
        f3_w = float(l_excel + face3_add)
        f4_w = float(w_excel + face4_add)
        b_h = float(h_excel + height_add)

        # flap_h = int(face2_w / 2) + 2 mm
        fl_h = float(int(f2_w / 2.0) + int(flap_add))

        total_w = float(glue_flap + f1_w + f2_w + f3_w + f4_w)
        total_h = float(fl_h + b_h + fl_h)

        return ConvertedDimensions(
            glue_flap=glue_flap,
            face1_w=f1_w,
            face2_w=f2_w,
            face3_w=f3_w,
            face4_w=f4_w,
            body_h=b_h,
            flap_h=fl_h,
            total_blank_w=total_w,
            total_blank_h=total_h
        )

    # --------------------------------------------------------------------------
    # 2. PHÂN CẤP CHIỀU CAO CỤM IN & CỠ CHỮ
    # --------------------------------------------------------------------------
    def evaluate_tier(self, h_excel: float) -> Tuple[int, float, float, float]:
        """
        Phân cấp cụm in theo chiều cao H_excel:
          - Tier 1 (72 <= H < 142 mm): cluster_h = 50 mm, letter_h = 6.0 mm, m3_pt = 24.0
          - Tier 2 (142 <= H < 327 mm): cluster_h = 75 mm, letter_h = 10.0 mm, m3_pt = 32.0
          - Tier 3 (H >= 327 mm): cluster_h = 100 mm, letter_h = 12.5 mm, m3_pt = 39.0
        """
        tiers = self.rules.get("tiers", [])
        for t in tiers:
            min_h = float(t.get("min_height_mm", 0.0))
            max_h = float(t.get("max_height_mm", 9999.0))
            if min_h <= h_excel < max_h:
                return (
                    int(t.get("tier_id", 2)),
                    float(t.get("cluster_height_mm", 75.0)),
                    float(t.get("letter_height_mm", 10.0)),
                    float(t.get("m3_pt", 32.0))
                )

        # Fallback an toàn nếu H nằm ngoài phạm vi
        if h_excel < 142.0:
            return 1, 50.0, 6.0, 24.0
        elif h_excel >= 327.0:
            return 3, 100.0, 12.5, 39.0
        return 2, 75.0, 10.0, 32.0

    # --------------------------------------------------------------------------
    # 3. QUY TẮC SÓNG GIẤY
    # --------------------------------------------------------------------------
    def evaluate_flute(self, h_excel: float) -> Tuple[str, str]:
        """
        Quy tắc sóng giấy:
          - H_excel <= 110 mm: Sóng đơn "CF" (C250/S185/C250)
          - H_excel > 110 mm: Sóng đôi "CBF" (C150/S115*3/C150)
        """
        cfg = self.rules.get("flute_rules", {})
        thresh = float(cfg.get("threshold_height_mm", 110.0))
        materials = cfg.get("materials", {})

        if h_excel <= thresh:
            f_code = cfg.get("low_height_flute", "CF")
        else:
            f_code = cfg.get("high_height_flute", "CBF")

        spec = materials.get(f_code, {}).get("spec", f"{f_code} Standard")
        return f_code, spec

    # --------------------------------------------------------------------------
    # 4. QUY TẮC Ô VUÔNG 110x110MM (HÀNG ASORT)
    # --------------------------------------------------------------------------
    def evaluate_asort_square(
        self,
        h_excel: float,
        w_excel: float,
        tier: int,
        box_type: int
    ) -> bool:
        """
        Điều kiện vẽ ô vuông 110x110 mm trên thùng Asort:
          - Thỏa mãn đồng thời:
            1. box_type == ASORT (2)
            2. H_excel >= 142 mm
            3. W_excel >= 286 mm
            4. Thuộc Tier 2 hoặc Tier 3 (cụm in 75 mm hoặc 100 mm)
        """
        cfg = self.rules.get("asort_square_rules", {})
        min_h = float(cfg.get("min_height_mm", 142.0))
        min_w = float(cfg.get("min_width_mm", 286.0))
        allowed_tiers = cfg.get("allowed_tiers", [2, 3])

        is_asort = (box_type == BoxType.ASORT.value or box_type == 2)
        condition = (
            is_asort and
            (h_excel >= min_h) and
            (w_excel >= min_w) and
            (tier in allowed_tiers)
        )
        return condition

    # --------------------------------------------------------------------------
    # 5. QUY TẮC LỀ & VÙNG DÁN TEM MÃ VẠCH (CLEARANCE MARGINS)
    # --------------------------------------------------------------------------
    def evaluate_clearance_margins(
        self,
        h_excel: float,
        has_asort_square: bool
    ) -> Dict[str, float]:
        """
        Xác định lề an toàn:
          - Lề trái (margin_left): Có ô vuông 110x110mm -> 10 mm; Không có ô vuông -> 25 mm.
          - Lề phải dán tem (margin_right):
            + H_excel <= 122 mm: 100 mm cho cả Mặt 2 và Mặt 4.
            + H_excel > 122 mm (hoặc có ô vuông): Mặt 2 = 80 mm; Mặt 4 = 77 mm.
          - Mã cảng (Port code): cách mép trên 30 mm, cách mép phải 25 mm.
        """
        asort_cfg = self.rules.get("asort_square_rules", {})
        label_cfg = self.rules.get("shipping_label_clearance", {})
        port_cfg = self.rules.get("port_code_margin", {})

        # Lề trái
        if has_asort_square:
            margin_left = float(asort_cfg.get("margin_left_with_square_mm", 10.0))
        else:
            margin_left = float(asort_cfg.get("margin_left_no_square_mm", 25.0))

        # Lề phải dán tem
        label_thresh = float(label_cfg.get("threshold_height_mm", 122.0))
        if h_excel <= label_thresh and not has_asort_square:
            clearance_f2 = float(label_cfg.get("low_height_clearance_mm", 100.0))
            clearance_f4 = float(label_cfg.get("low_height_clearance_mm", 100.0))
        else:
            clearance_f2 = float(label_cfg.get("standard_clearance_face2_mm", 80.0))
            clearance_f4 = float(label_cfg.get("standard_clearance_face4_mm", 77.0))

        port_top = float(port_cfg.get("top_mm", 30.0))
        port_right = float(port_cfg.get("right_mm", 25.0))

        return {
            "margin_left": margin_left,
            "clearance_face2": clearance_f2,
            "clearance_face4": clearance_f4,
            "port_code_top": port_top,
            "port_code_right": port_right
        }

    # --------------------------------------------------------------------------
    # 6. TÍNH TOÁN & CẬP NHẬT TOÀN DIỆN CHO CARTONPLATEORDER
    # --------------------------------------------------------------------------
    def apply_rules_to_order(self, order: CartonPlateOrder) -> ComputedLayout:
        """
        Thực thi toàn bộ bộ quy tắc đóng gói và cập nhật trực tiếp vào trường
        order.computed_layout của đối tượng CartonPlateOrder.
        """
        l_in = float(order.m_length_mm)
        w_in = float(order.m_width_mm)
        h_in = float(order.m_height_mm)

        # 1. Kích thước trải phẳng
        allow_cfg = self.rules.get("carton_allowance", {})
        dims = self.convert_carton_dimensions(
            l_excel=l_in,
            w_excel=w_in,
            h_excel=h_in,
            glue_flap=float(allow_cfg.get("glue_flap", 32.0)),
            face1_add=float(allow_cfg.get("face1_add", 8.0)),
            face2_add=float(allow_cfg.get("face2_add", 8.0)),
            face3_add=float(allow_cfg.get("face3_add", 8.0)),
            face4_add=float(allow_cfg.get("face4_add", 5.0)),
            height_add=float(allow_cfg.get("height_add", 16.0)),
            flap_add=float(allow_cfg.get("flap_add", 2.0))
        )

        # 2. Phân cấp cụm in & Cỡ chữ
        tier, cluster_h, letter_h, m3_pt = self.evaluate_tier(h_in)

        # 3. Sóng giấy
        flute_code, flute_spec = self.evaluate_flute(h_in)

        # 4. Ô vuông 110x110 mm
        has_sq = self.evaluate_asort_square(h_in, w_in, tier, order.box_type)

        # 5. Lề & Vùng an toàn
        margins = self.evaluate_clearance_margins(h_in, has_sq)

        # 6. Tọa độ bao (Face Coordinates) 4 mặt trên phôi trải phẳng
        face_bounds: Dict[str, FaceCoordinates] = {}
        curr_x = dims.glue_flap

        # Mặt 1
        face_bounds["face1"] = FaceCoordinates(
            face_index=1,
            x_start_mm=curr_x,
            x_end_mm=curr_x + dims.face1_w,
            y_start_mm=dims.flap_h,
            y_end_mm=dims.flap_h + dims.body_h,
            width_mm=dims.face1_w,
            height_mm=dims.body_h
        )
        curr_x += dims.face1_w

        # Mặt 2
        face_bounds["face2"] = FaceCoordinates(
            face_index=2,
            x_start_mm=curr_x,
            x_end_mm=curr_x + dims.face2_w,
            y_start_mm=dims.flap_h,
            y_end_mm=dims.flap_h + dims.body_h,
            width_mm=dims.face2_w,
            height_mm=dims.body_h
        )
        curr_x += dims.face2_w

        # Mặt 3
        face_bounds["face3"] = FaceCoordinates(
            face_index=3,
            x_start_mm=curr_x,
            x_end_mm=curr_x + dims.face3_w,
            y_start_mm=dims.flap_h,
            y_end_mm=dims.flap_h + dims.body_h,
            width_mm=dims.face3_w,
            height_mm=dims.body_h
        )
        curr_x += dims.face3_w

        # Mặt 4
        face_bounds["face4"] = FaceCoordinates(
            face_index=4,
            x_start_mm=curr_x,
            x_end_mm=curr_x + dims.face4_w,
            y_start_mm=dims.flap_h,
            y_end_mm=dims.flap_h + dims.body_h,
            width_mm=dims.face4_w,
            height_mm=dims.body_h
        )

        bottom_dist = max(0.0, (dims.body_h - cluster_h) / 2.0)

        allowances = CartonAllowances(
            glue_flap=dims.glue_flap,
            face1_add=float(allow_cfg.get("face1_add", 8.0)),
            face2_add=float(allow_cfg.get("face2_add", 8.0)),
            face3_add=float(allow_cfg.get("face3_add", 8.0)),
            face4_add=float(allow_cfg.get("face4_add", 5.0)),
            height_add=float(allow_cfg.get("height_add", 16.0)),
            flap_add=float(allow_cfg.get("flap_add", 2.0))
        )

        layout = ComputedLayout(
            tier=tier,
            cluster_height_mm=cluster_h,
            letter_height_mm=letter_h,
            m3_pt=m3_pt,
            flute_type=flute_code,
            flute_material=flute_spec,
            has_asort_square=has_sq,
            asort_square_w_mm=110.0,
            asort_square_h_mm=110.0,
            left_margin_mm=margins["margin_left"],
            shipping_label_clearance_face2_mm=margins["clearance_face2"],
            shipping_label_clearance_face4_mm=margins["clearance_face4"],
            port_code_top_margin_mm=margins["port_code_top"],
            port_code_right_margin_mm=margins["port_code_right"],
            allowances=allowances,
            face1_draw_mm=round(dims.face1_w, 1),
            face2_draw_mm=round(dims.face2_w, 1),
            face3_draw_mm=round(dims.face3_w, 1),
            face4_draw_mm=round(dims.face4_w, 1),
            height_draw_mm=round(dims.body_h, 1),
            top_flap_draw_mm=round(dims.flap_h, 1),
            bottom_flap_draw_mm=round(dims.flap_h, 1),
            total_blank_width_mm=round(dims.total_blank_w, 1),
            total_blank_height_mm=round(dims.total_blank_h, 1),
            m3_case="CASE_1",
            text_scale=1.0,
            m3_x_mm=margins["margin_left"],
            m3_y_mm=round(bottom_dist, 1),
            bottom_distance_mm=round(bottom_dist, 1),
            face_bounds=face_bounds
        )

        order.computed_layout = layout
        return layout
