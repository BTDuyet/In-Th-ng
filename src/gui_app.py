# -*- coding: utf-8 -*-
"""
Carton Prepress Automation Engine
Modern Windows 11 GUI Application (src/gui_app.py)

Giao diện đồ họa hiện đại chuẩn Windows 11 (Tông Trắng - Xanh Dương):
1. Thiết kế trực quan & Palette Windows 11:
   - Nền chính: Trắng xám dịu (#F3F6FB), Khung nội dung: Trắng (#FFFFFF)
   - Tiêu đề & Nút hành động chính: Xanh Dương Windows 11 (#0067C0 / #1B365D / #004A99)
   - Chữ đậm: #1E293B, Phông chuẩn: Segoe UI.
2. Hỗ trợ đa nguồn Input:
   - [📂 Chọn Cả Thư Mục (Excel / SQL)]: Quét toàn bộ file .xlsx và .sql hợp lệ (bỏ qua file schema rỗng).
   - [📄 Chọn File Lẻ (.xlsx / .sql / .json)]: Nạp 1 hoặc nhiều file bất kỳ.
   - [🗄 Nạp Từ SQL Server (GSSQLClient.ini)]: Đọc trực tiếp từ cơ sở dữ liệu PASS Server.
   - Quản lý đường dẫn Output & Nút mở thư mục kết quả.
3. Bảng danh sách bản in & Sửa nhanh trực tiếp:
   - Treeview hiển thị đầy đủ 17 cột thông số kỹ thuật đơn hàng (cuộn ngang mượt mà).
   - Double-click hoặc bấm [✏ Sửa Dòng Đang Chọn] để mở Popup hiệu chỉnh nhanh.
   - Tái tính toán Layout CAD ngay lập tức khi lưu thay đổi.
4. Thanh Điều Khiển & Khung Log PASS Server:
   - Thanh Điều Khiển Xuất Bản In (Control Bar) nằm ngay giữa Bảng danh sách và Khung Log.
   - Nút bấm to màu xanh đậm [▶ START - XUẤT BẢN IN HÀNG LOẠT].
   - 4 nút Radio chọn chế độ xuất đầu ra.
   - Thanh Progressbar và nhãn tiến độ rõ ràng.
   - Nhật ký tiến trình thời gian thực (chữ xanh lá sáng #4ADE80 trên nền đen) chuẩn PASS Server.
   - Khi chạy xong: CHỈ ghi thông báo ✅ [HOÀN TẤT] vào Log, TUYỆT ĐỐI KHÔNG tự động mở Windows Explorer.
"""

from __future__ import annotations

import os
import sys
import time
import threading
import subprocess
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple, Union

import tkinter as tk
from tkinter import ttk, messagebox, filedialog

from src.models import BoxType, CartonPlateOrder, ComputedLayout
from src.io_manager import (
    OutputDirectories,
    create_output_structure,
    get_standard_filename,
    get_preview_pdf_path,
    get_default_output_dir,
    export_order_parameters,
    import_order_parameters,
)
from src.po_parser import parse_po_excel
from src.sql_parser import (
    is_sql_file_with_orders,
    parse_sql_file,
    fetch_orders_from_sql_server,
)
from src.layout_solver import LayoutSolver
from src.pdf_renderer import TechnicalPdfRenderer, FlexoTifRenderer


# ==============================================================================
# BẢNG MÀU CHUẨN WINDOWS 11 (PALETTE)
# ==============================================================================
COLOR_BG = "#F3F6FB"            # Nền ứng dụng chính
COLOR_CARD = "#FFFFFF"          # Nền khung nội dung
COLOR_BORDER = "#CBD5E1"        # Viền nhẹ hiện đại
COLOR_PRIMARY = "#0067C0"       # Xanh Dương Windows 11
COLOR_PRIMARY_HOVER = "#005A9E" # Hover Xanh Dương
COLOR_PRIMARY_DARK = "#004A99"  # Xanh đậm cho nút START
COLOR_HERO_BG = "#1B365D"       # Xanh đậm cho Banner / Header
COLOR_TEXT_PRIMARY = "#1E293B"  # Chữ chính xám đen
COLOR_TEXT_MUTED = "#64748B"    # Chữ mờ / phụ
COLOR_SUCCESS = "#10B981"       # Xanh lá thông báo
COLOR_WARNING = "#F59E0B"       # Vàng cảnh báo
COLOR_ROW_ALT = "#F8FAFC"       # Dòng chẵn Treeview
COLOR_SEL_BG = "#E0F2FE"        # Màu chọn dòng Treeview
COLOR_SEL_FG = "#0369A1"        # Chữ khi chọn dòng

COLOR_LOG_BG = "#0A0F1D"        # Nền đen sâu cho Khung Log PASS Server
COLOR_LOG_GREEN = "#4ADE80"     # Màu chữ xanh lá sáng chuẩn PASS Server

FONT_FAMILY = "Segoe UI"


# ==============================================================================
# DIALOG CHỈNH SỬA NHANH BẢN IN (POPUP MODAL)
# ==============================================================================

class EditPlateDialog(tk.Toplevel):
    """
    Cửa sổ Popup hiện đại cho phép kỹ sư/designer chỉnh sửa nhanh
    các thông số bản in trực tiếp trên giao diện:
    - PO No, Tên hàng, Size/Lot, PCS, SL Thùng (Qty), GW/NW, Kích thước mm, Plate No, Designer
    - Ép vị trí M3 (CASE_1, CASE_2, CASE_3)
    - Tỷ lệ co chữ (text_scale: 0.60 - 1.00)
    - Lề trái, lề phải
    """
    def __init__(self, parent: tk.Tk, order: CartonPlateOrder, on_save_callback: Any) -> None:
        super().__init__(parent)
        self.order = order
        self.on_save_callback = on_save_callback
        self.title(f"✏ Chỉnh Sửa Thông Số Bản In - Mã Code: {order.code_str}")
        self.geometry("660x620")
        self.resizable(False, False)
        self.configure(bg=COLOR_BG)

        # Căn giữa cửa sổ con so với cửa sổ chính
        self.transient(parent)
        self.grab_set()

        # Icon cho popup
        ico_p = Path(__file__).resolve().parent.parent / "assets" / "app_icon.ico"
        if ico_p.is_file():
            try:
                self.iconbitmap(str(ico_p))
            except Exception:
                pass

        self._build_ui()
        self._populate_data()

    def _build_ui(self) -> None:
        # Header banner
        hdr = tk.Frame(self, bg=COLOR_PRIMARY, height=45)
        hdr.pack(fill=tk.X)
        tk.Label(
            hdr,
            text=f"HIỆU CHỈNH THÔNG SỐ BẢN IN: MÃ {self.order.code_str} (Plate: {self.order.plate_no_str})",
            font=(FONT_FAMILY, 10, "bold"),
            fg="#FFFFFF",
            bg=COLOR_PRIMARY
        ).pack(side=tk.LEFT, padx=16, pady=10)

        # Content card
        card = tk.Frame(self, bg=COLOR_CARD, bd=1, relief=tk.SOLID)
        card.pack(fill=tk.BOTH, expand=True, padx=14, pady=8)

        row = 0

        def make_row_entries(label1: str, label2: str, row_idx: int) -> Tuple[tk.Entry, tk.Entry]:
            tk.Label(card, text=label1, font=(FONT_FAMILY, 9, "bold"), fg=COLOR_TEXT_PRIMARY, bg=COLOR_CARD, anchor=tk.W).grid(row=row_idx, column=0, sticky=tk.W, padx=14, pady=5)
            ent1 = tk.Entry(card, font=(FONT_FAMILY, 9), width=18, bg="#FFFFFF", relief=tk.SOLID, bd=1, fg=COLOR_TEXT_PRIMARY)
            ent1.grid(row=row_idx, column=1, sticky=tk.W, padx=6, pady=5)

            tk.Label(card, text=label2, font=(FONT_FAMILY, 9, "bold"), fg=COLOR_TEXT_PRIMARY, bg=COLOR_CARD, anchor=tk.W).grid(row=row_idx, column=2, sticky=tk.W, padx=10, pady=5)
            ent2 = tk.Entry(card, font=(FONT_FAMILY, 9), width=18, bg="#FFFFFF", relief=tk.SOLID, bd=1, fg=COLOR_TEXT_PRIMARY)
            ent2.grid(row=row_idx, column=3, sticky=tk.W, padx=6, pady=5)
            return ent1, ent2

        # 1. PO No & Plate No
        self.ent_po, self.ent_plate = make_row_entries("Số PO (PO No):", "Mã khuôn (Plate No):", row)
        row += 1

        # 2. Item Name
        tk.Label(
            card, text="Tên sản phẩm:", font=(FONT_FAMILY, 9, "bold"),
            fg=COLOR_TEXT_PRIMARY, bg=COLOR_CARD, anchor=tk.W
        ).grid(row=row, column=0, sticky=tk.W, padx=14, pady=5)
        self.ent_item_name = tk.Entry(
            card, font=(FONT_FAMILY, 9), width=48,
            bg="#FFFFFF", relief=tk.SOLID, bd=1, fg=COLOR_TEXT_PRIMARY
        )
        self.ent_item_name.grid(row=row, column=1, columnspan=3, sticky=tk.W, padx=6, pady=5)
        row += 1

        # 3. Size/Lot & Designer
        self.ent_size_lot, self.ent_designer = make_row_entries("Size / Lot:", "Designer:", row)
        row += 1

        # 4. PCS & SL Thùng (Qty)
        self.ent_pcs, self.ent_qty = make_row_entries("Chiếc / Thùng (PCS):", "SL Thùng (Qty):", row)
        row += 1

        # 5. Kích thước (L x W x H mm)
        tk.Label(
            card, text="Kích thước lọt lòng (mm):", font=(FONT_FAMILY, 9, "bold"),
            fg=COLOR_TEXT_PRIMARY, bg=COLOR_CARD, anchor=tk.W
        ).grid(row=row, column=0, sticky=tk.W, padx=14, pady=5)
        dim_frame = tk.Frame(card, bg=COLOR_CARD)
        dim_frame.grid(row=row, column=1, columnspan=3, sticky=tk.W, padx=6, pady=5)

        self.ent_len = tk.Entry(dim_frame, width=7, font=(FONT_FAMILY, 9), relief=tk.SOLID, bd=1)
        self.ent_len.pack(side=tk.LEFT)
        tk.Label(dim_frame, text=" × ", bg=COLOR_CARD).pack(side=tk.LEFT)
        self.ent_wid = tk.Entry(dim_frame, width=7, font=(FONT_FAMILY, 9), relief=tk.SOLID, bd=1)
        self.ent_wid.pack(side=tk.LEFT)
        tk.Label(dim_frame, text=" × ", bg=COLOR_CARD).pack(side=tk.LEFT)
        self.ent_hei = tk.Entry(dim_frame, width=7, font=(FONT_FAMILY, 9), relief=tk.SOLID, bd=1)
        self.ent_hei.pack(side=tk.LEFT)
        tk.Label(dim_frame, text=" mm (Dài × Rộng × Cao)", font=(FONT_FAMILY, 8), fg=COLOR_TEXT_MUTED, bg=COLOR_CARD).pack(side=tk.LEFT, padx=6)
        row += 1

        # 6. Trọng lượng (GW / NW)
        tk.Label(
            card, text="Trọng lượng (kg):", font=(FONT_FAMILY, 9, "bold"),
            fg=COLOR_TEXT_PRIMARY, bg=COLOR_CARD, anchor=tk.W
        ).grid(row=row, column=0, sticky=tk.W, padx=14, pady=5)
        w_frame = tk.Frame(card, bg=COLOR_CARD)
        w_frame.grid(row=row, column=1, columnspan=3, sticky=tk.W, padx=6, pady=5)
        self.ent_gw = tk.Entry(w_frame, width=8, font=(FONT_FAMILY, 9), relief=tk.SOLID, bd=1)
        self.ent_gw.pack(side=tk.LEFT)
        tk.Label(w_frame, text=" GW (Cả bì)  /  ", bg=COLOR_CARD).pack(side=tk.LEFT)
        self.ent_nw = tk.Entry(w_frame, width=8, font=(FONT_FAMILY, 9), relief=tk.SOLID, bd=1)
        self.ent_nw.pack(side=tk.LEFT)
        tk.Label(w_frame, text=" NW (Tịnh)", bg=COLOR_CARD).pack(side=tk.LEFT)
        row += 1

        # 7. Ép vị trí M3 (Combobox: CASE_1 / CASE_2 / CASE_3)
        tk.Label(
            card, text="Ép Vị Trí Cụm M3:", font=(FONT_FAMILY, 9, "bold"),
            fg=COLOR_TEXT_PRIMARY, bg=COLOR_CARD, anchor=tk.W
        ).grid(row=row, column=0, sticky=tk.W, padx=14, pady=5)
        self.cbo_m3_case = ttk.Combobox(
            card, values=["CASE_1", "CASE_2", "CASE_3"], state="readonly", width=22
        )
        self.cbo_m3_case.grid(row=row, column=1, sticky=tk.W, padx=6, pady=5)
        row += 1

        # 8. Tỷ lệ co chữ (Text Scale: 0.60 - 1.00)
        tk.Label(
            card, text="Tỷ Lệ Co Chữ (Text Scale):", font=(FONT_FAMILY, 9, "bold"),
            fg=COLOR_TEXT_PRIMARY, bg=COLOR_CARD, anchor=tk.W
        ).grid(row=row, column=0, sticky=tk.W, padx=14, pady=5)
        self.cbo_text_scale = ttk.Combobox(
            card,
            values=["1.00 (100%)", "0.95 (95%)", "0.90 (90%)", "0.85 (85%)", "0.80 (80%)", "0.75 (75%)", "0.70 (70%)", "0.65 (65%)", "0.60 (60%)"],
            state="readonly",
            width=22
        )
        self.cbo_text_scale.grid(row=row, column=1, sticky=tk.W, padx=6, pady=5)
        row += 1

        # 9. Lề an toàn (Lề trái & Lề phải cảng mm)
        tk.Label(
            card, text="Khoảng cách lề (mm):", font=(FONT_FAMILY, 9, "bold"),
            fg=COLOR_TEXT_PRIMARY, bg=COLOR_CARD, anchor=tk.W
        ).grid(row=row, column=0, sticky=tk.W, padx=14, pady=5)
        m_frame = tk.Frame(card, bg=COLOR_CARD)
        m_frame.grid(row=row, column=1, columnspan=3, sticky=tk.W, padx=6, pady=5)
        tk.Label(m_frame, text="Trái: ", bg=COLOR_CARD).pack(side=tk.LEFT)
        self.ent_left_m = tk.Entry(m_frame, width=5, font=(FONT_FAMILY, 9), relief=tk.SOLID, bd=1)
        self.ent_left_m.pack(side=tk.LEFT)
        tk.Label(m_frame, text=" mm   Phải: ", bg=COLOR_CARD).pack(side=tk.LEFT)
        self.ent_right_m = tk.Entry(m_frame, width=5, font=(FONT_FAMILY, 9), relief=tk.SOLID, bd=1)
        self.ent_right_m.pack(side=tk.LEFT)
        tk.Label(m_frame, text=" mm", bg=COLOR_CARD).pack(side=tk.LEFT)
        row += 1

        # Nút hành động Lưu & Hủy
        btn_bar = tk.Frame(self, bg=COLOR_BG)
        btn_bar.pack(fill=tk.X, padx=14, pady=(4, 10))

        btn_save = tk.Button(
            btn_bar, text="💾 Lưu & Cập Nhật Ngay", font=(FONT_FAMILY, 9, "bold"),
            bg=COLOR_PRIMARY, fg="#FFFFFF", relief=tk.FLAT, padx=18, pady=6,
            cursor="hand2", command=self._on_save
        )
        btn_save.pack(side=tk.RIGHT, padx=4)

        btn_cancel = tk.Button(
            btn_bar, text="❌ Hủy Bỏ", font=(FONT_FAMILY, 9),
            bg="#E2E8F0", fg=COLOR_TEXT_PRIMARY, relief=tk.FLAT, padx=14, pady=6,
            cursor="hand2", command=self.destroy
        )
        btn_cancel.pack(side=tk.RIGHT, padx=4)

    def _populate_data(self) -> None:
        """Nạp dữ liệu hiện tại của đối tượng CartonPlateOrder vào form."""
        o = self.order
        self.ent_po.insert(0, str(o.po_no or ""))
        self.ent_plate.insert(0, str(o.plate_no_str or ""))
        self.ent_item_name.insert(0, str(o.item_name or ""))
        self.ent_size_lot.insert(0, str(o.lot_code or o.item_code_02 or o.sample_code or ""))
        self.ent_designer.insert(0, str(o.designer or "T.ANH"))

        self.ent_pcs.insert(0, str(o.item_pcs if o.item_pcs is not None else ""))
        qty_val = o.quantity if o.quantity is not None else o.order_quantity
        self.ent_qty.insert(0, str(qty_val if qty_val is not None else ""))

        self.ent_len.insert(0, str(o.m_length_mm or 0))
        self.ent_wid.insert(0, str(o.m_width_mm or 0))
        self.ent_hei.insert(0, str(o.m_height_mm or 0))

        self.ent_gw.insert(0, str(o.gross_w if o.gross_w is not None else ""))
        self.ent_nw.insert(0, str(o.net_w if o.net_w is not None else ""))

        # M3 case
        cur_case = o.m3_selected_case or (o.computed_layout.m3_case if o.computed_layout else "CASE_1")
        if cur_case in ["CASE_1", "CASE_2", "CASE_3"]:
            self.cbo_m3_case.set(cur_case)
        else:
            self.cbo_m3_case.set("CASE_1")

        # Text scale
        scale = 1.0
        if o.computed_layout and o.computed_layout.text_scale:
            scale = float(o.computed_layout.text_scale)
        scale_pct = int(round(scale * 100))
        match_str = f"{scale:.2f} ({scale_pct}%)"
        self.cbo_text_scale.set(match_str if match_str in self.cbo_text_scale["values"] else "1.00 (100%)")

        # Lề trái / phải
        left_m = o.computed_layout.left_margin_mm if o.computed_layout else 25.0
        right_m = o.computed_layout.port_code_right_margin_mm if o.computed_layout else 25.0
        self.ent_left_m.insert(0, str(int(round(left_m))))
        self.ent_right_m.insert(0, str(int(round(right_m))))

    def _on_save(self) -> None:
        """Lưu lại các thông số vừa sửa, giải toán lại Layout và cập nhật Treeview."""
        o = self.order
        o.po_no = self.ent_po.get().strip() or None
        o.h_control_no = self.ent_plate.get().strip() or None
        o.item_name = self.ent_item_name.get().strip() or None
        o.lot_code = self.ent_size_lot.get().strip() or None
        o.designer = self.ent_designer.get().strip() or "T.ANH"

        def parse_int(val_str: str, default: int = 0) -> int:
            try:
                return int(round(float(val_str.strip())))
            except Exception:
                return default

        def parse_float(val_str: str) -> Optional[float]:
            s = val_str.strip()
            if not s:
                return None
            try:
                return round(float(s), 2)
            except Exception:
                return None

        pcs_int = parse_int(self.ent_pcs.get(), 0)
        o.item_pcs = pcs_int if pcs_int > 0 else None

        qty_int = parse_int(self.ent_qty.get(), 0)
        o.quantity = qty_int if qty_int > 0 else None
        o.order_quantity = o.quantity

        o.m_length_mm = parse_int(self.ent_len.get(), o.m_length_mm)
        o.m_width_mm = parse_int(self.ent_wid.get(), o.m_width_mm)
        o.m_height_mm = parse_int(self.ent_hei.get(), o.m_height_mm)

        o.gross_w = parse_float(self.ent_gw.get())
        o.net_w = parse_float(self.ent_nw.get())

        selected_case = self.cbo_m3_case.get()
        o.m3_selected_case = selected_case

        scale_text = self.cbo_text_scale.get().split()[0]
        try:
            scale_val = float(scale_text)
        except Exception:
            scale_val = 1.0

        left_m = parse_int(self.ent_left_m.get(), 25)
        right_m = parse_int(self.ent_right_m.get(), 25)

        # Cập nhật trực tiếp vào computed_layout
        if o.computed_layout is not None:
            o.computed_layout.m3_case = selected_case
            o.computed_layout.text_scale = scale_val
            o.computed_layout.left_margin_mm = float(left_m)
            o.computed_layout.port_code_right_margin_mm = float(right_m)

        # Giải toán hình học lại toàn diện cho order này
        solver = LayoutSolver()
        solver.solve_layout(o)

        # Gọi callback để app chính refresh dòng trong Treeview
        if self.on_save_callback:
            self.on_save_callback(o)

        self.destroy()


# ==============================================================================
# LỚP ỨNG DỤNG CHÍNH: CartonApp (WINDOWS 11 MODERN THEME)
# ==============================================================================

class CartonApp:
    """
    Ứng dụng Máy Tính Tự Động Hóa Chế Bản & Bản Vẽ Thùng Carton.
    Kiến trúc Clean Separation giữa Data Source, Solver Engine, Renderer và GUI.
    """
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("Carton Prepress Automation Engine - Takeuchi Hi-Pack / Ojitex KDDI Standard V2.5")
        self.root.geometry("1340x840")
        self.root.minsize(1080, 680)
        self.root.configure(bg=COLOR_BG)

        # Trạng thái & Dữ liệu nội tại
        self.is_processing: bool = False
        self.orders: List[CartonPlateOrder] = []
        self.output_base_dir: Path = get_default_output_dir()

        # Cấu hình Icon ứng dụng thùng carton
        self._setup_app_icon()

        # Cấu hình Style TTK
        self._setup_styles()

        # Xây dựng giao diện với thứ tự pack chuẩn Tkinter để không bao giờ bị mất thanh điều khiển:
        # 1. Header banner (top, height 45px)
        self._build_header()
        # 2. Area 1 Toolbar (top)
        self._build_area1_toolbar()
        # 3. Area 3 Log (bottom trước, cố định 5 dòng)
        self._build_area3_log()
        # 4. Area 4 Control Bar (bottom tiếp theo, nằm ngay trên Log)
        self._build_area4_control_bar()
        # 5. Area 2 Treeview (pack sau cùng với expand=True để co giãn không đè mất thanh điều khiển)
        self._build_area2_treeview()

        # Log khởi động thời gian thực chuẩn PASS Server
        self.log("================================================================================")
        self.log("CARTON PREPRESS AUTOMATION ENGINE V2.5 - PASS SERVER ENGINE READY")
        self.log(f"Thời gian khởi động hệ thống: {datetime.now().strftime('%Y/%m/%d %H:%M:%S')}")
        self.log(f"Thư mục làm việc: {Path.cwd()}")
        self.log(f"Thư mục Output hiện tại: {self.output_base_dir}")
        self.log("================================================================================")

    def _setup_app_icon(self) -> None:
        """Cài đặt icon thùng carton sắc nét cho cửa sổ ứng dụng."""
        project_root = Path(__file__).resolve().parent.parent
        ico_path = project_root / "assets" / "app_icon.ico"
        png_path = project_root / "assets" / "app_icon.png"

        if ico_path.is_file():
            try:
                self.root.iconbitmap(default=str(ico_path))
            except Exception:
                pass
        if png_path.is_file():
            try:
                self._icon_img = tk.PhotoImage(file=str(png_path))
                self.root.iconphoto(True, self._icon_img)
            except Exception:
                pass

    # --------------------------------------------------------------------------
    # 1. STYLE CONFIGURATION
    # --------------------------------------------------------------------------
    def _setup_styles(self) -> None:
        style = ttk.Style()
        try:
            style.theme_use("clam")
        except Exception:
            pass

        # Cấu hình Treeview
        style.configure(
            "Custom.Treeview",
            background=COLOR_CARD,
            foreground=COLOR_TEXT_PRIMARY,
            fieldbackground=COLOR_CARD,
            font=(FONT_FAMILY, 9),
            rowheight=26,
            borderwidth=0
        )
        style.map(
            "Custom.Treeview",
            background=[("selected", COLOR_SEL_BG)],
            foreground=[("selected", COLOR_SEL_FG)]
        )
        style.configure(
            "Custom.Treeview.Heading",
            background="#F1F5F9",
            foreground=COLOR_TEXT_PRIMARY,
            font=(FONT_FAMILY, 8, "bold"),
            relief=tk.FLAT,
            padding=4
        )

        # Cấu hình Progressbar
        style.configure(
            "Custom.Horizontal.TProgressbar",
            troughcolor="#E2E8F0",
            background=COLOR_PRIMARY,
            thickness=10
        )

    # --------------------------------------------------------------------------
    # 2. KHU VỰC TIÊU ĐỀ (HEADER HERO BANNER - 45px)
    # --------------------------------------------------------------------------
    def _build_header(self) -> None:
        hero = tk.Frame(self.root, bg=COLOR_HERO_BG, height=45)
        hero.pack(side=tk.TOP, fill=tk.X)
        hero.pack_propagate(False)

        title_box = tk.Frame(hero, bg=COLOR_HERO_BG)
        title_box.pack(side=tk.LEFT, padx=14, pady=3)

        lbl_title = tk.Label(
            title_box,
            text="CARTON PREPRESS & LAYOUT GENERATION ENGINE",
            font=(FONT_FAMILY, 11, "bold"),
            fg="#FFFFFF",
            bg=COLOR_HERO_BG
        )
        lbl_title.pack(anchor=tk.W)

        lbl_sub = tk.Label(
            title_box,
            text="Takeuchi Hi-Pack / Ojitex - KDDI Packaging Prepress Standard V2.5 | Modern Windows 11",
            font=(FONT_FAMILY, 8),
            fg="#94A3B8",
            bg=COLOR_HERO_BG
        )
        lbl_sub.pack(anchor=tk.W)

        badge_box = tk.Frame(hero, bg=COLOR_HERO_BG)
        badge_box.pack(side=tk.RIGHT, padx=14, pady=8)

        lbl_badge = tk.Label(
            badge_box,
            text="● PASS SERVER ENGINE",
            font=(FONT_FAMILY, 8, "bold"),
            fg="#38BDF8",
            bg="#0F172A",
            padx=8,
            pady=2
        )
        lbl_badge.pack()

    # --------------------------------------------------------------------------
    # 3. KHU VỰC 1: THANH CÔNG CỤ INPUT VÀ ĐƯỜNG DẪN OUTPUT
    # --------------------------------------------------------------------------
    def _build_area1_toolbar(self) -> None:
        card = tk.Frame(self.root, bg=COLOR_CARD, bd=1, relief=tk.SOLID)
        card.pack(side=tk.TOP, fill=tk.X, padx=14, pady=4)

        # Tiêu đề khu vực
        top_row = tk.Frame(card, bg=COLOR_CARD)
        top_row.pack(fill=tk.X, padx=12, pady=(6, 2))

        tk.Label(
            top_row,
            text="📥 NGUỒN DỮ LIỆU ĐẦU VÀO & NƠI LƯU BẢN VẼ",
            font=(FONT_FAMILY, 9, "bold"),
            fg=COLOR_TEXT_PRIMARY,
            bg=COLOR_CARD
        ).pack(side=tk.LEFT)

        # Hàng 1: 3 Nút nạp dữ liệu
        btn_row = tk.Frame(card, bg=COLOR_CARD)
        btn_row.pack(fill=tk.X, padx=12, pady=2)

        # Nút 1: Chọn cả Folder
        btn_folder = tk.Button(
            btn_row,
            text="📂 Chọn Cả Thư Mục (Excel / SQL)",
            font=(FONT_FAMILY, 9, "bold"),
            bg="#EBF5FF",
            fg=COLOR_PRIMARY,
            activebackground=COLOR_SEL_BG,
            relief=tk.FLAT,
            bd=1,
            padx=12,
            pady=5,
            cursor="hand2",
            command=self.action_load_folder
        )
        btn_folder.pack(side=tk.LEFT, padx=(0, 6))

        # Nút 2: Chọn File lẻ
        btn_files = tk.Button(
            btn_row,
            text="📄 Chọn File Lẻ (.xlsx / .sql / .json)",
            font=(FONT_FAMILY, 9, "bold"),
            bg="#F1F5F9",
            fg=COLOR_TEXT_PRIMARY,
            activebackground="#E2E8F0",
            relief=tk.FLAT,
            bd=1,
            padx=12,
            pady=5,
            cursor="hand2",
            command=self.action_load_files
        )
        btn_files.pack(side=tk.LEFT, padx=6)

        # Nút 3: Nạp từ SQL Server
        btn_sql_srv = tk.Button(
            btn_row,
            text="🗄 Nạp Từ SQL Server (GSSQLClient.ini)",
            font=(FONT_FAMILY, 9, "bold"),
            bg="#EFF6FF",
            fg="#1D4ED8",
            activebackground="#DBEAFE",
            relief=tk.FLAT,
            bd=1,
            padx=12,
            pady=5,
            cursor="hand2",
            command=self.action_load_sql_server
        )
        btn_sql_srv.pack(side=tk.LEFT, padx=6)

        # Hàng 2: Đường dẫn Output + Nút đổi & Nút mở
        out_row = tk.Frame(card, bg=COLOR_CARD)
        out_row.pack(fill=tk.X, padx=12, pady=(2, 6))

        tk.Label(
            out_row,
            text="Nơi Lưu Output:",
            font=(FONT_FAMILY, 9, "bold"),
            fg=COLOR_TEXT_MUTED,
            bg=COLOR_CARD
        ).pack(side=tk.LEFT, padx=(0, 6))

        self.var_output_path = tk.StringVar(value=str(self.output_base_dir))
        self.ent_output = tk.Entry(
            out_row,
            textvariable=self.var_output_path,
            font=(FONT_FAMILY, 9),
            bg="#F8FAFC",
            fg=COLOR_TEXT_PRIMARY,
            relief=tk.SOLID,
            bd=1
        )
        self.ent_output.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=4)

        btn_change_out = tk.Button(
            out_row,
            text="📁 Đổi Nơi Lưu Output",
            font=(FONT_FAMILY, 8, "bold"),
            bg="#F1F5F9",
            fg=COLOR_TEXT_PRIMARY,
            relief=tk.FLAT,
            padx=10,
            pady=3,
            cursor="hand2",
            command=self.action_change_output_dir
        )
        btn_change_out.pack(side=tk.LEFT, padx=4)

        btn_open_out = tk.Button(
            out_row,
            text="🚀 Mở Thư Mục Output",
            font=(FONT_FAMILY, 8, "bold"),
            bg="#ECFDF5",
            fg="#059669",
            relief=tk.FLAT,
            padx=12,
            pady=3,
            cursor="hand2",
            command=self.action_open_output_dir
        )
        btn_open_out.pack(side=tk.LEFT, padx=(4, 0))

    # --------------------------------------------------------------------------
    # 4. KHU VỰC 3: KHUNG LOG CHUẨN PASS SERVER (ĐƯỢC PACK BOTTOM TRƯỚC)
    # --------------------------------------------------------------------------
    def _build_area3_log(self) -> None:
        self.card_log = tk.Frame(self.root, bg=COLOR_CARD, bd=1, relief=tk.SOLID)
        self.card_log.pack(side=tk.BOTTOM, fill=tk.X, padx=14, pady=4)

        # Top bar của Log
        top_bar = tk.Frame(self.card_log, bg=COLOR_CARD)
        top_bar.pack(fill=tk.X, padx=12, pady=(6, 2))

        tk.Label(
            top_bar,
            text="📜 NHẬT KÝ TIẾN TRÌNH THỜI GIAN THỰC (PASS SERVER PROCESS LOG)",
            font=(FONT_FAMILY, 9, "bold"),
            fg=COLOR_TEXT_PRIMARY,
            bg=COLOR_CARD
        ).pack(side=tk.LEFT)

        # Checkbox Display newest row at all times
        self.var_auto_scroll = tk.BooleanVar(value=True)
        chk_scroll = tk.Checkbutton(
            top_bar,
            text="Display newest row at all times",
            variable=self.var_auto_scroll,
            font=(FONT_FAMILY, 8),
            fg=COLOR_TEXT_PRIMARY,
            bg=COLOR_CARD,
            activebackground=COLOR_CARD
        )
        chk_scroll.pack(side=tk.RIGHT, padx=4)

        btn_clear_log = tk.Button(
            top_bar,
            text="🧹 Xóa Log",
            font=(FONT_FAMILY, 8),
            bg="#F1F5F9",
            fg=COLOR_TEXT_MUTED,
            relief=tk.FLAT,
            padx=8,
            pady=1,
            cursor="hand2",
            command=self.action_clear_log
        )
        btn_clear_log.pack(side=tk.RIGHT, padx=6)

        # Text Widget chứa log: Chiều cao chuẩn 5 dòng
        log_frame = tk.Frame(self.card_log, bg=COLOR_LOG_BG)
        log_frame.pack(fill=tk.BOTH, expand=False, padx=12, pady=(2, 6))

        self.txt_log = tk.Text(
            log_frame,
            height=5,
            font=("Consolas", 9),
            bg=COLOR_LOG_BG,
            fg=COLOR_LOG_GREEN,
            insertbackground=COLOR_LOG_GREEN,
            relief=tk.FLAT,
            wrap=tk.WORD,
            bd=0
        )
        log_scroll = ttk.Scrollbar(log_frame, orient=tk.VERTICAL, command=self.txt_log.yview)
        self.txt_log.configure(yscrollcommand=log_scroll.set)

        self.txt_log.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=4, pady=2)
        log_scroll.pack(side=tk.RIGHT, fill=tk.Y, pady=2)

        # Cấu hình màu sắc nhãn trong log chuẩn PASS Server
        self.txt_log.tag_configure("highlight", foreground="#38BDF8", font=("Consolas", 9, "bold"))
        self.txt_log.tag_configure("success", foreground="#4ADE80", font=("Consolas", 9, "bold"))
        self.txt_log.tag_configure("warn", foreground="#FBBF24")
        self.txt_log.tag_configure("error", foreground="#F87171", font=("Consolas", 9, "bold"))
        self.txt_log.tag_configure("timestamp", foreground="#94A3B8")
        self.txt_log.tag_configure("detail", foreground="#A7F3D0")
        self.txt_log.tag_configure("info", foreground="#4ADE80")

    # --------------------------------------------------------------------------
    # 5. KHU VỰC 4: THANH ĐIỀU KHIỂN XUẤT BẢN IN (CONTROL BAR - NẰM NGAY TRÊN LOG)
    # --------------------------------------------------------------------------
    def _build_area4_control_bar(self) -> None:
        self.card_control = tk.Frame(self.root, bg=COLOR_CARD, bd=1, relief=tk.SOLID)
        self.card_control.pack(side=tk.BOTTOM, fill=tk.X, padx=14, pady=4)

        # Hàng 1: Chế độ xuất & Nút START to màu xanh đậm
        row1 = tk.Frame(self.card_control, bg=COLOR_CARD)
        row1.pack(fill=tk.X, padx=12, pady=(6, 4))

        tk.Label(
            row1,
            text="CHẾ ĐỘ XUẤT BẢN IN:",
            font=(FONT_FAMILY, 9, "bold"),
            fg=COLOR_TEXT_PRIMARY,
            bg=COLOR_CARD
        ).pack(side=tk.LEFT, padx=(0, 10))

        self.var_export_mode = tk.StringVar(value="all")

        modes = [
            ("All (PDF + TIF + JSON)", "all"),
            ("Only PDF & JSON", "pdf_json"),
            ("Only TIF (Flexo)", "tif_only"),
            ("Re-render từ JSON", "rerender"),
        ]

        for text, val in modes:
            r = tk.Radiobutton(
                row1,
                text=text,
                variable=self.var_export_mode,
                value=val,
                font=(FONT_FAMILY, 9),
                fg=COLOR_TEXT_PRIMARY,
                bg=COLOR_CARD,
                activebackground=COLOR_CARD,
                selectcolor=COLOR_CARD,
                cursor="hand2"
            )
            r.pack(side=tk.LEFT, padx=6)

        # NÚT BẤM TO MÀU XANH ĐẬM [▶ START - XUẤT BẢN IN HÀNG LOẠT]
        self.btn_start = tk.Button(
            row1,
            text="▶  START - XUẤT BẢN IN HÀNG LOẠT",
            font=(FONT_FAMILY, 11, "bold"),
            bg=COLOR_PRIMARY_DARK,
            fg="#FFFFFF",
            activebackground="#00356E",
            activeforeground="#FFFFFF",
            relief=tk.FLAT,
            padx=20,
            pady=7,
            cursor="hand2",
            command=self.action_start_process
        )
        self.btn_start.pack(side=tk.RIGHT)

        # Hàng 2: Nhãn tiến trình & Thanh Progressbar
        row2 = tk.Frame(self.card_control, bg=COLOR_CARD)
        row2.pack(fill=tk.X, padx=12, pady=(2, 6))

        self.lbl_progress = tk.Label(
            row2,
            text="Sẵn sàng: 0/0 bản in",
            font=(FONT_FAMILY, 9, "bold"),
            fg=COLOR_PRIMARY,
            bg=COLOR_CARD
        )
        self.lbl_progress.pack(side=tk.LEFT, padx=(0, 10))

        self.progress = ttk.Progressbar(
            row2,
            style="Custom.Horizontal.TProgressbar",
            mode="determinate"
        )
        self.progress.pack(side=tk.LEFT, fill=tk.X, expand=True)

    # --------------------------------------------------------------------------
    # 6. KHU VỰC 2: BẢNG DANH SÁCH BẢN IN & SỬA NHANH (TREEVIEW - EXPAND=TRUE)
    # --------------------------------------------------------------------------
    def _build_area2_treeview(self) -> None:
        self.card_tree = tk.Frame(self.root, bg=COLOR_CARD, bd=1, relief=tk.SOLID)
        self.card_tree.pack(side=tk.TOP, fill=tk.BOTH, expand=True, padx=14, pady=4)

        # Thanh tiêu đề và công cụ bảng
        bar = tk.Frame(self.card_tree, bg=COLOR_CARD)
        bar.pack(fill=tk.X, padx=12, pady=(6, 4))

        self.lbl_stats = tk.Label(
            bar,
            text="📋 DANH SÁCH BẢN IN: 0 bản in (Solid: 0, Asort: 0)",
            font=(FONT_FAMILY, 9, "bold"),
            fg=COLOR_TEXT_PRIMARY,
            bg=COLOR_CARD
        )
        self.lbl_stats.pack(side=tk.LEFT)

        # Nút Sửa dòng đang chọn
        btn_edit = tk.Button(
            bar,
            text="✏ Sửa Dòng Đang Chọn",
            font=(FONT_FAMILY, 8, "bold"),
            bg="#FEF3C7",
            fg="#B45309",
            relief=tk.FLAT,
            padx=10,
            pady=3,
            cursor="hand2",
            command=self.action_edit_selected_row
        )
        btn_edit.pack(side=tk.RIGHT, padx=4)

        # Nút Xem trước PDF
        btn_preview = tk.Button(
            bar,
            text="👁 Xem Trước PDF",
            font=(FONT_FAMILY, 8, "bold"),
            bg="#EFF6FF",
            fg=COLOR_PRIMARY,
            relief=tk.FLAT,
            padx=10,
            pady=3,
            cursor="hand2",
            command=self.action_preview_pdf
        )
        btn_preview.pack(side=tk.RIGHT, padx=4)

        # Nút Xóa dòng
        btn_del = tk.Button(
            bar,
            text="🗑 Xóa Dòng",
            font=(FONT_FAMILY, 8),
            bg="#FEE2E2",
            fg="#B91C1C",
            relief=tk.FLAT,
            padx=8,
            pady=3,
            cursor="hand2",
            command=self.action_delete_selected_row
        )
        btn_del.pack(side=tk.RIGHT, padx=4)

        # Nút Xóa toàn bộ
        btn_clear = tk.Button(
            bar,
            text="🧹 Xóa Hết",
            font=(FONT_FAMILY, 8),
            bg="#F1F5F9",
            fg=COLOR_TEXT_MUTED,
            relief=tk.FLAT,
            padx=8,
            pady=3,
            cursor="hand2",
            command=self.action_clear_all_rows
        )
        btn_clear.pack(side=tk.RIGHT, padx=4)

        # Bảng Treeview
        tree_frame = tk.Frame(self.card_tree, bg=COLOR_CARD)
        tree_frame.pack(fill=tk.BOTH, expand=True, padx=12, pady=(0, 6))

        # 17 cột thông tin đơn hàng đầy đủ
        columns = (
            "stt", "code", "type", "size_lot", "plate",
            "po", "item_name", "pcs", "qty", "gw_nw",
            "excel_dim", "draw_dim", "m3", "cluster", "m3_case", "scale", "designer"
        )
        self.tree = ttk.Treeview(
            tree_frame,
            columns=columns,
            show="headings",
            style="Custom.Treeview",
            selectmode="browse"
        )

        col_defs = [
            ("stt", "STT", 40, tk.CENTER),
            ("code", "Mã Code", 75, tk.CENTER),
            ("type", "Loại", 60, tk.CENTER),
            ("size_lot", "Size/Lot", 70, tk.CENTER),
            ("plate", "Plate No", 125, tk.CENTER),
            ("po", "Số PO", 125, tk.CENTER),
            ("item_name", "Tên Sản Phẩm", 210, tk.W),
            ("pcs", "PCS", 48, tk.CENTER),
            ("qty", "SL Thùng (Qty)", 85, tk.CENTER),
            ("gw_nw", "Gross/Net (kg)", 105, tk.CENTER),
            ("excel_dim", "KT Excel (mm)", 110, tk.CENTER),
            ("draw_dim", "KT Vẽ (mm)", 105, tk.CENTER),
            ("m3", "M3", 75, tk.CENTER),
            ("cluster", "Cụm chữ", 85, tk.CENTER),
            ("m3_case", "Vị trí M3", 75, tk.CENTER),
            ("scale", "Tỷ lệ chữ", 65, tk.CENTER),
            ("designer", "Designer", 65, tk.CENTER),
        ]

        for col_id, col_text, col_w, col_align in col_defs:
            self.tree.heading(col_id, text=col_text)
            self.tree.column(col_id, width=col_w, minwidth=max(35, col_w - 20), anchor=col_align)

        # Scrollbars (Thanh cuộn ngang & dọc hoạt động mượt mà)
        v_scroll = ttk.Scrollbar(tree_frame, orient=tk.VERTICAL, command=self.tree.yview)
        h_scroll = ttk.Scrollbar(tree_frame, orient=tk.HORIZONTAL, command=self.tree.xview)
        self.tree.configure(yscrollcommand=v_scroll.set, xscrollcommand=h_scroll.set)

        self.tree.grid(row=0, column=0, sticky="nsew")
        v_scroll.grid(row=0, column=1, sticky="ns")
        h_scroll.grid(row=1, column=0, sticky="ew")

        tree_frame.rowconfigure(0, weight=1)
        tree_frame.columnconfigure(0, weight=1)

        # Tags cho màu dòng so le
        self.tree.tag_configure("evenrow", background=COLOR_CARD)
        self.tree.tag_configure("oddrow", background=COLOR_ROW_ALT)

        # Sự kiện nhấp đúp để mở popup sửa nhanh
        self.tree.bind("<Double-1>", lambda event: self.action_edit_selected_row())

    # --------------------------------------------------------------------------
    # TIỆN ÍCH ÁNH XẠ DỮ LIỆU ĐƠN HÀNG RA BẢNG TREEVIEW
    # --------------------------------------------------------------------------
    def _order_to_tree_values(self, stt: int, order: CartonPlateOrder) -> Tuple[Any, ...]:
        """Chuyển đổi đối tượng CartonPlateOrder thành tuple 17 cột hiển thị trên Treeview."""
        code_str = order.code_str
        type_str = "Solid" if order.box_type == BoxType.SOLID.value else "Asort"
        size_lot = order.lot_code or order.item_code_02 or order.sample_code or "-"
        plate_str = order.plate_no_str or "-"
        po_str = order.po_no or "-"
        item_name = order.item_name or "-"
        pcs_str = str(order.item_pcs) if order.item_pcs is not None else "-"

        qty_val = order.quantity if order.quantity is not None else order.order_quantity
        qty_str = str(qty_val) if qty_val is not None else "-"

        gw = f"{order.gross_w:.2f}" if order.gross_w is not None else "-"
        nw = f"{order.net_w:.2f}" if order.net_w is not None else "-"
        gw_nw = f"{gw} / {nw}" if (gw != "-" or nw != "-") else "-"

        excel_dim = f"{order.m_length_mm}×{order.m_width_mm}×{order.m_height_mm}"

        cl = order.computed_layout
        if cl:
            draw_dim = f"{int(round(cl.face1_draw_mm))}×{int(round(cl.face2_draw_mm))}×{int(round(cl.height_draw_mm))}"
            cluster_str = f"Tier {cl.tier} ({int(round(cl.cluster_height_mm))}mm)"
            m3_case_str = cl.m3_case
            scale_str = f"{int(round(cl.text_scale * 100))}%"
        else:
            draw_dim = "-"
            cluster_str = "-"
            m3_case_str = "-"
            scale_str = "100%"

        m3_str = order.volume_m3_display
        designer_str = order.designer or "T.ANH"

        return (
            stt,
            code_str,
            type_str,
            size_lot,
            plate_str,
            po_str,
            item_name,
            pcs_str,
            qty_str,
            gw_nw,
            excel_dim,
            draw_dim,
            m3_str,
            cluster_str,
            m3_case_str,
            scale_str,
            designer_str
        )

    # --------------------------------------------------------------------------
    # CÁC HÀM TIỆN ÍCH LOG & THÔNG BÁO (CHUẨN PASS SERVER)
    # --------------------------------------------------------------------------
    def log(self, message: str, level: str = "info") -> None:
        """Ghi dòng nhật ký thời gian thực theo định dạng chuẩn PASS Server (chữ xanh lá trên nền đen)."""
        now_str = datetime.now().strftime("%Y/%m/%d %H:%M:%S")

        tag = "info"
        if "----<" in message or "----" in message or "====" in message:
            tag = "highlight"
        elif "✅" in message or "[HOÀN TẤT]" in message or "[SUCCESS]" in message:
            tag = "success"
        elif "[WARN]" in message or "Cảnh báo" in message:
            tag = "warn"
        elif "[ERROR]" in message or "Lỗi" in message:
            tag = "error"
        elif "• Mã [" in message or "├─" in message or "└─" in message:
            tag = "detail"

        self.txt_log.insert(tk.END, now_str + "  ", "timestamp")
        self.txt_log.insert(tk.END, message + "\n", tag)

        if self.var_auto_scroll.get():
            self.txt_log.see(tk.END)

    def action_clear_log(self) -> None:
        self.txt_log.delete("1.0", tk.END)

    def _log_loaded_orders_summary(self, source_name: str, orders: List[CartonPlateOrder]) -> None:
        """In chi tiết danh sách bản in vừa nạp vào khung log theo chuẩn PASS Server."""
        total = len(orders)
        solids = sum(1 for o in orders if o.box_type == BoxType.SOLID.value)
        asorts = total - solids
        self.log(f"[NẠP FILE] Nguồn: {source_name} -> Tìm thấy {total} bản in (Solid: {solids}, Asort: {asorts})")
        for o in orders:
            b_type = "Solid" if o.box_type == BoxType.SOLID.value else "Asort"
            s_lot = o.lot_code or o.item_code_02 or o.sample_code or "-"
            p_no = o.plate_no_str or "-"
            dim_str = f"{o.m_length_mm}x{o.m_width_mm}x{o.m_height_mm}mm"
            qty_val = o.quantity if o.quantity is not None else o.order_quantity
            qty_str = f"Qty: {qty_val}" if qty_val is not None else "Qty: -"
            pcs_str = f"Pcs: {o.item_pcs}" if o.item_pcs is not None else "Pcs: -"
            self.log(f"  • Mã [{o.code_str}] | Plate: {p_no} | Loại: {b_type} | Size/Lot: {s_lot} | {dim_str} | {pcs_str} | {qty_str}")
        self.log(f"  └─ Đã nạp thành công và cập nhật vào bảng danh sách.")

    # --------------------------------------------------------------------------
    # THAO TÁC NẠP DỮ LIỆU (AREA 1)
    # --------------------------------------------------------------------------
    def action_change_output_dir(self) -> None:
        d = filedialog.askdirectory(initialdir=str(self.output_base_dir), title="Chọn Thư Mục Lưu Output")
        if d:
            self.output_base_dir = Path(d).resolve()
            self.var_output_path.set(str(self.output_base_dir))
            self.log(f"[CẤU HÌNH] Đã thay đổi thư mục lưu Output sang: {self.output_base_dir}")

    def action_open_output_dir(self) -> None:
        out_p = Path(self.var_output_path.get()).resolve()
        out_p.mkdir(parents=True, exist_ok=True)
        try:
            if sys.platform == "win32":
                os.startfile(str(out_p))
            else:
                subprocess.Popen(["xdg-open", str(out_p)])
            self.log(f"[EXPLORER] Đã mở thư mục Output: {out_p}")
        except Exception as e:
            self.log(f"[ERROR] Không thể mở thư mục Output: {e}")

    def action_load_folder(self) -> None:
        """
        Nút 1: Cho phép chọn 1 thư mục -> Tự động quét toàn bộ file .xlsx và .sql
        (bỏ qua file schema rỗng chỉ chứa CREATE TABLE) để nạp hàng loạt một lèo.
        """
        folder_selected = filedialog.askdirectory(
            initialdir=str(Path.cwd()),
            title="Chọn Thư Mục Chứa File Đơn Hàng Excel / SQL"
        )
        if not folder_selected:
            return

        folder_p = Path(folder_selected).resolve()
        self.log(f"----< Bắt đầu quét thư mục: {folder_p.name} >----")

        # Quét các file Excel
        excel_files = [f for f in folder_p.glob("*.xlsx") if not f.name.startswith("~$")]
        excel_files.extend([f for f in folder_p.glob("*.xlsm") if not f.name.startswith("~$")])

        # Quét các file SQL
        sql_files = list(folder_p.glob("*.sql"))

        # Lọc bỏ file SQL chỉ có CREATE TABLE mà không có đơn hàng
        valid_sql_files = [f for f in sql_files if is_sql_file_with_orders(f)]
        skipped_sql_files = [f for f in sql_files if f not in valid_sql_files]

        self.log(f"[QUÉT] Tìm thấy {len(excel_files)} file Excel và {len(valid_sql_files)} file SQL hợp lệ (Bỏ qua {len(skipped_sql_files)} file cấu trúc rỗng).")

        loaded_count = 0

        # Nạp Excel
        for ef in excel_files:
            try:
                orders = parse_po_excel(ef)
                for o in orders:
                    o.file_nm = ef.name
                    self._add_order_to_list(o)
                    loaded_count += 1
                self._log_loaded_orders_summary(ef.name, orders)
            except Exception as e:
                self.log(f"  [ERROR] Lỗi khi đọc file Excel {ef.name}: {e}")

        # Nạp SQL
        for sf in valid_sql_files:
            try:
                orders = parse_sql_file(sf)
                for o in orders:
                    self._add_order_to_list(o)
                    loaded_count += 1
                self._log_loaded_orders_summary(sf.name, orders)
            except Exception as e:
                self.log(f"  [ERROR] Lỗi khi parse file SQL {sf.name}: {e}")

        self._refresh_stats()
        self.log(f"----< Hoàn tất nạp thư mục: Tổng cộng đã nạp thêm {loaded_count} bản in >----")

    def action_load_files(self) -> None:
        """
        Nút 2: Cho phép chọn 1 hoặc nhiều file Excel (.xlsx), SQL (.sql), hoặc JSON (.json).
        """
        filetypes = [
            ("Tất cả định dạng hỗ trợ", "*.xlsx;*.xlsm;*.sql;*.json"),
            ("File Excel Đơn Hàng (*.xlsx, *.xlsm)", "*.xlsx;*.xlsm"),
            ("File Tập Dữ Liệu SQL (*.sql)", "*.sql"),
            ("File Thông Số JSON (*.json)", "*.json"),
            ("Tất cả các tệp", "*.*")
        ]
        chosen = filedialog.askopenfilenames(
            initialdir=str(Path.cwd()),
            title="Chọn File Đơn Hàng (Excel / SQL / JSON)",
            filetypes=filetypes
        )
        if not chosen:
            return

        self.log(f"----< Bắt đầu nạp {len(chosen)} file đã chọn >----")
        loaded_count = 0

        for f_str in chosen:
            p = Path(f_str).resolve()
            ext = p.suffix.lower()

            try:
                if ext in (".xlsx", ".xlsm", ".xls"):
                    orders = parse_po_excel(p)
                    for o in orders:
                        o.file_nm = p.name
                        self._add_order_to_list(o)
                        loaded_count += 1
                    self._log_loaded_orders_summary(p.name, orders)

                elif ext == ".sql":
                    if not is_sql_file_with_orders(p):
                        self.log(f"  [WARN] File {p.name} chỉ chứa cấu trúc bảng (không có dữ liệu INSERT INTO TD_ORDER). Bỏ qua.")
                        continue
                    orders = parse_sql_file(p)
                    for o in orders:
                        self._add_order_to_list(o)
                        loaded_count += 1
                    self._log_loaded_orders_summary(p.name, orders)

                elif ext == ".json":
                    order = import_order_parameters(p)
                    self._add_order_to_list(order)
                    loaded_count += 1
                    self._log_loaded_orders_summary(p.name, [order])

            except Exception as e:
                self.log(f"  [ERROR] Lỗi khi nạp file {p.name}: {e}")

        self._refresh_stats()
        self.log(f"----< Hoàn tất nạp {loaded_count} bản in vào danh sách >----")

    def action_load_sql_server(self) -> None:
        """
        Nút 3: Kết nối trực tiếp đến database PASS dựa theo GSSQLClient.ini.
        Nếu máy không có pyodbc hoặc SQL Server thì thông báo êm dịu và cho phép chọn file .sql.
        """
        self.log("----< Bắt đầu kết nối cơ sở dữ liệu PASS Server (GSSQLClient.ini) >----")
        try:
            orders = fetch_orders_from_sql_server()
            if not orders:
                self.log("[INFO] Kết nối SQL Server thành công nhưng bảng TD_ORDER hiện không có dữ liệu mới.")
                messagebox.showinfo("SQL Server", "Kết nối thành công nhưng bảng TD_ORDER hiện chưa có dữ liệu.")
                return

            for o in orders:
                self._add_order_to_list(o)

            self._refresh_stats()
            self._log_loaded_orders_summary("Database PASS SQL Server", orders)
            self.log(f"✅ [SUCCESS] Đã nạp thành công {len(orders)} bản in trực tiếp từ database PASS Server!")
            messagebox.showinfo("Thành Công", f"Đã nạp thành công {len(orders)} bản in trực tiếp từ SQL Server!")

        except Exception as e:
            err_msg = str(e)
            self.log(f"[WARN] Không thể kết nối SQL Server trực tiếp:\n    {err_msg}")
            ans = messagebox.askyesno(
                "Nạp Dữ Liệu SQL Ngoại Tuyến",
                f"{err_msg}\n\nBạn có muốn chọn một file tập dữ liệu .sql để nạp ngoại tuyến ngay không?"
            )
            if ans:
                self.action_load_files()

    # --------------------------------------------------------------------------
    # THAO TÁC QUẢN LÝ DANH SÁCH BẢN IN (AREA 2)
    # --------------------------------------------------------------------------
    def _add_order_to_list(self, order: CartonPlateOrder) -> None:
        """Thêm 1 đối tượng CartonPlateOrder vào mảng nội tại và chèn vào Treeview."""
        if order.computed_layout is None:
            solver = LayoutSolver()
            solver.solve_layout(order)

        self.orders.append(order)
        stt = len(self.orders)
        tag = "evenrow" if stt % 2 == 0 else "oddrow"

        values = self._order_to_tree_values(stt, order)

        self.tree.insert(
            "",
            tk.END,
            iid=str(stt - 1),
            values=values,
            tags=(tag,)
        )

    def _refresh_stats(self) -> None:
        """Cập nhật nhãn thống kê số lượng bản in và trạng thái sẵn sàng."""
        total = len(self.orders)
        solids = sum(1 for o in self.orders if o.box_type == BoxType.SOLID.value)
        asorts = total - solids
        self.lbl_stats.config(
            text=f"📋 DANH SÁCH BẢN IN: {total} bản in (Solid: {solids}, Asort: {asorts})"
        )
        if not self.is_processing:
            self.lbl_progress.config(text=f"Sẵn sàng: {total}/{total} bản in")
            self.progress.config(maximum=max(total, 1), value=0)

    def _refresh_tree_row(self, index: int) -> None:
        """Cập nhật lại giá trị hiển thị của 1 dòng cụ thể sau khi sửa."""
        if 0 <= index < len(self.orders):
            order = self.orders[index]
            values = self._order_to_tree_values(index + 1, order)
            self.tree.item(str(index), values=values)

    def action_edit_selected_row(self) -> None:
        """Mở cửa sổ Popup chỉnh sửa nhanh cho dòng đang được chọn."""
        sel = self.tree.selection()
        if not sel:
            self.log("[CẢNH BÁO] Chưa chọn dòng bản in nào để chỉnh sửa.", "warn")
            messagebox.showwarning("Chưa chọn", "Vui lòng bấm chọn 1 dòng bản in trên bảng để chỉnh sửa.")
            return

        idx = int(sel[0])
        order = self.orders[idx]

        self.log(f"[CHỈNH SỬA] Đang mở hộp thoại hiệu chỉnh thông số bản in Mã [{order.code_str}] (Plate: {order.plate_no_str}, Loại: {'Solid' if order.box_type == 1 else 'Asort'})...")

        def on_saved(updated_order: CartonPlateOrder) -> None:
            self._refresh_tree_row(idx)
            m3_case = updated_order.computed_layout.m3_case if updated_order.computed_layout else "CASE_1"
            scale_pct = int(round((updated_order.computed_layout.text_scale if updated_order.computed_layout else 1.0) * 100))
            dim_str = f"{updated_order.m_length_mm}x{updated_order.m_width_mm}x{updated_order.m_height_mm}mm"
            qty_val = updated_order.quantity if updated_order.quantity is not None else updated_order.order_quantity
            self.log(f"✅ [CHỈNH SỬA XONG] Đã lưu thông số bản in [{updated_order.code_str}]: M3={m3_case}, Co chữ={scale_pct}%, KT={dim_str}, PO={updated_order.po_no or '-'}, PCS={updated_order.item_pcs or '-'}, Qty={qty_val or '-'}, Designer={updated_order.designer or '-'}.")

        EditPlateDialog(self.root, order, on_save_callback=on_saved)

    def action_delete_selected_row(self) -> None:
        sel = self.tree.selection()
        if not sel:
            return
        idx = int(sel[0])
        del_order = self.orders.pop(idx)
        self.tree.delete(str(idx))

        # Re-index tree
        for i in range(len(self.orders)):
            cur_order = self.orders[i]
            self.tree.item(str(i), values=self._order_to_tree_values(i + 1, cur_order))

        self._refresh_stats()
        self.log(f"[XÓA] Đã gỡ bỏ bản in mã [{del_order.code_str}] khỏi danh sách.")

    def action_clear_all_rows(self) -> None:
        if not self.orders:
            return
        if messagebox.askyesno("Xóa tất cả", "Bạn có chắc chắn muốn xóa toàn bộ danh sách bản in hiện tại?"):
            self.orders.clear()
            for item in self.tree.get_children():
                self.tree.delete(item)
            self._refresh_stats()
            self.log("[XÓA HẾT] Đã làm trống danh sách bản in.")

    # --------------------------------------------------------------------------
    # THAO TÁC XEM TRƯỚC PDF (PREVIEW)
    # --------------------------------------------------------------------------
    def action_preview_pdf(self) -> None:
        """
        Nút [👁 Xem Trước PDF]:
        - TUYỆT ĐỐI KHÔNG lưu file PDF xem trước vào thư mục chứa file Input và không lưu vào thư mục Output chính thức.
        - Dùng thư viện chuẩn tempfile.gettempdir() của Python để xuất file PDF xem trước vào thư mục tạm của Windows
          (Path(tempfile.gettempdir()) / "carton_preview" / f"PREVIEW_{filename}.pdf").
        - Mở file đó lên bằng trình xem mặc định của Windows.
        """
        sel = self.tree.selection()
        if not sel:
            self.log("[CẢNH BÁO] Chưa chọn dòng bản in nào để xem trước PDF.", "warn")
            messagebox.showwarning("Xem Trước PDF", "Vui lòng nhấp chọn 1 dòng bản in trên bảng để xem trước.")
            return

        idx = int(sel[0])
        order = self.orders[idx]

        # Đảm bảo layout CAD cập nhật mới nhất
        if order.computed_layout is None:
            solver = LayoutSolver()
            solver.solve_layout(order)

        # Xuất vào thư mục tạm chuẩn Windows (không lẫn vào Input hay Output)
        preview_path = get_preview_pdf_path(order)
        self.log(f"[XEM TRƯỚC PDF] Yêu cầu xem trước bản vẽ kỹ thuật CAD cho Mã [{order.code_str}] (Plate: {order.plate_no_str})...")
        self.log(f"  ├─ Đang kết xuất bản vẽ nháp vào thư mục tạm Windows: {preview_path.parent}...")

        try:
            renderer = TechnicalPdfRenderer(page_size="A3")
            renderer.render(order, preview_path)

            if sys.platform == "win32":
                os.startfile(str(preview_path))
            else:
                subprocess.Popen(["xdg-open", str(preview_path)])
            self.log(f"  └─ ✅ Đã mở file PDF xem trước: {preview_path.name}")
        except Exception as e:
            self.log(f"  └─ [ERROR] Không thể mở trình xem PDF: {e}")
            messagebox.showerror("Lỗi mở PDF", f"Không thể tạo hoặc mở file PDF xem trước:\n{e}")

    # --------------------------------------------------------------------------
    # QUY TRÌNH START & XUẤT BẢN IN TRONG TIẾN TRÌNH NỀN (BACKGROUND THREAD)
    # --------------------------------------------------------------------------
    def action_start_process(self) -> None:
        """
        Bấm nút [▶ START - XUẤT BẢN IN HÀNG LOẠT]:
        - Luôn luôn lấy đúng đường dẫn đang hiển thị trên ô 'Nơi Lưu Output' (mặc định: D:\Carton_Auto_Tool\output)
          để tạo thư mục đơn hàng và 3 thư mục con, tuyệt đối không lưu ngược vào thư mục Input.
        - Chạy trong background thread để giao diện mượt mà không đơ.
        """
        if self.is_processing:
            return

        if not self.orders:
            messagebox.showwarning("Chưa có dữ liệu", "Vui lòng nạp ít nhất 1 file Excel hoặc SQL trước khi bấm Start.")
            return

        # Luôn luôn lấy đúng đường dẫn đang hiển thị trên ô Nơi Lưu Output
        out_text = self.var_output_path.get().strip()
        if out_text:
            self.output_base_dir = Path(out_text).resolve()
        else:
            self.output_base_dir = get_default_output_dir()
            self.var_output_path.set(str(self.output_base_dir))

        self.output_base_dir.mkdir(parents=True, exist_ok=True)

        mode = self.var_export_mode.get()
        self.is_processing = True
        self.btn_start.config(state=tk.DISABLED, text="⏳ Đang Xuất Bản In...")

        total = len(self.orders)
        self.log(f"▶▶▶ [START - XUẤT BẢN IN HÀNG LOẠT] Bắt đầu xuất {total} bản in (Chế độ: {mode.upper()})...")
        self.log(f"  ├─ Thư mục lưu Output chính thức: {self.output_base_dir}")

        # Chạy trong luồng riêng biệt và truyền chính xác base_out
        threading.Thread(target=self._worker_export, args=(mode, self.output_base_dir), daemon=True).start()

    def _worker_export(self, mode: str, base_out: Path) -> None:
        orders_to_process = list(self.orders)
        total = len(orders_to_process)

        self.root.after(0, lambda: self.log(f"----< Output process start >---- (Chế độ: {mode.upper()}, Số lượng: {total} bản in)"))
        self.root.after(0, lambda: self.progress.config(maximum=total, value=0))

        pdf_renderer = TechnicalPdfRenderer(page_size="A3")
        tif_renderer = FlexoTifRenderer(dpi=150)
        solver = LayoutSolver()

        success_count = 0
        start_time = time.time()

        for idx, order in enumerate(orders_to_process, 1):
            t0 = time.time()
            try:
                # 1. Nhóm theo tên file nguồn (chỉ lấy stem tên file, không lấy thư mục)
                if order.file_nm:
                    group_name = Path(order.file_nm).stem
                elif order.po_no:
                    group_name = str(order.po_no).strip()
                else:
                    group_name = "Standard_Orders"

                dirs = create_output_structure(group_name, base_output_dir=base_out)

                # 2. Đảm bảo layout CAD cập nhật
                solver.solve_layout(order)

                # 3. Xuất file theo chế độ được chọn
                if mode in ("all", "pdf_json"):
                    # Xuất JSON
                    export_order_parameters(order, dirs.edit_params)
                    # Xuất PDF
                    pdf_name = get_standard_filename(order, ".pdf")
                    pdf_p = dirs.drawings_pdf / pdf_name
                    pdf_renderer.render(order, pdf_p)

                if mode in ("all", "tif_only"):
                    # Xuất TIF Flexo
                    tif_name = get_standard_filename(order, ".tif")
                    tif_p = dirs.flexo_tif / tif_name
                    tif_renderer.render(order, tif_p)

                if mode == "rerender":
                    # Chế độ rerender: cập nhật lại cả PDF + TIF + JSON
                    export_order_parameters(order, dirs.edit_params)
                    pdf_name = get_standard_filename(order, ".pdf")
                    pdf_p = dirs.drawings_pdf / pdf_name
                    pdf_renderer.render(order, pdf_p)
                    tif_name = get_standard_filename(order, ".tif")
                    tif_p = dirs.flexo_tif / tif_name
                    tif_renderer.render(order, tif_p)

                elapsed = time.time() - t0
                success_count += 1
                msg = f"  [{idx}/{total}] ({elapsed:.2f}s) Đã xuất bản in [{order.code_str}] | Plate: {order.plate_no_str} | Loại: {'Solid' if order.box_type == 1 else 'Asort'} | KT: {order.m_length_mm}x{order.m_width_mm}x{order.m_height_mm}mm"
                self.root.after(0, lambda m=msg: self.log(m))

            except Exception as e:
                err_msg = f"  [{idx}/{total}] [ERROR] Thất bại khi xuất bản in [{order.code_str}]: {e}"
                self.root.after(0, lambda em=err_msg: self.log(em))

            # Cập nhật thanh tiến trình & nhãn tiến độ
            self.root.after(0, lambda v=idx, t=total: (
                self.progress.config(value=v),
                self.lbl_progress.config(text=f"Đang xuất: {v}/{t} bản in...")
            ))

        total_elapsed = time.time() - start_time

        # QUY TẮC QUAN TRỌNG:
        # CHỈ ghi thông báo vào Log, TUYỆT ĐỐI KHÔNG tự động bật Explorer!
        finish_log_1 = "----< Output process finish >----"
        finish_log_2 = f"✅ [HOÀN TẤT XUẤT HÀNG LOẠT] Đã xuất thành công {success_count}/{total} bản in trong {total_elapsed:.2f} giây!"
        finish_log_3 = f"Thư mục lưu trữ: {base_out} (Bấm nút [🚀 Mở Thư Mục Output] để xem)"

        def on_complete() -> None:
            self.log(finish_log_1)
            self.log(finish_log_2)
            self.log(finish_log_3)
            self.btn_start.config(state=tk.NORMAL, text="▶  START - XUẤT BẢN IN HÀNG LOẠT")
            self.lbl_progress.config(text=f"Hoàn tất: {success_count}/{total} bản in")
            self.is_processing = False

        self.root.after(0, on_complete)


# ==============================================================================
# HÀM KHỞI CHẠY GIAO DIỆN (ENTRYPOINT CHO GUI)
# ==============================================================================

def launch_gui() -> None:
    """Hàm khởi chạy giao diện Desktop Windows 11."""
    root = tk.Tk()
    app = CartonApp(root)
    root.mainloop()


if __name__ == "__main__":
    launch_gui()
