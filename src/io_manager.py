"""Carton Prepress Automation Engine
I/O & File Operations Manager (src/io_manager.py)

Quản lý toàn diện các thao tác xuất / nhập dữ liệu và hệ thống tệp tin:
1. Mở hộp thoại Windows (tkinter.filedialog) chọn 1 hoặc nhiều file Excel PO từ ổ cứng.
2. Tự động kiến tạo cấu trúc Folder Output chuyên biệt mang tên đơn hàng gồm 3 thư mục con:
   - 1_Thong_So_Chinh_Sua: Chứa file JSON thông số để người dùng hiệu chỉnh tay trực tiếp.
   - 2_Ban_Ve_Ky_Thuat_PDF: Chứa bản vẽ kỹ thuật CAD định dạng vector PDF và SVG.
   - 3_Ban_In_Flexo_TIF: Chứa bản in Flexo 1-bit đen trắng (1-bit TIFF bitmap).
3. Đặt tên file theo định dạng quy chuẩn Ojitex - KDDI:
   {code}-{plate_no}-{face1}X{face2}X{h_draw}MM-{customer_tag}
4. Xuất / Nhập thông số JSON hai chiều và tải / lưu cấu hình rules.json.
"""

from __future__ import annotations

import json
import os
import sys
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Dict, List, Literal, Optional, Union

import tempfile
import re

# Import models
from src.models import CartonPlateOrder, ComputedLayout


# ==============================================================================
# DATA STRUCTURE: OutputDirectories
# ==============================================================================

@dataclass
class OutputDirectories:
    """Cấu trúc đường dẫn các thư mục đầu ra của một đơn hàng PO."""
    root: Path            # Thư mục gốc mang tên file PO
    edit_params: Path     # 1_Thong_So_Chinh_Sua
    drawings_pdf: Path    # 2_Ban_Ve_Ky_Thuat_PDF
    flexo_tif: Path       # 3_Ban_In_Flexo_TIF

    def to_dict(self) -> Dict[str, Path]:
        """Chuyển thành từ điển tiện dụng."""
        return {
            "root": self.root,
            "edit_params": self.edit_params,
            "drawings_pdf": self.drawings_pdf,
            "flexo_tif": self.flexo_tif,
        }


# ==============================================================================
# TIỆN ÍCH ĐƯỜNG DẪN OUTPUT & PREVIEW TẠM
# ==============================================================================

def get_default_output_dir() -> Path:
    """Trả về thư mục output mặc định tại thư mục gốc dự án: D:\\Carton_Auto_Tool\\output."""
    project_root = Path(__file__).resolve().parent.parent
    out_dir = (project_root / "output").resolve()
    out_dir.mkdir(parents=True, exist_ok=True)
    return out_dir


def get_preview_pdf_path(order: CartonPlateOrder) -> Path:
    """
    Sinh đường dẫn file PDF xem trước trong thư mục tạm của hệ điều hành:
    Path(tempfile.gettempdir()) / "carton_preview" / f"PREVIEW_{filename}.pdf"

    TUYỆT ĐỐI không lưu vào thư mục chứa file Input và không lưu vào thư mục Output chính thức.
    """
    temp_dir = Path(tempfile.gettempdir()) / "carton_preview"
    temp_dir.mkdir(parents=True, exist_ok=True)
    base_name = get_standard_filename(order)
    return temp_dir / f"PREVIEW_{base_name}.pdf"


# ==============================================================================
# 1. HỘP THOẠI CHỌN FILE EXCEL (TKINTER FILE DIALOG)
# ==============================================================================

def select_excel_files(
    initial_dir: Optional[Union[str, Path]] = None,
    title: str = "Chọn File Excel Đơn Hàng Thùng Carton (PO)",
    multiple: bool = True
) -> List[Path]:
    """
    Mở cửa sổ giao diện đồ họa chuẩn của Windows để người dùng chọn trực tiếp
    1 hoặc nhiều file Excel PO từ bất kỳ ổ đĩa nào trên máy tính (C:, D:, E:...).

    Args:
        initial_dir: Thư mục khởi đầu khi mở hộp thoại (mặc định là thư mục dự án).
        title: Tiêu đề hiển thị trên thanh tiêu đề của hộp thoại Windows.
        multiple: True nếu cho phép chọn nhiều file cùng lúc, False nếu chỉ chọn 1 file.

    Returns:
        List[Path]: Danh sách các đường dẫn Path hợp lệ của các file Excel được chọn.
    """
    import tkinter as tk
    from tkinter import filedialog

    if initial_dir is None:
        initial_dir = Path(__file__).resolve().parent.parent
    else:
        initial_dir = Path(initial_dir)

    # Khởi tạo root Tkinter và ẩn cửa sổ chính để tránh xuất hiện cửa sổ trống
    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)  # Đưa hộp thoại lên trên cùng màn hình

    try:
        filetypes = [
            ("Excel Workbook", "*.xlsx;*.xlsm;*.xls"),
            ("Tất cả các tệp", "*.*")
        ]

        if multiple:
            selected_paths = filedialog.askopenfilenames(
                parent=root,
                title=title,
                initialdir=str(initial_dir),
                filetypes=filetypes
            )
            result = [Path(p).resolve() for p in selected_paths if p]
        else:
            selected_path = filedialog.askopenfilename(
                parent=root,
                title=title,
                initialdir=str(initial_dir),
                filetypes=filetypes
            )
            result = [Path(selected_path).resolve()] if selected_path else []

        return result
    finally:
        root.destroy()

# Bí danh tương thích
ask_open_excel_files = select_excel_files


def ask_open_json_files(
    initial_dir: Optional[Union[str, Path]] = None,
    title: str = "Chọn file thông số JSON cần chỉnh sửa & vẽ lại (Rerender)",
    multiple: bool = True
) -> List[Path]:
    """
    Mở hộp thoại Windows để người dùng chọn 1 hoặc nhiều file thông số JSON
    trong thư mục 1_Thong_So_Chinh_Sua để tái kết xuất PDF & TIF.
    """
    import tkinter as tk
    from tkinter import filedialog

    if initial_dir is None:
        initial_dir = get_default_output_dir()
    else:
        initial_dir = Path(initial_dir)

    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)

    try:
        filetypes = [
            ("JSON Parameter Files", "*.json"),
            ("Tất cả các tệp", "*.*")
        ]

        if multiple:
            selected_paths = filedialog.askopenfilenames(
                parent=root,
                title=title,
                initialdir=str(initial_dir),
                filetypes=filetypes
            )
            result = [Path(p).resolve() for p in selected_paths if p]
        else:
            selected_path = filedialog.askopenfilename(
                parent=root,
                title=title,
                initialdir=str(initial_dir),
                filetypes=filetypes
            )
            result = [Path(selected_path).resolve()] if selected_path else []

        return result
    finally:
        root.destroy()


def scan_excel_files_in_dir(
    directory: Union[str, Path],
    recursive: bool = False
) -> List[Path]:
    """
    Quét tự động toàn bộ file Excel PO trong một thư mục chỉ định trên ổ cứng.
    Hữu ích cho chế độ chạy tự động (Batch Automation Mode).
    """
    dir_path = Path(directory).resolve()
    if not dir_path.is_dir():
        return []

    pattern = "**/*.xlsx" if recursive else "*.xlsx"
    files = [f for f in dir_path.glob(pattern) if not f.name.startswith("~$")]
    return sorted(files)


# ==============================================================================
# 2. KHỞI TẠO CẤU TRÚC THƯ MỤC OUTPUT CHUẨN
# ==============================================================================

def create_output_structure(
    source_path_or_name: Union[str, Path],
    base_output_dir: Optional[Union[str, Path]] = None
) -> OutputDirectories:
    """
    Tự động kiến tạo 1 Folder Output duy nhất mang tên file đơn hàng PO,
    bên trong phân chia sẵn 3 thư mục con độc lập theo quy chuẩn V2.0:
      - 1_Thong_So_Chinh_Sua: Lưu trữ file JSON để sửa đổi thông số khi cần.
      - 2_Ban_Ve_Ky_Thuat_PDF: Lưu trữ bản vẽ vector PDF và SVG.
      - 3_Ban_In_Flexo_TIF: Lưu trữ bản in Flexo TIFF 1-bit đen trắng.

    TUYỆT ĐỐI không lưu ngược vào thư mục chứa file Input. Luôn xuất vào base_output_dir
    (mặc định là thư mục output của dự án: D:\\Carton_Auto_Tool\\output).

    Args:
        source_path_or_name: Tên nhóm hoặc đường dẫn file đơn hàng PO đầu vào.
        base_output_dir: Thư mục cha chứa kết quả. Nếu None, sẽ mặc định lưu tại D:\\Carton_Auto_Tool\\output.

    Returns:
        OutputDirectories: Đối tượng chứa đường dẫn của 4 thư mục (root + 3 subdirs).
    """
    p = Path(source_path_or_name)
    order_stem = p.stem if p.suffix else p.name
    if not order_stem or order_stem == ".":
        order_stem = "Standard_Orders"

    # Làm sạch ký tự không hợp lệ cho tên thư mục
    order_stem = re.sub(r'[\\/*?:"<>|]', '_', order_stem).strip()

    if base_output_dir is not None:
        target_root = Path(base_output_dir).resolve() / order_stem
    else:
        target_root = get_default_output_dir() / order_stem

    dir_edit_params = target_root / "1_Thong_So_Chinh_Sua"
    dir_drawings_pdf = target_root / "2_Ban_Ve_Ky_Thuat_PDF"
    dir_flexo_tif = target_root / "3_Ban_In_Flexo_TIF"

    # Tạo đầy đủ các thư mục nếu chưa tồn tại
    dir_edit_params.mkdir(parents=True, exist_ok=True)
    dir_drawings_pdf.mkdir(parents=True, exist_ok=True)
    dir_flexo_tif.mkdir(parents=True, exist_ok=True)

    return OutputDirectories(
        root=target_root,
        edit_params=dir_edit_params,
        drawings_pdf=dir_drawings_pdf,
        flexo_tif=dir_flexo_tif
    )


# ==============================================================================
# 3. QUY CHUẨN ĐẶT TÊN FILE (STANDARD NAMING CONVENTION)
# ==============================================================================

def get_standard_filename(
    order: CartonPlateOrder,
    extension: str = "",
    allowances: Optional[Dict[str, float]] = None
) -> str:
    """
    Sinh tên file quy chuẩn Ojitex - KDDI:
    {code}-{plate_no}-{face1}X{face2}X{h_draw}MM-{customer_tag}{extension}

    Ví dụ thực tế:
    2310104-A-11386C-S52-Y95-474X454X268MM-MAY SAKURAI-TAKE.pdf

    Trong đó:
    - code: Mã định danh bản in (SEQUENCE_NO, VD: 2310104)
    - plate_no: Mã khuôn in (VD: A-11386C-S52-Y95 hoặc DPS)
    - face1: Chiều rộng Mặt 1 trên bản vẽ (inner_L + face1_add = 466 + 8 = 474)
    - face2: Chiều rộng Mặt 2 trên bản vẽ (inner_W + face2_add = 446 + 8 = 454)
    - h_draw: Chiều cao thân thùng trên bản vẽ (inner_H + height_add = 252 + 16 = 268)
    - customer_tag: Tên máy in hoặc nhãn khách hàng (VD: MAY SAKURAI-TAKE hoặc MAY SAKURAI)
    """
    code = order.code_str
    plate_no = order.plate_no_str
    tag = order.customer_tag or "MAY SAKURAI-TAKE"

    # Nếu đã tính toán layout, lấy kích thước trải phẳng từ computed_layout
    if order.computed_layout is not None:
        f1 = int(round(order.computed_layout.face1_draw_mm))
        f2 = int(round(order.computed_layout.face2_draw_mm))
        hd = int(round(order.computed_layout.height_draw_mm))
    else:
        # Nếu chưa có computed_layout, tính nhanh bằng độ bù mặc định
        f1_add = 8
        f2_add = 8
        h_add = 16
        if allowances:
            f1_add = int(round(allowances.get("face1_add", 8.0)))
            f2_add = int(round(allowances.get("face2_add", 8.0)))
            h_add = int(round(allowances.get("height_add", 16.0)))

        f1 = int(order.m_length_mm + f1_add)
        f2 = int(order.m_width_mm + f2_add)
        hd = int(order.m_height_mm + h_add)

    dim_str = f"{f1}X{f2}X{hd}MM"

    base_name = f"{code}-{plate_no}-{dim_str}-{tag}"

    if extension:
        if not extension.startswith("."):
            extension = f".{extension}"
        return f"{base_name}{extension}"

    return base_name


def get_target_filepath(
    dirs: OutputDirectories,
    order: CartonPlateOrder,
    file_type: Literal["json", "pdf", "svg", "tif"]
) -> Path:
    """
    Trả về đường dẫn tuyệt đối đầy đủ của file xuất ra tương ứng trong đúng thư mục con.
    """
    ext = f".{file_type}"
    filename = get_standard_filename(order, extension=ext)

    if file_type == "json":
        return dirs.edit_params / filename
    elif file_type in ("pdf", "svg"):
        return dirs.drawings_pdf / filename
    elif file_type == "tif":
        return dirs.flexo_tif / filename
    else:
        return dirs.root / filename


# ==============================================================================
# 4. QUẢN LÝ QUY CHUẨN KỸ THUẬT (config/rules.json)
# ==============================================================================

def get_default_rules_path() -> Path:
    """Trả về đường dẫn tuyệt đối đến file config/rules.json trong dự án."""
    project_root = Path(__file__).resolve().parent.parent
    return project_root / "config" / "rules.json"


def load_rules(rules_path: Optional[Union[str, Path]] = None) -> Dict[str, Any]:
    """
    Đọc toàn bộ thông số quy chuẩn từ file config/rules.json.
    Nếu file chưa tồn tại hoặc lỗi, nạp fallback mặc định an toàn.
    """
    path = Path(rules_path).resolve() if rules_path else get_default_rules_path()

    if not path.is_file():
        raise FileNotFoundError(f"Không tìm thấy file cấu hình quy tắc tại: {path}")

    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)


def save_rules(rules_data: Dict[str, Any], rules_path: Optional[Union[str, Path]] = None) -> Path:
    """
    Ghi dữ liệu quy chuẩn vào file config/rules.json với định dạng thụt lề đẹp mắt.
    """
    path = Path(rules_path).resolve() if rules_path else get_default_rules_path()
    path.parent.mkdir(parents=True, exist_ok=True)

    with open(path, "w", encoding="utf-8") as f:
        json.dump(rules_data, f, indent=2, ensure_ascii=False)

    return path


# ==============================================================================
# 5. XUẤT / NHẬP THÔNG SỐ CHỈNH SỬA (1_Thong_So_Chinh_Sua)
# ==============================================================================

def export_order_parameters(
    order: CartonPlateOrder,
    output_dir: Union[str, Path]
) -> Path:
    """
    Xuất toàn bộ thông số của 1 bản in ra file JSON tại thư mục 1_Thong_So_Chinh_Sua.
    Người dùng có thể mở file này để:
      - Sửa tên sản phẩm (ITEM_NAME)
      - Ép vị trí M3 (đổi CASE_1 thành CASE_2 hoặc CASE_3)
      - Tinh chỉnh tỷ lệ co chữ (text_scale)
      - Sửa số lượng phân bổ size Asort
    Sau đó chạy lại script để cập nhật bản in ngay lập tức.
    """
    target_dir = Path(output_dir).resolve()
    target_dir.mkdir(parents=True, exist_ok=True)

    filename = get_standard_filename(order, extension=".json")
    json_path = target_dir / filename

    # Chuyển đổi model Pydantic sang dictionary chuẩn JSON
    order_dict = order.model_dump(by_alias=False, mode="json")

    with open(json_path, "w", encoding="utf-8") as f:
        json.dump(order_dict, f, indent=2, ensure_ascii=False)

    return json_path


def import_order_parameters(json_path: Union[str, Path]) -> CartonPlateOrder:
    """
    Nạp lại đối tượng CartonPlateOrder từ file JSON người dùng đã hiệu chỉnh tay
    trong thư mục 1_Thong_So_Chinh_Sua.
    """
    path = Path(json_path).resolve()
    if not path.is_file():
        raise FileNotFoundError(f"Không tìm thấy file thông số JSON tại: {path}")

    with open(path, "r", encoding="utf-8") as f:
        data = json.load(f)

    return CartonPlateOrder.model_validate(data)
