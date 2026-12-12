# -*- coding: utf-8 -*-
"""
================================================================================
CARTON PREPRESS & LAYOUT GENERATION AUTOMATION ENGINE (V2.0)
Hệ Thống Tự Động Hóa Chế Bản & Bản Vẽ Kỹ Thuật Thùng Carton
Quy chuẩn: Ojitex - KDDI Packaging Prepress Standard
================================================================================

Các chế độ chạy:
  1. Chế độ 1 (Mặc định - Chạy mới từ file Excel PO):
     $ python main.py [đường_dẫn_file_excel]
     -> Bật hộp thoại Windows chọn file Excel PO (nếu không truyền tham số)
     -> Tự động kiến tạo 3 thư mục: 1_Thong_So_Chinh_Sua, 2_Ban_Ve_Ky_Thuat_PDF, 3_Ban_In_Flexo_TIF
     -> Bóc tách dữ liệu -> Tính toán tọa độ -> Lưu JSON -> Xuất toàn bộ PDF + TIF

  2. Chế độ 2 (Chỉnh sửa & Vẽ lại nhanh từ file JSON):
     $ python main.py --rerender [đường_dẫn_file_json]
     $ python main.py -r [đường_dẫn_file_json]
     -> Bật hộp thoại Windows chọn file JSON vừa sửa tay (nếu không truyền tham số)
     -> Nạp thông số hiệu chỉnh (sửa chữ, đổi tên Designer, ép CASE_1/2/3, co chữ)
     -> Tái kết xuất đè lại bộ file PDF + TIF mới ngay lập tức (< 1 giây).
"""

import sys
import os
import time
import argparse
from pathlib import Path
from typing import List, Optional, Tuple, Dict, Any

# Đảm bảo in console an toàn không lỗi encoding cp1252 trên Windows
if sys.platform == "win32":
    try:
        sys.stdout.reconfigure(encoding="utf-8")
        sys.stderr.reconfigure(encoding="utf-8")
    except Exception:
        pass

from src.models import CartonPlateOrder, BoxType
from src.io_manager import (
    OutputDirectories,
    create_output_structure,
    get_standard_filename,
    ask_open_excel_files,
    ask_open_json_files,
    export_order_parameters,
    import_order_parameters,
)
from src.po_parser import parse_po_excel
from src.layout_solver import LayoutSolver, solve_and_update_orders
from src.pdf_renderer import (
    TechnicalPdfRenderer,
    FlexoTifRenderer,
    render_order_outputs,
    render_all_outputs_for_po,
)


# ==============================================================================
# HÀM HỖ TRỢ IN GIAO DIỆN CONSOLE ĐẸP MẮT
# ==============================================================================

def print_banner() -> None:
    banner = """
================================================================================
       CARTON PREPRESS & LAYOUT GENERATION AUTOMATION ENGINE V2.0
          Takeuchi Hi-Pack / Ojitex - KDDI Packaging Prepress
================================================================================
"""
    print(banner)


def print_summary_table(results: List[Tuple[Path, Path]]) -> None:
    """In bảng tóm tắt danh sách các file PDF và TIF đã kết xuất."""
    header = f"{'STT':<4} | {'FILE BẢN VẼ KỸ THUẬT PDF':<45} | {'FILE BẢN IN TIF':<40}"
    sep = "-" * len(header)
    print("\n" + sep)
    print(header)
    print(sep)
    for idx, (pdf_p, tif_p) in enumerate(results, 1):
        pdf_name = pdf_p.name if len(pdf_p.name) <= 45 else pdf_p.name[:42] + "..."
        tif_name = tif_p.name if len(tif_p.name) <= 40 else tif_p.name[:37] + "..."
        print(f"{idx:<4} | {pdf_name:<45} | {tif_name:<40}")
    print(sep + "\n")


# ==============================================================================
# CHẾ ĐỘ 1: XỬ LÝ MỚI TỪ FILE EXCEL PO
# ==============================================================================

from src.sql_parser import parse_sql_file, is_sql_file_with_orders


def process_new_excel_orders(excel_files: Optional[List[Path]] = None) -> None:
    """
    Quy trình Chế độ 1:
    1. Nhận hoặc mở hộp thoại Windows chọn file Excel PO hoặc file SQL.
    2. Bóc tách và chuẩn hóa dữ liệu.
    3. Tính toán toàn bộ hình học 2D CAD.
    4. Lưu trữ file JSON tham số.
    5. Xuất đồng thời bản vẽ kỹ thuật PDF và bản in Flexo TIF.
    """
    if not excel_files:
        print("[*] Đang mở hộp thoại Windows để chọn file Excel PO / SQL...")
        excel_files = ask_open_excel_files(multiple=True)

    if not excel_files:
        # Nếu người dùng bấm Cancel, kiểm tra xem có file mẫu trong thư mục làm việc không
        default_sample = Path(__file__).resolve().parent / "276F026F-FR-PO-003 2026.07.21 WS19.xlsx"
        if default_sample.exists():
            print(f"[!] Không có file nào được chọn. Sử dụng file đơn hàng mẫu mặc định:\n    {default_sample.name}")
            excel_files = [default_sample]
        else:
            print("[INFO] Người dùng đã hủy thao tác chọn file.")
            return

    for excel_path in excel_files:
        excel_p = Path(excel_path).resolve()
        if not excel_p.is_file():
            print(f"[ERROR] Không tìm thấy file: {excel_p}")
            continue

        start_time = time.time()
        print(f"\n>>> BẮT ĐẦU XỬ LÝ FILE: {excel_p.name}")

        try:
            results = []
            if excel_p.suffix.lower() == ".sql":
                if not is_sql_file_with_orders(excel_p):
                    print(f"[WARN] File {excel_p.name} chỉ chứa cấu trúc bảng (không có dữ liệu INSERT INTO TD_ORDER). Bỏ qua.")
                    continue
                orders = parse_sql_file(excel_p)
                dirs = create_output_structure(excel_p)
                for order in orders:
                    export_order_parameters(order, dirs.edit_params)
                    pdf_p, tif_p = render_order_outputs(order, dirs)
                    results.append((pdf_p, tif_p))
            else:
                results = render_all_outputs_for_po(excel_p)

            elapsed = time.time() - start_time

            if results:
                print(f"[HOÀN TẤT] Đã tạo thành công {len(results)} cặp file PDF & TIF trong {elapsed:.2f} giây.")
                print_summary_table(results)

                # Hiển thị đường dẫn thư mục kết quả
                out_dir = results[0][0].parent.parent
                print(f"[FOLDER OUTPUT ĐÃ LƯU TẠI]:\n    {out_dir}")
                print(f"    ├── 1_Thong_So_Chinh_Sua  ({len(results)} file JSON)")
                print(f"    ├── 2_Ban_Ve_Ky_Thuat_PDF ({len(results)} file PDF)")
                print(f"    └── 3_Ban_In_Flexo_TIF    ({len(results)} file TIF)\n")
            else:
                print(f"[WARN] Không có bản in nào được xuất cho {excel_p.name}")

        except Exception as e:
            print(f"[ERROR] Quá trình xử lý file {excel_p.name} gặp lỗi: {e}")
            import traceback
            traceback.print_exc()


# ==============================================================================
# CHẾ ĐỘ 2: CHỈNH SỬA & VẼ LẠI NHANH TỪ FILE JSON (RERENDER)
# ==============================================================================

def rerender_from_json(json_files: Optional[List[Path]] = None) -> None:
    """
    Quy trình Chế độ 2:
    1. Nhận hoặc mở hộp thoại Windows chọn file thông số JSON đã sửa tay.
    2. Nạp dữ liệu qua import_order_parameters.
    3. Tái tính toán layout (áp dụng ép vị trí M3, co chữ, đổi tên Designer, lề...).
    4. Xuất đè lại file PDF và TIF tương ứng chỉ trong tích tắc (< 1 giây).
    """
    if not json_files:
        print("[*] Đang mở hộp thoại Windows để chọn file JSON cần vẽ lại...")
        json_files = ask_open_json_files(multiple=True)

    if not json_files:
        print("[INFO] Người dùng đã hủy thao tác chọn file JSON.")
        return

    print(f"\n>>> BẮT ĐẦU CHẾ ĐỘ RERENDER TỪ {len(json_files)} FILE JSON:")

    solver = LayoutSolver()
    pdf_renderer = TechnicalPdfRenderer(page_size="A3")
    tif_renderer = FlexoTifRenderer(dpi=150)

    for json_path in json_files:
        jp = Path(json_path).resolve()
        if not jp.is_file():
            print(f"[ERROR] Không tìm thấy file JSON: {jp}")
            continue

        t0 = time.time()
        try:
            # 1. Nạp đối tượng đơn hàng từ JSON
            order = import_order_parameters(jp)

            # 2. Xác định thư mục cha Output của đơn hàng
            # Cấu trúc: <Order_Root>/1_Thong_So_Chinh_Sua/<filename>.json
            if jp.parent.name == "1_Thong_So_Chinh_Sua":
                order_root = jp.parent.parent
            else:
                order_root = jp.parent

            dirs = OutputDirectories(
                root=order_root,
                edit_params=order_root / "1_Thong_So_Chinh_Sua",
                drawings_pdf=order_root / "2_Ban_Ve_Ky_Thuat_PDF",
                flexo_tif=order_root / "3_Ban_In_Flexo_TIF"
            )
            dirs.drawings_pdf.mkdir(parents=True, exist_ok=True)
            dirs.flexo_tif.mkdir(parents=True, exist_ok=True)

            # 3. Tính toán lại layout với các thông số người dùng vừa sửa
            plan = solver.solve_layout(order)

            # 4. Xuất đè lại PDF và TIF
            pdf_filename = get_standard_filename(order, ".pdf")
            tif_filename = get_standard_filename(order, ".tif")

            pdf_path = dirs.drawings_pdf / pdf_filename
            tif_path = dirs.flexo_tif / tif_filename

            pdf_renderer.render(order, pdf_path)
            tif_renderer.render(order, tif_path)

            elapsed = time.time() - t0
            print(f"[RERENDER XONG] ({elapsed:.2f}s) Mã: {order.code_str}")
            print(f"  -> PDF: {pdf_path.name}")
            print(f"  -> TIF: {tif_path.name}")

        except Exception as e:
            print(f"[ERROR] Không thể rerender file {jp.name}: {e}")
            import traceback
            traceback.print_exc()

    print("[SUCCESS] Đã hoàn thành quá trình Rerender.\n")


# ==============================================================================
# HÀM MAIN VÀ XỬ LÝ ĐỐI SỐ DÒNG LỆNH (CLI ENTRYPOINT)
# ==============================================================================

from src.gui_app import launch_gui


def main() -> None:
    """Điểm khởi chạy chính của chương trình: Mặc định bật GUI Windows 11 hiện đại."""
    parser = argparse.ArgumentParser(
        description="Carton Prepress & Layout Generation Automation Engine V2.5 (Windows 11 Edition)",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Ví dụ sử dụng:
  1. Giao diện Đồ Họa Windows 11 (Mặc định):
     python main.py
     python main.py --gui

  2. Chế độ CLI Dòng Lệnh:
     python main.py "276F026F-FR-PO-003 2026.07.21 WS19.xlsx"
     python main.py sample_files/sample_dataset_orders.sql
     python main.py -r "output/.../1_Thong_So_Chinh_Sua/...json"
        """
    )

    parser.add_argument(
        "inputs",
        nargs="*",
        help="Đường dẫn đến 1 hoặc nhiều file Excel PO, file SQL hoặc file JSON"
    )

    parser.add_argument(
        "-g", "--gui",
        action="store_true",
        help="Khởi chạy giao diện đồ họa hiện đại chuẩn Windows 11 (Mặc định khi không truyền file)"
    )

    parser.add_argument(
        "-r", "--rerender",
        action="store_true",
        help="Kích hoạt Chế độ 2: Đọc file thông số JSON vừa sửa và lập tức vẽ lại file PDF + TIF"
    )

    parser.add_argument(
        "-c", "--cli",
        action="store_true",
        help="Bắt buộc chạy chế độ dòng lệnh Console thay vì mở giao diện GUI"
    )

    args = parser.parse_args()

    # Nếu người dùng truyền file hoặc yêu cầu CLI rõ ràng: chạy CLI
    if args.inputs or args.rerender or args.cli:
        print_banner()
        input_paths = [Path(p).resolve() for p in args.inputs if p] if args.inputs else None

        if args.rerender:
            rerender_from_json(input_paths)
        else:
            process_new_excel_orders(input_paths)
    else:
        # Mặc định: Khởi chạy Giao diện Đồ họa Windows 11 Hiện đại
        launch_gui()


if __name__ == "__main__":
    main()
