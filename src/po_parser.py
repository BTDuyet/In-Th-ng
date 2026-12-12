"""Carton Prepress Automation Engine
Adaptive Multi-Structure PO Parser (src/po_parser.py)

Bộ bóc tách và chuẩn hóa dữ liệu Excel đơn hàng (PO) thích nghi đa cấu trúc:
1. Dynamic Anchor Search:
   - Quét ma trận 2D tìm từ khóa điểm neo ('CARTON ORDER', 'THÔNG TIN PO', 'MADE IN VIETNAM', 'INTEM CODER').
   - Tuyệt đối không fix cứng chỉ số dòng/cột để thích ứng khi bảng bị dịch chuyển 1-5 dòng.
2. Phân biệt 4 vùng (4 Zones) và 2 loại Sheet:
   - Sheet Tổng hợp / Solid (Sheet đầu tiên, VD: S003):
     + Zone 1: Bảng danh sách bản in Solid (Code 2310104..2310108, Plate, Pcs, GW, NW, Dim cm/mm, Qty, M3).
     + Zone 3: Bảng tổng hợp toàn bộ các Lot (cả Solid và Asort F048, F049, X323...).
     + Zone 4: Bảng Master Packing Spec (PBSolid24, PKSolid20, HDSolid30...).
   - Sheet hàng ASORT (F048, F049, X323...):
     + Zone 1: Dòng dữ liệu chính. Lấy Printing Plate tại dòng ngay dưới Code (cột C) hoặc mặc định 'DPS'.
     + Zone 2: Bảng phân rã size và số lượng (dưới dòng 'MADE IN VIETNAM', cột M: size, cột N: pcs) -> asort_matrix.
3. Smart Fallback & Cross-Lookup:
   - Tự động tra cứu chéo sang Zone 3 hoặc Zone 4 khi Zone 1 bị khuyết Gross Weight, Net Weight hoặc Dimensions.
4. Xuất kết quả:
   - Xuất từng bản in và file tổng hợp ra thư mục '1_Thong_So_Chinh_Sua' dưới dạng JSON (indent=2, ensure_ascii=False).
"""

from __future__ import annotations

import json
import re
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple, Union

import openpyxl
from openpyxl.worksheet.worksheet import Worksheet

from src.io_manager import create_output_structure, export_order_parameters, load_rules
from src.models import BoxType, CartonPlateOrder


# ==============================================================================
# 1. HÀM CHUẨN HÓA VÀ KHỚP VAI TRÒ CỘT CHÍNH XÁC (EXACT & PRIORITY MATCHER)
# ==============================================================================

def normalize_header(text: Any) -> str:
    """Loại bỏ khoảng trắng thừa, ký tự xuống dòng và chuyển về chữ thường."""
    if text is None:
        return ""
    s = str(text).strip().lower()
    s = re.sub(r"[\r\n\t]+", " ", s)
    s = re.sub(r"\s+", " ", s)
    return s


def match_column_role(header_text: Any) -> Optional[str]:
    """
    Khớp vai trò cột với độ ưu tiên chính xác cao.
    Ngăn chặn việc 'old code', 'item code' hay 'picking unit' bị nhận diện nhầm thành 'code'.
    """
    s = normalize_header(header_text)
    if not s:
        return None

    # 1. Cột mã định danh bản in (Code)
    if s == "code" or s == "mã code" or s == "mã bản in":
        return "code"

    # 2. Cột mã khuôn in (Printing Plate)
    if s in ["printing plate", "plate", "khuôn in", "bản in", "plate no", "printing plate no"]:
        return "plate_no"

    # 3. Kích thước mm lọt lòng
    if "measurement" in s and ("mm" in s or "in" in s or "length" in s):
        return "measurement_mm"
    if s in ["(measurement）mm(in） length×width×height", "(measurement)mm(in) lengthxwidthxheight"]:
        return "measurement_mm"

    # 4. Kích thước phủ bì cm
    if s in ["measurement", "kích thước phủ bì", "outer dimension", "dim cm"]:
        return "measurement_cm"

    # 5. Trọng lượng cả bì (Gross Weight)
    if s in ["gross weight", "gross w", "gw", "g.w", "trọng lượng cả bì", "trọng lượng bì"]:
        return "gross_w"

    # 6. Trọng lượng tịnh (Net Weight)
    if s in ["net weight", "net w", "nw", "n.w", "trọng lượng tịnh"]:
        return "net_w"

    # 7. Số lượng chiếc / thùng (Pcs)
    if s in ["pcs", "pcs per carton", "pcs/carton", "số lượng/thùng", "số chiếc", "pcs per ctn", "pcs/ctn"]:
        return "pcs"

    # 8. Số lượng thùng (Quantity)
    if s in ["quantity", "qty", "sum of qty caton", "sum of qty", "số lượng thùng", "total carton", "qty1"]:
        return "quantity"

    # 9. Thể tích M3
    if s in ["m3", "cbm", "thể tích", "volume"]:
        return "m3"

    # 10. Số hợp đồng PO
    if s in ["po.no", "po no", "po no.", "po number", "số po", "hợp đồng"]:
        return "po_no"

    # 11. Mã hàng (Item Code)
    if s in ["item code", "item no", "mã hàng", "mã sản phẩm"]:
        return "item_code"

    # 12. Tên thương mại sản phẩm (Item Name)
    if s in ["item name", "itemname", "tên hàng", "tên sản phẩm", "description"]:
        return "item_name"

    # 13. Mã mẫu (Sample Code)
    if s in ["sample code", "sample", "mã mẫu", "lot", "lot no"]:
        return "sample_code"

    # 14. Quốc gia / Cảng đích (Country)
    if s in ["country", "cảng", "quốc gia", "cang", "destination", "port"]:
        return "country"

    # 15. Tên khách hàng (Customer Name)
    if s in ["customer name", "customer", "khách hàng", "buyer", "consignee"]:
        return "customer_name"

    # 16. Phân loại size (Size)
    if s in ["size", "quy cách", "cỡ", "mã size"]:
        return "size_tag"

    # 17. Các cột phụ khác
    if s in ["picking unit"]:
        return "picking_unit"
    if s in ["old code"]:
        return "old_code"
    if s in ["order no", "order no."]:
        return "order_no"
    if s in ["intem", "intem coder"]:
        return "intem_coder"

    return None


def parse_measurement_cm(val: Any) -> Tuple[Optional[float], Optional[float], Optional[float]]:
    """Tách 3 số chiều dài, rộng, cao (cm) từ chuỗi như '48X46X28' hoặc '46 CM X 23 CM X 28 CM'."""
    if not val:
        return None, None, None
    s = str(val).upper().replace("CM", "").strip()
    parts = re.findall(r"[\d\.]+", s)
    if len(parts) >= 3:
        try:
            return float(parts[0]), float(parts[1]), float(parts[2])
        except ValueError:
            pass
    return None, None, None


def parse_m3_string(val: Any) -> Tuple[Optional[str], str, Optional[str]]:
    """Tách cụm thể tích M3 như '0.062 M3 (C)' -> ('0.062', 'M3', '(C)')."""
    if not val:
        return None, "M3", None
    s = str(val).strip()
    match = re.search(r"([\d\.]+)\s*(M3|CBM)?\s*(\([A-Za-z0-9]+\))?", s, re.IGNORECASE)
    if match:
        vol = match.group(1)
        unit = match.group(2) or "M3"
        category = match.group(3) or None
        return vol, unit, category
    parts = re.findall(r"[\d\.]+", s)
    if parts:
        return parts[0], "M3", None
    return None, "M3", None


# ==============================================================================
# 2. BỘ ĐỊNH VỊ ĐIỂM NEO ĐỘNG (DYNAMIC ANCHOR SCANNER)
# ==============================================================================

def find_anchor(
    ws: Worksheet,
    keywords: List[str],
    max_row: int = 100,
    max_col: int = 40
) -> Optional[Tuple[int, int]]:
    """
    Quét tìm vị trí ô (row, col) đầu tiên chứa bất kỳ từ khóa nào trong danh sách.
    Không fix cứng vị trí giúp hệ thống không bị ảnh hưởng khi bảng xê dịch vài dòng.
    """
    norm_keywords = [k.upper() for k in keywords]
    for r in range(1, min(ws.max_row + 1, max_row + 1)):
        for c in range(1, min(ws.max_column + 1, max_col + 1)):
            cell_val = str(ws.cell(r, c).value or "").strip().upper()
            if cell_val:
                for kw in norm_keywords:
                    if kw in cell_val:
                        return (r, c)
    return None


# ==============================================================================
# 3. BÓC TÁCH ZONE 3 & ZONE 4 (MASTER SPEC & LOT SUMMARY)
# ==============================================================================

class MasterLookupTable:
    """Lưu trữ dữ liệu Zone 3 (Lot Summary) và Zone 4 (Master Packing Spec)."""
    def __init__(self) -> None:
        self.zone3_by_sheet: Dict[str, Dict[str, Any]] = {}
        self.zone3_by_item: Dict[str, Dict[str, Any]] = {}
        self.zone4_by_spec: Dict[str, Dict[str, Any]] = {}

    def add_zone3_record(self, key_sheet: str, key_item: str, record: Dict[str, Any]) -> None:
        if key_sheet:
            self.zone3_by_sheet[key_sheet.upper().strip()] = record
        if key_item:
            self.zone3_by_item[key_item.upper().strip()] = record

    def add_zone4_record(self, spec_code: str, record: Dict[str, Any]) -> None:
        if spec_code:
            self.zone4_by_spec[spec_code.upper().strip()] = record

    def lookup_lot(self, sheet_name: str, item_str: str) -> Optional[Dict[str, Any]]:
        """Tra cứu bảng Zone 3 theo tên sheet hoặc mã Item/Lot."""
        s_key = sheet_name.upper().strip()
        if s_key in self.zone3_by_sheet:
            return self.zone3_by_sheet[s_key]
        i_key = item_str.upper().strip()
        if i_key in self.zone3_by_item:
            return self.zone3_by_item[i_key]
        return None

    def lookup_spec(self, spec_code: str) -> Optional[Dict[str, Any]]:
        """Tra cứu bảng Zone 4 theo mã quy cách đóng gói (Master Spec)."""
        if not spec_code:
            return None
        return self.zone4_by_spec.get(spec_code.upper().strip())


def parse_master_zones(wb: openpyxl.Workbook) -> MasterLookupTable:
    """
    Quét toàn bộ các sheet (đặc biệt là sheet 'CT' hoặc các sheet có 'THÔNG TIN PO')
    để nạp bảng tra cứu phụ Zone 3 và Zone 4.
    """
    lookup = MasterLookupTable()

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]

        # 1. Tìm điểm neo Zone 3: "THÔNG TIN PO"
        anchor_z3 = find_anchor(ws, ["THÔNG TIN PO"], max_row=90, max_col=15)
        if anchor_z3:
            z3_r, _ = anchor_z3
            header_row = None
            col_map: Dict[str, int] = {}

            for r_scan in range(z3_r, min(z3_r + 15, ws.max_row + 1)):
                temp_map: Dict[str, int] = {}
                for c in range(1, min(ws.max_column + 1, 35)):
                    val = str(ws.cell(r_scan, c).value or "").strip()
                    role = match_column_role(val)
                    if role and role not in temp_map:
                        temp_map[role] = c
                    if "SHEET" in val.upper():
                        temp_map["sheet_col"] = c
                if len(temp_map) >= 3:
                    header_row = r_scan
                    col_map = temp_map
                    break

            if header_row:
                for r in range(header_row + 1, ws.max_row + 1):
                    item_val = str(ws.cell(r, col_map.get("code", 3)).value or "").strip()
                    sheet_val = str(ws.cell(r, col_map.get("sheet_col", 7)).value or "").strip()
                    if not item_val and not sheet_val:
                        if not any(ws.cell(r + 1, c).value for c in [3, 4, 7]):
                            break
                        continue

                    l_mm = ws.cell(r, 13).value
                    w_mm = ws.cell(r, 14).value
                    h_mm = ws.cell(r, 15).value

                    gw = ws.cell(r, col_map.get("gross_w", 11)).value
                    nw = ws.cell(r, col_map.get("net_w", 12)).value
                    pcs = ws.cell(r, col_map.get("pcs", 10)).value
                    qty = ws.cell(r, col_map.get("quantity", 16)).value
                    po = ws.cell(r, col_map.get("po_no", 4)).value
                    item_code = ws.cell(r, col_map.get("item_code", 5)).value
                    item_name = ws.cell(r, col_map.get("item_name", 6)).value
                    cang = ws.cell(r, col_map.get("country", 24)).value

                    rec = {
                        "sheet": sheet_val,
                        "item": item_val,
                        "gross_w": float(gw) if gw is not None and str(gw).replace(".", "").isdigit() else None,
                        "net_w": float(nw) if nw is not None and str(nw).replace(".", "").isdigit() else None,
                        "length_mm": int(round(float(l_mm))) if l_mm and str(l_mm).isdigit() else None,
                        "width_mm": int(round(float(w_mm))) if w_mm and str(w_mm).isdigit() else None,
                        "height_mm": int(round(float(h_mm))) if h_mm and str(h_mm).isdigit() else None,
                        "pcs": int(round(float(pcs))) if pcs and str(pcs).isdigit() else None,
                        "quantity": int(round(float(qty))) if qty and str(qty).isdigit() else None,
                        "po_no": str(po).strip() if po else None,
                        "item_code": str(item_code).strip() if item_code else None,
                        "item_name": str(item_name).strip() if item_name else None,
                        "country": str(cang).strip() if cang else None
                    }
                    lookup.add_zone3_record(sheet_val, item_val, rec)

        # 2. Tìm điểm neo Zone 4: "INTEM CODER" hoặc "PK/HD" từ cột AB (28) trở đi
        anchor_z4 = find_anchor(ws, ["INTEM CODER", "PK/HD"], max_row=30, max_col=40)
        if anchor_z4:
            z4_r, z4_c = anchor_z4
            for r in range(z4_r + 1, min(ws.max_row + 1, 150)):
                spec_code = str(ws.cell(r, z4_c).value or "").strip()
                pk_hd = str(ws.cell(r, z4_c + 1).value or "").strip()
                if not spec_code and not pk_hd:
                    continue

                pcs_val = ws.cell(r, z4_c + 7).value
                gw_val = ws.cell(r, z4_c + 9).value
                nw_val = ws.cell(r, z4_c + 10).value
                meas_val = ws.cell(r, z4_c + 11).value

                spec_rec = {
                    "spec_code": spec_code,
                    "pk_hd": pk_hd,
                    "pcs": int(round(float(pcs_val))) if pcs_val and str(pcs_val).isdigit() else None,
                    "gross_w": float(gw_val) if gw_val and str(gw_val).replace(".", "").isdigit() else None,
                    "net_w": float(nw_val) if nw_val and str(nw_val).replace(".", "").isdigit() else None,
                    "measurement_cm": str(meas_val).strip() if meas_val else None
                }
                lookup.add_zone4_record(spec_code, spec_rec)
                if pk_hd:
                    lookup.add_zone4_record(pk_hd, spec_rec)

    return lookup


# ==============================================================================
# 4. BÓC TÁCH ZONE 2 (MA TRẬN SIZE HÀNG ASORT)
# ==============================================================================

def parse_zone2_asort_matrix(ws: Worksheet) -> Tuple[List[Dict[str, Any]], Optional[str]]:
    """
    Quét tìm điểm neo 'MADE IN VIETNAM' trong sheet hàng Asort,
    sau đó bóc tách bảng phân rã size và số lượng ở cột M và N.

    Returns:
        Tuple[List[Dict[str, Any]], Optional[str]]:
          - Danh sách các ô {col, row, size, qty, data}
          - Mã màu (Color Code) nếu phát hiện (VD: '19', '09', '01')
    """
    matrix: List[Dict[str, Any]] = []
    color_code: Optional[str] = None

    anchor = find_anchor(ws, ["MADE IN VIETNAM"], max_row=80, max_col=10)
    if not anchor:
        return matrix, color_code

    made_in_r, _ = anchor
    size_col = 13  # Cột M
    qty_col = 14   # Cột N

    val_header_qty = ws.cell(made_in_r, qty_col).value
    if val_header_qty is not None:
        c_str = str(val_header_qty).strip()
        if c_str and c_str.isdigit():
            color_code = c_str

    known_sizes = {
        "XXS", "XS", "S", "M", "L", "XL", "XXL", "2XL", "3XL", "4XL",
        "28", "29", "30", "31", "32", "33", "34", "35", "36", "FREE"
    }

    entry_idx = 1
    for r in range(made_in_r + 1, min(ws.max_row + 1, made_in_r + 15)):
        s_val = ws.cell(r, size_col).value
        q_val = ws.cell(r, qty_col).value

        if s_val is None and q_val is None:
            continue

        s_str = str(s_val or "").strip().upper()
        if s_str in known_sizes or any(s in s_str for s in ["XS", "S", "M", "L", "XL"]):
            qty_num = None
            if q_val is not None:
                try:
                    qty_num = int(round(float(q_val)))
                except (ValueError, TypeError):
                    pass

            matrix.append({
                "col": 1,
                "row": entry_idx,
                "size": s_str,
                "qty": qty_num,
                "color": color_code,
                "data": f"{s_str}: {qty_num}" if qty_num is not None else s_str
            })
            entry_idx += 1

    return matrix, color_code


# ==============================================================================
# 5. BÓC TÁCH BẢNG ZONE 1 TRONG SHEET SOLID & SHEET ASORT
# ==============================================================================

def parse_solid_sheet(
    ws: Worksheet,
    file_name: str,
    master_lookup: MasterLookupTable,
    rules: Dict[str, Any]
) -> List[CartonPlateOrder]:
    """
    Bóc tách toàn bộ danh sách các bản in Solid tại Zone 1 của Sheet đầu tiên.
    Sử dụng exact header mapping và forward-fill dữ liệu.
    """
    orders: List[CartonPlateOrder] = []

    anchor = find_anchor(ws, ["CARTON ORDER"], max_row=10, max_col=15)
    if not anchor:
        return orders

    carton_order_r, _ = anchor

    # Dò Header Zone 1 (thường ở row 2)
    header_row = carton_order_r + 1
    col_map: Dict[str, int] = {}

    for r_check in range(carton_order_r + 1, carton_order_r + 4):
        temp_map: Dict[str, int] = {}
        for c in range(1, min(ws.max_column + 1, 35)):
            val = ws.cell(r_check, c).value
            role = match_column_role(val)
            if role and role not in temp_map:
                temp_map[role] = c
        if "code" in temp_map or "plate_no" in temp_map:
            header_row = r_check
            col_map = temp_map
            break

    # Cột Code mặc định là cột C (3), Printing Plate là cột G (7)
    code_col = col_map.get("code", 3)
    plate_col = col_map.get("plate_no", 7)
    size_col = col_map.get("size_tag", 4)
    pcs_col = col_map.get("pcs", 6)
    gw_col = col_map.get("gross_w", 8)
    nw_col = col_map.get("net_w", 9)
    meas_col = col_map.get("measurement_cm", 10)
    qty_col = col_map.get("quantity", 16)
    m3_col = col_map.get("m3", 22)
    sample_col = col_map.get("sample_code", 24)
    country_col = col_map.get("country", 25)
    cust_col = col_map.get("customer_name", 26)
    po_col = col_map.get("po_no", 28)
    item_code_col = col_map.get("item_code", 29)
    item_name_col = col_map.get("item_name", 31)

    # 3 cột kích thước mm: Length (K=11), Width (M=13), Height (O=15)
    l_mm_col = 11
    w_mm_col = 13
    h_mm_col = 15

    last_pcs = 24
    last_po_no: Optional[str] = None
    last_item_code: Optional[str] = None
    last_item_name: Optional[str] = None
    last_country: Optional[str] = None
    last_sample_code: Optional[str] = None

    for r in range(header_row + 1, ws.max_row + 1):
        code_val = ws.cell(r, code_col).value
        if code_val is None or not str(code_val).strip():
            # Kiểm tra xem còn dòng nào bên dưới không
            if not any(ws.cell(r, c).value for c in range(3, 10)):
                break
            continue

        code_str = str(code_val).strip()
        # Bỏ qua nếu dòng này là mã quy cách bao bì mặc định (PBSOLID...) hoặc dòng công thức rỗng
        if code_str.upper().startswith(("PBSOLID", "PBASORT", "PKSOLID", "PKASORT", "HDSOLID", "HDASORT")):
            continue

        plate_val = ws.cell(r, plate_col).value
        size_val = ws.cell(r, size_col).value
        qty_check = ws.cell(r, qty_col).value

        # Dòng dữ liệu hợp lệ phải có ít nhất Plate hoặc Size
        if not plate_val and not size_val and not qty_check:
            continue

        # Bỏ qua nếu dòng này không chứa số
        if not re.search(r"\d+", code_str):
            continue

        try:
            seq_no = int(re.search(r"\d+", code_str).group())
        except Exception:
            continue

        plate_str = str(plate_val).strip() if plate_val else "DPS"

        size_val = ws.cell(r, size_col).value
        size_str = str(size_val).strip() if size_val else ""

        # Tra cứu Zone 3 trước để lấy chuẩn Pcs và Kích thước
        zone3_lot = master_lookup.lookup_lot(ws.title, size_str)

        # Đọc Pcs (nếu trống hoặc sai, lấy từ Zone 3 hoặc forward-fill)
        pcs_val = ws.cell(r, pcs_col).value
        if zone3_lot and zone3_lot.get("pcs"):
            curr_pcs = zone3_lot.get("pcs")
            last_pcs = curr_pcs
        elif pcs_val is not None and str(pcs_val).strip().isdigit() and int(str(pcs_val).strip()) > 5:
            curr_pcs = int(str(pcs_val).strip())
            last_pcs = curr_pcs
        else:
            curr_pcs = last_pcs

        gw_val = ws.cell(r, gw_col).value
        nw_val = ws.cell(r, nw_col).value
        meas_val = ws.cell(r, meas_col).value

        l_mm_val = ws.cell(r, l_mm_col).value
        w_mm_val = ws.cell(r, w_mm_col).value
        h_mm_val = ws.cell(r, h_mm_col).value

        po_val = ws.cell(r, po_col).value
        if po_val: last_po_no = str(po_val).strip()

        item_code_val = ws.cell(r, item_code_col).value
        if item_code_val: last_item_code = str(item_code_val).strip()

        item_name_val = ws.cell(r, item_name_col).value
        if item_name_val: last_item_name = str(item_name_val).strip()

        country_val = ws.cell(r, country_col).value
        if country_val: last_country = str(country_val).strip()

        sample_val = ws.cell(r, sample_col).value
        if sample_val: last_sample_code = str(sample_val).strip()

        cust_val = ws.cell(r, cust_col).value
        customer_name = str(cust_val).strip() if cust_val else None

        m3_raw = ws.cell(r, m3_col).value
        m3_01, m3_02, m3_03 = parse_m3_string(m3_raw)

        # Smart Fallback & Tra cứu chéo
        l_cm, w_cm, h_cm = parse_measurement_cm(meas_val)
        l_mm = int(round(float(l_mm_val))) if l_mm_val and str(l_mm_val).isdigit() else None
        w_mm = int(round(float(w_mm_val))) if w_mm_val and str(w_mm_val).isdigit() else None
        h_mm = int(round(float(h_mm_val))) if h_mm_val and str(h_mm_val).isdigit() else None

        gross_w = float(gw_val) if gw_val and str(gw_val).replace(".", "").isdigit() else None
        net_w = float(nw_val) if nw_val and str(nw_val).replace(".", "").isdigit() else None

        if zone3_lot:
            if gross_w is None: gross_w = zone3_lot.get("gross_w")
            if net_w is None: net_w = zone3_lot.get("net_w")
            if l_mm is None: l_mm = zone3_lot.get("length_mm")
            if w_mm is None: w_mm = zone3_lot.get("width_mm")
            if h_mm is None: h_mm = zone3_lot.get("height_mm")
            if not last_po_no: last_po_no = zone3_lot.get("po_no")
            if not last_item_code: last_item_code = zone3_lot.get("item_code")
            if not last_item_name: last_item_name = zone3_lot.get("item_name")
            if not last_country: last_country = zone3_lot.get("country")

        # Fallback tính mm từ cm
        if l_mm is None and l_cm is not None:
            l_mm = int(l_cm * 10 - 14)
        if w_mm is None and w_cm is not None:
            w_mm = int(w_cm * 10 - 14)
        if h_mm is None and h_cm is not None:
            h_mm = int(h_cm * 10 - 28)

        l_mm = l_mm or 466
        w_mm = w_mm or 446
        h_mm = h_mm or 252

        order = CartonPlateOrder(
            SEQUENCE_NO=seq_no,
            FILE_NM=file_name,
            SHEET_NM=ws.title,
            PROC_FLG=0,
            BOX_TYPE=BoxType.SOLID.value,
            H_CUSTOMER=None,
            H_CONTROL_NO=plate_str,
            CUSTOMER_NAME=customer_name,
            PO_NO=last_po_no,
            GROSS_W=gross_w,
            NET_W=net_w,
            M_LENGTH_CM=l_cm,
            M_WIDTH_CM=w_cm,
            M_HEIGHT_CM=h_cm,
            M_LENGTH_MM=l_mm,
            M_WIDTH_MM=w_mm,
            M_HEIGHT_MM=h_mm,
            MADE_IN="MADE IN VIETNAM",
            CUSTOMER_COUNTORY=last_country,
            ITEM_CODE_01=last_item_code,
            ITEM_CODE_02=size_str,
            ITEM_PCS=curr_pcs,
            CONST_TEXT="PCS",
            ITEM_NAME=last_item_name,
            M3_DATA_01=m3_01,
            M3_DATA_02=m3_02,
            M3_DATA_03=m3_03,
            SAMPLE_CODE=last_sample_code,
            quantity=int(round(float(qty_check))) if qty_check and str(qty_check).strip().replace(".", "").isdigit() else (zone3_lot.get("quantity") if zone3_lot else None),
            lot_code=size_str or (last_sample_code or None),
            asort_matrix=[],
            customer_tag=rules.get("defaults", {}).get("customer_tag", "MAY SAKURAI-TAKE")
        )

        order.apply_rules_and_compute(rules)
        orders.append(order)

    return orders


def parse_asort_sheet(
    ws: Worksheet,
    file_name: str,
    master_lookup: MasterLookupTable,
    rules: Dict[str, Any],
    fallback_seq_base: int = 2310100
) -> Optional[CartonPlateOrder]:
    """
    Bóc tách bản in hàng ASORT trong sheet con riêng biệt (F048, F049, X323...).
    Quy định chuẩn:
      - Mã bản in Printing Plate nằm ở DÒNG NGAY BÊN DƯỚI ô Code (cột C, dòng 4).
      - Bóc tách bảng phân rã size tại Zone 2 đưa vào asort_matrix.
      - Bù dữ liệu khuyết từ Zone 3 theo tên sheet.
    """
    anchor = find_anchor(ws, ["CARTON ORDER"], max_row=10, max_col=15)
    if not anchor:
        return None

    carton_order_r, _ = anchor
    header_r = carton_order_r + 1
    data_r = header_r + 1

    # Cột cố định theo cấu trúc sheet con:
    # Col 3 (C): Code
    # Col 3 Row 4 (C4): Printing Plate
    # Col 5 (E): Lot Name (07276F026F-003-F048)
    # Col 6 (F): Pcs (12)
    # Col 7 (G): Gross Weight
    # Col 8 (H): Net Weight
    # Col 9 (I): Measurement cm
    # Col 10 (J): Length mm
    # Col 12 (L): Width mm
    # Col 14 (N): Height mm
    # Col 15 (O): Quantity
    # Col 19 (S): M3
    # Col 23 (W): Sample Code
    # Col 24 (X): Country
    # Col 27 (AA): PO.NO
    # Col 28 (AB): Item Code
    # Col 30 (AD): Item Name

    code_val = ws.cell(data_r, 3).value
    plate_val = ws.cell(data_r + 1, 3).value  # Dòng ngay dưới Code
    lot_code = ws.cell(data_r, 5).value

    # Nếu ô Code ở Sheet con bị trống (như F048), lấy từ bảng Zone 3 ở Sheet đầu hoặc ghép mã
    seq_no: Optional[int] = None
    if code_val is not None and re.search(r"\d+", str(code_val)):
        seq_no = int(re.search(r"\d+", str(code_val)).group())
    else:
        # Tra cứu Zone 3 theo tên sheet (VD: F048)
        zone3_info = master_lookup.lookup_lot(ws.title, ws.title)
        if zone3_info and zone3_info.get("item") and re.search(r"\d+", str(zone3_info.get("item"))):
            try:
                seq_no = int(re.search(r"\d+", str(zone3_info.get("item"))).group())
            except Exception:
                pass

        if seq_no is None:
            # Ghép mã từ số thứ tự sheet (VD: F048 -> 2310048)
            num_match = re.search(r"\d+", ws.title)
            if num_match:
                seq_no = 2310000 + int(num_match.group())
            else:
                seq_no = fallback_seq_base

    # Mã bản in: Lấy từ dòng dưới Code, nếu trống thì mặc định 'DPS'
    plate_str = "DPS"
    if plate_val and str(plate_val).strip():
        plate_str = str(plate_val).strip()

    # Bóc tách ma trận Asort tại Zone 2
    asort_matrix, _ = parse_zone2_asort_matrix(ws)

    pcs_val = ws.cell(data_r, 6).value
    gw_val = ws.cell(data_r, 7).value
    nw_val = ws.cell(data_r, 8).value
    meas_val = ws.cell(data_r, 9).value

    l_mm_val = ws.cell(data_r, 10).value
    w_mm_val = ws.cell(data_r, 12).value
    h_mm_val = ws.cell(data_r, 14).value
    qty_val = ws.cell(data_r, 15).value

    m3_raw = ws.cell(data_r, 19).value
    sample_val = ws.cell(data_r, 23).value
    country_val = ws.cell(data_r, 24).value
    po_val = ws.cell(data_r, 27).value
    item_code_val = ws.cell(data_r, 28).value
    item_name_val = ws.cell(data_r, 30).value

    m3_01, m3_02, m3_03 = parse_m3_string(m3_raw)

    l_cm, w_cm, h_cm = parse_measurement_cm(meas_val)
    l_mm = int(round(float(l_mm_val))) if l_mm_val and str(l_mm_val).isdigit() else None
    w_mm = int(round(float(w_mm_val))) if w_mm_val and str(w_mm_val).isdigit() else None
    h_mm = int(round(float(h_mm_val))) if h_mm_val and str(h_mm_val).isdigit() else None

    gross_w = float(gw_val) if gw_val and str(gw_val).replace(".", "").isdigit() else None
    net_w = float(nw_val) if nw_val and str(nw_val).replace(".", "").isdigit() else None
    curr_pcs = int(round(float(pcs_val))) if pcs_val and str(pcs_val).isdigit() else None

    # Smart Fallback tra cứu Zone 3 theo tên sheet
    zone3_data = master_lookup.lookup_lot(ws.title, ws.title)
    if zone3_data:
        if gross_w is None: gross_w = zone3_data.get("gross_w")
        if net_w is None: net_w = zone3_data.get("net_w")
        if l_mm is None: l_mm = zone3_data.get("length_mm")
        if w_mm is None: w_mm = zone3_data.get("width_mm")
        if h_mm is None: h_mm = zone3_data.get("height_mm")
        if curr_pcs is None: curr_pcs = zone3_data.get("pcs")
        if not po_val: po_val = zone3_data.get("po_no")
        if not item_code_val: item_code_val = zone3_data.get("item_code")
        if not item_name_val: item_name_val = zone3_data.get("item_name")
        if not country_val: country_val = zone3_data.get("country")

    l_mm = l_mm or 446
    w_mm = w_mm or 216
    h_mm = h_mm or 252

    if curr_pcs is None and asort_matrix:
        total_matrix_pcs = sum(int(item.get("qty", 0) or 0) for item in asort_matrix)
        if total_matrix_pcs > 0:
            curr_pcs = total_matrix_pcs

    sample_str = str(sample_val).strip() if sample_val else f"FR {ws.title}"
    if lot_code and str(lot_code).strip():
        sample_str = str(lot_code).strip()

    order = CartonPlateOrder(
        SEQUENCE_NO=seq_no,
        FILE_NM=file_name,
        SHEET_NM=ws.title,
        PROC_FLG=0,
        BOX_TYPE=BoxType.ASORT.value,
        H_CUSTOMER=None,
        H_CONTROL_NO=plate_str,
        CUSTOMER_NAME=None,
        PO_NO=str(po_val).strip() if po_val else None,
        GROSS_W=gross_w,
        NET_W=net_w,
        M_LENGTH_CM=l_cm,
        M_WIDTH_CM=w_cm,
        M_HEIGHT_CM=h_cm,
        M_LENGTH_MM=l_mm,
        M_WIDTH_MM=w_mm,
        M_HEIGHT_MM=h_mm,
        MADE_IN="MADE IN VIETNAM",
        CUSTOMER_COUNTORY=str(country_val).strip() if country_val else None,
        ITEM_CODE_01=str(item_code_val).strip() if item_code_val else None,
        ITEM_CODE_02=ws.title,
        ITEM_PCS=curr_pcs or 12,
        CONST_TEXT="PCS",
        ITEM_NAME=str(item_name_val).strip() if item_name_val else None,
        M3_DATA_01=m3_01,
        M3_DATA_02=m3_02,
        M3_DATA_03=m3_03,
        SAMPLE_CODE=sample_str,
        quantity=zone3_data.get("quantity") if zone3_data else None,
        lot_code=ws.title or sample_str,
        asort_matrix=asort_matrix,
        customer_tag=rules.get("defaults", {}).get("customer_tag", "MAY SAKURAI-TAKE")
    )

    order.apply_rules_and_compute(rules)
    return order


# ==============================================================================
# 6. PIPELINE CHÍNH: PARSE & EXPORT JSON
# ==============================================================================

def parse_po_excel(
    excel_path: Union[str, Path],
    rules: Optional[Dict[str, Any]] = None
) -> List[CartonPlateOrder]:
    """
    Đọc và chuẩn hóa toàn bộ các bản in từ file Excel PO về danh sách CartonPlateOrder.
    Hỗ trợ xử lý cả sheet Solid tổng hợp và các sheet Asort riêng lẻ.
    """
    path = Path(excel_path).resolve()
    if not path.is_file():
        raise FileNotFoundError(f"Không tìm thấy file Excel tại: {path}")

    if rules is None:
        rules = load_rules()

    wb = openpyxl.load_workbook(str(path), data_only=True)

    # Bước 1: Nạp bảng phụ Zone 3 và Zone 4
    master_lookup = parse_master_zones(wb)

    all_orders: List[CartonPlateOrder] = []

    # Bước 2: Phân loại và bóc tách từng Sheet
    for idx, sheet_name in enumerate(wb.sheetnames):
        ws = wb[sheet_name]

        anchor_carton = find_anchor(ws, ["CARTON ORDER"], max_row=10, max_col=15)
        if not anchor_carton:
            continue

        # Phân biệt Solid Sheet vs Asort Sheet
        is_asort = False
        if idx > 0 and (sheet_name.startswith(("F", "X", "A", "P")) or "ASORT" in sheet_name.upper()):
            is_asort = True
        elif find_anchor(ws, ["MADE IN VIETNAM"], max_row=50, max_col=10):
            matrix, _ = parse_zone2_asort_matrix(ws)
            if matrix:
                is_asort = True

        if is_asort:
            fallback_seq = 2310100 + idx
            asort_order = parse_asort_sheet(
                ws=ws,
                file_name=path.name,
                master_lookup=master_lookup,
                rules=rules,
                fallback_seq_base=fallback_seq
            )
            if asort_order:
                all_orders.append(asort_order)
        else:
            solid_orders = parse_solid_sheet(
                ws=ws,
                file_name=path.name,
                master_lookup=master_lookup,
                rules=rules
            )
            all_orders.extend(solid_orders)

    # Bước 3: Áp dụng bộ Layout Solver tính toán hình học 2D & định vị M3
    from src.layout_solver import solve_and_update_orders
    solve_and_update_orders(all_orders, rules=rules)

    return all_orders


def parse_and_export_po(
    excel_path: Union[str, Path],
    base_output_dir: Optional[Union[str, Path]] = None,
    rules: Optional[Dict[str, Any]] = None
) -> Tuple[List[CartonPlateOrder], Path]:
    """
    Thực hiện quy trình bóc tách dữ liệu hoàn chỉnh:
    1. Đọc file Excel PO.
    2. Khởi tạo cấu trúc Output (1_Thong_So_Chinh_Sua, 2_Ban_Ve_Ky_Thuat_PDF, 3_Ban_In_Flexo_TIF).
    3. Xuất từng bản in ra file JSON độc lập trong 1_Thong_So_Chinh_Sua.
    4. Xuất file tổng hợp toàn bộ PO '<PO_STEM>_all_orders.json'.

    Returns:
        Tuple[List[CartonPlateOrder], Path]: Danh sách các order và đường dẫn thư mục Output.
    """
    path = Path(excel_path).resolve()
    if rules is None:
        rules = load_rules()

    orders = parse_po_excel(path, rules=rules)
    out_dirs = create_output_structure(path, base_output_dir=base_output_dir)

    # Xuất từng file JSON đơn lẻ
    for order in orders:
        export_order_parameters(order, out_dirs.edit_params)

    # Xuất file JSON tổng hợp toàn bộ PO
    summary_path = out_dirs.edit_params / f"{path.stem}_all_orders.json"
    summary_data = [o.model_dump(by_alias=False, mode="json") for o in orders]
    with open(summary_path, "w", encoding="utf-8") as f:
        json.dump(summary_data, f, indent=2, ensure_ascii=False)

    return orders, out_dirs.root
