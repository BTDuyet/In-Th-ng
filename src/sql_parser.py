# -*- coding: utf-8 -*-
"""
Carton Prepress Automation Engine
SQL Dataset & Database Parser (src/sql_parser.py)

Kiến trúc xử lý tập dữ liệu SQL & kết nối cơ sở dữ liệu PASS Server:
1. Đọc và parse trực tiếp các file tập dữ liệu SQL (.sql):
   - Nhận diện và parse các câu lệnh:
       INSERT INTO [dbo].[TD_ORDER] ...
       INSERT INTO TD_ORDER ...
       INSERT [dbo].[TD_ORDER] ...
       INSERT INTO [dbo].[TD_ORDER_LIST] ...
       INSERT INTO TD_ORDER_LIST ...
   - Hỗ trợ đa dạng bảng mã Windows & SQL Server: UTF-8 (BOM), UTF-16LE, UTF-16BE, CP1252, CP1258, Latin-1.
   - Bóc tách an toàn các giá trị chuỗi (N'...', '...'), ký tự escape (''), CAST/CONVERT datetime, NULL, số thực/nguyên.
   - Liên kết bảng phụ TD_ORDER_LIST theo SEQUENCE_NO để tái tạo ma trận size Asort (asort_matrix).
   - Tự động bỏ qua các file SQL chỉ chứa cấu trúc bảng (CREATE TABLE, ALTER TABLE) mà không có dữ liệu INSERT.
2. Hỗ trợ kết nối trực tiếp đến SQL Server dựa theo file cấu hình GSSQLClient.ini:
   - Đọc cấu hình: SERVER_NAME, INITIAL_CATALOG (PASS), USER_ID/UID, PASSWORD/PWD, PORT.
   - Đọc bảng TD_ORDER và TD_ORDER_LIST qua pyodbc nếu môi trường có sẵn pyodbc và SQL Server.
   - Xử lý thông minh khi máy không có pyodbc hoặc SQL Server: không gây sập ứng dụng (graceful fallback).
3. Tích hợp trực tiếp với LayoutSolver để tự động tính toán hình học 2D CAD cho từng bản in.
"""

from __future__ import annotations

import configparser
import os
import re
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple, Union

from src.models import BoxType, CartonPlateOrder
from src.layout_solver import LayoutSolver


# ==============================================================================
# 1. HỖ TRỢ ĐỌC FILE VỚI NHIỀU BẢNG MÃ (MULTI-ENCODING DECODER)
# ==============================================================================

ENCODINGS_TO_TRY = [
    "utf-8-sig",
    "utf-16le",
    "utf-16be",
    "utf-8",
    "cp1252",
    "cp1258",
    "latin-1",
]


def read_sql_file_text(file_path: Union[str, Path]) -> str:
    """
    Đọc nội dung file .sql với cơ chế tự động thử nghiệm nhiều bảng mã phổ biến
    của SQL Server Management Studio và Windows (UTF-8 with BOM, UTF-16LE, CP1252...).
    """
    path = Path(file_path).resolve()
    if not path.is_file():
        raise FileNotFoundError(f"Không tìm thấy file SQL tại: {path}")

    # Đọc raw bytes trước
    with open(path, "rb") as f:
        raw_bytes = f.read()

    # Kiểm tra BOM đặc trưng
    if raw_bytes.startswith(b"\xff\xfe"):
        try:
            return raw_bytes.decode("utf-16le")
        except UnicodeDecodeError:
            pass
    elif raw_bytes.startswith(b"\xfe\xff"):
        try:
            return raw_bytes.decode("utf-16be")
        except UnicodeDecodeError:
            pass
    elif raw_bytes.startswith(b"\xef\xbb\xbf"):
        try:
            return raw_bytes.decode("utf-8-sig")
        except UnicodeDecodeError:
            pass

    # Thử lần lượt các bảng mã
    for enc in ENCODINGS_TO_TRY:
        try:
            return raw_bytes.decode(enc)
        except (UnicodeDecodeError, LookupError):
            continue

    # Fallback cuối cùng: giải mã bỏ qua ký tự lỗi
    return raw_bytes.decode("utf-8", errors="replace")


# ==============================================================================
# 2. SCHEMA CHUẨN CỦA BẢNG TD_ORDER & TD_ORDER_LIST
# ==============================================================================

TD_ORDER_DEFAULT_COLUMNS = [
    "SEQUENCE_NO", "C_TIME", "FILE_NM", "SHEET_NM", "PROC_FLG", "BOX_TYPE",
    "H_CUSTOMER", "H_ITEM", "H_CONTROL_NO", "H_COLOR_01", "H_COLOR_02", "H_COLOR_03", "H_COLOR_04",
    "SAMPLE_CODE", "CUSTOMER_NAME", "PO_NO", "GROSS_W", "NET_W",
    "M_LENGTH_CM", "M_WIDTH_CM", "M_HEIGHT_CM", "M_LENGTH_MM", "M_WIDTH_MM", "M_HEIGHT_MM",
    "MADE_IN", "CUSTOMER_COUNTORY", "ITEM_CODE_01", "ITEM_CODE_02", "ITEM_PCS",
    "CONST_TEXT", "ITEM_NAME", "M3_DATA_01", "M3_DATA_02", "M3_DATA_03", "CUSTOMER_COUNTORY_2"
]

TD_ORDER_LIST_DEFAULT_COLUMNS = [
    "SEQUENCE_NO", "LIST_COL", "LIST_ROW", "LIST_DATA"
]


# ==============================================================================
# 3. SQL TOKENIZER & VALUES PARSER CHÍNH XÁC CAO
# ==============================================================================

def clean_sql_token(token: str) -> Any:
    """
    Chuyển đổi một chuỗi giá trị token SQL thô sang kiểu dữ liệu Python tương ứng:
    - NULL / null -> None
    - 'chuỗi' hoặc N'chuỗi' -> str (xử lý escape '')
    - CAST(N'...' AS DateTime) -> datetime str
    - Số nguyên / số thực -> int / float
    """
    token = token.strip()
    if not token or token.upper() == "NULL":
        return None

    # Xử lý CAST(... AS ...) hoặc CONVERT(...)
    cast_match = re.search(r"CAST\s*\(\s*(?:N)?'([^']*)'\s+AS\s+[^)]+\)", token, re.IGNORECASE)
    if cast_match:
        return cast_match.group(1).replace("T", " ")

    convert_match = re.search(r"CONVERT\s*\([^,]+,\s*(?:N)?'([^']*)'[^)]*\)", token, re.IGNORECASE)
    if convert_match:
        return convert_match.group(1).replace("T", " ")

    # Xử lý chuỗi Unicode N'...' hoặc chuỗi chuẩn '...'
    if (token.startswith("N'") or token.startswith("n'")) and token.endswith("'") and len(token) >= 3:
        inner = token[2:-1]
        return inner.replace("''", "'")
    if token.startswith("'") and token.endswith("'") and len(token) >= 2:
        inner = token[1:-1]
        return inner.replace("''", "'")

    # Xử lý số nguyên
    if re.fullmatch(r"[-+]?\d+", token):
        try:
            return int(token)
        except ValueError:
            pass

    # Xử lý số thực
    if re.fullmatch(r"[-+]?\d+\.\d+", token):
        try:
            return float(token)
        except ValueError:
            pass

    return token


def parse_sql_values_block(values_str: str) -> List[List[Any]]:
    """
    Máy trạng thái (State Machine) bóc tách toàn bộ các bộ giá trị (tuples)
    trong khối VALUES của SQL INSERT:
    VALUES (v1, v2, ...), (v3, v4, ...)
    Xử lý chuẩn xác:
    - Chuỗi có chứa dấu phẩy: N'Hanoi, Vietnam'
    - Chuỗi có chứa dấu ngoặc đơn: N'UNIQLO(2726)'
    - Ký tự escape hai dấu nháy đơn: N'W''s Airism'
    - Các hàm lồng nhau: CAST(N'2022-12-28' AS DateTime)
    """
    rows: List[List[Any]] = []
    current_row: List[Any] = []
    current_val_chars: List[str] = []

    in_str = False
    str_quote = None
    paren_depth = 0
    in_row = False

    i = 0
    n = len(values_str)

    while i < n:
        c = values_str[i]

        if not in_row:
            if c == '(':
                in_row = True
                current_row = []
                current_val_chars = []
                paren_depth = 0
            i += 1
            continue

        # Đang nằm trong một bộ tuple (...)
        if in_str:
            if c == str_quote:
                # Kiểm tra ký tự escape nháy đôi ''
                if i + 1 < n and values_str[i + 1] == str_quote:
                    current_val_chars.append(c)
                    current_val_chars.append(values_str[i + 1])
                    i += 2
                    continue
                else:
                    in_str = False
                    str_quote = None
                    current_val_chars.append(c)
                    i += 1
                    continue
            else:
                current_val_chars.append(c)
                i += 1
                continue
        else:
            if c in ("'", '"'):
                in_str = True
                str_quote = c
                current_val_chars.append(c)
                i += 1
                continue
            elif c == '(':
                paren_depth += 1
                current_val_chars.append(c)
                i += 1
                continue
            elif c == ')':
                if paren_depth > 0:
                    paren_depth -= 1
                    current_val_chars.append(c)
                    i += 1
                    continue
                else:
                    # Kết thúc bộ tuple này
                    raw_val = "".join(current_val_chars).strip()
                    current_row.append(clean_sql_token(raw_val))
                    rows.append(current_row)
                    current_row = []
                    current_val_chars = []
                    in_row = False
                    i += 1
                    continue
            elif c == ',' and paren_depth == 0:
                raw_val = "".join(current_val_chars).strip()
                current_row.append(clean_sql_token(raw_val))
                current_val_chars = []
                i += 1
                continue
            else:
                current_val_chars.append(c)
                i += 1
                continue

    return rows


# ==============================================================================
# 4. TRÍCH XUẤT CÁC LỆNH INSERT CHO TD_ORDER VÀ TD_ORDER_LIST
# ==============================================================================

def is_sql_file_with_orders(file_path: Union[str, Path]) -> bool:
    """
    Kiểm tra nhanh xem file SQL có chứa dữ liệu đơn hàng INSERT INTO TD_ORDER hay không.
    Trả về False nếu file chỉ chứa CREATE TABLE, ALTER TABLE hoặc rỗng.
    """
    try:
        content = read_sql_file_text(file_path)
    except Exception:
        return False

    pattern = r"INSERT\s+(?:INTO\s+)?(?:\[?(?:dbo|dbo_pass|pass)\]?\.)?\[?TD_ORDER\]?\b"
    return bool(re.search(pattern, content, re.IGNORECASE))


def extract_insert_statements(sql_text: str, table_name: str) -> List[Tuple[Optional[List[str]], str]]:
    """
    Tìm kiếm toàn bộ các câu lệnh INSERT INTO dành cho một bảng chỉ định.
    Trả về danh sách các cặp (danh_sách_cột, chuỗi_values).
    """
    # Phân biệt chính xác giữa TD_ORDER và TD_ORDER_LIST
    if table_name == "TD_ORDER":
        tbl_pattern = r"INSERT\s+(?:INTO\s+)?(?:\[?(?:dbo|dbo_pass|pass)\]?\.)?\[?TD_ORDER\]?(?!_LIST\b)\b"
    else:
        tbl_pattern = rf"INSERT\s+(?:INTO\s+)?(?:\[?(?:dbo|dbo_pass|pass)\]?\.)?\[?{re.escape(table_name)}\]?\b"

    results: List[Tuple[Optional[List[str]], str]] = []

    for match in re.finditer(tbl_pattern, sql_text, re.IGNORECASE):
        start_pos = match.end()

        # Tìm từ khóa VALUES tiếp theo
        val_match = re.search(r"\bVALUES\b", sql_text[start_pos:], re.IGNORECASE)
        if not val_match:
            continue

        cols_str = sql_text[start_pos : start_pos + val_match.start()].strip()
        values_start_pos = start_pos + val_match.end()

        # Parse danh sách cột (nếu có dạng (col1, col2, ...))
        col_names: Optional[List[str]] = None
        if cols_str.startswith("(") and cols_str.endswith(")"):
            inner_cols = cols_str[1:-1]
            col_names = [
                re.sub(r"[\[\]\s]", "", c).upper()
                for c in inner_cols.split(",")
                if c.strip()
            ]

        # Xác định phạm vi của phần VALUES (cho tới dấu chấm phẩy ; hoặc lệnh tiếp theo hoặc hết file)
        # Để an toàn, lấy từ values_start_pos cho tới khi hết câu lệnh
        rest = sql_text[values_start_pos:]
        # Tìm dấu chấm phẩy hoặc lệnh GO hoặc INSERT tiếp theo
        end_match = re.search(r"(?:;|\bGO\b|\bINSERT\b)", rest, re.IGNORECASE)
        if end_match:
            values_block = rest[: end_match.start()]
        else:
            values_block = rest

        results.append((col_names, values_block))

    return results


# ==============================================================================
# 5. PARSE FILE .SQL TOÀN DIỆN THÀNH DANH SÁCH CartonPlateOrder
# ==============================================================================

def parse_sql_content(
    sql_text: str,
    file_name: str = "dataset.sql",
    rules: Optional[Dict[str, Any]] = None
) -> List[CartonPlateOrder]:
    """
    Phân tích cú pháp chuỗi SQL chứa các lệnh INSERT của TD_ORDER và TD_ORDER_LIST.
    Tạo ra danh sách đối tượng CartonPlateOrder hoàn chỉnh, đã tính toán hình học 2D.
    """
    solver = LayoutSolver(rule_engine=None if rules is None else None)

    # 1. Bóc tách toàn bộ dữ liệu bảng phụ TD_ORDER_LIST (ma trận size Asort)
    list_inserts = extract_insert_statements(sql_text, "TD_ORDER_LIST")
    order_list_data: Dict[int, List[Dict[str, Any]]] = {}

    for cols, val_block in list_inserts:
        col_names = cols or TD_ORDER_LIST_DEFAULT_COLUMNS
        rows = parse_sql_values_block(val_block)

        for row in rows:
            if not row:
                continue
            row_dict: Dict[str, Any] = {}
            for idx, cname in enumerate(col_names):
                if idx < len(row):
                    row_dict[cname] = row[idx]

            seq_no = row_dict.get("SEQUENCE_NO")
            if seq_no is not None:
                try:
                    seq_int = int(seq_no)
                except (ValueError, TypeError):
                    continue

                if seq_int not in order_list_data:
                    order_list_data[seq_int] = []

                order_list_data[seq_int].append({
                    "col": row_dict.get("LIST_COL", 1),
                    "row": row_dict.get("LIST_ROW", 1),
                    "data": str(row_dict.get("LIST_DATA", "")),
                })

    # Chuyển đổi danh sách ô thô TD_ORDER_LIST thành ma trận Asort có size và qty
    asort_matrix_by_seq: Dict[int, List[Dict[str, Any]]] = {}
    for seq_int, entries in order_list_data.items():
        # Sắp xếp theo cột và hàng
        entries.sort(key=lambda x: (int(x.get("col", 1)), int(x.get("row", 1))))

        # Nhóm theo cột
        cols_map: Dict[int, Dict[int, str]] = {}
        for entry in entries:
            c = int(entry.get("col", 1))
            r = int(entry.get("row", 1))
            val = str(entry.get("data", "")).strip()
            if c not in cols_map:
                cols_map[c] = {}
            cols_map[c][r] = val

        matrix_items: List[Dict[str, Any]] = []
        for c in sorted(cols_map.keys()):
            col_rows = cols_map[c]
            # Thông thường hàng 1 là Tên Size (S, M, L...), hàng 2 là Số lượng (8, 10...)
            size_val = col_rows.get(1, "")
            qty_val = col_rows.get(2, "")

            # Nếu chỉ có 1 hàng mà chuỗi có dạng "S: 8" hoặc "S/8"
            if not qty_val and ":" in size_val:
                parts = size_val.split(":", 1)
                size_val = parts[0].strip()
                qty_val = parts[1].strip()

            parsed_qty = None
            if qty_val:
                try:
                    parsed_qty = int(round(float(qty_val)))
                except (ValueError, TypeError):
                    pass

            matrix_items.append({
                "col": c,
                "row": 1,
                "size": size_val.upper(),
                "qty": parsed_qty,
                "data": f"{size_val}: {qty_val}" if qty_val else size_val,
            })

        asort_matrix_by_seq[seq_int] = matrix_items

    # 2. Bóc tách dữ liệu bảng chính TD_ORDER
    order_inserts = extract_insert_statements(sql_text, "TD_ORDER")
    orders: List[CartonPlateOrder] = []

    for cols, val_block in order_inserts:
        col_names = cols or TD_ORDER_DEFAULT_COLUMNS
        rows = parse_sql_values_block(val_block)

        for row in rows:
            if not row:
                continue

            record_dict: Dict[str, Any] = {}
            for idx, cname in enumerate(col_names):
                if idx < len(row):
                    record_dict[cname] = row[idx]

            seq_raw = record_dict.get("SEQUENCE_NO")
            seq_int = 0
            if seq_raw is not None:
                try:
                    seq_int = int(seq_raw)
                except (ValueError, TypeError):
                    pass

            # Lấy ma trận asort tương ứng nếu có
            asort_items = asort_matrix_by_seq.get(seq_int, [])

            # Nếu chưa có file_nm, đặt tên file nguồn
            if not record_dict.get("FILE_NM"):
                record_dict["FILE_NM"] = file_name

            # Khởi tạo đối tượng CartonPlateOrder
            try:
                order = CartonPlateOrder.from_sql_record(record_dict, asort_items=asort_items)
                # Tính toán hình học 2D CAD ngay lập tức
                solver.solve_layout(order)
                orders.append(order)
            except Exception as e:
                print(f"[WARN] Bỏ qua bản ghi SQL lỗi tại SEQUENCE_NO={seq_raw}: {e}")

    return orders


def parse_sql_file(
    file_path: Union[str, Path],
    rules: Optional[Dict[str, Any]] = None
) -> List[CartonPlateOrder]:
    """
    Đọc và phân tích cú pháp toàn bộ đơn hàng từ 1 file .sql cụ thể trên đĩa.
    """
    path = Path(file_path).resolve()
    content = read_sql_file_text(path)
    return parse_sql_content(content, file_name=path.name, rules=rules)


# ==============================================================================
# 6. KẾT NỐI TRỰC TIẾP SQL SERVER DỰA THEO GSSQLClient.ini
# ==============================================================================

def find_gssql_ini_path(custom_path: Optional[Union[str, Path]] = None) -> Optional[Path]:
    """
    Tìm kiếm file cấu hình GSSQLClient.ini ở các vị trí khả dụng trên hệ thống.
    """
    if custom_path:
        p = Path(custom_path).resolve()
        if p.is_file():
            return p

    search_locations = [
        Path.cwd() / "GSSQLClient.ini",
        Path.cwd() / "config" / "GSSQLClient.ini",
        Path(__file__).resolve().parent.parent / "GSSQLClient.ini",
        Path(__file__).resolve().parent.parent / "config" / "GSSQLClient.ini",
        Path("C:/PASS/GSSQLClient.ini"),
        Path("C:/GSSQLClient.ini"),
    ]

    for loc in search_locations:
        if loc.is_file():
            return loc

    return None


def parse_gssql_ini(ini_path: Union[str, Path]) -> Dict[str, str]:
    """
    Đọc file cấu hình GSSQLClient.ini.
    Hỗ trợ cả định dạng INI chuẩn có [Section] và định dạng key=value thô không có header.
    """
    path = Path(ini_path).resolve()
    if not path.is_file():
        raise FileNotFoundError(f"Không tìm thấy file cấu hình tại: {path}")

    raw_text = read_sql_file_text(path)
    config_dict: Dict[str, str] = {}

    # Đọc theo regex từng dòng để hỗ trợ file không có [Section]
    for line in raw_text.splitlines():
        line = line.strip()
        if not line or line.startswith(";") or line.startswith("#") or line.startswith("["):
            continue
        if "=" in line:
            key, val = line.split("=", 1)
            config_dict[key.strip().upper()] = val.strip()

    return config_dict


def fetch_orders_from_sql_server(
    ini_path: Optional[Union[str, Path]] = None,
    rules: Optional[Dict[str, Any]] = None,
    limit: Optional[int] = None
) -> List[CartonPlateOrder]:
    """
    Kết nối trực tiếp đến cơ sở dữ liệu PASS Server bằng pyodbc dựa trên GSSQLClient.ini.
    Đọc dữ liệu từ bảng TD_ORDER và TD_ORDER_LIST rồi chuyển đổi thành danh sách CartonPlateOrder.

    Lưu ý kiến trúc:
    Nếu máy không có thư viện pyodbc hoặc không thể kết nối tới SQL Server,
    hàm sẽ ném ra RuntimeError với thông điệp rõ ràng, cho phép giao diện xử lý
    mà không bao giờ gây sập toàn bộ ứng dụng.
    """
    try:
        import pyodbc
    except ImportError:
        raise RuntimeError(
            "Môi trường Python hiện tại chưa cài đặt thư viện 'pyodbc'.\n"
            "Hệ thống sẽ hoạt động độc lập ở chế độ nạp File Excel (.xlsx) và File SQL (.sql) mà không cần SQL Server."
        )

    # 1. Xác định file INI
    found_ini = find_gssql_ini_path(ini_path)
    cfg: Dict[str, str] = {}
    if found_ini:
        cfg = parse_gssql_ini(found_ini)

    server = cfg.get("SERVER_NAME") or cfg.get("SERVER") or "localhost"
    database = cfg.get("INITIAL_CATALOG") or cfg.get("DATABASE") or "PASS"
    user = cfg.get("USER_ID") or cfg.get("UID") or cfg.get("USER")
    pwd = cfg.get("PASSWORD") or cfg.get("PWD")

    # 2. Tìm driver ODBC phù hợp trên Windows
    available_drivers = [d for d in pyodbc.drivers() if "SQL Server" in d]
    if not available_drivers:
        raise RuntimeError(
            "Không tìm thấy bất kỳ Microsoft ODBC Driver for SQL Server nào trên hệ thống Windows này.\n"
            "Vui lòng nạp dữ liệu bằng file .sql hoặc .xlsx."
        )

    # Ưu tiên các phiên bản Driver mới nhất
    selected_driver = available_drivers[0]
    for preferred in ["ODBC Driver 18 for SQL Server", "ODBC Driver 17 for SQL Server", "SQL Server Native Client 11.0", "SQL Server"]:
        if preferred in available_drivers:
            selected_driver = preferred
            break

    # 3. Tạo chuỗi kết nối (Connection String)
    if user and pwd:
        conn_str = (
            f"DRIVER={{{selected_driver}}};"
            f"SERVER={server};"
            f"DATABASE={database};"
            f"UID={user};"
            f"PWD={pwd};"
            f"TrustServerCertificate=yes;"
        )
    else:
        # Sử dụng Windows Authentication (Trusted Connection)
        conn_str = (
            f"DRIVER={{{selected_driver}}};"
            f"SERVER={server};"
            f"DATABASE={database};"
            f"Trusted_Connection=yes;"
            f"TrustServerCertificate=yes;"
        )

    try:
        conn = pyodbc.connect(conn_str, timeout=5)
    except Exception as e:
        raise ConnectionError(
            f"Không thể kết nối đến máy chủ SQL Server '{server}' (Database: {database}).\n"
            f"Chi tiết lỗi: {e}\n"
            f"Bạn có thể chọn file tập dữ liệu .sql để nạp ngoại tuyến."
        )

    cursor = conn.cursor()
    solver = LayoutSolver()
    orders: List[CartonPlateOrder] = []

    try:
        # Lấy dữ liệu TD_ORDER_LIST
        cursor.execute("SELECT SEQUENCE_NO, LIST_COL, LIST_ROW, LIST_DATA FROM TD_ORDER_LIST ORDER BY SEQUENCE_NO, LIST_COL, LIST_ROW")
        order_list_map: Dict[int, List[Dict[str, Any]]] = {}
        for row in cursor.fetchall():
            seq = int(row[0])
            if seq not in order_list_map:
                order_list_map[seq] = []
            order_list_map[seq].append({
                "col": int(row[1]),
                "row": int(row[2]),
                "data": str(row[3] or "")
            })

        # Chuyển đổi TD_ORDER_LIST sang ma trận Asort
        asort_matrix_by_seq: Dict[int, List[Dict[str, Any]]] = {}
        for seq_int, entries in order_list_map.items():
            cols_map: Dict[int, Dict[int, str]] = {}
            for entry in entries:
                c = int(entry.get("col", 1))
                r = int(entry.get("row", 1))
                val = str(entry.get("data", "")).strip()
                if c not in cols_map:
                    cols_map[c] = {}
                cols_map[c][r] = val

            matrix_items: List[Dict[str, Any]] = []
            for c in sorted(cols_map.keys()):
                col_rows = cols_map[c]
                size_val = col_rows.get(1, "")
                qty_val = col_rows.get(2, "")
                parsed_qty = None
                if qty_val:
                    try:
                        parsed_qty = int(round(float(qty_val)))
                    except Exception:
                        pass
                matrix_items.append({
                    "col": c,
                    "row": 1,
                    "size": size_val.upper(),
                    "qty": parsed_qty,
                    "data": f"{size_val}: {qty_val}" if qty_val else size_val,
                })
            asort_matrix_by_seq[seq_int] = matrix_items

        # Lấy dữ liệu bảng TD_ORDER
        query = "SELECT * FROM TD_ORDER ORDER BY SEQUENCE_NO"
        if limit and limit > 0:
            query = f"SELECT TOP {limit} * FROM TD_ORDER ORDER BY SEQUENCE_NO"

        cursor.execute(query)
        columns = [col[0].upper() for col in cursor.description]

        for row in cursor.fetchall():
            rec_dict = dict(zip(columns, row))
            seq_val = rec_dict.get("SEQUENCE_NO", 0)
            asort_items = asort_matrix_by_seq.get(int(seq_val), [])

            try:
                order = CartonPlateOrder.from_sql_record(rec_dict, asort_items=asort_items)
                solver.solve_layout(order)
                orders.append(order)
            except Exception as ex:
                print(f"[WARN] Lỗi khi tạo order từ SQL record {seq_val}: {ex}")

        return orders

    finally:
        cursor.close()
        conn.close()
