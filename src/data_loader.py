from __future__ import annotations

import io
import re
import xml.etree.ElementTree as ET
import zipfile
from typing import Optional
from urllib.parse import parse_qs, urlparse

import openpyxl
import pandas as pd
import requests


def _has_calamine() -> bool:
    try:
        import python_calamine  # noqa: F401
        return True
    except ImportError:
        return False


_USE_CALAMINE = _has_calamine()


def _read_openpyxl_sheet_fast(worksheet) -> pd.DataFrame:
    """Read a worksheet in read_only mode into a DataFrame much faster than pandas default."""
    rows_iter = worksheet.iter_rows(values_only=True)
    header_row = None
    for row in rows_iter:
        if any(cell is not None and str(cell).strip() != "" for cell in row):
            header_row = list(row)
            break
    if header_row is None:
        return pd.DataFrame()

    # Trim trailing all-None header columns while preserving interior unnamed columns
    max_cols = len(header_row)
    data_rows: list[list[object]] = []
    for row in rows_iter:
        row_list = list(row)
        if len(row_list) > max_cols:
            max_cols = len(row_list)
        data_rows.append(row_list)

    columns: list[str] = []
    seen_counts: dict[str, int] = {}
    for idx in range(max_cols):
        val = header_row[idx] if idx < len(header_row) else None
        if val is None or str(val).strip() == "":
            base_name = f"Unnamed: {idx}"
        else:
            base_name = str(val).strip()
        count = seen_counts.get(base_name, 0)
        if count == 0:
            col_name = base_name
        else:
            col_name = f"{base_name}.{count}"
            while col_name in seen_counts:
                count += 1
                col_name = f"{base_name}.{count}"
        seen_counts[base_name] = count + 1
        seen_counts[col_name] = max(seen_counts.get(col_name, 0), 1)
        columns.append(col_name)

    normalized_rows = [
        row + [None] * (max_cols - len(row)) if len(row) < max_cols else row[:max_cols]
        for row in data_rows
    ]
    return pd.DataFrame(normalized_rows, columns=columns)


def _ensure_xlsx_bytes(file_bytes: bytes) -> None:
    if not file_bytes or not zipfile.is_zipfile(io.BytesIO(file_bytes)):
        raise ValueError(
            "Định dạng Excel không được hỗ trợ (file .xls cũ hoặc file bị hỏng). "
            "Vui lòng lưu lại thành .xlsx hoặc .csv rồi tải lên."
        )


def _decode_csv_bytes(raw_bytes: bytes) -> str:
    for encoding in ("utf-8-sig", "utf-8", "cp1258", "latin-1"):
        try:
            return raw_bytes.decode(encoding)
        except UnicodeDecodeError:
            continue
    return raw_bytes.decode("utf-8", errors="replace")


def validate_dataframe(df: pd.DataFrame, source_name: str = "Dữ liệu") -> pd.DataFrame:
    if df.empty:
        raise ValueError(f"{source_name} không có dòng dữ liệu nào.")
    duplicate_columns = [col for col in df.columns if list(df.columns).count(col) > 1]
    if duplicate_columns:
        names = ", ".join(dict.fromkeys(str(col) for col in duplicate_columns))
        raise ValueError(f"{source_name} có cột trùng tên: {names}.")
    return df


def normalize_dataframe(df: pd.DataFrame) -> pd.DataFrame:
    """Clean empty rows/cols and normalize column names."""
    cleaned = df.copy()
    cleaned = cleaned.dropna(axis=0, how="all").dropna(axis=1, how="all")
    cleaned.columns = [str(c).strip() for c in cleaned.columns]
    return cleaned.reset_index(drop=True)


def read_csv_bytes(file_bytes: bytes, source_name: str = "File CSV") -> pd.DataFrame:
    """Read dataframe from CSV bytes with UTF-8-first decoding."""
    if not file_bytes or not file_bytes.strip():
        raise ValueError(f"{source_name} trống, không có dữ liệu.")
    text = _decode_csv_bytes(file_bytes)
    df = pd.read_csv(io.StringIO(text))
    return validate_dataframe(normalize_dataframe(df), source_name)


def read_excel_bytes(file_bytes: bytes, sheet_name: Optional[str] = None) -> pd.DataFrame:
    """Read dataframe from Excel (.xlsx) bytes using fast streaming reader."""
    _ensure_xlsx_bytes(file_bytes)
    if _USE_CALAMINE:
        with io.BytesIO(file_bytes) as buffer:
            df = pd.read_excel(buffer, sheet_name=sheet_name or 0, engine="calamine")
        return validate_dataframe(normalize_dataframe(df), f"Sheet {sheet_name or 'mặc định'}")

    with io.BytesIO(file_bytes) as buffer:
        workbook = openpyxl.load_workbook(buffer, read_only=True, data_only=True)
        try:
            if not workbook.sheetnames:
                raise ValueError("File Excel không có sheet nào.")
            target_sheet = sheet_name if sheet_name is not None else workbook.sheetnames[0]
            if target_sheet not in workbook.sheetnames:
                raise ValueError(f"Không tìm thấy sheet '{target_sheet}' trong file Excel.")
            df = _read_openpyxl_sheet_fast(workbook[target_sheet])
        finally:
            workbook.close()
    return validate_dataframe(normalize_dataframe(df), f"Sheet {sheet_name or 'mặc định'}")


def list_excel_sheets(file_bytes: bytes) -> list[str]:
    """Return all sheet names from Excel (.xlsx) bytes quickly via workbook.xml."""
    _ensure_xlsx_bytes(file_bytes)
    try:
        with zipfile.ZipFile(io.BytesIO(file_bytes)) as archive:
            if "xl/workbook.xml" in archive.namelist():
                root = ET.fromstring(archive.read("xl/workbook.xml"))
                names = [
                    elem.attrib["name"]
                    for elem in root.iter()
                    if elem.tag.endswith("}sheet") and "name" in elem.attrib
                ]
                if names:
                    return names
    except Exception:
        pass
    with io.BytesIO(file_bytes) as buffer:
        excel_file = pd.ExcelFile(buffer, engine="openpyxl")
        return excel_file.sheet_names


def read_excel_all_sheets(file_bytes: bytes) -> dict[str, pd.DataFrame]:
    """Read all sheets and return a dict of non-empty normalized dataframes."""
    _ensure_xlsx_bytes(file_bytes)
    result: dict[str, pd.DataFrame] = {}
    if _USE_CALAMINE:
        with io.BytesIO(file_bytes) as buffer:
            raw_sheets = pd.read_excel(buffer, sheet_name=None, engine="calamine")
        for sheet, df in raw_sheets.items():
            normalized = normalize_dataframe(df)
            if not normalized.empty:
                result[str(sheet)] = normalized
        return result

    with io.BytesIO(file_bytes) as buffer:
        workbook = openpyxl.load_workbook(buffer, read_only=True, data_only=True)
        try:
            for sheet in workbook.sheetnames:
                df = _read_openpyxl_sheet_fast(workbook[sheet])
                normalized = normalize_dataframe(df)
                if not normalized.empty:
                    result[sheet] = normalized
        finally:
            workbook.close()
    return result


def _extract_sheet_id(value: str) -> str:
    value = value.strip()
    if "docs.google.com/spreadsheets" not in value:
        return value

    match = re.search(r"/d/([a-zA-Z0-9-_]+)", value)
    if not match:
        raise ValueError("Không tìm thấy Google Sheet ID trong URL.")
    return match.group(1)


def _extract_gid(value: str) -> Optional[str]:
    parsed = urlparse(value)
    if parsed.fragment:
        fragment_params = parse_qs(parsed.fragment)
        gid = fragment_params.get("gid")
        if gid:
            return gid[0]

    query_params = parse_qs(parsed.query)
    if "gid" in query_params:
        return query_params["gid"][0]

    return None


def _google_sheet_csv_url(sheet_id: str, gid: Optional[str] = None) -> str:
    if gid:
        return f"https://docs.google.com/spreadsheets/d/{sheet_id}/export?format=csv&gid={gid}"
    return f"https://docs.google.com/spreadsheets/d/{sheet_id}/export?format=csv"


def read_google_sheet(sheet_url_or_id: str) -> pd.DataFrame:
    """Read public/published Google Sheet as UTF-8 CSV."""
    sheet_id = _extract_sheet_id(sheet_url_or_id)
    gid = _extract_gid(sheet_url_or_id) if "http" in sheet_url_or_id else None
    csv_url = _google_sheet_csv_url(sheet_id, gid)

    try:
        response = requests.get(csv_url, timeout=20)
    except requests.RequestException as ex:
        raise ValueError(f"Lỗi kết nối tới Google Sheets: {ex}") from ex

    if response.status_code != 200:
        raise ValueError(
            "Không thể truy cập Google Sheets. Hãy đảm bảo sheet đang ở chế độ công khai (public) hoặc đã Publish to web."
        )

    csv_text = _decode_csv_bytes(response.content) if response.content else response.text
    df = pd.read_csv(io.StringIO(csv_text))
    return validate_dataframe(normalize_dataframe(df), "Google Sheets")
