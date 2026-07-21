from __future__ import annotations

import io
import re
from typing import Optional
from urllib.parse import parse_qs, urlparse

import pandas as pd
import requests


MIN_REQUIRED_COLUMNS = 2


def validate_dataframe(df: pd.DataFrame, source_name: str = "Du lieu") -> pd.DataFrame:
    if df.empty:
        raise ValueError(f"{source_name} khong co dong du lieu nao.")
    if len(df.columns) < MIN_REQUIRED_COLUMNS:
        raise ValueError(f"{source_name} can it nhat {MIN_REQUIRED_COLUMNS} cot de tao slide.")
    duplicate_columns = [col for col in df.columns if list(df.columns).count(col) > 1]
    if duplicate_columns:
        names = ", ".join(dict.fromkeys(str(col) for col in duplicate_columns))
        raise ValueError(f"{source_name} co cot trung ten: {names}.")
    return df


def normalize_dataframe(df: pd.DataFrame) -> pd.DataFrame:
    """Clean empty rows/cols and normalize column names."""
    cleaned = df.copy()
    cleaned = cleaned.dropna(axis=0, how="all").dropna(axis=1, how="all")
    cleaned.columns = [str(c).strip() for c in cleaned.columns]
    return cleaned.reset_index(drop=True)


def read_excel_bytes(file_bytes: bytes, sheet_name: Optional[str] = None) -> pd.DataFrame:
    """Read dataframe from Excel bytes."""
    with io.BytesIO(file_bytes) as buffer:
        df = pd.read_excel(buffer, sheet_name=sheet_name, engine="openpyxl")
    return validate_dataframe(normalize_dataframe(df), f"Sheet {sheet_name or 'mac dinh'}")


def list_excel_sheets(file_bytes: bytes) -> list[str]:
    """Return all sheet names from Excel bytes."""
    with io.BytesIO(file_bytes) as buffer:
        excel_file = pd.ExcelFile(buffer, engine="openpyxl")
        return excel_file.sheet_names


def read_excel_all_sheets(file_bytes: bytes) -> dict[str, pd.DataFrame]:
    """Read all sheets and return a dict of non-empty normalized dataframes."""
    result: dict[str, pd.DataFrame] = {}
    with io.BytesIO(file_bytes) as buffer:
        excel_file = pd.ExcelFile(buffer, engine="openpyxl")
        for sheet in excel_file.sheet_names:
            df = pd.read_excel(excel_file, sheet_name=sheet, engine="openpyxl")
            normalized = normalize_dataframe(df)
            if not normalized.empty and len(normalized.columns) >= MIN_REQUIRED_COLUMNS:
                result[sheet] = normalized
    return result


def _extract_sheet_id(value: str) -> str:
    value = value.strip()
    if "docs.google.com/spreadsheets" not in value:
        return value

    match = re.search(r"/d/([a-zA-Z0-9-_]+)", value)
    if not match:
        raise ValueError("Khong tim thay Google Sheet ID trong URL.")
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
    """Read public/published Google Sheet as CSV."""
    sheet_id = _extract_sheet_id(sheet_url_or_id)
    gid = _extract_gid(sheet_url_or_id) if "http" in sheet_url_or_id else None
    csv_url = _google_sheet_csv_url(sheet_id, gid)

    response = requests.get(csv_url, timeout=20)
    if response.status_code != 200:
        raise ValueError(
            "Khong the truy cap Google Sheets. Hay dam bao sheet public hoac da publish to web."
        )

    df = pd.read_csv(io.StringIO(response.text))
    return validate_dataframe(normalize_dataframe(df), "Google Sheets")
