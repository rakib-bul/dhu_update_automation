"""Excel loading and row-normalization helpers."""

from __future__ import annotations

import re
from typing import Any

import pandas as pd


def clean_label(column: Any) -> str:
    return re.sub(r"\d+$", "", str(column)).strip()


def fmt_val(value: Any) -> str:
    if pd.isna(value):
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def load_sheet_reject(path: str, profile: dict[str, Any]) -> pd.DataFrame:
    raw = pd.read_excel(path, sheet_name=profile["sheet"], header=None)
    header_index = int(profile["header_row"]) - 1
    header = list(raw.iloc[header_index])
    code_column = int(profile["size_code_col"]) - 1
    first_defect = next(
        (i for i in range(code_column + 1, len(header)) if pd.notna(header[i])), len(header)
    )

    size_table: dict[str, list[str]] = {}
    start_row, end_row = profile["size_table_rows"]
    for row_index in range(start_row - 1, end_row):
        code = fmt_val(raw.iloc[row_index, code_column])
        if code:
            size_table[code] = [fmt_val(raw.iloc[row_index, column])
                                for column in range(code_column + 1, first_defect)]

    columns = [str(column).strip() if pd.notna(column) else f"_c{i}"
               for i, column in enumerate(header)]
    frame = raw.iloc[header_index + 1:].copy()
    frame.columns = columns
    frame["_xl_row"] = frame.index + 1
    date_column = profile["date_column"]
    frame[date_column] = pd.to_datetime(frame[date_column], errors="coerce")
    frame = frame[frame[date_column].notna()]

    section = profile.get("section_filter")
    if section:
        section_column = "SECTION" if "SECTION" in frame.columns else frame.columns[2]
        frame = frame[frame[section_column].astype(str).str.strip().str.upper() == section.upper()]
    total_column = profile.get("reject_total_column")
    if total_column in frame.columns:
        frame = frame[pd.to_numeric(frame[total_column], errors="coerce").fillna(0) > 0]

    reason_columns = list(frame.columns)
    reason_start = profile.get("reasons_start")
    reason_end = profile.get("reasons_end_before")
    if reason_start in reason_columns:
        reason_columns = reason_columns[reason_columns.index(reason_start):]
        if reason_end in reason_columns:
            reason_columns = reason_columns[:reason_columns.index(reason_end)]
        reason_columns = [column for column in reason_columns if not str(column).startswith("_")]

    reasons_all: list[dict[str, int]] = []
    for _, row in frame.iterrows():
        reasons: dict[str, int] = {}
        for column in reason_columns:
            value = pd.to_numeric(row[column], errors="coerce")
            if pd.notna(value) and value != 0:
                reasons[str(column).strip()] = int(value)
        reasons_all.append(reasons)
    frame["_reasons"] = reasons_all

    sizes_all: list[dict[str, int]] = []
    codes: list[str] = []
    for _, row in frame.iterrows():
        sizes: dict[str, int] = {}
        code = fmt_val(row.iloc[code_column])
        labels = size_table.get(code)
        if labels:
            for offset, column in enumerate(range(code_column + 1, first_defect)):
                value = pd.to_numeric(row.iloc[column], errors="coerce")
                if pd.notna(value) and value != 0 and labels[offset]:
                    sizes[labels[offset]] = sizes.get(labels[offset], 0) + int(value)
        sizes_all.append(sizes)
        codes.append(code)
    frame["_sizes"] = sizes_all
    frame["_size_code"] = codes
    return frame.reset_index(drop=True)


def load_sheet(path: str, profile: dict[str, Any]) -> pd.DataFrame:
    if profile.get("kind") == "reject":
        return load_sheet_reject(path, profile)
    frame = pd.read_excel(path, sheet_name=profile["sheet"])
    frame.columns = [re.sub(r"\s+", " ", str(column)).strip() for column in frame.columns]
    frame = frame.dropna(how="all").reset_index(drop=False).rename(columns={"index": "_xl_row"})
    frame["_xl_row"] = frame["_xl_row"] + 2
    frame[profile["date_column"]] = pd.to_datetime(frame[profile["date_column"]], errors="coerce")
    return frame


def defect_columns(frame: pd.DataFrame, profile: dict[str, Any]) -> list[str]:
    columns = [column for column in frame.columns if column != "_xl_row"]
    start = profile["defects_start_after"].strip()
    if start not in columns:
        return []
    columns = columns[columns.index(start) + 1:]
    end = profile.get("defects_end_before", "").strip()
    if end in columns:
        columns = columns[:columns.index(end)]
    return columns


def row_defects(row: Any, defect_columns_: list[str]) -> dict[str, int | float]:
    result: dict[str, float] = {}
    for column in defect_columns_:
        value = row[column]
        if pd.isna(value) or value == 0:
            continue
        try:
            number = float(value)
        except (TypeError, ValueError):
            continue
        label = clean_label(column)
        result[label] = result.get(label, 0) + number
    return {key: int(value) if value.is_integer() else value for key, value in result.items()}

