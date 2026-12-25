#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Excel 時刻表解析モジュール (parsers/excel_parser.py)
.xlsx / .xlsm (openpyxl) および .xls (xlrd) に対応し、
シート構造・結合セル・時刻シリアル値・表ブロックを汎用抽出する。
"""

from __future__ import annotations

import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from common import analyze_table_grid, excel_serial_to_time_str, normalize_inline

try:
    import openpyxl  # type: ignore
except ImportError:
    openpyxl = None

try:
    import xlrd  # type: ignore
except ImportError:
    xlrd = None


def _is_time_number_format(num_fmt: Optional[str]) -> bool:
    if not num_fmt:
        return False
    fmt = num_fmt.lower()
    return ("h" in fmt and "m" in fmt) or fmt in ("h:mm", "hh:mm", "h:mm:ss", "[h]:mm")


def _format_excel_cell(value: Any, num_fmt: Optional[str] = None) -> str:
    if value is None:
        return ""
    if isinstance(value, datetime.datetime):
        if _is_time_number_format(num_fmt) or value.year in (1899, 1900):
            return f"{value.hour:02d}:{value.minute:02d}"
        return value.strftime("%Y-%m-%d %H:%M")
    if isinstance(value, datetime.time):
        return f"{value.hour:02d}:{value.minute:02d}"
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        if _is_time_number_format(num_fmt):
            t = excel_serial_to_time_str(float(value))
            if t:
                return t
        if isinstance(value, float) and value.is_integer():
            return str(int(value))
        return str(value)
    return normalize_inline(value)


def _split_into_table_blocks(grid: List[List[str]]) -> List[Tuple[int, List[List[str]]]]:
    """
    完全な空行で区切られたブロックごとにテーブルを分割する。
    戻り値: [(開始行0始まり, rows), ...]
    """
    blocks: List[Tuple[int, List[List[str]]]] = []
    cur_rows: List[List[str]] = []
    cur_start = 0

    for r_idx, row in enumerate(grid):
        if any(cell != "" for cell in row):
            if not cur_rows:
                cur_start = r_idx
            cur_rows.append(row)
        else:
            if cur_rows:
                blocks.append((cur_start, cur_rows))
                cur_rows = []
    if cur_rows:
        blocks.append((cur_start, cur_rows))

    # 各ブロックの右端の余分な空列をトリム
    trimmed_blocks: List[Tuple[int, List[List[str]]]] = []
    for start_r, rows in blocks:
        max_non_empty_col = 0
        for r in rows:
            for c_idx in range(len(r) - 1, -1, -1):
                if r[c_idx] != "":
                    if c_idx + 1 > max_non_empty_col:
                        max_non_empty_col = c_idx + 1
                    break
        if max_non_empty_col > 0:
            trimmed = [r[:max_non_empty_col] for r in rows]
            trimmed_blocks.append((start_r, trimmed))

    return trimmed_blocks


def _parse_xlsx(excel_path: Path, profile: Optional[Dict[str, Any]] = None) -> Dict[str, Any]:
    if openpyxl is None:
        raise RuntimeError("openpyxl がインストールされていません。'pip install openpyxl' を実行してください。")

    opts = (profile or {}).get("excel_options", {})
    target_sheets = set(opts.get("target_sheets") or [])
    ignore_hidden = bool(opts.get("ignore_hidden_sheets", True))

    wb = openpyxl.load_workbook(str(excel_path), data_only=True)
    units: List[Dict[str, Any]] = []

    for idx, ws in enumerate(wb.worksheets, start=1):
        if target_sheets and ws.title not in target_sheets:
            continue
        is_visible = ws.sheet_state == "visible"
        if ignore_hidden and not is_visible:
            continue

        max_row = ws.max_row or 0
        max_col = ws.max_column or 0
        merged_ranges = [str(rng) for rng in ws.merged_cells.ranges]

        # 結合セルの左上値を展開マップに記録
        merged_value_map: Dict[Tuple[int, int], str] = {}
        for rng in ws.merged_cells.ranges:
            top_left = ws.cell(rng.min_row, rng.min_col)
            val_str = _format_excel_cell(top_left.value, top_left.number_format)
            for r in range(rng.min_row, rng.max_row + 1):
                for c in range(rng.min_col, rng.max_col + 1):
                    merged_value_map[(r, c)] = val_str

        grid: List[List[str]] = []
        for r in range(1, max_row + 1):
            row_vals: List[str] = []
            for c in range(1, max_col + 1):
                if (r, c) in merged_value_map:
                    row_vals.append(merged_value_map[(r, c)])
                else:
                    cell = ws.cell(r, c)
                    row_vals.append(_format_excel_cell(cell.value, cell.number_format))
            grid.append(row_vals)

        blocks = _split_into_table_blocks(grid)
        tables: List[Dict[str, Any]] = []
        for t_idx, (start_row, rows) in enumerate(blocks):
            tables.append(
                {
                    "table_index": t_idx,
                    "start_row_1based": start_row + 1,
                    "rows": rows,
                    "analysis": analyze_table_grid(rows),
                }
            )

        units.append(
            {
                "unit_type": "excel_sheet",
                "index": idx,
                "name": ws.title,
                "visible": is_visible,
                "max_row": max_row,
                "max_col": max_col,
                "merged_ranges": merged_ranges,
                "tables": tables,
            }
        )

    wb.close()
    return {
        "schema_version": "1.0",
        "meta": {
            "source_type": "excel",
            "source_path": str(excel_path.resolve()),
            "file_name": excel_path.name,
            "parsed_at": datetime.datetime.now().isoformat(timespec="seconds"),
            "parser": "python/openpyxl",
            "sheet_count": len(units),
        },
        "units": units,
    }


def _parse_xls(excel_path: Path, profile: Optional[Dict[str, Any]] = None) -> Dict[str, Any]:
    if xlrd is None:
        raise RuntimeError("xlrd がインストールされていません。.xls 解析には 'pip install xlrd' を実行してください。")

    opts = (profile or {}).get("excel_options", {})
    target_sheets = set(opts.get("target_sheets") or [])
    ignore_hidden = bool(opts.get("ignore_hidden_sheets", True))

    wb = xlrd.open_workbook(str(excel_path), formatting_info=False)
    units: List[Dict[str, Any]] = []

    for idx in range(wb.nsheets):
        sh = wb.sheet_by_index(idx)
        if target_sheets and sh.name not in target_sheets:
            continue
        is_visible = sh.visibility == 0
        if ignore_hidden and not is_visible:
            continue

        grid: List[List[str]] = []
        for r in range(sh.nrows):
            row_vals: List[str] = []
            for c in range(sh.ncols):
                cell = sh.cell(r, c)
                if cell.ctype == xlrd.XL_CELL_DATE:
                    dt_tuple = xlrd.xldate_as_tuple(cell.value, wb.datemode)
                    row_vals.append(f"{dt_tuple[3]:02d}:{dt_tuple[4]:02d}")
                elif cell.ctype == xlrd.XL_CELL_NUMBER:
                    v = cell.value
                    row_vals.append(str(int(v)) if float(v).is_integer() else str(v))
                else:
                    row_vals.append(normalize_inline(cell.value))
            grid.append(row_vals)

        blocks = _split_into_table_blocks(grid)
        tables: List[Dict[str, Any]] = []
        for t_idx, (start_row, rows) in enumerate(blocks):
            tables.append(
                {
                    "table_index": t_idx,
                    "start_row_1based": start_row + 1,
                    "rows": rows,
                    "analysis": analyze_table_grid(rows),
                }
            )

        units.append(
            {
                "unit_type": "excel_sheet",
                "index": idx + 1,
                "name": sh.name,
                "visible": is_visible,
                "max_row": sh.nrows,
                "max_col": sh.ncols,
                "merged_ranges": [],
                "tables": tables,
            }
        )

    return {
        "schema_version": "1.0",
        "meta": {
            "source_type": "excel",
            "source_path": str(excel_path.resolve()),
            "file_name": excel_path.name,
            "parsed_at": datetime.datetime.now().isoformat(timespec="seconds"),
            "parser": "python/xlrd",
            "sheet_count": len(units),
        },
        "units": units,
    }


def parse_excel(excel_path: Path, profile: Optional[Dict[str, Any]] = None) -> Dict[str, Any]:
    """Excelファイル (.xlsx / .xlsm / .xls) を拡張子に応じて解析する。"""
    ext = excel_path.suffix.lower()
    if ext in (".xlsx", ".xlsm"):
        return _parse_xlsx(excel_path, profile=profile)
    if ext == ".xls":
        return _parse_xls(excel_path, profile=profile)
    raise ValueError(f"未対応のExcel拡張子です: {ext}")
