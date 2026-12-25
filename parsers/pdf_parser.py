#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
PDF 時刻表解析モジュール (parsers/pdf_parser.py)
pdfplumber を使用し、ページテキスト・罫線情報・表構造・時刻セル分布を汎用抽出する。
"""

from __future__ import annotations

import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from common import analyze_table_grid, normalize_inline, normalize_text

try:
    import pdfplumber  # type: ignore
except ImportError:
    pdfplumber = None


def _extract_tables_with_fallback(page: Any, strategy: str = "auto", snap_tol: int = 3, join_tol: int = 3) -> List[Dict[str, Any]]:
    """
    罫線ベース(lines)とテキスト整列ベース(text)を使い分けて表を抽出する。
    """
    candidates: List[Tuple[str, List[List[List[Optional[str]]]]]] = []

    line_settings = {
        "vertical_strategy": "lines",
        "horizontal_strategy": "lines",
        "snap_tolerance": snap_tol,
        "join_tolerance": join_tol,
    }
    text_settings = {
        "vertical_strategy": "text",
        "horizontal_strategy": "text",
        "snap_tolerance": snap_tol,
        "join_tolerance": join_tol,
    }

    if strategy in ("auto", "lines"):
        raw_lines = page.extract_tables(table_settings=line_settings) or []
        if raw_lines:
            candidates.append(("lines", raw_lines))

    if strategy == "text" or (strategy == "auto" and not candidates):
        raw_text = page.extract_tables(table_settings=text_settings) or []
        if raw_text:
            candidates.append(("text", raw_text))

    if not candidates:
        return []

    chosen_strategy, raw_tables = candidates[0]
    extracted: List[Dict[str, Any]] = []

    for idx, raw_tbl in enumerate(raw_tables):
        cleaned_rows: List[List[str]] = []
        for row in raw_tbl:
            cleaned = [normalize_inline(cell) for cell in row]
            if any(cleaned):
                cleaned_rows.append(cleaned)

        if not cleaned_rows:
            continue

        analysis = analyze_table_grid(cleaned_rows)
        extracted.append(
            {
                "table_index": idx,
                "strategy": chosen_strategy,
                "rows": cleaned_rows,
                "analysis": analysis,
            }
        )

    return extracted


def parse_pdf(pdf_path: Path, profile: Optional[Dict[str, Any]] = None) -> Dict[str, Any]:
    """
    PDF ファイルを解析し、統一スキーマの辞書を返す。
    """
    if pdfplumber is None:
        raise RuntimeError("pdfplumber がインストールされていません。'pip install pdfplumber' を実行してください。")

    pdf_opts = (profile or {}).get("pdf_options", {})
    strategy = pdf_opts.get("table_strategy", "auto")
    snap_tol = int(pdf_opts.get("snap_tolerance", 3))
    join_tol = int(pdf_opts.get("join_tolerance", 3))

    units: List[Dict[str, Any]] = []
    with pdfplumber.open(str(pdf_path)) as pdf:
        for page_num, page in enumerate(pdf.pages, start=1):
            raw_text = normalize_text(page.extract_text() or "")
            tables = _extract_tables_with_fallback(
                page,
                strategy=strategy,
                snap_tol=snap_tol,
                join_tol=join_tol,
            )

            # テーブルが1つも取れなかった場合、行分割テキストを疑似1列表として保持
            if not tables and raw_text:
                pseudo_rows = [[line] for line in raw_text.splitlines() if line.strip()]
                tables.append(
                    {
                        "table_index": 0,
                        "strategy": "raw_lines_fallback",
                        "rows": pseudo_rows,
                        "analysis": analyze_table_grid(pseudo_rows),
                    }
                )

            units.append(
                {
                    "unit_type": "pdf_page",
                    "index": page_num,
                    "name": f"Page {page_num}",
                    "width": round(float(page.width), 2),
                    "height": round(float(page.height), 2),
                    "line_count": len(page.lines or []),
                    "rect_count": len(page.rects or []),
                    "raw_text_preview": raw_text[:2000],
                    "tables": tables,
                }
            )

    return {
        "schema_version": "1.0",
        "meta": {
            "source_type": "pdf",
            "source_path": str(pdf_path.resolve()),
            "file_name": pdf_path.name,
            "parsed_at": datetime.datetime.now().isoformat(timespec="seconds"),
            "parser": "python/pdfplumber",
            "page_count": len(units),
        },
        "units": units,
    }
