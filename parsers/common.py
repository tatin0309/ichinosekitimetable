#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
共通ユーティリティ・時刻正規化・レイアウト推定・検算・レポート生成 (parsers/common.py)
"""

from __future__ import annotations

import datetime
import json
import re
import unicodedata
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

# 時刻パターン（例: 7:15, 07:15, 24:05, 7時15分, 7.15）
TIME_COLON_RE = re.compile(r"(?<!\d)(\d{1,2})\s*[:：]\s*(\d{2})(?!\d)")
TIME_KANJI_RE = re.compile(r"(?<!\d)(\d{1,2})\s*時\s*(\d{1,2})\s*分?")

# 通過・経由なし記号
PASS_MARKERS = {"レ", "ﾚ", "↓", "↑", "||", "‖", "＝", "=", "―", "—", "－", "-", "…", "・", "｜", "|"}

# 運行注釈マーカー
DEFAULT_NOTE_MARKERS = ("●", "★", "▲", "△", "◆", "◇", "※", "○", "◎", "☆", "■", "□")


def normalize_text(value: Any) -> str:
    """セル文字列をNFKC正規化し、余分な空白・改行を整理する。"""
    if value is None:
        return ""
    text = unicodedata.normalize("NFKC", str(value))
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    text = re.sub(r"[ \t\u3000]+", " ", text)
    return text.strip()


def normalize_inline(value: Any) -> str:
    """改行もスペースに潰した1行テキストを返す。"""
    text = normalize_text(value)
    return re.sub(r"\s+", " ", text).strip()


def is_pass_marker(text: str) -> bool:
    """通過記号（レ、↓、―等）かどうか判定する。"""
    cleaned = normalize_inline(text)
    if not cleaned:
        return False
    return cleaned in PASS_MARKERS or bool(re.fullmatch(r"[↓↑レﾚ―—－\-＝=｜|・…]+", cleaned))


def parse_time_cell(value: Any) -> Dict[str, Any]:
    """
    セル値から時刻情報を抽出・正規化する。
    datetime.time / datetime.datetime / float(Excel時刻シリアル) / 文字列 に対応。

    戻り値:
      {
        "raw": 元の文字列,
        "is_time": bool,
        "time": "HH:MM" or None,
        "minutes": int or None,
        "is_pass": bool,
        "markers": [...],
        "note": 残余テキスト
      }
    """
    if value is None:
        return {
            "raw": "",
            "is_time": False,
            "time": None,
            "minutes": None,
            "is_pass": False,
            "markers": [],
            "note": "",
        }

    # Python datetime.time / datetime.datetime
    if isinstance(value, datetime.datetime):
        # Excelで時刻のみセルが 1899-12-30 / 1899-12-31 基準の datetime になる場合に対応
        h, m = value.hour, value.minute
        return {
            "raw": value.strftime("%H:%M"),
            "is_time": True,
            "time": f"{h:02d}:{m:02d}",
            "minutes": h * 60 + m,
            "is_pass": False,
            "markers": [],
            "note": "",
        }
    if isinstance(value, datetime.time):
        h, m = value.hour, value.minute
        return {
            "raw": value.strftime("%H:%M"),
            "is_time": True,
            "time": f"{h:02d}:{m:02d}",
            "minutes": h * 60 + m,
            "is_pass": False,
            "markers": [],
            "note": "",
        }

    raw = normalize_inline(value)
    if not raw:
        return {
            "raw": "",
            "is_time": False,
            "time": None,
            "minutes": None,
            "is_pass": False,
            "markers": [],
            "note": "",
        }

    markers = [mk for mk in DEFAULT_NOTE_MARKERS if mk in raw]

    if is_pass_marker(raw):
        return {
            "raw": raw,
            "is_time": False,
            "time": None,
            "minutes": None,
            "is_pass": True,
            "markers": markers,
            "note": "",
        }

    m = TIME_COLON_RE.search(raw) or TIME_KANJI_RE.search(raw)
    if m:
        hour = int(m.group(1))
        minute = int(m.group(2))
        if 0 <= hour <= 29 and 0 <= minute <= 59:
            note = (raw[: m.start()] + " " + raw[m.end() :]).strip()
            return {
                "raw": raw,
                "is_time": True,
                "time": f"{hour:02d}:{minute:02d}",
                "minutes": hour * 60 + minute,
                "is_pass": False,
                "markers": markers,
                "note": note,
            }

    return {
        "raw": raw,
        "is_time": False,
        "time": None,
        "minutes": None,
        "is_pass": False,
        "markers": markers,
        "note": raw,
    }


def excel_serial_to_time_str(serial: float) -> Optional[str]:
    """Excel の時刻シリアル値 (0.0 <= x < 1.25) を 'HH:MM' へ変換する。"""
    if not isinstance(serial, (int, float)):
        return None
    if serial < 0 or serial >= 1.25:
        return None
    total_minutes = int(round(serial * 24 * 60))
    hour, minute = divmod(total_minutes, 60)
    if 0 <= hour <= 29 and 0 <= minute <= 59:
        return f"{hour:02d}:{minute:02d}"
    return None


def analyze_table_grid(rows: List[List[str]]) -> Dict[str, Any]:
    """
    2次元配列（表）の統計情報・時刻セル分布・レイアウト種別を推定する。
    """
    row_count = len(rows)
    col_count = max((len(r) for r in rows), default=0)

    time_cells: List[Dict[str, Any]] = []
    pass_count = 0
    non_empty_count = 0
    row_time_counts = [0] * row_count
    col_time_counts = [0] * col_count
    hour_col_hits = 0

    for r_idx, row in enumerate(rows):
        for c_idx, cell in enumerate(row):
            txt = normalize_inline(cell)
            if not txt:
                continue
            non_empty_count += 1
            parsed = parse_time_cell(txt)
            if parsed["is_time"]:
                time_cells.append(
                    {
                        "row": r_idx,
                        "col": c_idx,
                        "time": parsed["time"],
                        "minutes": parsed["minutes"],
                        "markers": parsed["markers"],
                        "raw": parsed["raw"],
                    }
                )
                row_time_counts[r_idx] += 1
                col_time_counts[c_idx] += 1
            elif parsed["is_pass"]:
                pass_count += 1

            # 駅時刻表型（1列目が 5〜23 の「時」列）の簡易判定
            if c_idx == 0 and re.fullmatch(r"([5-9]|1[0-9]|2[0-4])時?", txt):
                hour_col_hits += 1

    # レイアウト推定
    layout_guess = "unknown"
    if len(time_cells) >= 3:
        active_time_rows = sum(1 for c in row_time_counts if c >= 2)
        active_time_cols = sum(1 for c in col_time_counts if c >= 2)
        if active_time_rows >= 2 and active_time_cols >= 2:
            layout_guess = "matrix"  # 停留所 × 便 の標準時刻表
        elif active_time_cols == 1 and active_time_rows >= 3:
            layout_guess = "list"  # 1列時刻一覧
        else:
            layout_guess = "tabular_times"
    elif hour_col_hits >= 4:
        layout_guess = "station_clock"  # 時 × 分 の駅時刻表形式

    # 停留所列の候補（時刻が多く並んでいる行の左端非空テキスト列）
    stop_col_candidates: List[int] = []
    if layout_guess == "matrix":
        first_time_col = min((tc["col"] for tc in time_cells), default=1)
        for c in range(0, max(1, first_time_col)):
            text_hits = sum(
                1
                for r in range(row_count)
                if c < len(rows[r])
                and normalize_inline(rows[r][c])
                and not parse_time_cell(rows[r][c])["is_time"]
                and row_time_counts[r] > 0
            )
            if text_hits >= 2:
                stop_col_candidates.append(c)

    # 縦方向の時刻逆転チェック（マトリクス型の場合）
    warnings: List[str] = []
    if layout_guess == "matrix":
        by_col: Dict[int, List[Tuple[int, int, str]]] = {}
        for tc in time_cells:
            by_col.setdefault(tc["col"], []).append((tc["row"], tc["minutes"], tc["time"]))
        for c_idx, items in sorted(by_col.items()):
            items.sort(key=lambda x: x[0])
            for i in range(1, len(items)):
                prev_r, prev_m, prev_t = items[i - 1]
                cur_r, cur_m, cur_t = items[i]
                if cur_m < prev_m and (prev_m - cur_m) < 720:
                    warnings.append(
                        f"列{c_idx + 1}: 行{prev_r + 1}({prev_t}) -> 行{cur_r + 1}({cur_t}) で時刻逆転の可能性"
                    )

    return {
        "row_count": row_count,
        "col_count": col_count,
        "non_empty_cells": non_empty_count,
        "time_cell_count": len(time_cells),
        "pass_cell_count": pass_count,
        "layout_guess": layout_guess,
        "stop_col_candidates": stop_col_candidates,
        "time_rows": [i for i, cnt in enumerate(row_time_counts) if cnt > 0],
        "time_cols": [i for i, cnt in enumerate(col_time_counts) if cnt > 0],
        "warnings": warnings,
    }


def load_profile(profile_path: Optional[Path]) -> Dict[str, Any]:
    """プロファイルJSONを読み込む。未指定時は空辞書を返す。"""
    if not profile_path:
        return {}
    with profile_path.open("r", encoding="utf-8") as f:
        return json.load(f)


def build_inspection_markdown(result: Dict[str, Any]) -> str:
    """解析結果辞書から人間がフォーマット設計しやすい Markdown 構造診断レポートを生成する。"""
    lines: List[str] = []
    meta = result.get("meta", {})
    lines.append(f"# 構造診断レポート: {meta.get('file_name', 'unknown')}")
    lines.append("")
    lines.append(f"- **ファイル種別**: `{meta.get('source_type', 'unknown')}`")
    lines.append(f"- **元パス**: `{meta.get('source_path', '')}`")
    lines.append(f"- **解析日時**: `{meta.get('parsed_at', '')}`")
    lines.append(f"- **パーサー**: `{meta.get('parser', '')}`")
    lines.append("")

    units = result.get("units", [])
    lines.append(f"## セクション一覧（全 {len(units)} 件）")
    lines.append("")

    for idx, unit in enumerate(units, start=1):
        name = unit.get("name", f"Unit {idx}")
        lines.append(f"### {idx}. {name}")
        if "width" in unit and "height" in unit:
            lines.append(f"- ページサイズ: `{unit['width']} x {unit['height']} pt`")
        if "visible" in unit:
            lines.append(f"- シート表示: `{unit['visible']}`")
        merged = unit.get("merged_ranges", [])
        if merged:
            preview = ", ".join(merged[:12])
            suffix = f" ... 他 {len(merged) - 12} 件" if len(merged) > 12 else ""
            lines.append(f"- 結合セル ({len(merged)} 件): `{preview}`{suffix}")

        tables = unit.get("tables", [])
        lines.append(f"- 検出テーブル数: `{len(tables)}`")
        for t_idx, tbl in enumerate(tables, start=1):
            st = tbl.get("analysis", {})
            lines.append(
                f"  - **Table {t_idx}**: `{st.get('row_count', 0)}行 × {st.get('col_count', 0)}列` / "
                f"時刻セル `{st.get('time_cell_count', 0)}` / 通過記号 `{st.get('pass_cell_count', 0)}` / "
                f"推定レイアウト `{st.get('layout_guess', 'unknown')}`"
            )
            if st.get("stop_col_candidates"):
                cols = [c + 1 for c in st["stop_col_candidates"]]
                lines.append(f"    - 停留所列候補(1始まり): `{cols}`")
            for w in st.get("warnings", [])[:5]:
                lines.append(f"    - ⚠ {w}")

            # 先頭5行のプレビュー
            rows = tbl.get("rows", [])[:5]
            if rows:
                max_c = min(max(len(r) for r in rows), 10)
                lines.append("")
                header = "| " + " | ".join(f"C{c+1}" for c in range(max_c)) + " |"
                sep = "| " + " | ".join("---" for _ in range(max_c)) + " |"
                lines.append(header)
                lines.append(sep)
                for r in rows:
                    padded = [normalize_inline(r[c]) if c < len(r) else "" for c in range(max_c)]
                    escaped = [cell.replace("|", "\\|")[:24] for cell in padded]
                    lines.append("| " + " | ".join(escaped) + " |")
                lines.append("")

        raw_preview = unit.get("raw_text_preview", "")
        if raw_preview:
            lines.append("<details><summary>テキスト抜粋</summary>")
            lines.append("")
            lines.append("```text")
            lines.append(raw_preview[:1000])
            lines.append("```")
            lines.append("</details>")
            lines.append("")

    return "\n".join(lines)
