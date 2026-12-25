#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
一関営業所管轄 時刻表 PDF / Excel 統合解析 CLI (parsers/parse_cli.py)

使い方:
  python parsers/parse_cli.py input/pdf/sample.pdf --inspect
  python parsers/parse_cli.py input/ --inspect --out-dir output/parsed
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import List

# 同ディレクトリのモジュールを直接インポートできるようにパスを追加
SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from common import build_inspection_markdown, load_profile
from excel_parser import parse_excel
from pdf_parser import parse_pdf

SUPPORTED_EXTS = {".pdf", ".xlsx", ".xlsm", ".xls"}


def collect_target_files(input_path: Path) -> List[Path]:
    if input_path.is_file():
        return [input_path]
    if input_path.is_dir():
        files = [
            p
            for p in sorted(input_path.rglob("*"))
            if p.is_file()
            and p.suffix.lower() in SUPPORTED_EXTS
            and not p.name.startswith("~$")
        ]
        return files
    raise FileNotFoundError(f"入力パスが見つかりません: {input_path}")


def main() -> int:
    parser = argparse.ArgumentParser(
        description="一関営業所管轄 時刻表フォーマット (PDF / Excel) 解析CLI"
    )
    parser.add_argument("input", type=Path, help="解析対象のファイルまたはフォルダ")
    parser.add_argument(
        "--out-dir",
        type=Path,
        default=SCRIPT_DIR.parent / "output" / "parsed",
        help="解析JSON・レポートの出力先フォルダ (既定: output/parsed)",
    )
    parser.add_argument(
        "--profile",
        type=Path,
        default=None,
        help="フォーマットプロファイルJSONのパス (任意)",
    )
    parser.add_argument(
        "--inspect",
        action="store_true",
        help="構造診断レポート (.md) も同時に出力する",
    )
    args = parser.parse_args()

    profile = load_profile(args.profile)
    targets = collect_target_files(args.input)
    if not targets:
        print(f"[WARN] 解析対象ファイル (.pdf/.xlsx/.xlsm/.xls) が見つかりませんでした: {args.input}")
        return 0

    args.out_dir.mkdir(parents=True, exist_ok=True)
    ok_count = 0
    err_count = 0

    for target in targets:
        ext = target.suffix.lower()
        print(f"[PARSE] {target} ...")
        try:
            if ext == ".pdf":
                result = parse_pdf(target, profile=profile)
            elif ext in (".xlsx", ".xlsm", ".xls"):
                result = parse_excel(target, profile=profile)
            else:
                print(f"  [SKIP] 未対応形式: {ext}")
                continue

            out_json = args.out_dir / f"{target.stem}.parsed.json"
            with out_json.open("w", encoding="utf-8") as f:
                json.dump(result, f, ensure_ascii=False, indent=2)
            print(f"  -> JSON出力: {out_json}")

            if args.inspect:
                out_md = args.out_dir / f"{target.stem}.inspect.md"
                md = build_inspection_markdown(result)
                out_md.write_text(md, encoding="utf-8")
                print(f"  -> 診断レポート: {out_md}")

            ok_count += 1
        except Exception as exc:
            err_count += 1
            print(f"  [ERROR] {target.name}: {exc}", file=sys.stderr)

    print(f"\n完了: 成功 {ok_count} 件 / エラー {err_count} 件")
    return 0 if err_count == 0 else 1


if __name__ == "__main__":
    sys.exit(main())
