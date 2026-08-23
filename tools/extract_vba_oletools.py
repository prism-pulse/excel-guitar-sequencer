#!/usr/bin/env python3
"""
extract_vba_oletools.py
Excel マクロ（VBA）を .xlsm ファイルから抽出して保存します。
"""

import os
import sys
import argparse
from oletools.olevba import VBA_Parser

def sanitize(name: str) -> str:
    return "".join(c if (c.isalnum() or c in ('_', '.', '-')) else '_' for c in name)

def extract_vba(infile: str, outdir: str, encoding: str = 'utf-8'):
    if not os.path.exists(infile):
        print(f"エラー: 入力ファイルが見つかりません: {infile}")
        sys.exit(1)

    os.makedirs(outdir, exist_ok=True)
    parser = VBA_Parser(infile)
    try:
        if not parser.detect_vba_macros():
            print("VBA マクロは検出されませんでした。")
            return

        exported = 0
        for (filename, stream_path, vba_filename, vba_code) in parser.extract_macros():
            name_candidates = [vba_filename, filename, stream_path]
            base = next((c for c in name_candidates if c), None) or f"module_{exported}"
            base = sanitize(base)

            if not any(base.lower().endswith(ext) for ext in ('.bas', '.cls', '.frm', '.vba')):
                out_name = base + '.bas'
            else:
                out_name = base

            dest_path = os.path.join(outdir, out_name)
            i = 1
            while os.path.exists(dest_path):
                name_only, ext = os.path.splitext(out_name)
                dest_path = os.path.join(outdir, f"{name_only}_{i}{ext}")
                i += 1

            try:
                with open(dest_path, 'w', encoding=encoding, errors='replace') as f:
                    f.write(vba_code or '')
                print(f"抽出成功: {dest_path}")
                exported += 1
            except Exception as e:
                print(f"書き込み失敗 {dest_path}: {e}")

        print(f"完了: {exported} 個のモジュールを {outdir} に抽出しました。")
    finally:
        parser.close()

def main():
    ap = argparse.ArgumentParser(description="Extract VBA macros from Excel files using oletools")
    ap.add_argument("input", nargs="?", default="Excelギターシーケンサー.xlsm", help="入力ファイルパス (.xlsm)")
    ap.add_argument("-o", "--outdir", default="excel/vba_export", help="出力ディレクトリ（デフォルト: excel/vba_export）")
    ap.add_argument("--encoding", default="utf-8", help="出力文字コード（デフォルト: utf-8）")
    args = ap.parse_args()

    extract_vba(args.input, args.outdir, args.encoding)

if __name__ == "__main__":
    main()
