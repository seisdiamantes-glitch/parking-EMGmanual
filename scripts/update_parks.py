#!/usr/bin/env python3
"""駐車場マスタ（scripts/data/parks.csv）を、物件一覧を持つHTMLにまとめて反映する。

対象ファイル:
    parking_quick_access.html … 駐車場マニュアル クイックアクセス
    emergency_notice.html     … 緊急通達（緊急要請フォーム）

使い方:
    # CSVの内容を2つのHTMLに書き込む
    python3 scripts/update_parks.py

    # 書き込まずに、HTMLがCSVと一致しているかだけ確認する（違えば終了コード1）
    python3 scripts/update_parks.py --check

    # 別のCSVやExcel（シート「駐車場」）を使う
    python3 scripts/update_parks.py --csv my_parks.csv
    python3 scripts/update_parks.py --workbook parks.xlsx

CSVの列は「ID,物件名」。行の順番がそのままボタンの並び順になる。
IDは画面内の選択に使う英数字（park、park2 など）。一度決めたら変えない。
"""
import argparse
import re
import sys
from pathlib import Path

from common import (
    load_workbook,
    make_record_mapper,
    read_records_csv,
    read_sheet_records,
    require_sheets,
)

SCRIPT_VERSION = "2026-11-28a"

REPO_ROOT = Path(__file__).resolve().parent.parent
DEFAULT_CSV = REPO_ROOT / "scripts" / "data" / "parks.csv"
SHEET_NAME = "駐車場"
TARGETS = [
    REPO_ROOT / "parking_quick_access.html",
    REPO_ROOT / "emergency_notice.html",
]

PARK_COLUMNS = ["ID", "物件名"]
map_park_record = make_record_mapper(PARK_COLUMNS)

PARKS_BLOCK_RE = re.compile(r"(const parks = \[\n)(.*?)(^\];)", re.DOTALL | re.MULTILINE)
ID_RE = re.compile(r"^[A-Za-z][A-Za-z0-9_-]*$")


def js_string(text):
    return "'" + text.replace("\\", "\\\\").replace("'", "\\'") + "'"


def load_parks(args):
    if args.workbook:
        wb = load_workbook(args.workbook)
        require_sheets(wb, SHEET_NAME)
        parks = read_sheet_records(wb[SHEET_NAME], "ID", map_park_record, PARK_COLUMNS)
    else:
        parks = read_records_csv(args.csv, map_park_record, PARK_COLUMNS)
    if not parks:
        sys.exit("駐車場が1件もありません。")
    seen = set()
    for i, park in enumerate(parks, start=1):
        pid, name = park["ID"], park["物件名"]
        if not pid or not name:
            sys.exit(f"{i}行目: 「ID」と「物件名」の両方を入力してください。")
        if not ID_RE.match(pid):
            sys.exit(f"{i}行目: IDは英字で始まる英数字にしてください（例：park4）: {pid!r}")
        if pid in seen:
            sys.exit(f"{i}行目: IDが重複しています: {pid!r}")
        seen.add(pid)
    return parks


def build_block(parks):
    return "".join(
        f"  {{ id: {js_string(p['ID'])}, name: {js_string(p['物件名'])} }},\n" for p in parks
    )


def main():
    parser = argparse.ArgumentParser(
        description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter
    )
    parser.add_argument("--csv", type=Path, default=DEFAULT_CSV, help="駐車場マスタCSV（ID,物件名）")
    parser.add_argument("--workbook", type=Path, help=f"シート「{SHEET_NAME}」を含むExcelファイル(.xlsx)")
    parser.add_argument("--check", action="store_true", help="書き込まずに一致しているかだけ確認する")
    args = parser.parse_args()

    print(f"update_parks.py version {SCRIPT_VERSION}")
    parks = load_parks(args)
    block = build_block(parks)

    out_of_date = []
    for path in TARGETS:
        text = path.read_text(encoding="utf-8")
        m = PARKS_BLOCK_RE.search(text)
        if not m:
            sys.exit(f"{path.name} に「const parks = [」〜「];」のブロックが見つかりません。")
        if m.group(2) == block:
            print(f"変更なし: {path.name}")
            continue
        out_of_date.append(path.name)
        if args.check:
            print(f"CSVと違います: {path.name}")
            continue
        text = text[: m.start(2)] + block + text[m.end(2):]
        path.write_text(text, encoding="utf-8")
        print(f"更新しました: {path.name}（{len(parks)}件）")

    if args.check and out_of_date:
        sys.exit(1)


if __name__ == "__main__":
    main()
