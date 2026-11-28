#!/usr/bin/env python3
"""スプレッドシート（Excel/CSV）の会議情報・議題を議事次第メールテンプレートに流し込む。

使い方:
    # Excelワークブック（シート「会議情報」「議題」を含む .xlsx）から生成
    python3 scripts/generate_agenda_email.py --workbook meeting_data.xlsx

    # CSV2ファイル（会議情報・議題を分けて管理）から生成
    python3 scripts/generate_agenda_email.py --info meeting_info.csv --items agenda_items.csv

出力先は省略時 output/<YYYYMMDD>_meeting_agenda.html。
ブラウザで開いて全選択→コピーし、メールソフトの本文に貼り付けて送信する。

入力フォーマットは scripts/sample_data/ のサンプルを参照。
"""
import argparse
import html
import sys
from pathlib import Path

from common import (
    date_prefix,
    format_datetime,
    load_workbook,
    make_record_mapper,
    normalize_month_day_key,
    parse_month_day,
    read_info_csv,
    read_info_sheet,
    read_records_csv,
    read_sheet_records,
    replace_field,
    replace_rows,
    require_sheets,
    validate_required,
)

SCRIPT_VERSION = "2026-11-28a"

REPO_ROOT = Path(__file__).resolve().parent.parent
DEFAULT_TEMPLATE = REPO_ROOT / "meeting_agenda_template.html"

REQUIRED_INFO_KEYS = ["年", "月日", "時間帯", "場所", "議長", "記録係", "出席者"]
OPTIONAL_INFO_KEYS = ["欠席者", "件名"]

# 議題シートの列名。「説明・論点」「資料/備考」は空欄可。
AGENDA_REQUIRED_COLUMNS = ["No", "議題", "担当", "想定時間（分）"]
AGENDA_OPTIONAL_COLUMNS = ["説明・論点", "資料/備考"]
AGENDA_COLUMNS = AGENDA_REQUIRED_COLUMNS + AGENDA_OPTIONAL_COLUMNS

ROW_TEMPLATE = """        <tr>
          <td align="center" style="font-size:13px; color:#1a1a1a; padding:12px 6px;{border}">{no}</td>
          <td style="font-size:13px; color:#1a1a1a; padding:12px 10px;{border}">
            {topic}{sub_lines}
          </td>
          <td style="font-size:13px; color:#1a1a1a; padding:12px 10px;{border}">{owner}</td>
          <td align="center" style="font-size:13px; color:#1a1a1a; padding:12px 6px;{border}">{minutes}分</td>
        </tr>"""
ROW_BORDER = " border-bottom:1px solid #eef0f2;"
SUB_LINE = '<br><span style="font-size:11px; color:#8a92a0; line-height:1.5;">{label}{text}</span>'


map_agenda_record = make_record_mapper(AGENDA_COLUMNS)


def read_workbook(path):
    wb = load_workbook(path)
    require_sheets(wb, "会議情報", "議題")
    info = read_info_sheet(wb["会議情報"])
    items = read_sheet_records(wb["議題"], "No", map_agenda_record, AGENDA_COLUMNS)
    return info, items


def build_agenda_rows(items):
    if not items:
        sys.exit("議題が1件もありません。")
    rows = []
    last = len(items) - 1
    for i, item in enumerate(items):
        missing = [k for k in AGENDA_REQUIRED_COLUMNS if not item.get(k)]
        if missing:
            sys.exit(f"議題の{i + 1}行目に不足があります: {', '.join(missing)}")

        sub_lines = ""
        note = (item.get("説明・論点") or "").strip()
        if note:
            sub_lines += SUB_LINE.format(label="", text=html.escape(note))
        material = (item.get("資料/備考") or "").strip()
        if material:
            sub_lines += SUB_LINE.format(label="資料/備考：", text=html.escape(material))

        minutes = str(item.get("想定時間（分）", "")).strip()
        if minutes.endswith("分"):
            minutes = minutes[:-1]

        rows.append(
            ROW_TEMPLATE.format(
                no=html.escape(item.get("No", "")),
                topic=html.escape(item.get("議題", "")),
                sub_lines=sub_lines,
                owner=html.escape(item.get("担当", "")),
                minutes=html.escape(minutes),
                border="" if i == last else ROW_BORDER,
            )
        )
    return "\n".join(rows)


def main():
    parser = argparse.ArgumentParser(
        description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter
    )
    parser.add_argument("--workbook", type=Path, help="会議情報・議題シートを含むExcelファイル(.xlsx)")
    parser.add_argument("--info", type=Path, help="会議情報CSVファイル（--items とセットで指定）")
    parser.add_argument("--items", type=Path, help="議題CSVファイル（--info とセットで指定）")
    parser.add_argument("--template", type=Path, default=DEFAULT_TEMPLATE, help="元になるHTMLテンプレート")
    parser.add_argument("--output", type=Path, help="出力先HTMLファイル（省略時は output/<YYYYMMDD>_meeting_agenda.html）")
    args = parser.parse_args()

    print(f"generate_agenda_email.py version {SCRIPT_VERSION}")

    if args.workbook:
        info, items = read_workbook(args.workbook)
    elif args.info and args.items:
        info = read_info_csv(args.info)
        items = read_records_csv(args.items, map_agenda_record, AGENDA_COLUMNS)
    else:
        parser.error("--workbook か、--info と --items の組み合わせのいずれかを指定してください。")

    info = normalize_month_day_key(info)
    validate_required(info, REQUIRED_INFO_KEYS)
    month, day = parse_month_day(info["月日"])

    title = info.get("件名") or f"【{info['年']}年{month}月度】定例会議"

    if not args.template.exists():
        sys.exit(f"テンプレートが見つかりません: {args.template}")
    text = args.template.read_text(encoding="utf-8")
    text = replace_field(text, "TITLE", title)
    text = replace_field(text, "DATETIME", format_datetime(info["年"], month, day, info["時間帯"]))
    text = replace_field(text, "PLACE", info["場所"])
    text = replace_field(text, "CHAIR", info["議長"])
    text = replace_field(text, "RECORDER", info["記録係"])
    text = replace_field(text, "ATTENDEES", info["出席者"])
    text = replace_field(text, "ABSENTEES", info.get("欠席者") or "なし")
    text = replace_rows(text, "ROWS:AGENDA", build_agenda_rows(items))

    output = args.output
    if output is None:
        output = REPO_ROOT / "output" / f"{date_prefix(info['年'], month, day)}_meeting_agenda.html"
    output.parent.mkdir(parents=True, exist_ok=True)
    output.write_text(text, encoding="utf-8")
    print(f"生成しました: {output}")


if __name__ == "__main__":
    main()
