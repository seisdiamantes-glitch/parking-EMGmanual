#!/usr/bin/env python3
"""スプレッドシート（Excel/CSV）の発令内容を安否確認メールテンプレートに流し込む。

使い方:
    # CSV（「項目,内容」の2列）から生成
    python3 scripts/generate_safety_check_email.py --info safety_check.csv

    # Excelワークブック（シート「安否確認」を含む .xlsx）から生成
    python3 scripts/generate_safety_check_email.py --workbook safety_check.xlsx

出力先は省略時、リポジトリ直下の <発信日YYYYMMDD>_emergency-<号数2桁>.html
（例：20260824_emergency-02.html）。GitHub Pages でそのまま公開できる場所に置く。
このとき「緊急対応の窓」（emergency_portal.html）の安否確認サイトのリンクも今回の号に
書き換える（--no-portal で書き換えない）。
ブラウザで開いて全選択→コピーし、メールソフトの本文に貼り付けて送信する。

入力フォーマットは scripts/sample_data/safety_check.csv を参照。
"""
import argparse
import html
import re
import sys
from pathlib import Path

from common import (
    load_workbook,
    make_date,
    normalize_month_day_key,
    parse_month_day,
    read_info_csv,
    read_info_sheet,
    replace_field,
    require_sheets,
    validate_required,
)

SCRIPT_VERSION = "2026-11-28b"

REPO_ROOT = Path(__file__).resolve().parent.parent
DEFAULT_TEMPLATE = REPO_ROOT / "safety_check_template.html"
PORTAL = REPO_ROOT / "emergency_portal.html"
SHEET_NAME = "安否確認"

REQUIRED_KEYS = ["号数", "年", "発信月日", "発信時刻", "発生事象", "状況説明", "本日の勤務", "回答期限"]
OPTIONAL_KEYS = ["補足の記入例", "フォームURL", "回答項目ID"]

COMPANY = "日本タウンマネージメント株式会社"

# Googleフォームの事前入力リンク（…/viewform?usp=pp_url&entry.123=回答）を見つける。
FORM_LINK_RE = re.compile(
    r'href="(https://docs\.google\.com/forms/[^"?]+)\?usp=pp_url&amp;(entry\.\d+)=([^"]*)"'
)
# 緊急対応の窓（emergency_portal.html）の「安否確認サイト」カードのリンクと説明文。
PORTAL_LINK_RE = re.compile(r'(href="[^"]*/)(\d{8}_emergency-(\d+)\.html)(")')
PORTAL_SUB_RE = re.compile(r"\d{8}_emergency-\d+\.html（最新版・第\d+号）")
TIME_RE = re.compile(r"^\s*(\d{1,2})\s*[:：時]\s*(\d{1,2})?\s*分?\s*$")


def read_input(args, parser):
    if args.workbook:
        wb = load_workbook(args.workbook)
        require_sheets(wb, SHEET_NAME)
        return read_info_sheet(wb[SHEET_NAME])
    if args.info:
        return read_info_csv(args.info)
    parser.error("--info か --workbook のいずれかを指定してください。")


def parse_issue_no(value):
    digits = re.sub(r"\D", "", str(value))
    if not digits:
        sys.exit(f"「号数」の値が正しくありません: {value!r}。「2」のように数字で入力してください。")
    return int(digits)


def parse_time(value):
    """「6:00」「06：00」「6時」などを (時, 分) にする。"""
    m = TIME_RE.match(str(value))
    if not m:
        sys.exit(f"「発信時刻」の値が正しくありません: {value!r}。「6:00」のように入力してください。")
    hour, minute = int(m.group(1)), int(m.group(2) or 0)
    if not (0 <= hour <= 23 and 0 <= minute <= 59):
        sys.exit(f"「発信時刻」の値が正しくありません: {value!r}。")
    return hour, minute


def normalize_form_base(url):
    """フォームの共有URL（…/viewform?… など）から …/viewform までを取り出す。"""
    url = url.strip().split("?", 1)[0]
    if not url.startswith("https://docs.google.com/forms/"):
        sys.exit(f"「フォームURL」はGoogleフォームのURLを入力してください: {url!r}")
    if not url.endswith("/viewform"):
        url = url.rstrip("/")
        url = re.sub(r"/(edit|formResponse)$", "", url) + "/viewform"
    return url


def replace_form_links(text, form_base, entry_id):
    """3つの回答ボタンのリンク先を、指定のフォーム・項目IDに付け替える（回答値はそのまま）。"""
    if not form_base and not entry_id:
        return text
    if entry_id:
        entry_id = entry_id.strip()
        if not entry_id.startswith("entry."):
            entry_id = "entry." + entry_id
        if not re.fullmatch(r"entry\.\d+", entry_id):
            sys.exit(f"「回答項目ID」は「entry.1234567890」の形で入力してください: {entry_id!r}")

    def sub(m):
        base = form_base or m.group(1)
        entry = entry_id or m.group(2)
        return f'href="{html.escape(base)}?usp=pp_url&amp;{entry}={m.group(3)}"'

    text, count = FORM_LINK_RE.subn(sub, text)
    if count == 0:
        sys.exit("テンプレートに回答フォームのリンクが見つかりません。")
    return text


def update_portal(filename, issue_no):
    """緊急対応の窓の「安否確認サイト」を、今回生成した号へのリンクに差し替える。"""
    if not PORTAL.exists():
        print(f"緊急対応の窓が見つからないため、リンクは更新していません: {PORTAL.name}")
        return
    text = PORTAL.read_text(encoding="utf-8")
    links = PORTAL_LINK_RE.findall(text)
    if len(links) != 1 or not PORTAL_SUB_RE.search(text):
        print(f"{PORTAL.name} の安否確認サイトのリンクが見つからない（または複数ある）ため、更新していません。")
        return
    current_file, current_no = links[0][1], int(links[0][2])
    if current_file == filename:
        print(f"緊急対応の窓は既に {filename} を指しています。")
        return
    if issue_no < current_no:
        print(
            f"緊急対応の窓は第{current_no}号（{current_file}）を指しており、今回の第{issue_no}号より新しいため、"
            "リンクは更新していません。"
        )
        return
    text = PORTAL_LINK_RE.sub(lambda m: m.group(1) + filename + m.group(4), text)
    text = PORTAL_SUB_RE.sub(f"{filename}（最新版・第{issue_no}号）", text)
    PORTAL.write_text(text, encoding="utf-8")
    print(f"緊急対応の窓のリンクを更新しました: {current_file} → {filename}")


def main():
    parser = argparse.ArgumentParser(
        description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter
    )
    parser.add_argument("--info", type=Path, help="安否確認の発令内容CSV（項目,内容）")
    parser.add_argument("--workbook", type=Path, help=f"シート「{SHEET_NAME}」を含むExcelファイル(.xlsx)")
    parser.add_argument("--template", type=Path, default=DEFAULT_TEMPLATE, help="元になるHTMLテンプレート")
    parser.add_argument(
        "--output", type=Path, help="出力先HTMLファイル（省略時はリポジトリ直下の YYYYMMDD_emergency-NN.html）"
    )
    parser.add_argument(
        "--no-portal",
        action="store_true",
        help="緊急対応の窓（emergency_portal.html）のリンクを更新しない",
    )
    args = parser.parse_args()

    print(f"generate_safety_check_email.py version {SCRIPT_VERSION}")

    info = normalize_month_day_key(read_input(args, parser), "発信月日")
    validate_required(info, REQUIRED_KEYS, label="安否確認の入力")

    issue_no = parse_issue_no(info["号数"])
    month, day = parse_month_day(info["発信月日"], label="発信月日")
    make_date(info["年"], month, day)  # 日付として正しいか確認
    hour, minute = parse_time(info["発信時刻"])
    issued_at = f"{info['年']}.{month:02d}.{day:02d} {hour:02d}:{minute:02d}"

    if not args.template.exists():
        sys.exit(f"テンプレートが見つかりません: {args.template}")
    text = args.template.read_text(encoding="utf-8")

    title = f"【緊急通達】安否確認のご連絡（第{issue_no}号）｜{COMPANY}"
    text, n = re.subn(r"<title>.*?</title>", lambda m: f"<title>{html.escape(title)}</title>", text, count=1)
    if n == 0:
        sys.exit("テンプレートに <title> が見つかりません。")

    text = replace_field(text, "ISSUE_NO", str(issue_no))
    text = replace_field(text, "ISSUED_AT", issued_at)
    text = replace_field(text, "SUMMARY", info["状況説明"])
    text = replace_field(text, "EVENT", info["発生事象"])
    text = replace_field(text, "WORK", info["本日の勤務"])
    text = replace_field(text, "DEADLINE", info["回答期限"])
    if info.get("補足の記入例"):
        text = replace_field(text, "NOTE_EXAMPLE", info["補足の記入例"])

    form_base = normalize_form_base(info["フォームURL"]) if info.get("フォームURL") else ""
    text = replace_form_links(text, form_base, info.get("回答項目ID", ""))

    output = args.output
    if output is None:
        output = REPO_ROOT / f"{info['年']}{month:02d}{day:02d}_emergency-{issue_no:02d}.html"
    output.parent.mkdir(parents=True, exist_ok=True)
    output.write_text(text, encoding="utf-8")
    print(f"件名: {title.split('｜')[0]}")
    print(f"生成しました: {output}")

    # 公開場所（リポジトリ直下）に出力したときだけ、緊急対応の窓のリンクも最新号に合わせる。
    if not args.no_portal and output.resolve().parent == REPO_ROOT:
        update_portal(output.name, issue_no)


if __name__ == "__main__":
    main()
