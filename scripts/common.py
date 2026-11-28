"""CSV/Excel からHTMLテンプレートへ値を差し込むスクリプト群の共通処理。

各 generate_*.py から `from common import ...` で使う（scripts/ フォルダ内に置いたまま実行する）。

テンプレート側の目印:
    <!--F:キー-->値<!--/F-->                 … replace_field() で値を差し替える
    <!--ROWS:名前:START--> ... <!--ROWS:名前:END-->  … replace_rows() で間を丸ごと差し替える
"""
import csv
import datetime
import html
import re
import sys
import unicodedata

WEEKDAY_JA = ["月", "火", "水", "木", "金", "土", "日"]

# 「月日」の項目名として区切り文字だけ違う表記（月/日、月ノ日、月・日 など）を許容する。
MONTH_DAY_SEPARATORS = "/\\-ノ・　 "

MONTH_DAY_VALUE_RE = re.compile(r"(\d{1,2})\s*[/\-月]\s*(\d{1,2})")


# ---------------------------------------------------------------
# 読み込み
# ---------------------------------------------------------------

def cell_to_str(value):
    """Excelセルの値を文字列化する。

    - 整数値扱いの小数（5.0など）は末尾の.0を除く。
    - 「8/28」のように入力してExcelが自動で日付型に変換したセルは
      "8/28" 形式のテキストに戻す（parse_month_dayが読める形にする）。
    """
    if value is None:
        return ""
    if isinstance(value, (datetime.datetime, datetime.date)):
        return f"{value.month}/{value.day}"
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def normalize_column(text):
    """列見出しの全角/半角括弧・空白の違いを吸収して比較できる形にする。"""
    text = unicodedata.normalize("NFKC", str(text)).strip()
    for ch in "（）() 　":
        text = text.replace(ch, "")
    return text


def make_record_mapper(columns):
    """{見出しテキスト: 値} を正規の列名（columns）にマッピングする関数を返す。"""
    lookup = {normalize_column(c): c for c in columns}

    def mapper(raw):
        mapped = {}
        for key, value in raw.items():
            canonical = lookup.get(normalize_column(key))
            if canonical:
                mapped[canonical] = value
        return {
            k: (str(mapped[k]).strip() if mapped.get(k) is not None else "")
            for k in columns
        }

    return mapper


def read_info_csv(path):
    """「項目,内容」形式のCSVを {項目: 内容} として読む。"""
    info = {}
    with open(path, encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f)
        for row in reader:
            if not row.get("項目"):
                continue
            info[row["項目"].strip()] = (row.get("内容") or "").strip()
    return info


def read_records_csv(path, mapper, columns):
    """明細CSVを読み、すべて空欄の行を除いたレコードのリストを返す。"""
    records = []
    with open(path, encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f)
        for row in reader:
            record = mapper(row)
            if not any(record.get(k) for k in columns):
                continue
            records.append(record)
    return records


def load_workbook(path):
    try:
        import openpyxl
    except ImportError:
        sys.exit(
            "xlsxファイルを読むには openpyxl が必要です。`pip install openpyxl` を実行してください。"
        )
    return openpyxl.load_workbook(path, data_only=True)


def require_sheets(wb, *names):
    for name in names:
        if name not in wb.sheetnames:
            sys.exit(f"シート「{name}」が見つかりません。")


def read_info_sheet(ws):
    """「項目 / 内容」の2列シート（1行目は見出し）を {項目: 内容} として読む。"""
    info = {}
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row or row[0] is None:
            continue
        key, value = row[0], row[1] if len(row) > 1 else None
        info[cell_to_str(key)] = cell_to_str(value)
    return info


def find_header_row(ws, first_column_name, scan_limit=20):
    """A列が first_column_name と一致する行を見出し行として探す。"""
    limit = min(scan_limit, ws.max_row)
    for row_num, row in enumerate(
        ws.iter_rows(min_row=1, max_row=limit, values_only=True), start=1
    ):
        if row and unicodedata.normalize("NFKC", cell_to_str(row[0])).strip().lower() == first_column_name.lower():
            return row_num, [cell_to_str(c) for c in row]
    return None, None


def read_sheet_records(ws, first_column_names, mapper, columns):
    """first_column_names に列挙した候補のいずれかがA列に現れる行を見出し行とみなす。"""
    if isinstance(first_column_names, str):
        first_column_names = [first_column_names]
    header_row_index = header = None
    for name in first_column_names:
        header_row_index, header = find_header_row(ws, name)
        if header is not None:
            break
    if header is None:
        candidates = "」「".join(first_column_names)
        sys.exit(
            f'シート「{ws.title}」で見出し行（A列が「{candidates}」のいずれかの行）が見つかりません。'
        )
    records = []
    for row in ws.iter_rows(min_row=header_row_index + 1, values_only=True):
        if not row or all(v is None for v in row):
            continue
        raw = {header[i]: cell_to_str(row[i]) for i in range(min(len(header), len(row)))}
        record = mapper(raw)
        if not any(record.get(k) for k in columns):
            continue
        records.append(record)
    return records


# ---------------------------------------------------------------
# 項目名・日付
# ---------------------------------------------------------------

def strip_separators(text):
    for ch in MONTH_DAY_SEPARATORS:
        text = text.replace(ch, "")
    return text


def normalize_month_day_key(info, key="月日"):
    """「月/日」「月ノ日」のように書き方が違う項目名を key（既定は「月日」）に寄せる。

    key が「月日」の場合は、項目名が「月」だけのものも受け付ける。
    """
    if key in info:
        return info
    for k in list(info):
        if strip_separators(k) == key:
            info[key] = info[k]
            return info
    bare = key[: -len("月日")] + "月" if key.endswith("月日") else None
    if bare and bare in info:
        info[key] = info[bare]
    return info


def validate_required(info, required_keys, label="会議情報"):
    missing = [k for k in required_keys if not info.get(k)]
    if missing:
        found = ", ".join(repr(k) for k in info.keys()) or "(1件も読み取れませんでした)"
        sys.exit(
            f"{label}に不足があります: {', '.join(missing)}\n"
            f"読み取れた項目名: {found}"
        )


def parse_month_day(value, label="月日"):
    """「9/10」「9-10」「9月10日」など、月日の数字が読み取れる形式から (月, 日) を取り出す。"""
    text = str(value).strip()
    m = MONTH_DAY_VALUE_RE.search(text)
    if m:
        return int(m.group(1)), int(m.group(2))
    sys.exit(
        f"「{label}」の値が正しくありません: {value!r}。"
        "「9/10」または「9月10日」のように月と日の数字を入力してください。"
    )


def make_date(year, month, day):
    try:
        return datetime.date(int(year), month, day)
    except (TypeError, ValueError):
        sys.exit(f"「年」の値が正しくありません（年={year!r}）。")


def weekday_ja(d):
    return WEEKDAY_JA[d.weekday()]


def format_datetime(year, month, day, time_range):
    """2026年9月10日（木）　14:00〜15:00 の形にする。"""
    d = make_date(year, month, day)
    return f"{year}年{month}月{day}日（{weekday_ja(d)}）　{time_range}"


def date_prefix(year, month, day):
    return f"{year}{str(month).zfill(2)}{str(day).zfill(2)}"


# ---------------------------------------------------------------
# テンプレート差し込み
# ---------------------------------------------------------------

def replace_field(text, key, value, raw_html=False):
    """<!--F:key-->…<!--/F--> の間を value に差し替える（全箇所）。

    raw_html=True のときはエスケープせずに差し込む（URLの & など、呼び出し側でエスケープ済みの場合）。
    """
    pattern = re.compile(r"(<!--F:%s-->)(.*?)(<!--/F-->)" % re.escape(key), re.DOTALL)
    if not pattern.search(text):
        sys.exit(f"テンプレートにマーカー <!--F:{key}--> が見つかりません。")
    value = value if raw_html else html.escape(value)
    return pattern.sub(lambda m: m.group(1) + value + m.group(3), text)


def replace_rows(text, marker, rows_html):
    """<!--marker:START-->…<!--marker:END--> の間を rows_html に差し替える。"""
    pattern = re.compile(
        r"(<!--%s:START-->)(.*?)(<!--%s:END-->)" % (re.escape(marker), re.escape(marker)),
        re.DOTALL,
    )
    if not pattern.search(text):
        sys.exit(f"テンプレートにマーカー <!--{marker}:START--> が見つかりません。")
    return pattern.sub(lambda m: m.group(1) + "\n" + rows_html + "\n" + m.group(3), text)
