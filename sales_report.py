#!/usr/bin/env python3
"""担当者ごとの売上CSVをまとめて集計し、月次会議用の report.txt を作る。

使い方:
  python sales_report.py 売上_佐藤.csv 売上_鈴木.csv -o report.txt
  python sales_report.py data/   # フォルダ内の *.csv をすべて読む
"""

import argparse
import csv
import io
import re
import sys
import unicodedata
from collections import Counter, defaultdict
from dataclasses import dataclass
from datetime import date, datetime
from decimal import ROUND_HALF_UP, Decimal, InvalidOperation
from pathlib import Path

COLUMNS = ("日付", "担当者", "商品名", "数量", "単価")

# UTF-8 を先に試す。cp932 はほとんどのバイト列をエラーなく通してしまうため、
# 逆順にすると UTF-8 のファイルが文字化けしたまま読めてしまう。
# Excel の「CSV」保存は Shift_JIS ではなく cp932（①や㈱を含む）なので cp932 で読む。
ENCODINGS = ("utf-8-sig", "cp932")

# 2026/1/5、2026-01-05、2026.1.5 に加え、Excel が付けがちな時刻部分も許容する
DATE_RE = re.compile(r"(\d{4})[/\-.](\d{1,2})[/\-.](\d{1,2})(?:\s+\d{1,2}:\d{2}(?::\d{2})?)?")


@dataclass
class Sale:
    day: date
    staff: str
    item: str
    qty: Decimal
    amount: Decimal


class SkipRow(Exception):
    def __init__(self, reason, value=""):
        super().__init__(reason)
        self.reason, self.value = reason, value.strip()


# ---------------------------------------------------------------- 読み込み

def read_csv_text(path):
    raw = path.read_bytes()
    for enc in ENCODINGS:
        try:
            return raw.decode(enc), enc
        except UnicodeDecodeError:
            continue
    raise ValueError("文字コードを判別できません（UTF-8 / Shift_JIS 以外の可能性）")


def to_number(value, label):
    # 全角数字・全角カンマ（Excel から手入力されたもの）を半角に寄せてから読む
    s = unicodedata.normalize("NFKC", value).replace(",", "").replace("円", "").strip()
    if not s:
        raise SkipRow(f"{label}が空欄")
    try:
        n = Decimal(s)
    except InvalidOperation:
        raise SkipRow(f"{label}が数値ではない", value)
    if not n.is_finite():
        raise SkipRow(f"{label}が数値ではない", value)
    return n


def to_date(value):
    s = unicodedata.normalize("NFKC", value).strip()
    if not s:
        raise SkipRow("日付が空欄")
    m = DATE_RE.fullmatch(s)
    if not m:
        raise SkipRow("日付の形式が不正", value)
    try:
        return date(*map(int, m.groups()[:3]))
    except ValueError:
        raise SkipRow("存在しない日付", value)


def clean_name(value):
    # 「佐藤 一郎」「佐藤　一郎」のような空白のゆれで別人・別商品として集計されないようにする
    return " ".join(value.replace("　", " ").split())


def parse_row(row, col):
    if not any(c.strip() for c in row):
        raise SkipRow("空行")

    def get(name):
        # 列数が足りない行（途中で切れた行）は空欄扱いにして、理由を出せるようにする
        i = col[name]
        return row[i] if i < len(row) else ""

    day = to_date(get("日付"))
    staff = clean_name(get("担当者"))
    item = clean_name(get("商品名"))
    if not staff:
        raise SkipRow("担当者が空欄")
    if not item:
        raise SkipRow("商品名が空欄")
    qty = to_number(get("数量"), "数量")
    price = to_number(get("単価"), "単価")
    return Sale(day, staff, item, qty, qty * price)


def load_sales(paths):
    sales, skipped, sources = [], [], []

    for path in paths:
        try:
            text, enc = read_csv_text(path)
        except (OSError, ValueError) as e:
            print(f"[警告] {path.name} を読めませんでした: {e}", file=sys.stderr)
            continue

        reader = csv.reader(io.StringIO(text))
        header = [h.strip() for h in next(reader, [])]
        missing = [c for c in COLUMNS if c not in header]
        if missing:
            print(f"[警告] {path.name} に必要な列がありません: {'、'.join(missing)}", file=sys.stderr)
            continue
        # 列の並び順は担当者ごとに違うことがあるので、見出し名で位置を引く
        col = {name: header.index(name) for name in COLUMNS}

        count = 0
        try:
            for row in reader:
                try:
                    sales.append(parse_row(row, col))
                    count += 1
                except SkipRow as e:
                    skipped.append((path.name, reader.line_num, e.reason, e.value))
        except csv.Error as e:
            # 閉じていない引用符などで以降が読めない場合も、そこまでの行は集計に使う
            print(f"[警告] {path.name} の{reader.line_num}行目以降を読めませんでした: {e}", file=sys.stderr)
        sources.append((path.name, enc, count))

    return sales, skipped, sources


# ---------------------------------------------------------------- 集計

def summarize(sales):
    months = defaultdict(Decimal)
    staff = defaultdict(lambda: defaultdict(Decimal))
    items = defaultdict(lambda: [Decimal(0), Decimal(0)])  # [数量, 金額]

    for s in sales:
        ym = (s.day.year, s.day.month)
        months[ym] += s.amount
        staff[s.staff][ym] += s.amount
        items[s.item][0] += s.qty
        items[s.item][1] += s.amount

    return dict(sorted(months.items())), staff, items


def change_rate(cur, prev):
    if prev is None or prev == 0:
        return "-"
    rate = (cur - prev) / prev * 100
    return f"{rate:+.1f}%"


# ---------------------------------------------------------------- 出力

def yen(n):
    return f"{n.quantize(Decimal(1), ROUND_HALF_UP):,}円"


def num(n):
    n = n.normalize()
    return f"{n:,.0f}" if n == n.to_integral() else f"{n:,}"


def width(s):
    # 表の桁揃えは文字数ではなく表示幅で数える。「×」「―」などの幅が曖昧な文字(A)も
    # 日本語環境の等幅フォント（MSゴシック等）では全角で表示されるので2桁とする。
    return sum(2 if unicodedata.east_asian_width(c) in "WFA" else 1 for c in s)


def table(header, rows, align):
    """align は列ごとに 'l' か 'r'。見出しの下に罫線を引いた桁揃え表を行のリストで返す。"""
    cols = list(zip(header, *rows))
    widths = [max(width(c) for c in col) for col in cols]

    def line(cells):
        out = []
        for c, w, a in zip(cells, widths, align):
            pad = " " * (w - width(c))
            out.append(pad + c if a == "r" else c + pad)
        return "  " + "  ".join(out).rstrip()

    rule = "  " + "-" * (sum(widths) + 2 * (len(widths) - 1))
    return [line(header), rule] + [line(r) for r in rows]


def bar(value, max_value, cells=20):
    """構成比を ■ の本数で表す簡易グラフ。最大の行が cells 本になる。"""
    if max_value <= 0:
        return ""
    filled = int((value / max_value * cells).quantize(Decimal(1), ROUND_HALF_UP))
    return "■" * filled + "□" * (cells - filled)


def ym_label(ym, short=False):
    return f"{ym[1]}月" if short else f"{ym[0]}年{ym[1]}月"


def render_report(sales, skipped, sources, top):
    months, staff, items = summarize(sales)
    total = sum(months.values())

    def share(a):
        return f"{a / total * 100:.1f}%" if total else "-"

    yms = list(months)
    # 年をまたぐ場合だけ担当者表の見出しに年を付ける
    short = len({y for y, _ in yms}) == 1
    enc_label = {"utf-8-sig": "UTF-8", "cp932": "Shift_JIS"}

    out = ["売上集計レポート", "=" * 64, ""]
    summary = [
        ("対象期間", f"{ym_label(yms[0])} 〜 {ym_label(yms[-1])}"),
        ("総売上", f"{yen(total)}（税抜）"),
        ("集計行数", f"{len(sales):,}行"),
        ("担当者", f"{len(staff)}名"),
        ("商品数", f"{len(items)}点"),
        ("集計元", "、".join(f"{n}（{enc_label[e]}・{c:,}行）" for n, e, c in sources)),
        ("作成日時", f"{datetime.now():%Y-%m-%d %H:%M}"),
    ]
    for k, v in summary:
        out.append(f"  {k} : {v}")
    out.append("")
    out.append("  ※金額はすべて税抜（数量×単価）です。")

    out += ["", "■ 月別売上", ""]
    rows, prev = [], None
    for ym, amt in months.items():
        rows.append([ym_label(ym), yen(amt), change_rate(amt, prev)])
        prev = amt
    rows.append(["合計", yen(total), ""])
    out += table(["月", "売上金額", "前月比"], rows, "lrr")

    out += ["", "■ 担当者別売上", ""]
    ranked = sorted(staff.items(), key=lambda kv: -sum(kv[1].values()))
    rows = []
    for name, by_ym in ranked:
        sub = sum(by_ym.values())
        rows.append([name] + [yen(by_ym.get(ym, Decimal(0))) for ym in yms] + [yen(sub), share(sub)])
    rows.append(["合計"] + [yen(months[ym]) for ym in yms] + [yen(total), share(total)])
    header = ["担当者"] + [ym_label(ym, short) for ym in yms] + ["合計", "構成比"]
    out += table(header, rows, "l" + "r" * (len(yms) + 2))
    out.append("")
    top_sub = sum(ranked[0][1].values()) if ranked else Decimal(0)
    for name, by_ym in ranked:
        sub = sum(by_ym.values())
        out.append(f"  {name}  {bar(sub, top_sub)}  {share(sub)}")

    out += ["", f"■ 商品別ランキング（売上金額 上位{top}件）", ""]
    # 同額のときは商品名順にして、実行のたびに順位が入れ替わらないようにする
    ranked_items = sorted(items.items(), key=lambda kv: (-kv[1][1], kv[0]))[:top]
    rows = [[str(i), name, num(q), yen(a), share(a)]
            for i, (name, (q, a)) in enumerate(ranked_items, 1)]
    out += table(["順位", "商品名", "数量", "売上金額", "構成比"], rows, "rlrrr")

    out += ["", f"■ 読み飛ばした行 : {len(skipped)}行", ""]
    if skipped:
        counts = Counter(r for _, _, r, _ in skipped).most_common()
        out += table(["理由", "行数"], [[r, f"{n}行"] for r, n in counts], "lr")
        out.append("")
        out += table(["ファイル", "行", "理由", "入力値"],
                     [[f, str(ln), r, v] for f, ln, r, v in skipped], "lrll")
        out.append("")
        out.append("  ※読み飛ばした行は集計に含まれていません。入力値を確認して直すと、次回から集計されます。")
    else:
        out.append("  なし（すべての行を集計しました）")

    return "\n".join(out) + "\n"


# ---------------------------------------------------------------- main

def collect_paths(args):
    paths = []
    for a in args:
        p = Path(a)
        paths += sorted(p.glob("*.csv")) if p.is_dir() else [p]
    return paths


def main():
    ap = argparse.ArgumentParser(description="売上CSVを集計して report.txt を作成します。")
    ap.add_argument("inputs", nargs="+", help="売上CSVファイル、またはCSVの入ったフォルダ")
    ap.add_argument("-o", "--output", default="report.txt", help="出力先（既定: report.txt）")
    ap.add_argument("--top", type=int, default=10, help="商品ランキングの件数（既定: 10）")
    args = ap.parse_args()

    sales, skipped, sources = load_sales(collect_paths(args.inputs))
    if not sales:
        print("集計できる行が1件もありませんでした。", file=sys.stderr)
        return 1

    report = render_report(sales, skipped, sources, args.top)
    Path(args.output).write_text(report, encoding="utf-8")

    print(f"{args.output} を作成しました（集計 {len(sales):,}行 / 読み飛ばし {len(skipped)}行）")
    if skipped:
        print("読み飛ばした行の内訳はレポート末尾を確認してください。")
    return 0


if __name__ == "__main__":
    sys.exit(main())
