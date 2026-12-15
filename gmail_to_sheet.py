#!/usr/bin/env python3
"""
Gmail → スプレッドシート転記ツール
==================================

フォルダ内のメールファイル（.eml）をまとめて読み込み、
受信日・差出人・件名・注文番号・金額を1つのスプレッドシートに転記します。

使い方:
    python gmail_to_sheet.py <メールフォルダ> [--output 転記結果.xlsx]

Gmail から .eml を取り出す方法:
    Gmail の画面でメールを開き、右上の「︙」→「メッセージをダウンロード」
    を選ぶと .eml ファイルが保存できます。複数件を同じフォルダに入れて
    このツールに渡すだけです。

対応するメールの形:
    - 件名と本文から分類を自動で判定します
      （注文確認 / 領収書・支払い / 配送通知 / その他）
    - 金額は「合計 ¥12,800」「12,800円」のような表記から拾います
    - 注文番号・受注番号・予約番号があれば一緒に転記します
    - 金額のないメール（配送通知など）も行として残し、金額は空欄にします

出力:
    - 転記結果.xlsx（「転記一覧」「分類別集計」の2シート）
    - 転記結果.csv（転記一覧と同じ内容）
"""

import argparse
import csv
import re
import sys
from email import policy
from email.parser import BytesParser
from email.utils import parseaddr, parsedate_to_datetime
from pathlib import Path

import openpyxl

# 注文番号として拾う表記
ORDER_RE = re.compile(r"(?:注文番号|受注番号|予約番号|オーダー番号|注文ID)\s*[:：]\s*([A-Za-z0-9][A-Za-z0-9\-]{4,})")

# 分類の判定ルール（件名・本文に含まれる言葉で判定）
CATEGORY_RULES = [
    ("注文確認", ("ご注文ありがとう", "注文を確認", "注文を受け付け", "注文が確定", "ご注文内容")),
    ("領収書・支払い", ("領収書", "お支払いが完了", "決済が完了", "請求書", "ご利用明細", "お支払い金額")),
    ("配送通知", ("発送しました", "配送中", "お届け予定", "配達が完了", "出荷しました", "追跡番号")),
]


def _classify(subject: str, body: str) -> str:
    """件名と本文から分類を判定する。"""
    text = f"{subject}\n{body}"
    for category, keywords in CATEGORY_RULES:
        if any(k in text for k in keywords):
            return category
    return "その他"


def _pick_amount(body: str):
    """本文から金額を拾う。「合計」付きの金額を優先し、なければ最初の金額。

    拾う表記は「合計 ¥12,800」と「12,800円」の両方。
    戻り値: 金額（int）または None（金額が見つからない場合）。
    """
    amounts = []
    for line in body.splitlines():
        has_total = any(k in line for k in ("合計", "請求金額", "お支払い金額", "ご利用金額"))
        for m in re.finditer(r"[¥￥]\s*([0-9]{1,3}(?:,[0-9]{3})*|[0-9]+)", line):
            amounts.append((has_total, int(m.group(1).replace(",", ""))))
        for m in re.finditer(r"([0-9]{1,3}(?:,[0-9]{3})+|[0-9]+)\s*円", line):
            amounts.append((has_total, int(m.group(1).replace(",", ""))))
    if not amounts:
        return None
    # 「合計」付きの金額があればそれを、なければ最大の金額を使う
    # （送料や手数料の内訳より合計を優先するため）
    totals = [v for total, v in amounts if total]
    return max(totals) if totals else max(v for _, v in amounts)


def _pick_order_no(body: str) -> str:
    """本文から注文番号・受注番号などを拾う。なければ空文字。"""
    m = ORDER_RE.search(body)
    return m.group(1) if m else ""


def read_mail(path: Path) -> dict:
    """メール1ファイルを読み、転記する項目を返す。"""
    with open(path, "rb") as f:
        msg = BytesParser(policy=policy.default).parse(f)

    subject = str(msg["Subject"] or "")
    sender = parseaddr(str(msg["From"] or ""))[1] or str(msg["From"] or "")
    try:
        received = parsedate_to_datetime(str(msg["Date"])).strftime("%Y-%m-%d %H:%M")
    except (TypeError, ValueError):
        received = str(msg["Date"] or "")

    body_part = msg.get_body(preferencelist=("plain",))
    body = body_part.get_content() if body_part is not None else ""

    return {
        "file": path.name,
        "date": received,
        "sender": sender,
        "subject": subject,
        "category": _classify(subject, body),
        "order_no": _pick_order_no(body),
        "amount": _pick_amount(body),
    }


def collect(folder: Path) -> list[dict]:
    """フォルダ内の全 .eml を読み、転記行を1リストにまとめる。"""
    files = sorted(folder.glob("*.eml"))
    if not files:
        print(f"エラー: {folder} に .eml ファイルがありません", file=sys.stderr)
        sys.exit(1)
    rows = []
    for path in files:
        row = read_mail(path)
        amount = f"{row['amount']:,}円" if row["amount"] is not None else "金額なし"
        print(f"読込: {path.name}（{row['category']}・{amount}）")
        rows.append(row)
    return rows


def write_outputs(rows: list[dict], out_xlsx: Path, out_csv: Path):
    """転記一覧と分類別集計を xlsx と csv に書き出す。"""
    out_xlsx.parent.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "転記一覧"
    headers = ["ファイル", "受信日", "差出人", "件名", "分類", "注文番号", "金額"]
    ws.append(headers)
    for r in rows:
        ws.append([r["file"], r["date"], r["sender"], r["subject"],
                   r["category"], r["order_no"], r["amount"]])
    total = sum(r["amount"] for r in rows if r["amount"] is not None)
    ws.append(["", "", "", "", "", "合計", total])
    for col, width in zip("ABCDEFG", (32, 17, 28, 34, 14, 16, 12)):
        ws.column_dimensions[col].width = width

    ws2 = wb.create_sheet("分類別集計")
    ws2.append(["分類", "件数", "合計金額"])
    by_cat: dict[str, list] = {}
    for r in rows:
        by_cat.setdefault(r["category"], []).append(r["amount"] or 0)
    for cat, amounts in by_cat.items():
        ws2.append([cat, len(amounts), sum(amounts)])
    ws2.append(["合計", len(rows), total])
    for col, width in zip("ABC", (16, 8, 14)):
        ws2.column_dimensions[col].width = width
    wb.save(out_xlsx)

    with open(out_csv, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f)
        writer.writerow(headers)
        for r in rows:
            writer.writerow([r["file"], r["date"], r["sender"], r["subject"],
                             r["category"], r["order_no"], r["amount"]])
        writer.writerow(["", "", "", "", "", "合計", total])

    known = sum(1 for r in rows if r["amount"] is not None)
    print(f"出力: {out_xlsx}（{len(rows)}件、金額あり {known}件、合計 {total:,.0f}円）")
    print(f"出力: {out_csv}")


def main():
    parser = argparse.ArgumentParser(description="Gmail → スプレッドシート転記ツール")
    parser.add_argument("folder", help="メールファイル（.eml）の入ったフォルダ")
    parser.add_argument("--output", default="転記結果.xlsx",
                        help="出力する Excel ファイル名（既定: 転記結果.xlsx）")
    args = parser.parse_args()

    folder = Path(args.folder)
    if not folder.is_dir():
        print(f"エラー: {folder} はフォルダではありません", file=sys.stderr)
        sys.exit(1)

    rows = collect(folder)
    out_xlsx = Path(args.output)
    out_csv = out_xlsx.with_suffix(".csv")
    write_outputs(rows, out_xlsx, out_csv)


if __name__ == "__main__":
    main()
