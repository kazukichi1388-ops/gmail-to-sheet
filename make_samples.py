#!/usr/bin/env python3
"""サンプルメール（.eml）4件を作るスクリプト。

すべて架空の内容です。形式のバリエーション確認用。
"""

from email.message import EmailMessage
from pathlib import Path

OUT = Path(__file__).parent / "sample_mails"
OUT.mkdir(exist_ok=True)

SAMPLES = [
{
"file": "2026-12-02_注文確認_サンプルストア.eml",
"from": "サンプルストア <order@example-shop.jp>",
"to": "kazukichi1388@gmail.com",
"subject": "サンプルストア：ご注文ありがとうございます",
"date": "Tue, 02 Dec 2026 10:15:00 +0900",
"body": """サンプルストアをご利用いただきありがとうございます。
ご注文内容は以下のとおりです。

注文番号：D-1234567890
注文日：2026年12月2日

■ ご注文商品
・ワイヤレスマウス　3,800円
・キーボードカバー　2,000円
・USBハブ　7,000円

合計　¥12,800
""",
},
{
"file": "2026-12-05_領収書_チケット販売.eml",
"from": "チケット販売 <receipt@example-ticket.jp>",
"to": "kazukichi1388@gmail.com",
"subject": "お支払いが完了しました（領収書）",
"date": "Fri, 05 Dec 2026 18:30:00 +0900",
"body": """お支払いが完了しました。領収書をお送りします。

予約番号：TK-2026-0841
イベント：サンプルライブ 2026冬
座席：A席 1枚

お支払い金額：6,500円
お支払い方法：クレジットカード
""",
},
{
"file": "2026-12-08_決済完了_サブスク.eml",
"from": "サブスクサービス <billing@example-sub.jp>",
"to": "kazukichi1388@gmail.com",
"subject": "月額プランの決済が完了しました",
"date": "Tue, 08 Dec 2026 09:00:00 +0900",
"body": """いつもご利用ありがとうございます。
月額プランの決済が完了しました。

プラン：スタンダードプラン（月額）
ご利用金額 1,100円
次回決済日：2027年1月8日
""",
},
{
"file": "2026-12-10_配送通知_サンプルストア.eml",
"from": "サンプルストア <shipping@example-shop.jp>",
"to": "kazukichi1388@gmail.com",
"subject": "商品を発送しました",
"date": "Thu, 10 Dec 2026 15:40:00 +0900",
"body": """ご注文の商品を発送しました。

注文番号：D-1234567890
追跡番号：123456789012
お届け予定：2026年12月11日

※このメールに金額は記載されていません。
""",
},
]

for s in SAMPLES:
    msg = EmailMessage()
    msg["From"] = s["from"]
    msg["To"] = s["to"]
    msg["Subject"] = s["subject"]
    msg["Date"] = s["date"]
    msg.set_content(s["body"])
    (OUT / s["file"]).write_bytes(msg.as_bytes())
    print(f"作成: {s['file']}")

print(f"\n{len(SAMPLES)}件のサンプルメールを作成しました（{OUT}）")
