# Mail-Auto-Organizer
Outlook受信メールを期間指定で抽出し、件名をタスク名として期日や送信者情報を正規表現で解析し、Excelに整理保存するコード。

import win32com.client
import re
from datetime import datetime
from openpyxl import Workbook

# 📅 受信期間を指定
start_date = datetime(2025, 8, 25)
end_date = datetime(2025, 8, 26)

# Outlookに接続
outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
inbox = outlook.GetDefaultFolder(6)  # 受信トレイ
messages = inbox.Items
messages.Sort("[ReceivedTime]", True)

# Restrictで期間フィルタ（効率化）
filter_str = f"[ReceivedTime] >= '{start_date.strftime('%m/%d/%Y %H:%M %p')}' AND [ReceivedTime] <= '{end_date.strftime('%m/%d/%Y %H:%M %p')}'"
filtered_messages = messages.Restrict(filter_str)

# Excelワークブック作成
wb = Workbook()
ws = wb.active
ws.title = "Outlook Tasks"
ws.append(["タスク", "依頼日（受信日）", "期日", "依頼元会社", "依頼元担当者", "依頼元メールアドレス"])

# 期日抽出用の正規表現
deadline_pattern = r"(期限[:：]?\s*)(\d{4}/\d{1,2}/\d{1,2})"

# メールを走査
for message in filtered_messages:
    try:
        subject = message.Subject
        body = message.Body
        received_time = message.ReceivedTime
        received_str = received_time.strftime("%Y/%m/%d %H:%M")  # ← 時間も含める

        # タスク名は件名と仮定
        task = subject

        # 期日抽出
        deadline_match = re.search(deadline_pattern, body)
        deadline = deadline_match.group(2) if deadline_match else "未記載"

        # 送信者情報
        sender = message.Sender
        sender_name = getattr(sender, "Name", "")
        sender_email = getattr(sender, "Address", "")
        company_name = getattr(sender, "CompanyName", "")

        # Excelに書き込み
        ws.append([task, received_str, deadline, company_name, sender_name, sender_email])

    except Exception as e:
        print(f"エラー: {e}")
        continue

# Excelファイル保存
wb.save("Outlook_Tasks_Detailed.xlsx")
print("Excelファイルに出力しました。")
