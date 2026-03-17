import openpyxl
from openpyxl.styles import Alignment, Border, Side

session_data = [
    ("09:00~09:30", "報到", "無"),
    ("09:30~09:50", "開場致詞", "林院長"),
    ("09:50~10:20", "5G 專網與企業數位轉型的實踐之路", "張教授"),
    ("10:20~10:50", "AI 驅動的智慧工廠無線網路架構設計", "李教授"),
    ("10:50~11:10", "Break", "無"),
    ("11:10~11:40", "Open RAN 生態系統的發展與挑戰", "研究團隊"),
    ("11:40~12:10", "雲原生架構在 5G 核心網路中的應用", "研究團隊"),
    ("12:10~13:30", "Lunch", "無"),
    ("13:30~14:00", "毫米波通訊技術與室內定位整合應用", "研究團隊"),
    ("14:00~14:30", "網路切片技術於醫療場域的實證研究", "胡教授"),
    ("14:30~14:50", "Break", "無"),
    ("14:50~15:30", "O-RAN 近即時控制器 xApp 開發實戰", "研究團隊"),
    ("15:30~16:00", "綜合座談與交流", "研究團隊"),
    ("16:00~16:20", "Break", "無"),
    ("16:20~17:00", "Energy-Efficient Resource Allocation in O-RAN Architecture", "賴博士"),
    ("17:00~17:40", "Deep Reinforcement Learning for Network Slicing Optimization", "賴博士"),
    ("17:40~18:10", "Dinner", "無"),
    ("18:10~18:50", "Federated Learning Approaches for Privacy-Preserving 6G Networks", "陳教授"),
    ("18:50~19:30", "Digital Twin-Enabled Intelligent RAN Management", "陳教授"),
    ("19:30~20:00", "Panel Discussion and Closing Remarks", "研究團隊"),
]

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Agenda"

headers = ["時間", "內容", "講者"]
ws.append(headers)

# 寫入資料
for time_slot, content, speaker in session_data:
    ws.append([time_slot, content, speaker])

# 樣式設定：格線
thin = Side(border_style="thin", color="000000")
border = Border(left=thin, right=thin, top=thin, bottom=thin)

max_row = ws.max_row
max_col = ws.max_column
for r in range(1, max_row + 1):
    speaker_value = ws.cell(row=r, column=3).value if r > 1 else None
    for c in range(1, max_col + 1):
        cell = ws.cell(row=r, column=c)
        cell.border = border
        if r == 1:
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        else:
            if c == 2 and speaker_value is not None and str(speaker_value).strip() != "無":
                # 有講者的內容向左對齊並自動換行
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            else:
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

# 無講者時水平合併內容與講者欄
for r in range(2, max_row + 1):
    speaker_cell = ws.cell(row=r, column=3).value
    if str(speaker_cell).strip() == "無":
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)

# 相鄰講者相同時，講者欄垂直合併 (不合併 "無" 的行)
start = 2
for r in range(2, max_row + 2):
    if r <= max_row:
        current = ws.cell(row=r, column=3).value
    else:
        current = None

    if r == 2:
        prev_speaker = current
        continue

    if r <= max_row and current != "無" and current == prev_speaker:
        # keep extending
        pass
    else:
        # end segment [start, r-1]
        if prev_speaker not in (None, "無") and r - 1 > start:
            ws.merge_cells(start_row=start, start_column=3, end_row=r - 1, end_column=3)
        start = r

    if r <= max_row:
        prev_speaker = current

# 調整欄寬
ws.column_dimensions["A"].width = 14
ws.column_dimensions["B"].width = 60
ws.column_dimensions["C"].width = 22

wb.save("agenda.xlsx")
print("agenda.xlsx 已生成")
