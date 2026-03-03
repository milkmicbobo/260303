from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from datetime import datetime

# 课表数据
schedule_data = [
    {"time": "09:00~09:30", "content": "報到", "speaker": "無"},
    {"time": "09:30~09:40", "content": "開場致詞", "speaker": "王教授"},
    {"time": "09:40~10:05", "content": "從 MWC 2026 到 6G：AI-RAN 標準、開源與互通測試的最新進展", "speaker": "劉教授"},
    {"time": "10:05~10:30", "content": "基於 O-RAN 開放介面的 ISAC 無線感知技術", "speaker": "陳教授"},
    {"time": "10:30~10:50", "content": "Break", "speaker": "無"},
    {"time": "10:50~11:20", "content": "Federated Foundational Models in AI-RAN：Practical and Forward Looking Perspective", "speaker": "教學團隊"},
    {"time": "11:20~12:00", "content": "O-RAN 環境與各模組化功能介紹", "speaker": "教學團隊"},
    {"time": "12:00~13:30", "content": "Lunch", "speaker": "無"},
    {"time": "13:30~14:00", "content": "O-RAN 開源軟體組織簡介", "speaker": "教學團隊"},
    {"time": "14:00~14:30", "content": "O-RAN 實驗環境建置教學", "speaker": "教學團隊"},
    {"time": "14:30~14:50", "content": "Break", "speaker": "無"},
    {"time": "14:50~15:50", "content": "O-RAN xApps 實作建置教學", "speaker": "教學團隊"},
    {"time": "15:50~16:30", "content": "現場討論時間", "speaker": "教學團隊"},
]

# 創建工作簿
wb = Workbook()
ws = wb.active
ws.title = "課表"

# 設定列寬
ws.column_dimensions['A'].width = 15
ws.column_dimensions['B'].width = 60
ws.column_dimensions['C'].width = 15

# 定義樣式
header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
header_font = Font(bold=True, color="FFFFFF", size=12)
border = Border(
    left=Side(style='thin'),
    right=Side(style='thin'),
    top=Side(style='thin'),
    bottom=Side(style='thin')
)

# 寫入表頭
headers = ["時間", "內容", "講者"]
for col, header in enumerate(headers, 1):
    cell = ws.cell(row=1, column=col, value=header)
    cell.fill = header_fill
    cell.font = header_font
    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    cell.border = border

# 寫入課表數據
for row_idx, item in enumerate(schedule_data, 2):
    # 時間
    time_cell = ws.cell(row=row_idx, column=1, value=item['time'])
    time_cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    time_cell.border = border
    
    # 內容
    content_cell = ws.cell(row=row_idx, column=2, value=item['content'])
    content_cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    content_cell.border = border
    
    # 講者
    speaker_cell = ws.cell(row=row_idx, column=3, value=item['speaker'])
    speaker_cell.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
    speaker_cell.border = border
    
    # 如果講者是"無"，合併內容和講者單元格
    if item['speaker'] == '無':
        ws.merge_cells(f'B{row_idx}:C{row_idx}')

# 設定行高
ws.row_dimensions[1].height = 25
for row in range(2, len(schedule_data) + 2):
    ws.row_dimensions[row].height = 30

# 保存Excel文檔
output_file = "260303.xlsx"
wb.save(output_file)
print(f"課表已成功生成：{output_file}")
