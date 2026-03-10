import openpyxl
from openpyxl.styles import Alignment, Border, Side, PatternFill

# 輸入數據：時間、內容、講者
data = [
    {"time": "09:00~09:30", "content": "報到", "speaker": "無"},
    {"time": "09:30~09:40", "content": "開場致詞", "speaker": "王教授"},
    {"time": "09:40~10:05", "content": "邁向6G 的AI-RAN及O-RAN 趨勢介紹", "speaker": "劉教授"},
    {"time": "10:05~10:30", "content": "下世代B5G/6G專網應用與未來趨勢", "speaker": "陳教授"},
    {"time": "10:30~10:50", "content": "Break", "speaker": "無"},
    {"time": "10:50~11:20", "content": "從O-RAN到AI-RAN 智慧通訊的節能應用", "speaker": "教學團隊"},
    {"time": "11:20~12:00", "content": "O-RAN環境和各模組化功能介紹", "speaker": "教學團隊"},
    {"time": "12:00~13:30", "content": "Lunch", "speaker": "無"},
    {"time": "13:30~14:00", "content": "O-RAN 的市場應用案例", "speaker": "教學團隊"},
    {"time": "14:00~14:30", "content": "O-RAN OSC環境建置教學", "speaker": "教學團隊"},
    {"time": "14:30~14:50", "content": "Break", "speaker": "無"},
    {"time": "14:50~15:50", "content": "O-RAN OSC第三方應用程式 xApps建置教學", "speaker": "教學團隊"},
    {"time": "15:50~16:30", "content": "現場討論時間", "speaker": "教學團隊"},
]

# 創建工作簿和工作表
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Timetable"

# 設置欄位標題
ws['A1'] = "時間"
ws['B1'] = "內容"
ws['C1'] = "講者"

# 定義樣式
center_alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
red_fill = PatternFill(start_color="FFFF0000", end_color="FFFF0000", fill_type="solid")

# 設置標題樣式
for col in ['A', 'B', 'C']:
    ws[f'{col}1'].alignment = center_alignment
    ws[f'{col}1'].border = border

# 填充數據
for row, item in enumerate(data, start=2):
    ws[f'A{row}'] = item['time']
    ws[f'A{row}'].alignment = center_alignment
    ws[f'A{row}'].border = border
    
    if item['speaker'] == "無":
        # 合併 B 和 C 欄，顯示內容，底色紅
        ws.merge_cells(f'B{row}:C{row}')
        ws[f'B{row}'] = item['content']
        ws[f'B{row}'].alignment = center_alignment
        ws[f'B{row}'].border = border
        ws[f'B{row}'].fill = red_fill
    else:
        ws[f'B{row}'] = item['content']
        ws[f'B{row}'].alignment = center_alignment
        ws[f'B{row}'].border = border
        
        ws[f'C{row}'] = item['speaker']
        ws[f'C{row}'].alignment = center_alignment
        ws[f'C{row}'].border = border

# 設置欄寬
ws.column_dimensions['A'].width = 15
ws.column_dimensions['B'].width = 40
ws.column_dimensions['C'].width = 15

# 保存文件
wb.save('ggbro.xlsx')