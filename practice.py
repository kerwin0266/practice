import openpyxl

# data for the schedule
schedule = [
    ('時間', '內容', '講者'),
    ('09:00~09:30', '報到', '無'),
    ('09:30~09:40', '開場致詞', '王教授'),
    ('09:40~10:05', '從 MWC 2026 到 6G：AI-RAN 標準、開源與互通測試的最新進展', '劉教授'),
    ('10:05~10:30', '基於 O-RAN 開放介面的 ISAC 無線感知技術', '陳教授'),
    ('10:30~10:50', 'Break', '無'),
    ('10:50~11:20', 'Federated Foundational Models in AI-RAN：Practical and Forward Looking Perspective', '教學團隊'),
    ('11:20~12:00', 'O-RAN 環境與各模組化功能介紹', '教學團隊'),
    ('12:00~13:30', 'Lunch', '無'),
    ('13:30~14:00', 'O-RAN 開源軟體組織簡介', '教學團隊'),
    ('14:00~14:30', 'O-RAN 實驗環境建置教學', '教學團隊'),
    ('14:30~14:50', 'Break', '無'),
    ('14:50~15:50', 'O-RAN xApps 實作建置教學', '教學團隊'),
    ('15:50~16:30', '現場討論時間', '教學團隊'),
]

# create workbook and sheet
wb = openpyxl.Workbook()
ws = wb.active
ws.title = 'Schedule'

for row in schedule:
    ws.append(row)

# save workbook
output_path = 'practice.xlsx'
wb.save(output_path)
print(f"Workbook saved to {output_path}")
