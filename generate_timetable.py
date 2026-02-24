import openpyxl
from openpyxl.styles import Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

# 課程資料
courses = [
    {"name": "雲端化無線存取網路實務", "teacher": "劉恩成教授", "day": "週二", "start": 13, "end": 16},
    {"name": "工程數學", "teacher": "郭慶祥教授", "day": "週二", "start": 9, "end": 12},
    {"name": "體育", "teacher": "林柏化教授", "day": "週三", "start": 13, "end": 15},
    {"name": "影像處理概論", "teacher": "王柏仁教授", "day": "週五", "start": 13, "end": 16},
]

# 時間區間
TIME_SLOTS = [
    (9, 10), (10, 11), (11, 12), (12, 13),
    (13, 14), (14, 15), (15, 16), (16, 17)
]
TIME_LABELS = [f"{str(s).zfill(2)}:00~{str(e).zfill(2)}:00" for s, e in TIME_SLOTS]

# 星期對應欄位
DAYS = ["週一", "週二", "週三", "週四", "週五"]
DAY_COL = {d: i+2 for i, d in enumerate(DAYS)}  # 1為時間欄

# 建立工作簿與工作表
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Timetable"

# 設定標題列
ws.cell(row=1, column=1, value="時間")
for i, day in enumerate(DAYS):
    ws.cell(row=1, column=i+2, value=day)

# 設定時間欄
for i, label in enumerate(TIME_LABELS):
    ws.cell(row=i+2, column=1, value=label)

# 格子內容與衝突檢查
cell_map = {}  # (row, col): (課名, 老師)
conflicts = []
for course in courses:
    col = DAY_COL[course["day"]]
    # 找到起始與結束row
    start_row = None
    end_row = None
    for idx, (s, e) in enumerate(TIME_SLOTS):
        if s == course["start"]:
            start_row = idx + 2
        if e == course["end"]:
            end_row = idx + 2
    if start_row is None or end_row is None:
        continue
    # 檢查衝突
    conflict = False
    for r in range(start_row, end_row):
        if (r, col) in cell_map:
            conflict = True
            conflicts.append((course, cell_map[(r, col)]))
    # 填寫內容
    content = f"{course['name']}\n/ {course['teacher']}"
    if not conflict:
        ws.merge_cells(start_row=start_row, start_column=col, end_row=end_row-1, end_column=col)
        ws.cell(row=start_row, column=col, value=content)
        for r in range(start_row, end_row):
            cell_map[(r, col)] = (course["name"], course["teacher"])
    else:
        # 衝突格子全部標紅
        for r in range(start_row, end_row):
            ws.cell(row=r, column=col, value="衝突")
            cell_map[(r, col)] = (course["name"], course["teacher"])
            ws.cell(row=r, column=col).fill = PatternFill("solid", fgColor="FF0000")

# 格式設定
align = Alignment(horizontal="center", vertical="center", wrap_text=True)
border = Border(
    left=Side(style="thin"), right=Side(style="thin"),
    top=Side(style="thin"), bottom=Side(style="thin")
)
for row in ws.iter_rows(min_row=1, max_row=len(TIME_LABELS)+1, min_col=1, max_col=6):
    for cell in row:
        cell.alignment = align
        cell.border = border

# 欄寬調整
ws.column_dimensions[get_column_letter(1)].width = 13
for i in range(2, 7):
    ws.column_dimensions[get_column_letter(i)].width = 18

# 輸出檔案
wb.save("timetable.xlsx")

# 衝突提示
if conflicts:
    print("課程時間衝突：")
    for c1, c2 in conflicts:
        print(f"{c1['day']} {c1['start']}:00~{c1['end']}:00 {c1['name']} 與 {c2[0]} 衝突")
else:
    print("無課程時間衝突。")
