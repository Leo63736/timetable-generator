from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter

# 定義課程資料
courses = [
    {
        'name': '電子實習',
        'teacher': '邱聰輝',
        'day': '週二',
        'day_col': 2,
        'start_time': '08:00',
        'end_time': '11:00',
    },
    {
        'name': '雲端化無線存取網路實務',
        'teacher': '劉恩成',
        'day': '週二',
        'day_col': 2,
        'start_time': '13:00',
        'end_time': '16:00',
    },
    {
        'name': '工程數學',
        'teacher': '羅慶祥',
        'day': '週三',
        'day_col': 3,
        'start_time': '08:00',
        'end_time': '09:00',
    },
    {
        'name': '人工智慧概論',
        'teacher': '賴文政',
        'day': '週三',
        'day_col': 3,
        'start_time': '09:00',
        'end_time': '11:00',
    },
    {
        'name': '積體電路設計',
        'teacher': '賴文政',
        'day': '週三',
        'day_col': 3,
        'start_time': '11:00',
        'end_time': '15:00',
    },
    {
        'name': '專題製作',
        'teacher': '陳瓊安',
        'day': '週三',
        'day_col': 3,
        'start_time': '15:00',
        'end_time': '17:00',
    },
    {
        'name': '英語聽講',
        'teacher': '待安排',
        'day': '週四',
        'day_col': 4,
        'start_time': '08:00',
        'end_time': '10:00',
    },
    {
        'name': '體育',
        'teacher': '王學中',
        'day': '週四',
        'day_col': 4,
        'start_time': '10:00',
        'end_time': '12:00',
    },
    {
        'name': '自動控制與實習',
        'teacher': '謝飛虎',
        'day': '週四',
        'day_col': 4,
        'start_time': '13:00',
        'end_time': '17:00',
    },
    {
        'name': '人工智慧概論',
        'teacher': '賴文政',
        'day': '週五',
        'day_col': 5,
        'start_time': '08:00',
        'end_time': '09:00',
    },
    {
        'name': '工程數學',
        'teacher': '郭慶祥',
        'day': '週五',
        'day_col': 5,
        'start_time': '09:00',
        'end_time': '11:00',
    },
    {
        'name': '影像處理概論',
        'teacher': '王柏仁',
        'day': '週五',
        'day_col': 5,
        'start_time': '13:00',
        'end_time': '16:00',
    },
]

# 時間區間（從 08:00 到 17:00）
time_slots = [
    '08:00~09:00',
    '09:00~10:00',
    '10:00~11:00',
    '11:00~12:00',
    '12:00~13:00',
    '13:00~14:00',
    '14:00~15:00',
    '15:00~16:00',
    '16:00~17:00',
]

def time_to_minutes(time_str):
    """將時間字串轉換為分鐘"""
    hours, minutes = map(int, time_str.split(':'))
    return hours * 60 + minutes

def get_time_slot_start_index(start_time):
    """取得課程開始時間對應的時間槽索引"""
    start_min = time_to_minutes(start_time)
    for i, slot in enumerate(time_slots):
        slot_start, _ = slot.split('~')
        slot_start_min = time_to_minutes(slot_start)
        if slot_start_min == start_min:
            return i
    return -1

def get_duration_slots(start_time, end_time):
    """計算課程涵蓋的時間槽數"""
    start_min = time_to_minutes(start_time)
    end_min = time_to_minutes(end_time)
    return (end_min - start_min) // 60

def check_conflicts(courses):
    """檢查課程時間是否衝突"""
    conflicts = []
    
    for i, course1 in enumerate(courses):
        for j, course2 in enumerate(courses):
            if i < j and course1['day_col'] == course2['day_col']:
                # 同一天，檢查時間是否重疊
                start1 = time_to_minutes(course1['start_time'])
                end1 = time_to_minutes(course1['end_time'])
                start2 = time_to_minutes(course2['start_time'])
                end2 = time_to_minutes(course2['end_time'])
                
                # 檢查是否重疊（不包含邊界接觸）
                if not (end1 <= start2 or end2 <= start1):
                    conflicts.append({
                        'course1_idx': i,
                        'course2_idx': j,
                        'day': course1['day'],
                    })
    
    return conflicts

def create_timetable(courses, output_file='timetable.xlsx'):
    """生成課表 Excel 檔案"""
    
    # 檢查衝突
    conflicts = check_conflicts(courses)
    conflict_course_indices = set()
    
    if conflicts:
        print("⚠️ 發現課程時間衝突：")
        for conflict in conflicts:
            idx1 = conflict['course1_idx']
            idx2 = conflict['course2_idx']
            c1 = courses[idx1]
            c2 = courses[idx2]
            print(f"  - {conflict['day']}")
            print(f"    {c1['name']}（{c1['teacher']}教授）& {c2['name']}（{c2['teacher']}教授）")
            conflict_course_indices.add(idx1)
            conflict_course_indices.add(idx2)
    else:
        print("✓ 沒有發現課程時間衝突")
    
    # 創建 Excel 工作簿
    wb = Workbook()
    ws = wb.active
    ws.title = '課表'
    
    # 設定列寬
    ws.column_dimensions['A'].width = 12
    for col in range(2, 7):
        ws.column_dimensions[get_column_letter(col)].width = 18
    
    # 設定行高
    ws.row_dimensions[1].height = 25
    for row in range(2, 2 + len(time_slots)):
        ws.row_dimensions[row].height = 60
    
    # 定義樣式
    header_alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    cell_alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin'),
    )
    red_fill = PatternFill(start_color='FF0000', end_color='FF0000', fill_type='solid')
    
    # 寫入表頭（時間欄）
    ws['A1'] = '時間'
    ws['A1'].alignment = header_alignment
    ws['A1'].border = thin_border
    
    # 寫入表頭（日期）
    day_names = ['週一', '週二', '週三', '週四', '週五']
    for col, day_name in enumerate(day_names, start=2):
        cell = ws.cell(row=1, column=col)
        cell.value = day_name
        cell.alignment = header_alignment
        cell.border = thin_border
    
    # 記錄已處理過的儲存格（用於跳過合併儲存格中的其他行）
    processed_cells = set()
    
    # 寫入時間和課程
    for row_idx, time_slot in enumerate(time_slots, start=2):
        # 時間欄
        time_cell = ws.cell(row=row_idx, column=1)
        time_cell.value = time_slot
        time_cell.alignment = cell_alignment
        time_cell.border = thin_border
        
        # 課程欄
        for day_col in range(2, 7):  # 列 2-6 對應週一到週五
            if (row_idx, day_col) in processed_cells:
                continue  # 跳過已合併的儲存格
            
            cell = ws.cell(row=row_idx, column=day_col)
            cell.border = thin_border
            cell.alignment = cell_alignment
            
            # 尋找該時間槽和日期對應的課程
            matching_course = None
            matching_course_idx = None
            
            for course_idx, course in enumerate(courses):
                # day_col 為 2-6，對應週一到週五
                # course['day_col'] 為 1-5，對應週一到週五
                if course['day_col'] == (day_col - 1):
                    start_idx = get_time_slot_start_index(course['start_time'])
                    if start_idx == (row_idx - 2):  # row_idx - 2 是 time_slots 的索引
                        matching_course = course
                        matching_course_idx = course_idx
                        break
            
            if matching_course:
                duration = get_duration_slots(matching_course['start_time'], matching_course['end_time'])
                
                # 合併儲存格
                if duration > 1:
                    merge_end_row = row_idx + duration - 1
                    merge_range = f'{get_column_letter(day_col)}{row_idx}:{get_column_letter(day_col)}{merge_end_row}'
                    ws.merge_cells(merge_range)
                    
                    # 標記所有合併的儲存格為已處理
                    for merge_row in range(row_idx, merge_end_row + 1):
                        processed_cells.add((merge_row, day_col))
                else:
                    processed_cells.add((row_idx, day_col))
                
                # 設定課程內容
                cell.value = f"{matching_course['name']}\n{matching_course['teacher']}教授"
                
                # 如果有衝突，填充紅色
                if matching_course_idx in conflict_course_indices:
                    cell.fill = red_fill
    
    # 保存檔案
    wb.save(output_file)
    print(f"\n✓ 課表已生成：{output_file}")

if __name__ == '__main__':
    create_timetable(courses)
