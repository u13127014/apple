#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
課表生成程式
根據課程資訊生成格式規範的Excel時間表
包含衝突檢查功能
"""

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Side, Font, PatternFill
from openpyxl.utils import get_column_letter
from datetime import datetime

# 定義課程資料
COURSES = [
    {
        'name': '雲端化無線存取網路實務',
        'teacher': '劉恩成',
        'day': '週二',
        'day_index': 2,  # 1=週一, 2=週二,..., 5=週五
        'start_hour': 13,
        'end_hour': 16
    },
    {
        'name': '工程數學',
        'teacher': '郭慶祥',
        'day': '週三',
        'day_index': 3,
        'start_hour': 9,
        'end_hour': 11
    },
    {
        'name': '電子學',
        'teacher': '吳長洲',
        'day': '週三',
        'day_index': 3,
        'start_hour': 13,
        'end_hour': 15
    },
    {
        'name': '資料結構',
        'teacher': '邱機平',
        'day': '週四',
        'day_index': 4,
        'start_hour': 13,
        'end_hour': 15
    },
    {
        'name': '人工智慧概論',
        'teacher': '賴文政',
        'day': '週五',
        'day_index': 5,
        'start_hour': 8,
        'end_hour': 9
    },
    {
        'name': 'MATLAB實務',
        'teacher': '王伯仍',
        'day': '週五',
        'day_index': 5,
        'start_hour': 13,
        'end_hour': 16
    }
]

# 時間槽設定
TIME_SLOTS = [
    (8, 9),
    (9, 10),
    (10, 11),
    (11, 12),
    (12, 13),
    (13, 14),
    (14, 15),
    (15, 16),
    (16, 17)
]

DAYS = ['週一', '週二', '週三', '週四', '週五']
DAY_INDICES = [1, 2, 3, 4, 5]


def check_conflicts():
    """
    檢查課程是否有時間衝突
    返回衝突列表和衝突的課程索引集合
    """
    conflicts = []
    conflict_course_indices = set()
    
    # 按日期分組課程
    courses_by_day = {}
    for idx, course in enumerate(COURSES):
        day_idx = course['day_index']
        if day_idx not in courses_by_day:
            courses_by_day[day_idx] = []
        courses_by_day[day_idx].append((idx, course))
    
    # 檢查每一天的課程是否重疊
    for day_idx, day_courses in courses_by_day.items():
        for i, (idx1, course1) in enumerate(day_courses):
            for idx2, course2 in day_courses[i+1:]:
                # 檢查時間是否重疊
                if not (course1['end_hour'] <= course2['start_hour'] or 
                        course2['end_hour'] <= course1['start_hour']):
                    # 發現衝突
                    conflicts.append({
                        'day': course1['day'],
                        'course1': course1['name'],
                        'teacher1': course1['teacher'],
                        'time1': f"{course1['start_hour']:02d}:00~{course1['end_hour']:02d}:00",
                        'course2': course2['name'],
                        'teacher2': course2['teacher'],
                        'time2': f"{course2['start_hour']:02d}:00~{course2['end_hour']:02d}:00"
                    })
                    conflict_course_indices.add(idx1)
                    conflict_course_indices.add(idx2)
    
    return conflicts, conflict_course_indices


def create_timetable():
    """建立課表Excel文件"""
    
    # 檢查衝突
    conflicts, conflict_course_indices = check_conflicts()
    
    # 打印衝突信息到console
    if conflicts:
        print("\n【⚠️  衝突警告】")
        print("=" * 60)
        for idx, conflict in enumerate(conflicts, 1):
            print(f"\n衝突 {idx}:")
            print(f"  日期：{conflict['day']}")
            print(f"  課程1：{conflict['course1']} ({conflict['teacher1']})")
            print(f"         時間：{conflict['time1']}")
            print(f"  課程2：{conflict['course2']} ({conflict['teacher2']})")
            print(f"         時間：{conflict['time2']}")
        print("=" * 60)
    else:
        print("\n✓ 課程檢查完成，沒有時間衝突")
    
    # 建立新的Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = '課表'
    
    # 定義邊框樣式
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    
    # 定義對齊樣式
    center_alignment = Alignment(
        horizontal='center',
        vertical='center',
        wrap_text=True
    )
    
    # 定義紅色填充
    red_fill = PatternFill(start_color='FF0000', end_color='FF0000', fill_type='solid')
    
    # 設定列寬
    ws.column_dimensions['A'].width = 13
    for col in range(2, 7):
        ws.column_dimensions[get_column_letter(col)].width = 20
    
    # 寫入表頭
    ws['A1'] = '時間'
    ws['A1'].alignment = center_alignment
    ws['A1'].border = thin_border
    ws['A1'].font = Font(bold=True)
    
    for idx, day in enumerate(DAYS, start=2):
        cell = ws.cell(row=1, column=idx)
        cell.value = day
        cell.alignment = center_alignment
        cell.border = thin_border
        cell.font = Font(bold=True)
    
    # 寫入時間槽
    for row_idx, (start_hour, end_hour) in enumerate(TIME_SLOTS, start=2):
        time_str = f'{start_hour:02d}:00~{end_hour:02d}:00'
        cell = ws.cell(row=row_idx, column=1)
        cell.value = time_str
        cell.alignment = center_alignment
        cell.border = thin_border
    
    # 建立課程映射字典
    # key: (day_index, start_hour), value: (course_idx, course_name, teacher, end_hour)
    course_map = {}
    merged_cells = set()  # 追蹤已合併的單元格
    
    # 填入課程
    for idx, course in enumerate(COURSES):
        day_idx = course['day_index']
        start_hour = course['start_hour']
        end_hour = course['end_hour']
        
        course_map[(day_idx, start_hour)] = {
            'course_idx': idx,
            'name': course['name'],
            'teacher': course['teacher'],
            'end_hour': end_hour
        }
    
    # 在Excel中填入課程並處理合併
    for (day_idx, start_hour), course_info in course_map.items():
        course_idx = course_info['course_idx']
        name = course_info['name']
        teacher = course_info['teacher']
        end_hour = course_info['end_hour']
        
        # 計算起始和結束的行號
        start_row = None
        end_row = None
        
        for row_idx, (slot_start, slot_end) in enumerate(TIME_SLOTS, start=2):
            if slot_start == start_hour:
                start_row = row_idx
            if slot_end == end_hour:
                end_row = row_idx
        
        if start_row is None or end_row is None:
            continue
        
        # 計算列號（day_idx對應的列：1=週一->列2, 2=週二->列3, 等等）
        col = day_idx + 1
        
        # 檢查是否是衝突課程，決定是否填充
        is_conflict = course_idx in conflict_course_indices
        
        # 填入課程內容
        cell = ws.cell(row=start_row, column=col)
        cell.value = f'{name}\n{teacher}'
        cell.alignment = center_alignment
        cell.border = thin_border
        
        # 如果衝突，填紅色背景
        if is_conflict:
            cell.fill = red_fill
            # 白色字體以便在紅色背景上可見
            cell.font = Font(color='FFFFFF', bold=True)
        
        # 如果課程跨越多個時段，需要合併單元格
        if start_row < end_row:
            ws.merge_cells(start_row=start_row, end_row=end_row, 
                          start_column=col, end_column=col)
            
            # 為已合併的單元格設定邊框和填充
            for merge_row in range(start_row, end_row + 1):
                merge_cell = ws.cell(row=merge_row, column=col)
                merge_cell.border = thin_border
                merge_cell.alignment = center_alignment
                if is_conflict:
                    merge_cell.fill = red_fill
                    merge_cell.font = Font(color='FFFFFF', bold=True)
        
        # 標記已填入的單元格
        for row in range(start_row, end_row + 1):
            merged_cells.add((row, col))
    
    # 為所有空白單元格添加邊框
    for row in range(2, len(TIME_SLOTS) + 2):
        for col in range(2, 7):
            if (row, col) not in merged_cells:
                cell = ws.cell(row=row, column=col)
                if cell.value is None:  # 只為空白單元格添加邊框
                    cell.border = thin_border
                    cell.alignment = center_alignment
    
    # 設定行高
    ws.row_dimensions[1].height = 25
    for row in range(2, len(TIME_SLOTS) + 2):
        ws.row_dimensions[row].height = 50
    
    # 保存文件
    output_path = '/home/student/apple/timetable.xlsx'
    wb.save(output_path)
    print(f'\n課表已生成：{output_path}\n')
    return output_path


if __name__ == '__main__':
    create_timetable()
