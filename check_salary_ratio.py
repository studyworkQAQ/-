# -*- coding: utf-8 -*-
"""
用于检查考勤Excel文件中工资比例是否正确计算的工具
"""

import pandas as pd
import os
from datetime import datetime
import chinese_calendar


def check_salary_ratio():
    # 获取考勤表文件夹中的最新文件
    attendance_dir = '考勤表'
    if not os.path.exists(attendance_dir):
        print(f"错误：{attendance_dir} 文件夹不存在")
        return
    
    # 获取所有Excel文件并按修改时间排序，排除临时文件
    excel_files = [f for f in os.listdir(attendance_dir) if f.endswith('.xlsx') and not f.startswith('~$')]
    if not excel_files:
        print("错误：未找到Excel文件")
        return
    
    # 打印找到的文件，方便用户确认
    print(f"找到的Excel文件：{excel_files}")
    
    # 按修改时间排序，获取最新的文件
    excel_files.sort(key=lambda x: os.path.getmtime(os.path.join(attendance_dir, x)), reverse=True)
    latest_file = os.path.join(attendance_dir, excel_files[0])
    print(f"选择文件：{excel_files[0]}")
    
    print(f"正在检查最新的考勤文件：{latest_file}")
    
    # 读取Excel文件的所有sheet
    try:
        xl = pd.ExcelFile(latest_file)
        
        # 遍历所有sheet
        for sheet_name in xl.sheet_names:
            print(f"\n检查Sheet: {sheet_name}")
            df = xl.parse(sheet_name)
            
            # 打印表头，确认列名
            print("表头列名:", df.columns.tolist())
            
            # 查找关键列的索引
            name_col = None
            attendance_days_col = None
            workdays_col = None
            salary_ratio_col = None
            
            for i, col in enumerate(df.columns.tolist()):
                if '姓名' in str(col):
                    name_col = i
                elif '考勤天数' in str(col):
                    attendance_days_col = i
                elif '工作日天数' in str(col):
                    workdays_col = i
                elif '工资比例' in str(col):
                    salary_ratio_col = i
            
            if name_col is None or attendance_days_col is None or workdays_col is None or salary_ratio_col is None:
                print(f"警告：Sheet {sheet_name} 中未找到所有必要的列")
                continue
            
            # 打印前5行数据作为示例
            print("\n前5行数据示例:")
            for i in range(min(5, len(df))):
                row = df.iloc[i]
                name = row.iloc[name_col]
                attendance_days = row.iloc[attendance_days_col]
                workdays = row.iloc[workdays_col]
                salary_ratio = row.iloc[salary_ratio_col]
                
                # 计算预期的工资比例
                expected_ratio = 0
                if pd.notna(attendance_days) and pd.notna(workdays) and workdays > 0:
                    try:
                        attendance_days_num = float(attendance_days)
                        workdays_num = float(workdays)
                        expected_ratio = attendance_days_num / workdays_num
                        # 四舍五入向上取整
                        rounded_expected_ratio = round(expected_ratio * 100)
                        # 格式化为整数百分比字符串
                        expected_ratio_str = f"{rounded_expected_ratio}%"
                    except ValueError:
                        expected_ratio_str = "无法计算"
                else:
                    expected_ratio_str = "0%"
                
                print(f"员工: {name}, 出勤天数: {attendance_days}, 工作日天数: {workdays}, 工资比例: {salary_ratio}, 预期比例: {expected_ratio_str}")
                
                # 验证工资比例是否正确
                if pd.notna(salary_ratio) and expected_ratio_str != "无法计算":
                    if str(salary_ratio).strip() == expected_ratio_str:
                        print("  ✓ 工资比例计算正确")
                    else:
                        print(f"  ✗ 工资比例计算错误: 实际={salary_ratio}, 预期={expected_ratio_str}")
    except Exception as e:
        print(f"读取Excel文件时出错: {str(e)}")
        
    print("\n检查完成！")


if __name__ == "__main__":
    check_salary_ratio()