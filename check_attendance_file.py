#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
检查生成的考勤Excel文件内容
"""

import pandas as pd
import os
from openpyxl import load_workbook

# 文件路径
file_path = '考勤表/项目A_考勤表.xlsx'

# 检查文件是否存在
if os.path.exists(file_path):
    print(f"Excel文件已生成: {file_path}")
    
    # 获取所有sheet名称
    excel_file = pd.ExcelFile(file_path)
    print(f"Sheet列表: {excel_file.sheet_names}")
    print(f"共生成了 {len(excel_file.sheet_names)} 个Sheet页")
    
    # 检查第一个Sheet的内容
    print("\n第一个Sheet的前5行数据:")
    df = pd.read_excel(file_path, sheet_name=0)
    print(df.head())
    
    # 检查表头是否正确
    headers = df.columns.tolist()
    required_headers = ['序号', '姓名', '课题信息', '工资比例', '考勤天数', '工作日天数']
    print("\n表头检查:")
    for header in required_headers:
        if header in headers:
            print(f"✓ 包含'{header}'列")
        else:
            print(f"✗ 缺少'{header}'列")
    
    # 检查是否已移除月份字段
    if '月份' not in headers:
        print(f"✓ '月份'字段已成功移除")
    else:
        print(f"✗ '月份'字段仍存在")
    
    # 检查数据完整性
    print("\n数据统计:")
    print(f"共 {len(df)} 行数据")
    
    # 检查出勤天数是否与实际勾选的天数匹配
    print("\n出勤天数一致性检查:")
    # 找出所有日期列
    date_columns = [col for col in headers if '月' in col and '日' in col]
    for idx, row in df.iterrows():
        # 计算实际勾选的天数
        actual_attendance = sum(1 for col in date_columns if row[col] == '√')
        # 获取配置的出勤天数
        configured_attendance = row['考勤天数']
        print(f"{row['姓名']}: 配置 {configured_attendance} 天, 实际勾选 {actual_attendance} 天")
    
    # 使用openpyxl检查单元格格式
    print("\n格式检查:")
    wb = load_workbook(file_path)
    ws = wb[wb.sheetnames[0]]
    
    # 检查第一个数据单元格的对齐方式和边框
    sample_cell = ws['A1']
    
    # 检查对齐方式
    if sample_cell.alignment.horizontal == 'center' and sample_cell.alignment.vertical == 'center':
        print("✓ 单元格内容已居中显示")
    else:
        print("✗ 单元格内容未居中显示")
    
    # 检查边框
    has_border = (sample_cell.border.left.style is not None and 
                 sample_cell.border.right.style is not None and 
                 sample_cell.border.top.style is not None and 
                 sample_cell.border.bottom.style is not None)
    
    if has_border:
        print("✓ 单元格已添加所有框线边框")
    else:
        print("✗ 单元格未添加所有框线边框")
else:
    print(f"错误: Excel文件不存在: {file_path}")