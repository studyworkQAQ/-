#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
检查考勤Excel文件的Sheet页数量和名称"""

import pandas as pd

if __name__ == "__main__":
    # 指定Excel文件路径
    excel_file = "考勤表/项目A_考勤表.xlsx"
    
    try:
        # 使用pandas读取Excel文件的所有Sheet页
        excel_data = pd.ExcelFile(excel_file)
        
        # 获取所有Sheet页的名称
        sheet_names = excel_data.sheet_names
        
        # 打印Sheet页数量和名称
        print(f"Excel文件包含 {len(sheet_names)} 个Sheet页")
        print("Sheet页名称列表：")
        for i, sheet_name in enumerate(sheet_names, 1):
            print(f"{i}. {sheet_name}")
            
    except Exception as e:
        print(f"读取Excel文件失败: {str(e)}")