#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
考勤Excel文件生成器
功能：
1. 为每个项目生成一个Excel文档
2. 每个月创建一个sheet页
3. 支持配置月份范围、员工信息、工资比例等
4. 自动随机勾选工作日作为出勤日期，跳过双休和节假日
5. 确保勾选的出勤天数与配置的出勤天数吻合
6. 支持配置出勤天数范围，在范围内随机选择实际出勤天数
"""

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment
from datetime import datetime, timedelta
import random
import os
from collections import defaultdict
import json
import argparse
import re

# 尝试导入chinese-calendar库，如果未安装则自动安装
import subprocess
import sys
try:
    import chinese_calendar
    has_chinese_calendar = True
except ImportError:
    print("未安装chinese-calendar库，正在自动安装...")
    try:
        subprocess.check_call([sys.executable, "-m", "pip", "install", "chinese-calendar"])
        import chinese_calendar
        has_chinese_calendar = True
        print("chinese-calendar库安装成功！")
    except Exception as e:
        has_chinese_calendar = False
        print(f"自动安装chinese-calendar库失败: {str(e)}")
        print("将使用硬编码的节假日数据，但可能不准确")
        print("建议手动运行: pip install chinese-calendar 以获取准确的中国法定节假日数据")

class AttendanceExcelGenerator:
    def __init__(self):
        # 维护特殊节假日
        self.holidays = self._load_holidays()
    
    def _load_holidays(self):
        """加载节假日配置"""
        # 这里可以从配置文件或数据库加载节假日
        # 示例中使用硬编码的节假日列表
        holidays = {
            '2024': {
                1: [1, 2, 3, 4, 5, 6, 7],  # 元旦
                2: [10, 11, 12, 13, 14, 15, 16],  # 春节
                4: [4, 5, 6],  # 清明节
                5: [1, 2, 3, 4, 5],  # 劳动节
                6: [10, 11, 12],  # 端午节
                9: [15, 16, 17],  # 中秋节
                10: [1, 2, 3, 4, 5, 6, 7]  # 国庆节
            },
            '2025': {
                1: [1, 2, 3, 4, 5, 6, 7],  # 元旦
                2: [1, 2, 3, 4, 5, 6, 7],  # 春节（假设）
                # 可以继续添加其他月份的节假日
            }
        }
        return holidays
    
    def load_config_from_file(self, config_file):
        """从配置文件加载配置"""
        if os.path.exists(config_file):
            try:
                with open(config_file, 'r', encoding='utf-8') as f:
                    config = json.load(f)
                    
                # 如果配置文件中包含节假日信息，则更新节假日
                if 'holidays' in config:
                    self.holidays = config['holidays']
                    # 确保节假日数据格式正确
                    # 创建一个新字典来避免在迭代时修改原字典
                    formatted_holidays = {}
                    for year, months in self.holidays.items():
                        formatted_months = {}
                        for month, days in months.items():
                            if isinstance(month, str):
                                try:
                                    int_month = int(month)
                                    formatted_months[int_month] = days
                                except ValueError:
                                    formatted_months[month] = days
                            else:
                                formatted_months[month] = days
                        formatted_holidays[year] = formatted_months
                    # 使用格式化后的节假日数据
                    self.holidays = formatted_holidays
                
                return config
            except Exception as e:
                print(f"加载配置文件失败: {str(e)}")
                print("请确保配置文件格式正确并包含必要的配置项。")
                print("配置文件模板示例：")
                print('''{
    "project_name": "项目名称",
    "start_month": "24年6月",
    "end_month": "25年9月",
    "employees": [
        {
            "name": "员工姓名",
            "subject": "课题信息",
            "attendance_days": 19
        }
    ]
}
''')
                raise ValueError(f"配置文件加载失败: {str(e)}")
        else:
            print(f"配置文件不存在: {config_file}")
            print("请创建配置文件并包含必要的配置项。")
            print("配置文件模板示例：")
            print('''{
    "project_name": "项目名称",
    "start_month": "24年6月",
    "end_month": "25年9月",
    "employees": [
        {
            "name": "员工姓名",
            "subject": "课题信息",
            "attendance_days": 19
        }
    ]
}
''')
            raise FileNotFoundError(f"配置文件不存在: {config_file}")
    
    def is_holiday(self, date):
        """判断给定日期是否为节假日"""
        # 如果已安装chinese-calendar库，优先使用该库判断节假日
        if has_chinese_calendar:
            # chinese_calendar.is_holiday会判断法定节假日
            # chinese_calendar.is_workday会判断工作日（非周末和非节假日）
            # 这里我们使用not chinese_calendar.is_workday来判断是否为非工作日（周末或节假日）
            return not chinese_calendar.is_workday(date)
        
        # 如果未安装chinese-calendar库，使用原有的硬编码节假日判断逻辑
        year_str = str(date.year)
        month = date.month
        day = date.day
        
        # 检查是否为周末
        if date.weekday() in [5, 6]:  # 周六和周日
            return True
        
        # 检查是否为法定节假日
        if year_str in self.holidays:
            year_holidays = self.holidays[year_str]
            # 处理月份键可能是字符串或整数的情况
            if isinstance(month, int) and month in year_holidays:
                return day in year_holidays[month]
            elif isinstance(month, int) and str(month) in year_holidays:
                return day in year_holidays[str(month)]
        
        return False
    
    def get_workdays_in_month(self, year, month):
        """获取指定月份的工作日数量"""
        # 计算月份第一天和最后一天
        first_day = datetime(year, month, 1)
        # 获取下个月的第一天，然后减一天得到当月最后一天
        if month == 12:
            next_month = datetime(year + 1, 1, 1)
        else:
            next_month = datetime(year, month + 1, 1)
        last_day = next_month - timedelta(days=1)
        
        # 计算工作日数量
        workdays = 0
        current_day = first_day
        
        while current_day <= last_day:
            if not self.is_holiday(current_day):
                workdays += 1
            current_day += timedelta(days=1)
        
        return workdays
        
    def _format_excel_cells(self, worksheet):
        """设置Excel单元格的格式：居中对齐并添加边框"""
        from openpyxl.styles import Alignment, Border, Side
        
        # 定义边框样式
        thin_border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        
        # 定义居中对齐样式
        center_alignment = Alignment(horizontal='center', vertical='center')
        
        # 遍历所有使用的单元格
        for row in worksheet.iter_rows():
            for cell in row:
                # 设置居中对齐
                cell.alignment = center_alignment
                # 添加边框
                cell.border = thin_border
    
    def generate_attendance_dates(self, year, month, required_days):
        """随机生成指定月份的出勤日期"""
        # 计算月份第一天和最后一天
        first_day = datetime(year, month, 1)
        if month == 12:
            next_month = datetime(year + 1, 1, 1)
        else:
            next_month = datetime(year, month + 1, 1)
        last_day = next_month - timedelta(days=1)
        
        # 收集所有工作日
        all_workdays = []
        current_day = first_day
        
        while current_day <= last_day:
            if not self.is_holiday(current_day):
                all_workdays.append(current_day)
            current_day += timedelta(days=1)
        
        # 随机选择指定数量的工作日作为出勤日期
        # 如果需要的天数大于可用工作日数量，则使用所有工作日
        available_days = len(all_workdays)
        actual_days = min(required_days, available_days)
        
        if available_days >= actual_days:
            attendance_dates = random.sample(all_workdays, actual_days)
        else:
            # 如果可用工作日不足，使用所有工作日
            attendance_dates = all_workdays
            print(f"警告: {year}年{month}月只有{available_days}个工作日，但配置了{required_days}天出勤")
        
        return attendance_dates
    
    def convert_month_format(self, month_str):
        """将月份字符串转换为年份和月份数字"""
        # 支持的格式：'24年6月'或'2024年6月'
        if '年' in month_str and '月' in month_str:
            year_part, month_part = month_str.split('年')
            month = int(month_part.replace('月', ''))
            
            # 处理年份
            if len(year_part) == 2:
                year = 2000 + int(year_part)
            else:
                year = int(year_part)
            
            return year, month
        else:
            raise ValueError(f"月份格式不正确: {month_str}，应为'24年6月'或'2024年6月'格式")
    
    def get_months_between(self, start_month, end_month):
        """获取起始月份和结束月份之间的所有月份"""
        start_year, start_month_num = self.convert_month_format(start_month)
        end_year, end_month_num = self.convert_month_format(end_month)
        
        months = []
        current_year = start_year
        current_month = start_month_num
        
        while (current_year < end_year) or (current_year == end_year and current_month <= end_month_num):
            # 格式化为'24年09月'样式
            formatted_month = f"{current_year % 100:02d}年{current_month:02d}月"
            months.append({
                'year': current_year,
                'month': current_month,
                'formatted': formatted_month
            })
            
            # 移动到下一个月
            current_month += 1
            if current_month > 12:
                current_month = 1
                current_year += 1
        
        return months
    
    def get_attendance_days(self, attendance_config):
        """解析出勤天数配置，可以是单个数字或范围
        
        Args:
            attendance_config: 出勤天数配置，可以是整数或字符串格式的范围（如"18-22"）
        
        Returns:
            int: 随机选择的出勤天数
        """
        # 如果是整数，直接返回
        if isinstance(attendance_config, int):
            return attendance_config
        
        # 如果是字符串，尝试解析为范围
        if isinstance(attendance_config, str):
            # 尝试匹配范围格式，如"18-22"或"18~22"
            range_match = re.match(r'^(\d+)\s*[-~]\s*(\d+)$', attendance_config)
            if range_match:
                min_days = int(range_match.group(1))
                max_days = int(range_match.group(2))
                # 确保最小值小于等于最大值
                min_days, max_days = min(min_days, max_days), max(min_days, max_days)
                # 随机选择一个范围内的天数
                return random.randint(min_days, max_days)
            
            # 尝试将字符串转换为整数
            try:
                return int(attendance_config)
            except ValueError:
                # 如果无法转换，返回默认值17
                print(f"警告：出勤天数配置 '{attendance_config}' 格式不正确，使用默认值17")
                return 17
        
        # 其他情况返回默认值17
        print(f"警告：出勤天数配置类型 '{type(attendance_config)}' 不支持，使用默认值17")
        return 17
    
    def generate_excel(self, config=None):
        """生成考勤Excel文件"""
        # 使用默认配置或传入的配置
        if config is None:
            config = self.default_config
        
        # 获取需要生成的月份列表
        months = self.get_months_between(config['start_month'], config['end_month'])
        
        # 创建Excel工作簿
        wb = Workbook()
        
        # 为每个月创建一个sheet页
        for month_info in months:
            sheet_name = f"{month_info['formatted']}打卡"
            
            # 如果是第一个sheet，使用默认创建的，否则创建新的
            if len(wb.sheetnames) == 1 and wb.sheetnames[0] == 'Sheet':
                ws = wb.active
                ws.title = sheet_name
            else:
                ws = wb.create_sheet(title=sheet_name)
            
            # 设置表头 - 去掉了"月份"字段
            headers = ['序号', '姓名', '课题信息', '工资比例', '考勤天数', '工作日天数']
            
            # 添加日期列
            year, month = month_info['year'], month_info['month']
            first_day = datetime(year, month, 1)
            if month == 12:
                next_month = datetime(year + 1, 1, 1)
            else:
                next_month = datetime(year, month + 1, 1)
            last_day = next_month - timedelta(days=1)
            
            current_day = first_day
            while current_day <= last_day:
                # 格式化日期为'5月1日'样式
                date_str = f"{current_day.month}月{current_day.day}日"
                headers.append(date_str)
                current_day += timedelta(days=1)
            
            # 写入表头并设置样式
            ws.append(headers)
            
            # 为每个员工生成考勤数据
            for idx, employee in enumerate(config['employees'], 1):
                # 计算实际可用的工作日数量
                actual_workdays = self.get_workdays_in_month(year, month)
                
                # 获取配置的出勤天数（可能是范围）
                configured_days = self.get_attendance_days(employee['attendance_days'])
                
                # 确保出勤天数不超过实际可用工作日数量
                actual_attendance_days = min(configured_days, actual_workdays)
                
                # 生成出勤日期
                attendance_dates = self.generate_attendance_dates(
                    year, month, actual_attendance_days
                )
                
                # 计算工资比例：出勤天数 / 工作日天数
                if actual_workdays > 0:
                    salary_ratio = actual_attendance_days / actual_workdays
                    # 四舍五入向上取整
                    rounded_ratio = round(salary_ratio * 100)
                    # 格式化为整数百分比字符串
                    salary_ratio_str = f"{rounded_ratio}%"
                else:
                    salary_ratio_str = "0%"
                
                # 构建行数据，使用实际出勤天数和工作日数量 - 去掉了月份字段
                row_data = [
                    idx,  # 序号
                    employee['name'],  # 姓名
                    employee['subject'],  # 课题信息
                    salary_ratio_str,  # 工资比例（根据出勤天数自动计算）
                    actual_attendance_days,  # 实际考勤天数
                    actual_workdays,  # 实际工作日天数
                ]
                
                # 添加日期列数据
                current_day = first_day
                while current_day <= last_day:
                    # 检查是否为出勤日期
                    if current_day in attendance_dates:
                        row_data.append('√')
                    else:
                        row_data.append('')
                    current_day += timedelta(days=1)
                
                # 写入行数据
                ws.append(row_data)
            
            # 设置所有单元格居中对齐并添加边框
            self._format_excel_cells(ws)
        
        # 保存Excel文件
        output_dir = '考勤表'
        if not os.path.exists(output_dir):
            os.makedirs(output_dir)
        
        # 尝试保存文件，如果遇到权限错误则使用时间戳生成新文件名
        try:
            output_file = os.path.join(output_dir, f"{config['project_name']}_考勤表.xlsx")
            wb.save(output_file)
        except PermissionError:
            # 如果文件被占用，使用时间戳生成新文件名
            timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
            output_file = os.path.join(output_dir, f"{config['project_name']}_考勤表_{timestamp}.xlsx")
            wb.save(output_file)
        
        print(f"考勤Excel文件已生成: {output_file}")
        return output_file

def parse_arguments():
    """解析命令行参数"""
    parser = argparse.ArgumentParser(description='考勤Excel文件生成器')
    parser.add_argument('-c', '--config', help='配置文件路径', default='attendance_config.json')
    
    return parser.parse_args()

# 示例用法
if __name__ == "__main__":
    # 解析命令行参数
    args = parse_arguments()
    
    # 创建生成器实例
    generator = AttendanceExcelGenerator()
    
    # 从配置文件加载配置
    config = generator.load_config_from_file(args.config)
    
    # 使用配置生成Excel文件
    generator.generate_excel(config)
    
    print("\n注意：本脚本不包含默认配置，必须通过配置文件指定所有必要的配置项。")
    print("提示：如需自定义配置，请修改配置文件 'attendance_config.json'，或使用 -c 参数指定其他配置文件路径")
    print("配置文件中可自定义的项包括：项目名称、起始月份、结束月份、员工信息（姓名、课题信息、出勤天数）、节假日信息等")
    print("出勤天数支持两种格式：1. 固定天数（如19）；2. 天数范围（如'18-22'或'18~22'），系统会在范围内随机选择实际出勤天数")
    print("工资比例会根据员工的出勤天数与当月工作日天数的比率自动计算，无需在配置文件中指定。")