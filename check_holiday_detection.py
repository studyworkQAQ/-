# -*- coding: utf-8 -*-
"""
验证节假日检测功能的脚本
功能：
1. 测试chinese-calendar库的安装情况
2. 验证系统对2024-2025年重要日期的节假日判断是否正确
3. 对比chinese-calendar库和脚本的判断结果
"""

from datetime import datetime
import sys

# 尝试导入chinese-calendar库
print("=== 检查chinese-calendar库安装情况 ===")
try:
    import chinese_calendar
    has_chinese_calendar = True
    print("✓ chinese-calendar库已成功安装")
except ImportError:
    has_chinese_calendar = False
    print("✗ chinese-calendar库未安装")
    print("如需安装，请运行: pip install chinese-calendar")

# 尝试导入我们的考勤生成器类
print("\n=== 加载AttendanceExcelGenerator类 ===")
try:
    # 将当前目录添加到Python路径
    sys.path.append('d:\\工作任务')
    from attendance_excel_generator import AttendanceExcelGenerator, has_chinese_calendar as script_has_chinese_calendar
    print("✓ 成功加载AttendanceExcelGenerator类")
    generator = AttendanceExcelGenerator()
except Exception as e:
    print(f"✗ 加载AttendanceExcelGenerator类失败: {str(e)}")
    sys.exit(1)

# 定义一些测试日期（2024-2025年的重要节假日和工作日）
test_dates = [
    # 2024年测试日期
    (2024, 1, 1, "元旦（法定节假日）"),
    (2024, 2, 10, "春节第一天（法定节假日）"),
    (2024, 4, 4, "清明节（法定节假日）"),
    (2024, 5, 1, "劳动节（法定节假日）"),
    (2024, 6, 10, "端午节（法定节假日）"),
    (2024, 9, 15, "中秋节（法定节假日）"),
    (2024, 10, 1, "国庆节（法定节假日）"),
    (2024, 10, 12, "国庆节调休工作日"),
    (2024, 12, 31, "年末工作日"),
    (2024, 1, 6, "周六（周末）"),
    (2024, 1, 29, "周一（工作日）"),
    
    # 2025年测试日期
    (2025, 1, 1, "元旦（法定节假日）"),
    (2025, 2, 1, "春节第一天（法定节假日）"),
    (2025, 1, 11, "周六（周末）"),
    (2025, 1, 13, "周一（工作日）"),
]

print("\n=== 验证节假日判断功能 ===")
print(f"{'日期':<12}{'描述':<20}{'系统判断':<10}{'库判断':<10}{'结果'}")
print("-" * 70)

for year, month, day, description in test_dates:
    date = datetime(year, month, day)
    date_str = date.strftime("%Y-%m-%d")
    
    # 使用我们的脚本判断是否为节假日
    script_is_holiday = generator.is_holiday(date)
    
    # 使用chinese-calendar库判断是否为节假日（如果已安装）
    if has_chinese_calendar:
        library_is_workday = chinese_calendar.is_workday(date)
        library_is_holiday = not library_is_workday
        library_result = "节假日" if library_is_holiday else "工作日"
    else:
        library_result = "N/A"
    
    # 显示结果
    script_result = "节假日" if script_is_holiday else "工作日"
    
    # 判断结果是否一致
    if has_chinese_calendar:
        is_consistent = "✓ 一致" if script_is_holiday == library_is_holiday else "✗ 不一致"
    else:
        is_consistent = "N/A"
    
    print(f"{date_str:<12}{description:<20}{script_result:<10}{library_result:<10}{is_consistent}")

print("\n=== 总结 ===")
if has_chinese_calendar:
    print("1. chinese-calendar库已安装，系统会优先使用该库判断节假日")
    print("2. 该库包含了准确的中国法定节假日和调休信息")
else:
    print("1. chinese-calendar库未安装，系统使用硬编码的节假日数据")
    print("2. 硬编码数据可能不完全准确，特别是调休信息")
print("3. 建议安装chinese-calendar库以获取最准确的节假日信息")
print("4. 安装命令：pip install chinese-calendar")