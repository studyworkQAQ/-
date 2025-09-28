import os
import json
from datetime import datetime
import pandas as pd

# 测试函数：验证脚本功能

def test_config_file_not_exist():
    """测试配置文件不存在的情况"""
    print("=== 测试：配置文件不存在的情况 ===")
    # 运行脚本并指定不存在的配置文件
    result = os.system('python attendance_excel_generator.py -c 不存在的测试配置.json')
    print(f"退出码: {result}")
    print("提示：配置文件不存在时，应显示错误信息并提供配置文件模板")
    print()

def test_config_file_format_error():
    """测试配置文件格式错误的情况"""
    print("=== 测试：配置文件格式错误的情况 ===")
    # 运行脚本并指定格式错误的配置文件
    result = os.system('python attendance_excel_generator.py -c 格式错误的配置文件.json')
    print(f"退出码: {result}")
    print("提示：配置文件格式错误时，应显示错误信息并提供配置文件模板")
    print()

def test_valid_config_file():
    """测试有效的配置文件"""
    print("=== 测试：有效的配置文件 ===")
    # 使用现有的有效配置文件运行脚本
    result = os.system('python attendance_excel_generator.py')
    print(f"退出码: {result}")
    print("提示：有效配置文件时，应成功生成Excel文件")
    print()
    
    # 检查生成的Excel文件
    check_excel_file()

def check_excel_file():
    """检查生成的Excel文件中的工资比例计算"""
    print("=== 检查生成的Excel文件 ===")
    
    # 查找最新的考勤表文件
    attendance_dir = '考勤表'
    if not os.path.exists(attendance_dir):
        print(f"错误：未找到考勤表目录 '{attendance_dir}'")
        return
    
    # 获取目录中的所有文件并按修改时间排序
    files = [os.path.join(attendance_dir, f) for f in os.listdir(attendance_dir) 
             if f.endswith('.xlsx') and not f.startswith('~$')]
    if not files:
        print("错误：未找到考勤表Excel文件")
        return
    
    # 按修改时间排序，获取最新的文件
    latest_file = max(files, key=os.path.getmtime)
    print(f"找到最新的考勤表文件: {latest_file}")
    
    try:
        # 读取Excel文件
        excel_data = pd.ExcelFile(latest_file)
        
        # 检查每个Sheet
        for sheet_name in excel_data.sheet_names:
            print(f"\n检查Sheet: {sheet_name}")
            df = pd.read_excel(latest_file, sheet_name=sheet_name)
            
            # 检查是否包含工资比例列
            if '工资比例' in df.columns:
                print(f"✅ 包含工资比例列")
                # 显示前几行的工资比例
                print("前5行的工资比例:")
                print(df['工资比例'].head())
            else:
                print("❌ 未找到工资比例列")
                
        print("\n✅ Excel文件检查完成")
    except Exception as e:
        print(f"❌ 检查Excel文件时出错: {str(e)}")

if __name__ == "__main__":
    print("考勤Excel生成器测试脚本")
    print(f"当前时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    print("======================================")
    
    # 运行测试
    test_valid_config_file()  # 先测试有效的配置文件，确保有Excel文件生成
    test_config_file_not_exist()
    test_config_file_format_error()
    
    print("======================================")
    print("测试完成！")