#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Quick test for pivot-table-analyzer skill
"""

import sys
import os

# Add parent directory to path
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from scripts.create_pivot_table import analyze_data, create_pivot_table

def test_analyze():
    """Test data analysis"""
    print("="*60)
    print("测试1: 数据分析")
    print("="*60)
    
    # 使用当前目录的订单管理.xlsx
    file_path = os.path.join(os.path.dirname(os.path.dirname(__file__)), '..', '..', '订单管理.xlsx')
    
    if not os.path.exists(file_path):
        print(f"错误: 找不到测试文件 {file_path}")
        return False
    
    result = analyze_data(file_path, sheet_name='数据')
    
    if result:
        print("\n分析成功!")
        print(f"文件: {result['file_path']}")
        print(f"工作表: {result['sheet_name']}")
        print(f"总行数: {result['total_rows']}")
        print(f"总列数: {result['total_cols']}")
        print(f"列名: {', '.join(result['headers'])}")
        return True
    else:
        print("\n分析失败!")
        return False


def test_create_pivot():
    """Test pivot table creation"""
    print("\n" + "="*60)
    print("测试2: 创建透视表")
    print("="*60)
    
    file_path = os.path.join(os.path.dirname(os.path.dirname(__file__)), '..', '..', '订单管理.xlsx')
    
    if not os.path.exists(file_path):
        print(f"错误: 找不到测试文件 {file_path}")
        return False
    
    success = create_pivot_table(
        file_path=file_path,
        sheet_name='数据',
        row_field='推荐人姓名',
        value_field='资金账号'
    )
    
    if success:
        print("\n透视表创建成功!")
        return True
    else:
        print("\n透视表创建失败!")
        return False


if __name__ == '__main__':
    print("Pivot Table Analyzer 测试")
    print("="*60)
    
    # 测试分析
    analyze_ok = test_analyze()
    
    # 如果分析成功，继续测试创建
    if analyze_ok:
        input("\n按Enter继续测试透视表创建...")
        create_ok = test_create_pivot()
        
        if analyze_ok and create_ok:
            print("\n" + "="*60)
            print("所有测试通过!")
            print("="*60)
        else:
            print("\n部分测试失败")
            sys.exit(1)
    else:
        print("\n测试失败")
        sys.exit(1)
