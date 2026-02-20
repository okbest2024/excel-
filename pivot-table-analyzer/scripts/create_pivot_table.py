#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Excel Pivot Table Creator with Distinct Count
Creates pivot tables with non-duplicate counting functionality
"""

import os
import sys
import argparse
import win32com.client
from win32com.client import constants

def create_pivot_table(file_path, sheet_name='数据', row_field=None, value_field=None, header_row=1):
    """
    Create a pivot table with distinct count
    
    Args:
        file_path: Path to Excel file
        sheet_name: Name of data sheet
        row_field: Column name for row grouping
        value_field: Column name for value counting
        header_row: Row number containing headers (default: 1)
    
    Returns:
        True if successful, False otherwise
    """
    
    # Validate file exists
    if not os.path.exists(file_path):
        print(f"Error: File not found: {file_path}")
        return False
    
    # Get absolute path
    abs_path = os.path.abspath(file_path)
    excel = None
    
    try:
        # Start Excel
        excel = win32com.client.Dispatch('Excel.Application')
        excel.Visible = True
        excel.DisplayAlerts = False
        
        # Open workbook
        wb = excel.Workbooks.Open(abs_path)
        
        # Get data sheet
        try:
            ws_data = wb.Worksheets(sheet_name)
        except:
            print(f"Error: Sheet '{sheet_name}' not found")
            print(f"Available sheets: {[ws.Name for ws in wb.Worksheets]}")
            excel.Quit()
            return False
        
        # Find last row with data
        last_row = ws_data.Cells(ws_data.Rows.Count, 1).End(-4162).Row  # xlUp
        
        # Find last column with data
        last_col = ws_data.Cells(header_row, ws_data.Columns.Count).End(-4159).Column  # xlToLeft
        
        print(f"Data range: A{header_row}:{chr(64+last_col)}{last_row}")
        print(f"Total rows: {last_row - header_row}")
        
        # Find column indices for row_field and value_field
        row_col_idx = None
        value_col_idx = None
        
        for col in range(1, last_col + 1):
            header = ws_data.Cells(header_row, col).Value
            if header == row_field:
                row_col_idx = col
            if header == value_field:
                value_col_idx = col
        
        if row_col_idx is None:
            print(f"Error: Row field '{row_field}' not found in headers")
            print(f"Available headers: {[ws_data.Cells(header_row, col).Value for col in range(1, last_col + 1)]}")
            excel.Quit()
            return False
        
        if value_col_idx is None:
            print(f"Error: Value field '{value_field}' not found in headers")
            print(f"Available headers: {[ws_data.Cells(header_row, col).Value for col in range(1, last_col + 1)]}")
            excel.Quit()
            return False
        
        print(f"Row field '{row_field}' found in column {chr(64+row_col_idx)}")
        print(f"Value field '{value_field}' found in column {chr(64+value_col_idx)}")
        
        # Delete existing pivot table sheet if exists
        for ws in list(wb.Worksheets):
            if '透视表' in ws.Name or 'PivotTable' in ws.Name or 'Statistics' in ws.Name or '统计' in ws.Name:
                ws.Delete()
        
        # Create new pivot table sheet
        ws_pivot = wb.Worksheets.Add(After=wb.Worksheets(wb.Worksheets.Count))
        ws_pivot.Name = '透视表'
        
        # Create pivot table
        data_range = f"{sheet_name}!R{header_row}C1:R{last_row}C{last_col}"
        
        pc = wb.PivotCaches().Create(
            SourceType=1,  # xlDatabase
            SourceData=data_range
        )
        
        pt = pc.CreatePivotTable(
            TableDestination=ws_pivot.Range('A3'),
            TableName='PivotTable1'
        )
        
        # Set row field
        pt.PivotFields(row_field).Orientation = 1  # xlRowField
        
        # Add data field with distinct count (11)
        df = pt.AddDataField(
            pt.PivotFields(value_field),
            f'{value_field}(非重复)',
            11  # xlDistinctCount
        )
        
        # Refresh pivot table
        pt.RefreshTable()
        
        # Display results
        print("\n" + "="*50)
        print("透视表创建成功!")
        print("="*50)
        print(f"\n统计结果:")
        
        for row in range(3, last_row + 5):
            val1 = ws_pivot.Cells(row, 1).Value
            val2 = ws_pivot.Cells(row, 2).Value
            if val1 and val2:
                try:
                    # Try to convert to int if possible
                    if isinstance(val2, (int, float)):
                        print(f"  {val1}: {int(val2)}")
                    else:
                        print(f"  {val1}: {val2}")
                except:
                    print(f"  {val1}: {val2}")
        
        # Save workbook
        wb.Save()
        print(f"\n文件已保存: {abs_path}")
        print("\n注意: Excel保持打开状态，请检查透视表结果")
        print("如果非重复计数不正确，请手动设置:")
        print("  1. 右键点击透视表数值")
        print("  2. 选择'值字段设置'")
        print("  3. 选择'非重复计数'")
        print("  4. 点击确定")
        
        # Don't quit Excel - let user verify
        return True
        
    except Exception as e:
        print(f"Error: {e}")
        if excel:
            try:
                excel.Quit()
            except:
                pass
        return False


def analyze_data(file_path, sheet_name='数据', header_row=1):
    """
    Analyze Excel data structure and suggest pivot table configuration
    
    Args:
        file_path: Path to Excel file
        sheet_name: Name of data sheet
        header_row: Row number containing headers
    
    Returns:
        Dictionary with analysis results
    """
    
    if not os.path.exists(file_path):
        print(f"Error: File not found: {file_path}")
        return None
    
    abs_path = os.path.abspath(file_path)
    excel = None
    
    try:
        excel = win32com.client.Dispatch('Excel.Application')
        excel.Visible = False
        excel.DisplayAlerts = False
        
        wb = excel.Workbooks.Open(abs_path)
        
        try:
            ws_data = wb.Worksheets(sheet_name)
        except:
            print(f"Error: Sheet '{sheet_name}' not found")
            print(f"Available sheets: {[ws.Name for ws in wb.Worksheets]}")
            excel.Quit()
            return None
        
        # Find data range
        last_row = ws_data.Cells(ws_data.Rows.Count, 1).End(-4162).Row
        last_col = ws_data.Cells(header_row, ws_data.Columns.Count).End(-4159).Column
        
        # Get headers
        headers = []
        for col in range(1, last_col + 1):
            header = ws_data.Cells(header_row, col).Value
            if header:
                headers.append(header)
        
        # Get sample data
        sample_data = []
        for row in range(header_row + 1, min(header_row + 6, last_row + 1)):
            row_data = []
            for col in range(1, last_col + 1):
                val = ws_data.Cells(row, col).Value
                row_data.append(val)
            sample_data.append(row_data)
        
        wb.Close()
        excel.Quit()
        
        return {
            'file_path': abs_path,
            'sheet_name': sheet_name,
            'headers': headers,
            'total_rows': last_row - header_row,
            'total_cols': last_col,
            'sample_data': sample_data
        }
        
    except Exception as e:
        print(f"Error analyzing data: {e}")
        if excel:
            try:
                excel.Quit()
            except:
                pass
        return None


def main():
    parser = argparse.ArgumentParser(description='Create Excel pivot table with distinct count')
    parser.add_argument('--file', required=True, help='Excel file path')
    parser.add_argument('--sheet', default='数据', help='Sheet name (default: 数据)')
    parser.add_argument('--row-field', help='Row field column name')
    parser.add_argument('--value-field', help='Value field column name')
    parser.add_argument('--header-row', type=int, default=1, help='Header row number (default: 1)')
    parser.add_argument('--analyze', action='store_true', help='Only analyze data, don\'t create pivot table')
    
    args = parser.parse_args()
    
    # 验证参数
    if not args.analyze:
        if not args.row_field or not args.value_field:
            parser.error("--row-field and --value-field are required when not using --analyze")
    
    if args.analyze:
        result = analyze_data(args.file, args.sheet, args.header_row)
        if result:
            print("\n" + "="*60)
            print("数据分析结果")
            print("="*60)
            print(f"\n文件: {result['file_path']}")
            print(f"工作表: {result['sheet_name']}")
            print(f"总行数: {result['total_rows']}")
            print(f"总列数: {result['total_cols']}")
            print(f"\n列名: {', '.join(result['headers'])}")
            print(f"\n示例数据 (前5行):")
            for i, row in enumerate(result['sample_data'], 1):
                print(f"  Row {i}: {row}")
    else:
        success = create_pivot_table(
            args.file,
            args.sheet,
            args.row_field,
            args.value_field,
            args.header_row
        )
        if not success:
            sys.exit(1)


if __name__ == '__main__':
    main()
