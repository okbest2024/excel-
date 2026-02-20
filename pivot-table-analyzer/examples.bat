@echo off
chcp 65001 >nul
echo ========================================
echo Excel Pivot Table Analyzer - 使用示例
echo ========================================
echo.

echo 示例1: 分析数据
echo python scripts\create_pivot_table.py --file "订单管理.xlsx" --analyze
echo.

echo 示例2: 创建透视表
echo python scripts\create_pivot_table.py --file "订单管理.xlsx" --sheet "数据" --row-field "推荐人姓名" --value-field "资金账号"
echo.

echo ========================================
echo 参数说明
echo ========================================
echo --file        Excel文件路径 (必需)
echo --sheet       工作表名称 (默认: 数据)
echo --row-field   行字段列名 (必需)
echo --value-field 值字段列名 (必需)
echo --header-row  标题行行号 (默认: 1)
echo --analyze     仅分析数据
echo.

pause
