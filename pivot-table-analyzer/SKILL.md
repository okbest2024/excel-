---
name: pivot-table-analyzer
description: "Use this skill when user wants to analyze Excel data with pivot tables, especially when needing distinct count (non-duplicate counting). 自动创建Excel数据透视表，支持非重复计数。适用于：统计每个销售员的客户数、每个部门的员工数、每个推荐人的客户数等场景。"
license: MIT
---

# Excel Pivot Table Analyzer / Excel数据透视表分析器

自动创建带有非重复计数功能的Excel数据透视表。

## 触发场景 / When to Trigger

**中文触发词**:
- "统计每个XXX有多少个YYY"
- "分析XX表，统计..."
- "创建透视表"
- "非重复计数"
- "去重统计"
- "唯一客户数"
- "每个推荐人的客户数"
- "每个销售员的客户数"

**English Triggers**:
- "Create a pivot table"
- "Count unique/distinct values"
- "How many customers per..."
- "Non-duplicate count"
- "Distinct count analysis"

## 快速开始 / Quick Start

### 典型工作流程

1. **用户提供Excel文件**，提出分析需求
2. **AI先读取文件**，了解数据结构
3. **确认列名**，找到分组字段和计数字段
4. **运行脚本**，自动创建透视表
5. **Excel保持打开**，用户验证结果

### 使用示例

**用户**: "请分析订单管理.xlsx，统计每个推荐人有多少个客户，资金账号是客户唯一标识"

**AI操作流程**:
```bash
# 1. 先分析数据
python scripts/create_pivot_table.py --file "订单管理.xlsx" --analyze

# 2. 确认列名后创建透视表
python scripts/create_pivot_table.py \
  --file "订单管理.xlsx" \
  --sheet "数据" \
  --row-field "推荐人姓名" \
  --value-field "资金账号"
```

**输出结果**:
```
透视表创建成功!
统计结果:
  李四: 2
  王五: 2
  张三: 1
  总计: 5
```

## 脚本位置

```bash
C:\Users\Administrator\.claude\skills\pivot-table-analyzer\scripts\create_pivot_table.py
```

## Required Parameters

Before running the script, you MUST ask the user for:

1. **Excel file path** - Full path to the Excel file
2. **Data sheet name** - Name of the sheet containing data (default: "数据" or ask user)
3. **Row field column** - Column name for grouping (e.g., "推荐人姓名")
4. **Value field column** - Column name for counting (e.g., "资金账号")
5. **Column header row** - Row number containing headers (default: 1)

## Usage

### Step 1: Read the Excel file first
```python
import pandas as pd
df = pd.read_excel('file.xlsx', sheet_name='数据')
print(df.head())
print(df.columns.tolist())
```

### Step 2: Confirm column names with user
Ask user to confirm:
- Which column to group by (row field)
- Which column to count (value field)
- Whether the column contains the unique identifier

### Step 3: Run the pivot table creation script
```bash
python scripts/create_pivot_table.py --file "path/to/file.xlsx" --sheet "数据" --row-field "推荐人姓名" --value-field "资金账号"
```

## Important Notes

### Distinct Count Implementation
The script uses `xlDistinctCount = 11` to implement non-duplicate counting.

### WPS Compatibility
- WPS may have issues with VBA-created pivot tables
- If distinct count doesn't work properly, instruct user to manually set it:
  1. Right-click on pivot table value
  2. Select "Value Field Settings"
  3. Choose "Distinct Count"
  4. Click OK

### Data Requirements
- Data must have column headers in the first row
- No merged cells in data range
- No blank rows in the middle of data

## Output

The script will:
1. Create a new "透视表" (PivotTable) sheet
2. Generate pivot table with distinct count
3. Display statistical results
4. Keep Excel open for user verification

## Example Workflow

1. User: "请分析订单管理.xlsx，统计每个推荐人有多少个客户"
2. Assistant reads file and identifies columns
3. Assistant asks: "请确认：推荐人姓名在B列，资金账号在A列，对吗？"
4. User confirms
5. Assistant runs script
6. Pivot table is created with correct distinct count

## Troubleshooting

### Issue: Distinct count shows wrong results
**Solution**: WPS VBA implementation may be unstable. Instruct user to manually set distinct count.

### Issue: Column names not found
**Solution**: Check actual column names by reading the file first with pandas.

### Issue: Permission denied error
**Solution**: Close Excel before running the script, or use `Stop-Process` command.

## Script Parameters

| Parameter | Required | Description |
|-----------|----------|-------------|
| --file | Yes | Excel file path |
| --sheet | No | Sheet name (default: "数据") |
| --row-field | Yes | Row field column name |
| --value-field | Yes | Value field column name |
| --header-row | No | Header row number (default: 1) |

## Best Practices

1. Always read the file first to understand data structure
2. Confirm column names with user before creating pivot table
3. Keep Excel open after creation for user verification
4. Provide clear instructions if manual steps are needed
