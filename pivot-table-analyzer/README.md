# Excel Pivot Table Analyzer

自动创建带有非重复计数功能的Excel数据透视表。

## 功能特点

- ✅ 自动分析Excel数据结构
- ✅ 创建数据透视表并设置非重复计数
- ✅ 支持中英文环境
- ✅ 兼容WPS和Microsoft Excel

## 安装依赖

```bash
pip install pywin32 pandas openpyxl
```

## 使用方法

### 方法1: 命令行使用

#### 1. 先分析数据结构

```bash
python scripts/create_pivot_table.py --file "订单管理.xlsx" --analyze
```

输出示例:
```
数据分析结果
============================================================
文件: F:\项目\订单管理.xlsx
工作表: 数据
总行数: 7
总列数: 2

列名: 资金账号, 推荐人姓名

示例数据 (前5行):
  Row 1: [2099000001, '张三']
  Row 2: [2099000002, '李四']
  ...
```

#### 2. 创建透视表

```bash
python scripts/create_pivot_table.py \
  --file "订单管理.xlsx" \
  --sheet "数据" \
  --row-field "推荐人姓名" \
  --value-field "资金账号"
```

### 方法2: Python代码调用

```python
from scripts.create_pivot_table import create_pivot_table, analyze_data

# 分析数据
result = analyze_data('订单管理.xlsx', sheet_name='数据')
print(f"列名: {result['headers']}")

# 创建透视表
success = create_pivot_table(
    file_path='订单管理.xlsx',
    sheet_name='数据',
    row_field='推荐人姓名',
    value_field='资金账号'
)
```

## 参数说明

| 参数 | 必需 | 说明 | 默认值 |
|------|------|------|--------|
| --file | 是 | Excel文件路径 | - |
| --sheet | 否 | 工作表名称 | 数据 |
| --row-field | 是 | 行字段列名 | - |
| --value-field | 是 | 值字段列名 | - |
| --header-row | 否 | 标题行行号 | 1 |
| --analyze | 否 | 仅分析数据 | False |

## 使用场景示例

### 场景1: 统计每个推荐人的客户数量

**需求**: 资金账号是客户的唯一标识，需要统计每个推荐人有多少个唯一客户。

**步骤**:
```bash
# 1. 分析数据
python scripts/create_pivot_table.py --file "订单管理.xlsx" --analyze

# 2. 确认列名后创建透视表
python scripts/create_pivot_table.py \
  --file "订单管理.xlsx" \
  --sheet "数据" \
  --row-field "推荐人姓名" \
  --value-field "资金账号"
```

**结果**: 透视表会显示每个推荐人对应的唯一客户数量。

### 场景2: 统计每个部门的员工数量

```bash
python scripts/create_pivot_table.py \
  --file "员工表.xlsx" \
  --sheet "员工数据" \
  --row-field "部门" \
  --value-field "员工ID"
```

### 场景3: 统计每个产品的订单数量

```bash
python scripts/create_pivot_table.py \
  --file "订单表.xlsx" \
  --sheet "订单" \
  --row-field "产品名称" \
  --value-field "订单号"
```

## 重要说明

### 关于非重复计数

1. **xlDistinctCount = 11**: 脚本使用此常量实现非重复计数
2. **WPS兼容性**: WPS的VBA实现可能不稳定，如果结果不正确，请手动设置:
   - 右键点击透视表数值
   - 选择"值字段设置"
   - 选择"非重复计数"
   - 点击确定

### 数据要求

- ✅ 第一行必须是列标题
- ✅ 数据中不能有合并单元格
- ✅ 数据中间不能有空行
- ✅ 列名必须与参数完全匹配

### 刷新数据

添加新数据后:
1. 保存文件
2. 打开透视表工作表
3. 右键点击透视表 -> 刷新

## 故障排除

### 问题1: 找不到文件
**错误**: `Error: File not found`
**解决**: 使用完整文件路径，或确认当前工作目录

### 问题2: 找不到工作表
**错误**: `Error: Sheet '数据' not found`
**解决**: 使用 `--analyze` 参数查看所有工作表名称

### 问题3: 找不到列名
**错误**: `Error: Row field 'XXX' not found`
**解决**: 使用 `--analyze` 参数查看所有列名，注意大小写和空格

### 问题4: 权限被拒绝
**错误**: `PermissionError`
**解决**: 关闭Excel后重试，或使用:
```bash
powershell -Command "Stop-Process -Name 'excel' -Force"
```

## 技术细节

### 实现原理

1. 使用 `win32com` 调用Excel COM接口
2. 创建 PivotCache 和 PivotTable
3. 设置行字段 (`xlRowField = 1`)
4. 设置数据字段为非重复计数 (`xlDistinctCount = 11`)

### 代码结构

```
pivot-table-analyzer/
├── SKILL.md                      # Skill说明文档
├── README.md                     # 使用说明
├── scripts/
│   └── create_pivot_table.py     # 主脚本
└── examples/                     # 示例文件
```

## 版本历史

- v1.0.0 (2026-02-19)
  - 初始版本
  - 支持基本的透视表创建
  - 支持非重复计数功能
  - 支持数据分析功能

## 许可证

MIT License

## 联系方式

如有问题或建议，请提交Issue。
