# 快速开始指南

## 安装

```bash
cd F:\ai-skills\pivot-table-analyzer
pip install -r requirements.txt
```

## 使用步骤

### 第1步: 分析数据

首先分析你的Excel文件，了解数据结构:

```bash
python scripts\create_pivot_table.py --file "你的文件.xlsx" --analyze
```

输出示例:
```
数据分析结果
============================================================
文件: F:\项目\你的文件.xlsx
工作表: 数据
总行数: 100
总列数: 5

列名: 订单号, 客户ID, 产品名称, 销售员, 金额
```

### 第2步: 创建透视表

根据分析结果，创建透视表:

```bash
python scripts\create_pivot_table.py ^
  --file "你的文件.xlsx" ^
  --sheet "数据" ^
  --row-field "销售员" ^
  --value-field "客户ID"
```

### 第3步: 验证结果

Excel会保持打开状态，检查透视表:
1. 查看统计结果是否正确
2. 如果非重复计数不对，右键点击数值 -> 值字段设置 -> 选择"非重复计数"

## 常见用例

### 1. 统计每个销售员的客户数
```bash
python scripts\create_pivot_table.py ^
  --file "销售数据.xlsx" ^
  --row-field "销售员" ^
  --value-field "客户ID"
```

### 2. 统计每个部门的人数
```bash
python scripts\create_pivot_table.py ^
  --file "员工表.xlsx" ^
  --row-field "部门" ^
  --value-field "员工ID"
```

### 3. 统计每个产品的订单数
```bash
python scripts\create_pivot_table.py ^
  --file "订单表.xlsx" ^
  --row-field "产品名称" ^
  --value-field "订单号"
```

## 参数详解

| 参数 | 必需 | 说明 | 示例 |
|------|------|------|------|
| --file | ✓ | Excel文件路径 | "订单管理.xlsx" |
| --sheet | | 工作表名称 | "数据" (默认) |
| --row-field | ✓ | 分组字段 | "推荐人姓名" |
| --value-field | ✓ | 计数字段 | "资金账号" |
| --header-row | | 标题行号 | 1 (默认) |
| --analyze | | 仅分析 | 无需参数 |

## 注意事项

1. **文件格式**: 必须是 .xlsx 格式
2. **标题行**: 第一行必须是列标题
3. **数据完整性**: 不能有合并单元格或空行
4. **列名匹配**: 列名必须与参数完全一致（区分大小写）

## 故障排除

### 问题: 找不到文件
- 使用完整路径
- 确保文件名正确

### 问题: 找不到列
- 先使用 --analyze 查看所有列名
- 注意大小写和空格

### 问题: Excel被锁定
- 关闭Excel后重试
- 或运行: `taskkill /F /IM excel.exe`

### 问题: 非重复计数不对
- WPS可能需要手动设置
- 右键 -> 值字段设置 -> 非重复计数

## 下一步

- 查看 README.md 了解更多功能
- 查看 SKILL.md 了解技术细节
- 运行 examples.bat 查看更多示例
