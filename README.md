# Excel Pivot Table Analyzer / Excel数据透视表分析器

[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](https://opensource.org/licenses/MIT)
[![Python 3.x](https://img.shields.io/badge/Python-3.x-blue.svg)](https://www.python.org/)

自动创建带有非重复计数功能的Excel数据透视表。支持WPS和Microsoft Excel。

## ✨ 功能特点

- ✅ **自动分析** - 智能识别Excel数据结构
- ✅ **非重复计数** - 自动设置Distinct Count
- ✅ **通用性强** - 适用于任何Excel文件
- ✅ **易于使用** - 一条命令完成所有操作
- ✅ **多语言支持** - 中英文界面

## 🚀 快速开始

### 安装依赖

```bash
pip install pywin32 pandas openpyxl
```

### 使用方法

#### 1. 分析数据

```bash
python scripts/create_pivot_table.py --file "你的文件.xlsx" --analyze
```

输出示例：
```
数据分析结果
============================================================
文件: F:\项目\你的文件.xlsx
工作表: 数据
总行数: 100
总列数: 5

列名: 订单号, 客户ID, 产品名称, 销售员, 金额
```

#### 2. 创建透视表

```bash
python scripts/create_pivot_table.py \
  --file "你的文件.xlsx" \
  --sheet "数据" \
  --row-field "销售员" \
  --value-field "客户ID"
```

输出示例：
```
透视表创建成功!
统计结果:
  李四: 2
  王五: 2
  张三: 1
  总计: 5
```

## 📖 使用场景

### 场景1: 统计推荐人的客户数量

```bash
python scripts/create_pivot_table.py \
  --file "订单管理.xlsx" \
  --row-field "推荐人姓名" \
  --value-field "资金账号"
```

### 场景2: 统计销售员的客户数

```bash
python scripts/create_pivot_table.py \
  --file "销售表.xlsx" \
  --row-field "销售员" \
  --value-field "客户ID"
```

### 场景3: 统计部门的员工数

```bash
python scripts/create_pivot_table.py \
  --file "员工表.xlsx" \
  --row-field "部门" \
  --value-field "员工ID"
```

## 📋 参数说明

| 参数 | 必需 | 说明 | 默认值 |
|------|------|------|--------|
| `--file` | ✅ | Excel文件路径 | - |
| `--sheet` | ❌ | 工作表名称 | 数据 |
| `--row-field` | ✅* | 行字段列名 | - |
| `--value-field` | ✅* | 值字段列名 | - |
| `--header-row` | ❌ | 标题行行号 | 1 |
| `--analyze` | ❌ | 仅分析数据 | False |

*使用`--analyze`时不需要

## 🔧 技术架构

### 核心技术

- **win32com** - Excel COM自动化
- **xlDistinctCount = 11** - 非重复计数实现

### 工作原理

1. 使用COM接口调用Excel/WPS
2. 创建PivotCache和PivotTable
3. 设置行字段和数据字段
4. 配置非重复计数（Distinct Count）
5. 刷新并保存结果

## 📁 项目结构

```
pivot-table-analyzer/
├── README.md                # 项目说明
├── QUICKSTART.md            # 快速开始指南
├── EXAMPLES.md              # 使用场景示例
├── INSTALL.md               # 安装信息
├── requirements.txt         # Python依赖
├── examples.bat             # Windows示例脚本
├── SKILL.md                 # Claude Skill定义
└── scripts/
    ├── create_pivot_table.py  # 主脚本 ⭐
    └── test_skill.py          # 测试脚本
```

## ⚠️ 注意事项

### WPS用户

WPS的VBA实现可能不稳定，如果非重复计数不准确，请手动设置：

1. 右键点击透视表数值
2. 选择"值字段设置"
3. 选择"非重复计数"
4. 点击确定

### 数据要求

- ✅ 第一行必须是列标题
- ✅ 不能有合并单元格
- ✅ 数据中间不能有空行
- ✅ 列名必须与参数完全匹配

## 🐛 故障排除

### 问题：找不到文件

**解决方案**：使用完整文件路径

```bash
python scripts/create_pivot_table.py --file "C:\完整\路径\文件.xlsx" --analyze
```

### 问题：找不到列名

**解决方案**：先用`--analyze`查看所有列名

```bash
python scripts/create_pivot_table.py --file "文件.xlsx" --analyze
```

### 问题：权限被拒绝

**解决方案**：关闭Excel后重试

```bash
# Windows
taskkill /F /IM excel.exe

# 或使用PowerShell
powershell -Command "Stop-Process -Name 'excel' -Force"
```

## 📊 示例结果

### 输入数据

| 资金账号 | 推荐人姓名 |
|---------|----------|
| 2099000001 | 张三 |
| 2099000002 | 李四 |
| 2099000003 | 王五 |
| 2099000004 | 王五 |
| 2099000004 | 王五 |
| 2099000004 | 王五 |
| 2099000008 | 李四 |

### 输出结果

| 推荐人 | 客户数量 |
|--------|---------|
| 李四 | 2 |
| 王五 | 2 |
| 张三 | 1 |
| 总计 | 5 |

## 🤝 贡献

欢迎提交Issue和Pull Request！

## 📝 版本历史

### v1.0.0 (2026-02-20)

- ✅ 初始版本
- ✅ 支持数据透视表创建
- ✅ 支持非重复计数
- ✅ 支持数据分析功能
- ✅ 支持Claude Skill集成

## 📄 许可证

[MIT License](LICENSE)

## 👤 作者

Created with ❤️ by AI Assistant

## 🙏 致谢

感谢以下技术和资源：

- Microsoft Excel COM接口
- WPS Office兼容性
- Python win32com库
- Claude AI Skill系统

---

**如果这个项目对您有帮助，请给一个 ⭐️ Star！**
