# Pivot Table Analyzer - 使用场景

## 场景1: 统计每个推荐人的客户数量

**用户需求**:
> "请分析订单管理.xlsx，统计每个推荐人有多少个客户，资金账号是客户的唯一标识"

**AI操作**:

1. 分析数据结构
```bash
python scripts/create_pivot_table.py --file "订单管理.xlsx" --analyze
```

2. 确认列名
- 推荐人姓名（分组字段）
- 资金账号（计数字段，唯一标识）

3. 创建透视表
```bash
python scripts/create_pivot_table.py \
  --file "订单管理.xlsx" \
  --sheet "数据" \
  --row-field "推荐人姓名" \
  --value-field "资金账号"
```

**结果**:
- 李四: 2个客户
- 王五: 2个客户
- 张三: 1个客户
- 总计: 5个客户

---

## 场景2: 统计每个销售员的客户数

**用户需求**:
> "分析销售表，看每个销售员有多少个不同的客户"

**AI操作**:

1. 分析数据
```bash
python scripts/create_pivot_table.py --file "销售表.xlsx" --analyze
```

2. 确认列名（假设）
- 销售员（分组字段）
- 客户ID（计数字段，唯一标识）

3. 创建透视表
```bash
python scripts/create_pivot_table.py \
  --file "销售表.xlsx" \
  --sheet "销售数据" \
  --row-field "销售员" \
  --value-field "客户ID"
```

---

## 场景3: 统计每个部门的员工数

**用户需求**:
> "统计员工表中每个部门有多少人"

**AI操作**:

1. 分析数据
```bash
python scripts/create_pivot_table.py --file "员工表.xlsx" --analyze
```

2. 创建透视表
```bash
python scripts/create_pivot_table.py \
  --file "员工表.xlsx" \
  --sheet "员工数据" \
  --row-field "部门" \
  --value-field "员工ID"
```

---

## 场景4: 统计每个产品的订单数

**用户需求**:
> "看每个产品有多少个不同的订单"

**AI操作**:
```bash
python scripts/create_pivot_table.py \
  --file "订单表.xlsx" \
  --row-field "产品名称" \
  --value-field "订单号"
```

---

## 重要提示

### WPS用户
如果透视表的"非重复计数"不准确，请手动设置：
1. 右键点击透视表数值
2. 选择"值字段设置"
3. 选择"非重复计数"
4. 点击确定

### Excel用户
Microsoft Excel对非重复计数支持更好，通常能自动正确显示。

### 数据要求
- ✅ 第一行必须是列标题
- ✅ 不能有合并单元格
- ✅ 数据中间不能有空行
- ✅ 列名必须与参数完全匹配
