---
name: process-order
description: 处理小红书订单Excel数据。按规则删除列、排序、筛选、解析SKU规格、计算单价总价。
tools:
- Read
- Bash
---

# 小红书订单数据处理工具

## 功能说明

处理小红书订单Excel表格数据，按规则完成以下操作：

1. **删除指定列** - 移除59列无关数据
2. **排序** - 按订单创建时间升序排列
3. **筛选时间** - 删除早于指定截止时间的订单
4. **筛选状态** - 删除"已取消"订单
5. **解析规格** - 从SKU规格提取规格信息（手柄小窗→手柄小窗，四边磁吸+金刚网+尺寸→尺寸）
6. **计算价格** - 插入单价、总价列（基于商家应收金额和SKU件数）

## 使用方法

### 参数说明

| 参数 | 说明 | 必须 | 默认值 |
|------|------|------|--------|
| input_file | 输入Excel文件路径 | 是 | - |
| output_file | 输出Excel文件路径 | 否 | 原目录生成 `*_processed.xlsx` |
| cutoff_time | 截止时间（筛选订单创建时间>=此时间） | 否 | `2026/5/11 11:00:00` |

### 支持的时间格式

- `2026/5/11 11:00:00`
- `2026-05-11 11:00:00`
- `2026/5/11`
- `2026-05-11`

### 执行命令

```bash
python3 ~/.claude/skills/process-order/process_order.py "<输入文件>" [输出文件] [截止时间]
```

### 示例

```bash
# 基本用法
python3 ~/.claude/skills/process-order/process_order.py "/path/to/input.xlsx"

# 指定输出路径
python3 ~/.claude/skills/process-order/process_order.py "/path/to/input.xlsx" "/path/to/output.xlsx"

# 指定截止时间
python3 ~/.claude/skills/process-order/process_order.py "/path/to/input.xlsx" "" "2026/5/15 00:00:00"

# 同时指定输出和截止时间
python3 ~/.claude/skills/process-order/process_order.py "/path/to/input.xlsx" "/path/to/output.xlsx" "2026-05-15"
```

## 输出结果

- 数据按订单创建时间升序排列
- 删除早于截止时间的数据
- 删除已取消订单
- 新增"规格"列（解析自SKU规格）
- 新增"单价"列（商家应收金额 ÷ SKU件数）
- 新增"总价"列（单价 × SKU件数）

## 脚本位置

`~/.claude/skills/process-order/process_order.py`