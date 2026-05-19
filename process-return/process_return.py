#!/usr/bin/env python3
"""
小红书退货表数据处理脚本

用法:
  python3 process_return.py "<输入文件>" "<价格表文件>" [输出文件] [截止时间]

示例:
  python3 process_return.py "/path/to/退货表.xlsx" "/path/to/价格表.csv"
  python3 process_return.py "/path/to/退货表.xlsx" "/path/to/价格表.csv" "/path/to/output.xlsx"
  python3 process_return.py "/path/to/退货表.xlsx" "/path/to/价格表.csv" "" "2026/5/15 00:00:00"
"""

import openpyxl
import csv
import sys
import re
from datetime import datetime
from pathlib import Path


def parse_time(time_str):
    """解析时间字符串"""
    formats = [
        "%Y/%m/%d %H:%M:%S",
        "%Y-%m-%d %H:%M:%S",
        "%Y/%m/%d",
        "%Y-%m-%d"
    ]
    for fmt in formats:
        try:
            return datetime.strptime(time_str, fmt)
        except ValueError:
            continue
    raise ValueError(f"无法解析时间: {time_str}")


def parse_spec(product_name):
    """解析商品名称获取规格"""
    if not product_name:
        return ''
    name = str(product_name)
    if '手柄小窗' in name:
        return '小窗'
    if '四边磁吸+金刚网' in name:
        size_match = re.search(r'(\d+x\d+cm)', name)
        return size_match.group(1) if size_match else '四边磁吸+金刚网'
    size_match = re.search(r'(\d+x\d+cm)', name)
    return size_match.group(1) if size_match else ''


def load_price_map(price_file):
    """读取价格表"""
    price_map = {}
    with open(price_file, 'r', encoding='utf-8') as f:
        reader = csv.DictReader(f)
        for row in reader:
            spec = row.get('规格', '').strip()
            price = row.get('价格', '').strip()
            if spec:
                price_map[spec] = float(price) if price else 0
    return price_map


def process_return(input_file, price_file, output_file=None, cutoff_time_str="2026/5/11 11:00:00"):
    """处理退货表"""

    print(f"处理退货表: {input_file}")
    print(f"价格表: {price_file}")

    # 读取价格表
    price_map = load_price_map(price_file)
    print(f"读取价格表: {len(price_map)}条")

    # 读取退货表
    wb = openpyxl.load_workbook(input_file)
    ws = wb.active
    orig_headers = [cell.value for cell in ws[1]]

    print(f"原始数据: {ws.max_row - 1}行, {len(orig_headers)}列")

    # 读取所有数据行
    all_rows = []
    for row_idx in range(2, ws.max_row + 1):
        row_data = [ws.cell(row=row_idx, column=col_idx).value for col_idx in range(1, len(orig_headers) + 1)]
        all_rows.append(row_data)

    # ===== 步骤1: 按退货创建时间升序排序 =====
    return_time_col = orig_headers.index('退货创建时间') + 1

    def get_return_time(row):
        val = row[return_time_col - 1]
        if isinstance(val, datetime):
            return val
        if isinstance(val, str):
            try:
                return datetime.strptime(val, '%Y/%m/%d %H:%M:%S')
            except:
                try:
                    return datetime.strptime(val, '%Y-%m-%d %H:%M:%S')
                except:
                    return datetime.min
        return datetime.min

    all_rows.sort(key=get_return_time)
    print(f"排序完成: {len(all_rows)}行")

    # ===== 步骤2: 筛选时间（删除早于截止时间的数据） =====
    cutoff = parse_time(cutoff_time_str)
    filtered_rows = [row for row in all_rows if get_return_time(row) >= cutoff]
    print(f"筛选时间({cutoff_time_str})后: {len(filtered_rows)}行")

    # ===== 步骤3: 删除"未发货仅退款" =====
    aftersale_type_col = orig_headers.index('售后类型') + 1
    filtered_rows = [row for row in filtered_rows if row[aftersale_type_col - 1] != '未发货仅退款']
    print(f"删除'未发货仅退款'后: {len(filtered_rows)}行")

    # ===== 步骤4-9: 构建新数据 =====

    # 新表头顺序
    new_headers = [
        '订单号', '售后类型', '状态', '退货运单号', '商品名称', '规格', '价格', '申请退货数量', '总价',
        '商家发货运单号', '原因', '用户描述', '商家确认收货时间', '退货创建时间', '订单创建时间', '拦截发起时间', '备注'
    ]

    # 列索引
    col_idx = {
        '订单号': orig_headers.index('订单号'),
        '售后类型': orig_headers.index('售后类型'),
        '状态': orig_headers.index('状态'),
        '退货运单号': orig_headers.index('退货运单号'),
        '商品名称': orig_headers.index('商品名称'),
        '用户实付金额(元)': orig_headers.index('用户实付金额(元)'),
        '申请售后金额(元)': orig_headers.index('申请售后金额(元)'),
        '申请退货数量': orig_headers.index('申请退货数量'),
        '商家发货运单号': orig_headers.index('商家发货运单号'),
        '原因': orig_headers.index('原因'),
        '用户描述': orig_headers.index('用户描述'),
        '商家确认收货时间': orig_headers.index('商家确认收货时间'),
        '退货创建时间': orig_headers.index('退货创建时间'),
        '订单创建时间': orig_headers.index('订单创建时间'),
        '拦截发起时间': orig_headers.index('拦截发起时间'),
    }

    new_rows = []
    for row in filtered_rows:
        product_name = row[col_idx['商品名称']]
        actual_amount = row[col_idx['用户实付金额(元)']]
        apply_amount = row[col_idx['申请售后金额(元)']]
        qty = row[col_idx['申请退货数量']]

        # 解析规格
        spec = parse_spec(product_name)

        # 判断备注（金额不匹配填写"部分退"）
        remark = '部分退' if actual_amount != apply_amount else ''

        # 获取价格
        price = price_map.get(spec, '')

        # 计算总价
        try:
            qty_int = int(qty) if qty else 0
        except:
            qty_int = 0

        total_price = price * qty_int if price else ''

        new_row = [
            row[col_idx['订单号']],
            row[col_idx['售后类型']],
            row[col_idx['状态']],
            row[col_idx['退货运单号']],
            product_name,
            spec,
            price,          # 价格
            qty,            # 申请退货数量
            total_price,    # 总价
            row[col_idx['商家发货运单号']],
            row[col_idx['原因']],
            row[col_idx['用户描述']],
            row[col_idx['商家确认收货时间']],
            row[col_idx['退货创建时间']],
            row[col_idx['订单创建时间']],
            row[col_idx['拦截发起时间']],
            remark
        ]
        new_rows.append(new_row)

    print(f"构建完成: {len(new_rows)}行")

    # ===== 生成输出文件 =====
    if output_file is None:
        input_path = Path(input_file)
        output_file = str(input_path.parent / f"{input_path.stem}_processed.xlsx")

    new_wb = openpyxl.Workbook()
    new_ws = new_wb.active
    new_ws.title = '售后详情'

    # 写入表头
    for col_idx, header in enumerate(new_headers, 1):
        new_ws.cell(row=1, column=col_idx, value=header)

    # 写入数据
    for row_idx, row_data in enumerate(new_rows, 2):
        for col_idx, value in enumerate(row_data, 1):
            new_ws.cell(row=row_idx, column=col_idx, value=value)

    new_wb.save(output_file)

    # ===== 统计 =====
    filled_count = sum(1 for r in new_rows if r[6] != '')
    total_sum = sum(r[8] for r in new_rows if r[8] != '')
    remark_count = sum(1 for r in new_rows if r[16] == '部分退')

    print(f"\n========== 处理完成 ==========")
    print(f"总行数: {len(new_rows)}")
    print(f"已填充价格: {filled_count}条")
    print(f"价格总计: {total_sum:.2f}元")
    print(f"部分退: {remark_count}条")
    print(f"输出文件: {output_file}")

    return output_file


def main():
    if len(sys.argv) < 3:
        print(__doc__)
        sys.exit(1)

    input_file = sys.argv[1]
    price_file = sys.argv[2]
    output_file = sys.argv[3] if len(sys.argv) > 3 and sys.argv[3] else None
    cutoff_time = sys.argv[4] if len(sys.argv) > 4 else "2026/5/11 11:00:00"

    if not Path(input_file).exists():
        print(f"错误: 文件不存在 - {input_file}")
        sys.exit(1)

    if not Path(price_file).exists():
        print(f"错误: 价格表不存在 - {price_file}")
        sys.exit(1)

    try:
        process_return(input_file, price_file, output_file, cutoff_time)
    except Exception as e:
        print(f"错误: {e}")
        import traceback
        traceback.print_exc()
        sys.exit(1)


if __name__ == "__main__":
    main()