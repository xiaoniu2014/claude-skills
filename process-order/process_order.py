#!/usr/bin/env python3
"""
小红书订单数据处理脚本
用法:
  python3 process_order.py <输入文件> [输出文件] [截止时间]
  python3 process_order.py "/path/to/input.xlsx" "/path/to/output.xlsx" "2026/5/11 11:00:00"

参数说明:
  输入文件   : Excel文件路径 (必需)
  输出文件   : 输出文件路径 (可选，默认在原文件同目录生成 _processed.xlsx)
  截止时间   : 筛选订单创建时间 >= 此时间 (可选，默认 2026/5/11 11:00:00)
"""

import pandas as pd
import re
import sys
import argparse
from pathlib import Path
from datetime import datetime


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
            return pd.Timestamp(datetime.strptime(time_str, fmt))
        except ValueError:
            continue
    raise ValueError(f"无法解析时间: {time_str}")


def process_xiaohongshu_order(input_path: str, output_path: str = None, cutoff_time: str = "2026/5/11 11:00:00"):
    """处理小红书订单Excel数据"""

    df = pd.read_excel(input_path)
    df_original = pd.read_excel(input_path)
    cutoff = parse_time(cutoff_time)

    print(f"原始数据: {len(df)}行, {len(df.columns)}列")
    print(f"截止时间: {cutoff}")

    # 规则1: 删除列
    columns_to_drop = [
        '订单类型', '省', '市', '区', '区域编码', '小红书编码', '条形码', '规格ID',
        '达人ID', '达人名称', 'SKU名称', '是否为赠品', '发票/Invoice', '平台优惠(元)',
        '支付渠道优惠(元)', 'SKU商家改价(元)', '支付方式', '支付渠道订单号', '支付期数',
        '利息费用', '手续费承担方', '支付时间', 'sku净重(kg)', '包裹总净重(kg)',
        '包裹总运费(元)', '发货链接', '大头笔/Paint Marker', '集包地/Express Extend 1',
        '三段码/Express Extend 2', '订购人身份证姓名/ID Name', '订购人身份证号/ID Number',
        '收件人身份证姓名', '收件人身份证号', '预售订单开始发货时间', '预售订单截止发货时间',
        '承诺发货时间', '订单发货时间', '订单完成时间', '发货仓库', '异常原因', '店铺名称',
        '用户编号', '运费模版名称', '物流方案名称', '第三方机构订单号', '国补模式', '供应商id',
        '供应商名称', '商家编码', '商品ID', '商品名称', '供货商ID', '供货商名称', '供货单号',
        '商品总价(元)', '用户应付金额(元)', '店铺优惠(元)', '商家应收金额(元)（支付金额）', '订单标记'
    ]

    existing_cols_to_drop = [col for col in columns_to_drop if col in df.columns]
    df = df.drop(columns=existing_cols_to_drop)
    print(f"删除列后: {len(df)}行, {len(df.columns)}列")

    # 规则2: 按订单创建时间升序排序
    df['订单创建时间'] = pd.to_datetime(df['订单创建时间'])
    df = df.sort_values(by='订单创建时间', ascending=True)

    # 规则3: 删除早于截止时间的订单
    df = df[df['订单创建时间'] >= cutoff]
    print(f"删除早于{cutoff_time}的数据后: {len(df)}行")

    # 规则4: 删除订单状态为"已取消"的数据
    df = df[df['订单状态'] != '已取消']
    print(f"删除已取消订单后: {len(df)}行")

    # 规则5: 解析SKU规格并新增"规格"列
    def parse_sku_spec(sku_spec):
        if pd.isna(sku_spec):
            return ''
        sku_spec = str(sku_spec)
        if '手柄小窗' in sku_spec:
            return '手柄小窗'
        elif '四边磁吸+金刚网' in sku_spec:
            match = re.search(r'(\d+x\d+cm)', sku_spec)
            if match:
                return match.group(1)
        return ''

    # 规则6: 计算单价和总价
    df['单价'] = df_original.loc[df.index, '商家应收金额(元)（支付金额）'] / df['SKU件数']
    df['总价'] = df['单价'] * df['SKU件数']

    # 创建规格列
    df['规格'] = df['SKU规格'].apply(parse_sku_spec)

    # 重新组织列顺序
    final_cols = ['订单号', '订单状态', '售后状态', '收件人姓名', '收件人电话', '收件人地址',
                  'SKU规格', '规格', '单价', 'SKU件数', '总价',
                  '快递公司', '快递单号', '订单创建时间', '确认收货类型', '是否延迟收货',
                  '用户备注', '包裹备注标记', '包裹备注信息']

    df = df[final_cols]
    df = df.reset_index(drop=True)

    # 生成输出路径
    if output_path is None:
        input_file = Path(input_path)
        output_path = str(input_file.parent / f"{input_file.stem}_processed.xlsx")

    df.to_excel(output_path, index=False)
    print(f"\n处理完成! 保存到: {output_path}")
    print(f"最终数据: {len(df)}行, {len(df.columns)}列")

    return df


def main():
    parser = argparse.ArgumentParser(
        description='小红书订单数据处理',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
示例:
  python3 process_order.py "/path/to/input.xlsx"
  python3 process_order.py "/path/to/input.xlsx" "/path/to/output.xlsx"
  python3 process_order.py "/path/to/input.xlsx" "" "2026/5/11 11:00:00"
  python3 process_order.py "/path/to/input.xlsx" "/path/to/output.xlsx" "2026-05-11"
        """
    )
    parser.add_argument('input_file', help='输入Excel文件路径')
    parser.add_argument('output_file', nargs='?', default=None, help='输出Excel文件路径 (默认: 原文件目录生成 _processed.xlsx)')
    parser.add_argument('cutoff_time', nargs='?', default='2026/5/11 11:00:00',
                        help='截止时间，筛选订单创建时间 >= 此时间 (默认: 2026/5/11 11:00:00)')

    args = parser.parse_args()

    if not Path(args.input_file).exists():
        print(f"错误: 文件不存在 - {args.input_file}")
        sys.exit(1)

    try:
        process_xiaohongshu_order(args.input_file, args.output_file, args.cutoff_time)
    except Exception as e:
        print(f"错误: {e}")
        sys.exit(1)


if __name__ == "__main__":
    main()