#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
账单去重工具
以微信和支付宝为基准，去除工商银行中的重复记录
"""

import re
from datetime import datetime, timedelta
from typing import List, Dict, Set, Tuple
from collections import defaultdict

class Transaction:
    """交易记录"""
    def __init__(self, date: str, amount: float, narration: str, source: str, line_num: int, raw_line: str):
        self.date = date
        self.amount = amount
        self.narration = narration
        self.source = source  # 'wechat', 'alipay', 'icbc'
        self.line_num = line_num
        self.raw_line = raw_line

    def __repr__(self):
        return f"Transaction({self.date}, {self.amount}, {self.narration[:20]}, {self.source})"

def parse_bean_file(file_path: str, source: str) -> List[Transaction]:
    """解析beancount文件"""
    transactions = []

    with open(file_path, 'r', encoding='utf-8') as f:
        lines = f.readlines()

    i = 0
    while i < len(lines):
        line = lines[i].strip()

        # 跳过注释和空行
        if not line or line.startswith(';'):
            i += 1
            continue

        # 匹配交易行：日期 * "..." "..."
        match = re.match(r'^(\d{4}-\d{2}-\d{2})\s+\*\s+"([^"]+)"\s+"([^"]+)"', line)
        if match:
            date = match.group(1)
            narration = match.group(3)

            # 读取下一行获取金额
            amount = 0.0
            if i + 1 < len(lines):
                next_line = lines[i + 1].strip()
                # 匹配金额：Expenses:Misc  123.45 CNY 或 Assets:Bank:ICBC  -123.45 CNY
                amount_match = re.search(r'([-+]?\d+[,\d]*\.?\d*)\s+CNY', next_line)
                if amount_match:
                    amount_str = amount_match.group(1).replace(',', '')
                    amount = abs(float(amount_str))

            if amount > 0:
                transactions.append(Transaction(
                    date=date,
                    amount=amount,
                    narration=narration,
                    source=source,
                    line_num=i + 1,
                    raw_line=line
                ))

        i += 1

    return transactions

def is_duplicate(trans1: Transaction, trans2: Transaction, time_window: int = 3) -> bool:
    """
    判断两条交易是否重复

    规则：
    1. 金额完全相同
    2. 日期在time_window天内（默认3天）
    """
    # 金额必须完全相同
    if abs(trans1.amount - trans2.amount) > 0.01:
        return False

    # 日期在time_window天内
    date1 = datetime.strptime(trans1.date, '%Y-%m-%d')
    date2 = datetime.strptime(trans2.date, '%Y-%m-%d')

    days_diff = abs((date1 - date2).days)

    return days_diff <= time_window

def deduplicate_transactions(
    wechat_trans: List[Transaction],
    alipay_trans: List[Transaction],
    icbc_trans: List[Transaction],
    time_window: int = 3
) -> Tuple[List[Transaction], List[Transaction], Dict]:
    """
    去重交易记录

    返回：
    - 保留的工商银行交易
    - 重复的工商银行交易
    - 统计信息
    """
    # 合并微信和支付宝作为基准
    base_trans = wechat_trans + alipay_trans

    # 按日期分组，加速查找
    base_by_date = defaultdict(list)
    for trans in base_trans:
        base_by_date[trans.date].append(trans)

    kept_icbc = []
    duplicate_icbc = []

    for icbc_t in icbc_trans:
        is_dup = False
        matched_trans = None

        # 检查当前日期及前后time_window天
        date_obj = datetime.strptime(icbc_t.date, '%Y-%m-%d')

        for days_offset in range(-time_window, time_window + 1):
            check_date = (date_obj + timedelta(days=days_offset)).strftime('%Y-%m-%d')

            if check_date in base_by_date:
                for base_t in base_by_date[check_date]:
                    if is_duplicate(icbc_t, base_t, time_window):
                        is_dup = True
                        matched_trans = base_t
                        break

            if is_dup:
                break

        if is_dup:
            duplicate_icbc.append((icbc_t, matched_trans))
        else:
            kept_icbc.append(icbc_t)

    # 统计信息
    stats = {
        'wechat_count': len(wechat_trans),
        'alipay_count': len(alipay_trans),
        'icbc_total': len(icbc_trans),
        'icbc_kept': len(kept_icbc),
        'icbc_duplicate': len(duplicate_icbc),
        'duplicate_rate': len(duplicate_icbc) / len(icbc_trans) * 100 if icbc_trans else 0
    }

    return kept_icbc, duplicate_icbc, stats

def write_deduplicated_bean(
    output_path: str,
    wechat_trans: List[Transaction],
    alipay_trans: List[Transaction],
    kept_icbc: List[Transaction]
):
    """写入去重后的beancount文件"""

    # 合并所有交易并按日期排序
    all_trans = wechat_trans + alipay_trans + kept_icbc
    all_trans.sort(key=lambda t: (t.date, t.source, t.amount))

    with open(output_path, 'w', encoding='utf-8') as f:
        f.write("; ==============================================================================\n")
        f.write("; 去重后的账单文件\n")
        f.write(f"; 生成时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
        f.write(f"; 微信交易: {len(wechat_trans)} 条\n")
        f.write(f"; 支付宝交易: {len(alipay_trans)} 条\n")
        f.write(f"; 工商银行交易（去重后）: {len(kept_icbc)} 条\n")
        f.write(f"; 总计: {len(all_trans)} 条\n")
        f.write("; ==============================================================================\n\n")

        current_date = None
        for trans in all_trans:
            # 日期分隔符
            if trans.date != current_date:
                f.write(f"\n; ------------------------------ {trans.date} 交易 ------------------------------\n")
                current_date = trans.date

            # 写入原始行（从原文件读取完整内容）
            f.write(trans.raw_line + '\n')

def write_duplicate_report(
    output_path: str,
    duplicate_icbc: List[Tuple[Transaction, Transaction]]
):
    """写入重复记录报告"""

    with open(output_path, 'w', encoding='utf-8') as f:
        f.write("# 工商银行重复记录报告\n\n")
        f.write(f"总计发现 {len(duplicate_icbc)} 条重复记录\n\n")
        f.write("="*80 + "\n\n")

        for i, (icbc_t, matched_t) in enumerate(duplicate_icbc, 1):
            f.write(f"## 重复 {i}\n\n")
            f.write(f"**工商银行记录:**\n")
            f.write(f"- 日期: {icbc_t.date}\n")
            f.write(f"- 金额: {icbc_t.amount:.2f} CNY\n")
            f.write(f"- 描述: {icbc_t.narration}\n")
            f.write(f"- 行号: {icbc_t.line_num}\n\n")

            f.write(f"**匹配的{matched_t.source}记录:**\n")
            f.write(f"- 日期: {matched_t.date}\n")
            f.write(f"- 金额: {matched_t.amount:.2f} CNY\n")
            f.write(f"- 描述: {matched_t.narration}\n")
            f.write(f"- 行号: {matched_t.line_num}\n\n")

            date_diff = abs((datetime.strptime(icbc_t.date, '%Y-%m-%d') -
                           datetime.strptime(matched_t.date, '%Y-%m-%d')).days)
            f.write(f"**日期差异:** {date_diff} 天\n\n")
            f.write("-"*80 + "\n\n")

def main():
    """主函数"""
    print("="*80)
    print("账单去重工具")
    print("="*80)

    # 文件路径
    wechat_file = "微信支付账单流水文件(20250101-20250331)_20260127103213_converted.bean"
    alipay_file = "支付宝交易明细(20250101-20251231)_converted.bean"
    icbc_file = "工商银行历史明细（申请单号：26012711481848807121）_converted.bean"

    # 解析文件
    print("\n正在解析文件...")
    print(f"  微信: {wechat_file}")
    wechat_trans = parse_bean_file(wechat_file, 'wechat')
    print(f"    解析了 {len(wechat_trans)} 条交易")

    print(f"  支付宝: {alipay_file}")
    alipay_trans = parse_bean_file(alipay_file, 'alipay')
    print(f"    解析了 {len(alipay_trans)} 条交易")

    print(f"  工商银行: {icbc_file}")
    icbc_trans = parse_bean_file(icbc_file, 'icbc')
    print(f"    解析了 {len(icbc_trans)} 条交易")

    # 去重
    print("\n正在去重...")
    kept_icbc, duplicate_icbc, stats = deduplicate_transactions(
        wechat_trans, alipay_trans, icbc_trans, time_window=1
    )

    # 打印统计
    print("\n" + "="*80)
    print("去重统计")
    print("="*80)
    print(f"微信交易:           {stats['wechat_count']} 条")
    print(f"支付宝交易:         {stats['alipay_count']} 条")
    print(f"工商银行交易总数:   {stats['icbc_total']} 条")
    print(f"  - 保留:           {stats['icbc_kept']} 条")
    print(f"  - 重复（舍弃）:   {stats['icbc_duplicate']} 条")
    print(f"  - 重复率:         {stats['duplicate_rate']:.2f}%")
    print(f"\n合并后总交易数:     {stats['wechat_count'] + stats['alipay_count'] + stats['icbc_kept']} 条")

    # 写入去重后的文件
    output_file = "merged_deduplicated.bean"
    print(f"\n正在写入去重后的文件: {output_file}")
    write_deduplicated_bean(output_file, wechat_trans, alipay_trans, kept_icbc)
    print(f"  ✓ 已保存")

    # 写入重复记录报告
    if duplicate_icbc:
        report_file = "duplicate_report.md"
        print(f"\n正在写入重复记录报告: {report_file}")
        write_duplicate_report(report_file, duplicate_icbc)
        print(f"  ✓ 已保存")

        # 显示前5条重复记录
        print(f"\n前5条重复记录示例:")
        for i, (icbc_t, matched_t) in enumerate(duplicate_icbc[:5], 1):
            print(f"\n  {i}. 工商银行: {icbc_t.date} {icbc_t.amount:.2f} - {icbc_t.narration[:30]}")
            print(f"     匹配{matched_t.source}: {matched_t.date} {matched_t.amount:.2f} - {matched_t.narration[:30]}")

    print("\n" + "="*80)
    print("去重完成！")
    print("="*80)

if __name__ == "__main__":
    main()
