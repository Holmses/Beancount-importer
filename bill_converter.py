#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
账单转换工具 - 将微信、支付宝和工商银行账单转换为Beancount格式

功能特性：
- 自动识别资产转移交易（基金、黄金、理财、转账等）
- 支付宝默认从余额宝（Assets:Cash）扣款
- 微信默认从银行卡（Assets:Bank:ICBC）扣款
- 工商银行账单解析（PDF格式）
- 基于时间+金额的智能去重机制
- 自动标记可能重复的转账交易

使用方法:
    python bill_converter.py alipay <csv文件路径> [输出文件路径]
    python bill_converter.py wechat <xlsx文件路径> [输出文件路径]
    python bill_converter.py icbc <pdf文件路径> [输出文件路径]

示例:
    python bill_converter.py alipay 支付宝交易明细.csv alipay_2026_01.bean
    python bill_converter.py wechat 微信支付账单.xlsx wechat_2026_01.bean
    python bill_converter.py icbc 工商银行历史明细.pdf icbc_2026_01.bean
"""

import csv
import sys
import os
import re
from datetime import datetime, timedelta
from typing import List, Dict, Optional, Set, Tuple
import openpyxl


class Transaction:
    """交易记录基类"""
    def __init__(self, date: str, payee: str, narration: str,
                 amount: float, account: str, is_income: bool = False,
                 source_account: Optional[str] = None, is_transfer: bool = False,
                 time: Optional[str] = None, source_type: Optional[str] = None):
        self.date = date
        self.time = time  # 交易时间（HH:MM:SS）
        self.payee = payee
        self.narration = narration
        self.amount = amount
        self.account = account
        self.is_income = is_income
        self.source_account = source_account  # 资金来源账户
        self.is_transfer = is_transfer  # 是否为资产转移
        self.source_type = source_type  # 来源类型：alipay/wechat/icbc
        self.tags: List[str] = []  # 标签列表
        self.is_duplicate = False  # 是否为重复交易

    def add_tag(self, tag: str):
        """添加标签"""
        if tag not in self.tags:
            self.tags.append(tag)

    def get_dedup_key(self) -> str:
        """生成去重键：日期+金额"""
        return f"{self.date}_{self.amount:.2f}"

    def to_beancount(self) -> str:
        """转换为Beancount格式"""
        amount_str = f"{self.amount:.2f}"

        # 构建标签字符串
        tags_str = ' '.join(self.tags) if self.tags else ''

        # 第一行：日期、标记、收款人、描述、标签
        first_line = f'{self.date} * "{self.payee}" "{self.narration}"'
        if tags_str:
            first_line += f' {tags_str}'

        lines = [first_line]

        if self.is_transfer and self.source_account:
            # 资产转移：账户之间的转移
            lines.append(f'  {self.account}  {amount_str} CNY')
            lines.append(f'  {self.source_account}  -{amount_str} CNY')
        elif self.source_account and not self.is_transfer:
            # 普通交易但指定了资金来源
            if self.is_income:
                # 收入：资产账户增加，收入账户减少
                lines.append(f'  {self.source_account}  {amount_str} CNY')
                lines.append(f'  {self.account}  -{amount_str} CNY')
            else:
                # 支出：支出账户增加，资产账户减少
                lines.append(f'  {self.account}  {amount_str} CNY')
                lines.append(f'  {self.source_account}  -{amount_str} CNY')
        else:
            # 使用 Equity:HistoricalAdjustment 平衡（历史账单）
            lines.append(f'  {self.account}  {amount_str} CNY')
            lines.append(f'  Equity:HistoricalAdjustment  -{amount_str} CNY')

        lines.append('')
        return '\n'.join(lines)


class DuplicateDetector:
    """交易去重检测器"""

    def __init__(self):
        # 存储已见过的交易：key = (日期, 金额), value = [Transaction列表]
        self.seen_transactions: Dict[str, List[Transaction]] = {}
        self.duplicate_pairs: List[Tuple[Transaction, Transaction]] = []

    def add_transaction(self, transaction: Transaction):
        """添加交易并检测重复"""
        # 只对转账类交易进行去重检测
        if not self._is_transfer_like(transaction):
            return

        key = transaction.get_dedup_key()

        if key in self.seen_transactions:
            # 发现可能的重复交易
            for existing in self.seen_transactions[key]:
                if self._is_likely_duplicate(transaction, existing):
                    transaction.add_tag('#duplicate')
                    transaction.is_duplicate = True
                    self.duplicate_pairs.append((existing, transaction))
                    print(f"  发现可能重复: {transaction.date} {transaction.amount:.2f} - {transaction.narration}")

            self.seen_transactions[key].append(transaction)
        else:
            self.seen_transactions[key] = [transaction]

    def _is_transfer_like(self, transaction: Transaction) -> bool:
        """判断是否为转账类交易"""
        keywords = ['转账', '提现', '转入', '转出', '充值', '余额宝', '零钱']
        narration = transaction.narration.lower()
        return any(kw in narration for kw in keywords)

    def _is_likely_duplicate(self, trans1: Transaction, trans2: Transaction) -> bool:
        """判断两笔交易是否可能重复"""
        # 同一来源的交易不算重复
        if trans1.source_type == trans2.source_type:
            return False

        # 金额必须相同
        if abs(trans1.amount - trans2.amount) > 0.01:
            return False

        # 日期必须相同
        if trans1.date != trans2.date:
            return False

        # 一个是收入，一个是支出（转账的两端）
        if trans1.is_income == trans2.is_income:
            return False

        return True

    def generate_report(self) -> str:
        """生成去重报告"""
        if not self.duplicate_pairs:
            return "未发现重复交易"

        lines = [
            "=" * 80,
            f"发现 {len(self.duplicate_pairs)} 组可能重复的交易",
            "=" * 80,
            ""
        ]

        for i, (trans1, trans2) in enumerate(self.duplicate_pairs, 1):
            lines.append(f"重复组 {i}:")
            lines.append(f"  交易1: [{trans1.source_type}] {trans1.date} {trans1.amount:.2f} - {trans1.narration}")
            lines.append(f"  交易2: [{trans2.source_type}] {trans2.date} {trans2.amount:.2f} - {trans2.narration}")
            lines.append("")

        return "\n".join(lines)


class AlipayConverter:
    """支付宝账单转换器"""

    # 交易分类到账户的映射（支付宝）
    CATEGORY_MAPPING = {
        '餐饮美食': 'Expenses:FoodAndDining:Other',
        '交通出行': 'Expenses:AutoAndTransport:Other',
        '购物': 'Expenses:Shopping:Other',
        '娱乐': 'Expenses:Entertainment:Other',
        '医疗健康': 'Expenses:HealthAndFitness',
        '住房缴费': 'Expenses:Housing',
        '生活服务': 'Expenses:Misc',
        '通讯物流': 'Expenses:BillsAndUtilities',
        '投资理财': 'Assets:Cash',  # 理财收益
        '转账': 'Assets:Cash',
        '其他': 'Expenses:Misc',
    }

    def __init__(self, csv_file: str):
        self.csv_file = csv_file
        self.transactions: List[Transaction] = []

    def parse(self) -> List[Transaction]:
        """解析支付宝CSV文件"""
        print(f"正在解析支付宝账单: {self.csv_file}")

        with open(self.csv_file, 'r', encoding='gbk') as f:
            lines = f.readlines()

        # 找到CSV数据开始的行（包含表头的行）
        data_start = 0
        for i, line in enumerate(lines):
            if '交易时间' in line and '交易分类' in line:
                data_start = i
                break

        if data_start == 0:
            raise ValueError("无法找到CSV数据表头")

        # 解析CSV数据
        csv_data = lines[data_start:]
        reader = csv.DictReader(csv_data)

        for row in reader:
            try:
                # 跳过空行
                if not row.get('交易时间'):
                    continue

                # 解析日期
                date_str = row['交易时间'].strip()
                date = datetime.strptime(date_str, '%Y-%m-%d %H:%M:%S').strftime('%Y-%m-%d')

                # 解析金额
                amount_str = row['金额'].strip()
                amount = abs(float(amount_str))

                # 判断收入还是支出
                trade_type = row['收/支'].strip()

                # 获取商品说明和交易分类
                narration = row['商品说明'].strip()
                category = row['交易分类'].strip()

                # 判断逻辑：
                # 1. 如果"收/支"字段是"收入"或"支出"，严格按照该字段判断
                # 2. 如果是"不计收支"或空值，则使用关键词检测
                if trade_type == '收入':
                    is_income = True
                elif trade_type == '支出':
                    is_income = False
                else:
                    # "不计收支"或空值时，使用关键词检测
                    income_keywords = ['收款', '转账收入', '退款', '报销', '工资', '奖金', '红包', '收益发放', '利息']
                    is_income = any(keyword in narration for keyword in income_keywords)

                # 检测资产转移交易
                is_transfer = False
                source_account = None
                target_account = None

                # 支付宝资产转移关键词（按优先级排序，具体的在前面）
                transfer_patterns = [
                    # 余额宝转入/转出（银行卡 ↔ 余额宝）
                    ('余额宝-单次转入', 'Assets:Alipay:YeEbao', 'Assets:Bank:ICBC', 'transfer'),
                    ('余额宝-转入', 'Assets:Alipay:YeEbao', 'Assets:Bank:ICBC', 'transfer'),
                    ('余额宝-转出到银行卡', 'Assets:Bank:ICBC', 'Assets:Alipay:YeEbao', 'transfer'),
                    ('转出到银行卡', 'Assets:Bank:ICBC', 'Assets:Alipay:YeEbao', 'transfer'),

                    # 黄金相关（优先匹配，避免被通用的"卖出"匹配）
                    ('华安黄金-买入', 'Assets:Gold', 'Assets:Alipay:YeEbao', 'buy'),
                    ('华安黄金-卖出', 'Assets:Alipay:YeEbao', 'Assets:Gold', 'sell'),
                    ('黄金-买入', 'Assets:Gold', 'Assets:Alipay:YeEbao', 'buy'),
                    ('黄金-卖出', 'Assets:Alipay:YeEbao', 'Assets:Gold', 'sell'),
                    ('存金宝', 'Assets:Gold', 'Assets:Alipay:YeEbao', 'buy'),

                    # 基金相关
                    ('蚂蚁财富', 'Assets:Stock', 'Assets:Alipay:YeEbao', 'auto'),
                    ('基金-买入', 'Assets:Stock', 'Assets:Alipay:YeEbao', 'buy'),
                    ('基金-卖出', 'Assets:Alipay:YeEbao', 'Assets:Stock', 'sell'),
                    ('基金-申购', 'Assets:Stock', 'Assets:Alipay:YeEbao', 'buy'),
                    ('基金-赎回', 'Assets:Alipay:YeEbao', 'Assets:Stock', 'sell'),

                    # 转账相关
                    ('转账到银行卡', 'Assets:Bank:ICBC', 'Assets:Alipay:YeEbao', 'transfer'),
                    ('提现', 'Assets:Bank:ICBC', 'Assets:Alipay:YeEbao', 'transfer'),
                ]

                # 排除收益发放（这是收入，不是资产转移）
                if '收益发放' not in narration and '利息' not in narration:
                    for keyword, to_account, from_account, direction_type in transfer_patterns:
                        if keyword in narration:
                            if direction_type == 'buy':
                                # 买入：从 Cash 到其他资产
                                target_account = to_account
                                source_account = from_account
                                is_transfer = True
                            elif direction_type == 'sell':
                                # 卖出：从其他资产到 Cash
                                target_account = to_account
                                source_account = from_account
                                is_transfer = True
                            elif direction_type == 'transfer':
                                # 转账
                                target_account = to_account
                                source_account = from_account
                                is_transfer = True
                            elif direction_type == 'auto':
                                # 自动判断方向（蚂蚁财富）
                                if '买入' in narration:
                                    target_account = to_account
                                    source_account = from_account
                                    is_transfer = True
                                elif '卖出' in narration or '赎回' in narration:
                                    target_account = from_account
                                    source_account = to_account
                                    is_transfer = True
                            break

                # 确定账户
                if is_transfer:
                    account = target_account
                else:
                    # 如果是收入，使用收入账户
                    if is_income:
                        # 利息/理财收益细分
                        if '余额宝' in narration and ('收益' in narration or '利息' in narration):
                            account = 'Income:InterestIncome:YuEBao'
                        elif '理财' in narration or '收益' in narration or '利息' in narration:
                            if '银行' in narration:
                                account = 'Income:InterestIncome:Bank'
                            else:
                                account = 'Income:InterestIncome:Investment'
                        # 工资
                        elif '工资' in narration:
                            account = 'Income:Paycheck'
                        # 奖金细分
                        elif '年终奖' in narration:
                            account = 'Income:Bonus:YearEnd'
                        elif '绩效' in narration or '季度奖' in narration:
                            account = 'Income:Bonus:Performance'
                        elif '奖金' in narration or '红包' in narration:
                            account = 'Income:Bonus:Other'
                        # 退款
                        elif '退款' in narration:
                            account = 'Income:ReturnedPurchase'
                        # 报销
                        elif '报销' in narration:
                            account = 'Income:Reimbursement'
                        # 其他收入
                        else:
                            account = 'Income:Reimbursement'
                    else:
                        # 支出账户细分
                        # 交通出行细分
                        if '地铁' in narration or '轨道交通' in narration:
                            account = 'Expenses:AutoAndTransport:Subway'
                        elif '公交' in narration:
                            account = 'Expenses:AutoAndTransport:Bus'
                        elif '滴滴' in narration or '打车' in narration or '网约车' in narration or '出租车' in narration:
                            account = 'Expenses:AutoAndTransport:Taxi'
                        elif '加油' in narration or '中国石油' in narration or '中国石化' in narration:
                            account = 'Expenses:AutoAndTransport:Gas'
                        elif '停车' in narration:
                            account = 'Expenses:AutoAndTransport:Parking'
                        # 餐饮细分
                        elif '美团外卖' in narration or '美团订单' in narration:
                            account = 'Expenses:FoodAndDining:MeiTuan'
                        elif '餐厅' in narration or '饭店' in narration or '食堂' in narration or category == '餐饮美食':
                            account = 'Expenses:FoodAndDining:Restaurant'
                        # 购物细分
                        elif '京东' in narration or 'JD' in narration:
                            account = 'Expenses:Shopping:JD'
                        elif '淘宝' in narration or '天猫' in narration:
                            account = 'Expenses:Shopping:Taobao'
                        # 娱乐/运动细分
                        elif '羽毛球' in narration or '球馆' in narration:
                            account = 'Expenses:Entertainment:Badminton'
                        elif '徒步' in narration or '登山' in narration or '户外' in narration:
                            account = 'Expenses:Entertainment:Hiking'
                        # 使用分类映射作为默认
                        else:
                            account = self.CATEGORY_MAPPING.get(category, 'Expenses:Misc')

                    # 支付宝普通交易：如果不是资产转移，设置从余额宝扣款/入账
                    if not is_transfer:
                        source_account = 'Assets:Alipay:YeEbao'  # 使用细分后的支付宝余额宝账户

                # 创建交易记录
                payee = f"【支付宝】{narration[:20]}"  # 限制长度
                transaction = Transaction(date, payee, narration, amount, account,
                                        is_income, source_account, is_transfer,
                                        time=None, source_type='alipay')
                self.transactions.append(transaction)

            except Exception as e:
                print(f"警告: 跳过无效行 - {e}")
                continue

        print(f"成功解析 {len(self.transactions)} 条交易记录")
        return self.transactions

    def to_beancount(self, output_file: Optional[str] = None) -> str:
        """转换为Beancount格式"""
        if not self.transactions:
            self.parse()

        # 按日期分组
        transactions_by_date = {}
        for trans in self.transactions:
            if trans.date not in transactions_by_date:
                transactions_by_date[trans.date] = []
            transactions_by_date[trans.date].append(trans)

        # 生成Beancount内容
        lines = [
            '; ' + '='*78,
            '; 支付宝账单补录文件',
            f'; 生成时间: {datetime.now().strftime("%Y-%m-%d %H:%M:%S")}',
            f'; 交易记录数: {len(self.transactions)}',
            '; 说明：所有交易通过Equity:HistoricalAdjustment平衡',
            '; ' + '='*78,
            ''
        ]

        # 按日期排序
        for date in sorted(transactions_by_date.keys(), reverse=True):
            lines.append(f'; {"-"*30} {date} 交易 {"-"*30}')
            for trans in transactions_by_date[date]:
                lines.append(trans.to_beancount())

        content = '\n'.join(lines)

        # 写入文件
        if output_file:
            with open(output_file, 'w', encoding='utf-8') as f:
                f.write(content)
            print(f"已生成Beancount文件: {output_file}")

        return content


class WechatConverter:
    """微信账单转换器"""

    # 交易类型到账户的映射（微信）
    CATEGORY_MAPPING = {
        '餐饮': 'Expenses:FoodAndDining:Other',
        '交通': 'Expenses:AutoAndTransport:Other',
        '购物': 'Expenses:Shopping:Other',
        '娱乐': 'Expenses:Entertainment:Other',
        '医疗': 'Expenses:HealthAndFitness',
        '住房': 'Expenses:Housing',
        '生活': 'Expenses:Misc',
        '通讯': 'Expenses:BillsAndUtilities',
        '理财': 'Assets:Cash',
        '转账': 'Assets:Cash',
    }

    def __init__(self, xlsx_file: str):
        self.xlsx_file = xlsx_file
        self.transactions: List[Transaction] = []

    def parse(self) -> List[Transaction]:
        """解析微信XLSX文件"""
        print(f"正在解析微信账单: {self.xlsx_file}")

        wb = openpyxl.load_workbook(self.xlsx_file)
        ws = wb.active

        # 找到数据开始的行
        data_start = 0
        for i, row in enumerate(ws.iter_rows(values_only=True), 1):
            if row and '交易时间' in str(row):
                data_start = i
                break

        if data_start == 0:
            raise ValueError("无法找到数据表头")

        # 获取表头
        headers = [cell for cell in ws[data_start]]
        header_names = [cell.value for cell in headers]

        # 解析数据
        for row in ws.iter_rows(min_row=data_start+1, values_only=True):
            try:
                if not row or not row[0]:
                    continue

                # 创建字典
                row_dict = dict(zip(header_names, row))

                # 解析日期
                date_str = str(row_dict.get('交易时间', '')).strip()
                if not date_str or date_str == 'None':
                    continue

                date = datetime.strptime(date_str, '%Y-%m-%d %H:%M:%S').strftime('%Y-%m-%d')

                # 解析金额
                amount_str = str(row_dict.get('金额(元)', '')).strip().replace('¥', '')
                amount = abs(float(amount_str))

                # 判断收入还是支出
                trade_type = str(row_dict.get('收/支', '')).strip()
                is_income = (trade_type == '收入')

                # 获取商户名称
                merchant = str(row_dict.get('交易对方', '')).strip()
                narration = str(row_dict.get('商品', '')).strip()

                # 检测资产转移交易（微信）
                is_transfer = False
                source_account = 'Assets:WeChat:Balance'  # 微信默认从微信余额扣款
                target_account = None

                # 微信资产转移关键词（微信的理财和转账较少，主要是转账）
                if '转账' in narration or '转账' in merchant:
                    if is_income:
                        # 收到转账：微信余额增加
                        target_account = 'Assets:WeChat:Balance'
                        source_account = 'Assets:WeChat:Balance'  # 这里用同一个账户，实际会被 Equity 替代
                        is_transfer = False  # 转账收入不算资产转移，算收入
                    else:
                        # 转出：微信余额减少
                        is_transfer = False  # 转账支出也不算资产转移
                elif '提现' in narration:
                    # 提现到银行卡（从微信零钱到银行卡）
                    target_account = 'Assets:Bank:ICBC'
                    source_account = 'Assets:WeChat:Balance'
                    is_transfer = True
                elif '充值' in narration:
                    # 充值零钱（从银行卡到微信零钱）
                    target_account = 'Assets:WeChat:Balance'
                    source_account = 'Assets:Bank:ICBC'
                    is_transfer = True

                # 确定账户
                if is_transfer:
                    account = target_account
                else:
                    # 如果是收入，使用收入账户
                    if is_income:
                        # 微信转账收入
                        if '转账' in narration or '转账' in merchant:
                            account = 'Income:WeChat:Transfer'
                        # 微信红包收入
                        elif '红包' in narration or '红包' in merchant:
                            account = 'Income:WeChat:RedPacket'
                        # 利息/理财收益
                        elif '理财' in narration or '利息' in narration or '收益' in narration:
                            account = 'Income:InterestIncome:Investment'
                        # 退款
                        elif '退款' in narration:
                            account = 'Income:ReturnedPurchase'
                        # 其他收入
                        else:
                            account = 'Income:Reimbursement'
                    else:
                        # 支出账户细分
                        # 交通出行细分
                        if '地铁' in narration or '轨道交通' in narration:
                            account = 'Expenses:AutoAndTransport:Subway'
                        elif '公交' in narration:
                            account = 'Expenses:AutoAndTransport:Bus'
                        elif '滴滴' in merchant or '滴滴' in narration or '高德' in merchant or '打车' in narration or '网约车' in narration:
                            account = 'Expenses:AutoAndTransport:Taxi'
                        elif '加油' in narration or '中国石油' in narration or '中国石化' in narration:
                            account = 'Expenses:AutoAndTransport:Gas'
                        elif '停车' in narration:
                            account = 'Expenses:AutoAndTransport:Parking'
                        # 餐饮细分
                        elif '美团外卖' in merchant or '美团外卖' in narration:
                            account = 'Expenses:FoodAndDining:MeiTuan'
                        elif '美团' in merchant or '饿了么' in merchant or '餐' in narration:
                            account = 'Expenses:FoodAndDining:Restaurant'
                        # 购物细分
                        elif '京东' in merchant or '京东' in narration:
                            account = 'Expenses:Shopping:JD'
                        elif '淘宝' in merchant or '天猫' in merchant:
                            account = 'Expenses:Shopping:Taobao'
                        # 娱乐/运动细分
                        elif '羽毛球' in narration or '球馆' in narration:
                            account = 'Expenses:Entertainment:Badminton'
                        elif '徒步' in narration or '登山' in narration or '户外' in narration:
                            account = 'Expenses:Entertainment:Hiking'
                        # 默认分类
                        else:
                            account = 'Expenses:Misc'

                    # 微信普通消费：如果不是资产转移且不是收入，设置从微信余额扣款
                    if not is_transfer and not is_income:
                        source_account = 'Assets:WeChat:Balance'

                # 创建交易记录
                payee = f"【微信支付】{merchant}"
                transaction = Transaction(date, payee, narration, amount, account,
                                        is_income, source_account, is_transfer,
                                        time=None, source_type='wechat')
                self.transactions.append(transaction)

            except Exception as e:
                print(f"警告: 跳过无效行 - {e}")
                continue

        print(f"成功解析 {len(self.transactions)} 条交易记录")
        return self.transactions

    def to_beancount(self, output_file: Optional[str] = None) -> str:
        """转换为Beancount格式"""
        if not self.transactions:
            self.parse()

        # 按日期分组
        transactions_by_date = {}
        for trans in self.transactions:
            if trans.date not in transactions_by_date:
                transactions_by_date[trans.date] = []
            transactions_by_date[trans.date].append(trans)

        # 生成Beancount内容
        lines = [
            '; ' + '='*78,
            '; 微信支付账单补录文件',
            f'; 生成时间: {datetime.now().strftime("%Y-%m-%d %H:%M:%S")}',
            f'; 交易记录数: {len(self.transactions)}',
            '; 说明：所有交易通过Equity:HistoricalAdjustment平衡',
            '; ' + '='*78,
            ''
        ]

        # 按日期排序
        for date in sorted(transactions_by_date.keys(), reverse=True):
            lines.append(f'; {"-"*30} {date} 交易 {"-"*30}')
            for trans in transactions_by_date[date]:
                lines.append(trans.to_beancount())

        content = '\n'.join(lines)

        # 写入文件
        if output_file:
            with open(output_file, 'w', encoding='utf-8') as f:
                f.write(content)
            print(f"已生成Beancount文件: {output_file}")

        return content


class ICBCConverter:
    """工商银行账单转换器（PDF格式）"""

    def __init__(self, pdf_file: str):
        self.pdf_file = pdf_file
        self.transactions: List[Transaction] = []

    def parse(self) -> List[Transaction]:
        """解析工商银行PDF文件"""
        print(f"正在解析工商银行账单: {self.pdf_file}")

        try:
            import pdfplumber
        except ImportError:
            print("错误: 需要安装 pdfplumber 库")
            print("请运行: pip install pdfplumber")
            sys.exit(1)

        with pdfplumber.open(self.pdf_file) as pdf:
            for page_num, page in enumerate(pdf.pages, 1):
                print(f"  正在处理第 {page_num}/{len(pdf.pages)} 页...")

                # 提取表格数据
                tables = page.extract_tables()

                for table in tables:
                    if not table:
                        continue

                    # 查找表头行
                    header_row = None
                    for i, row in enumerate(table):
                        if row and any('交易日期' in str(cell) or '交易时间' in str(cell) for cell in row if cell):
                            header_row = i
                            break

                    if header_row is None:
                        continue

                    # 解析数据行
                    headers = table[header_row]
                    for row in table[header_row + 1:]:
                        try:
                            transaction = self._parse_row(headers, row)
                            if transaction:
                                self.transactions.append(transaction)
                        except Exception as e:
                            print(f"    警告: 跳过无效行 - {e}")
                            continue

        print(f"成功解析 {len(self.transactions)} 条交易记录")
        return self.transactions

    def _parse_row(self, headers: List, row: List) -> Optional[Transaction]:
        """解析单行数据"""
        if not row or not any(row):
            return None

        # 创建字典，清理换行符
        row_dict = {}
        for i, header in enumerate(headers):
            if header and i < len(row):
                # 清理换行符和多余空格
                clean_header = str(header).strip().replace('\n', '').replace('\r', '')
                clean_value = str(row[i]).strip().replace('\n', ' ').replace('\r', '') if row[i] else ''
                row_dict[clean_header] = clean_value

        # 查找日期字段（使用模糊匹配）
        date_str = None
        for key in row_dict.keys():
            if ('交易' in key and '时间' in key) or '日期' in key:
                if row_dict[key] and row_dict[key] != 'None':
                    date_str = row_dict[key]
                    break

        if not date_str:
            return None

        # 解析日期
        try:
            # 优先尝试匹配标准格式：YYYY-MM-DD
            date_match = re.search(r'\d{4}-\d{2}-\d{2}', date_str)
            if date_match:
                date = datetime.strptime(date_match.group(), '%Y-%m-%d').strftime('%Y-%m-%d')
            else:
                # 如果标准格式失败，尝试提取所有数字并重组
                # 处理各种分割情况：
                # - "202 4-01-21" (空格分割)
                # - "� 2�025-01-05" (乱码分割)
                all_digits = re.findall(r'\d+', date_str)
                if len(all_digits) >= 3:
                    year = None
                    month = None
                    day = None

                    # 策略1: 查找4位年份
                    for i, digit in enumerate(all_digits):
                        if len(digit) == 4:
                            year = digit
                            if i + 2 < len(all_digits):
                                month = all_digits[i + 1]
                                day = all_digits[i + 2]
                            break

                    # 策略2: 如果没找到4位年份，尝试组合
                    if not year:
                        for i, digit in enumerate(all_digits):
                            # 3位数字开头为0 (如"025")，前面有1位数字
                            if len(digit) == 3 and digit.startswith('0'):
                                if i > 0 and len(all_digits[i - 1]) == 1:
                                    year = all_digits[i - 1] + digit
                                    if i + 2 < len(all_digits):
                                        month = all_digits[i + 1]
                                        day = all_digits[i + 2]
                                    break
                            # 3位数字 (如"202")，后面有1位数字 (如"4")
                            elif len(digit) == 3 and digit.startswith('20'):
                                if i + 1 < len(all_digits) and len(all_digits[i + 1]) == 1:
                                    year = digit + all_digits[i + 1]
                                    if i + 3 < len(all_digits):
                                        month = all_digits[i + 2]
                                        day = all_digits[i + 3]
                                    break

                    if year and month and day:
                        # 补齐月份和日期为2位
                        month = month.zfill(2)
                        day = day.zfill(2)
                        date_str_reconstructed = f"{year}-{month}-{day}"
                        date = datetime.strptime(date_str_reconstructed, '%Y-%m-%d').strftime('%Y-%m-%d')
                    else:
                        return None
                else:
                    return None
        except:
            return None

        # 查找金额字段（使用模糊匹配）
        amount = 0.0
        is_income = False

        for key in row_dict.keys():
            if ('收入' in key and '支出' in key) or '金额' in key:
                if row_dict[key] and row_dict[key] != 'None':
                    amount_str = row_dict[key]

                    # 使用正则表达式提取有效的金额（处理乱码）
                    # 优先匹配带正负号的金额：[+-]数字,数字.数字
                    amount_match = re.search(r'[+-]\d+[,\d]*\.?\d*', amount_str)

                    # 如果没有匹配到，尝试匹配带小数点的金额
                    if not amount_match:
                        amount_match = re.search(r'\d+[,\d]*\.\d+', amount_str)

                    if amount_match:
                        clean_amount = amount_match.group().replace(',', '')
                        try:
                            amount_value = float(clean_amount)
                            amount = abs(amount_value)
                            # 正数是收入，负数是支出
                            if amount_value > 0:
                                is_income = True
                            break
                        except:
                            continue

        if amount == 0.0:
            return None

        # 获取摘要/描述和对方信息（使用模糊匹配）
        narration = ''
        counterparty = ''
        remark = ''

        # 模糊匹配摘要字段
        for key in row_dict.keys():
            if '摘要' in key and row_dict[key]:
                narration = row_dict[key]
                break

        # 模糊匹配对方字段
        for key in row_dict.keys():
            if '对方' in key and row_dict[key]:
                counterparty = row_dict[key]
                break

        # 模糊匹配备注字段
        for key in row_dict.keys():
            if '备注' in key and row_dict[key]:
                remark = row_dict[key]
                break

        # 组合描述信息（优先级：对方+摘要 > 备注 > 默认）
        description_parts = []

        if counterparty and counterparty != '无':
            description_parts.append(counterparty)

        if narration:
            # 简单清理摘要（去除多余空格和换行）
            narration_clean = ' '.join(narration.split())
            if narration_clean:
                description_parts.append(narration_clean)

        if remark and not description_parts:
            description_parts.append(remark)

        final_narration = '-'.join(description_parts) if description_parts else '工商银行交易'

        # 判断是否为转账（检测关键词）
        is_transfer = False
        source_account = None
        target_account = 'Assets:Bank:ICBC'

        transfer_keywords = ['转账', '转入', '转出', '他行转入', '他行转出', '支付宝', '微信', '财付通', '余额宝']
        is_transfer_like = any(kw in final_narration for kw in transfer_keywords)

        # 确定账户
        if is_income:
            account = 'Income:Reimbursement'
            if '工资' in final_narration or '代发' in final_narration:
                account = 'Income:Paycheck'
            elif '利息' in final_narration:
                account = 'Income:InterestIncome'
            elif '退款' in final_narration:
                account = 'Income:ReturnedPurchase'
            source_account = 'Assets:Bank:ICBC'
        else:
            account = 'Expenses:Misc'
            if '餐' in final_narration or '美食' in final_narration or '饮' in final_narration:
                account = 'Expenses:FoodAndDining'
            elif '交通' in final_narration or '出行' in final_narration or '滴滴' in final_narration:
                account = 'Expenses:AutoAndTransport'
            elif '购物' in final_narration or '商场' in final_narration:
                account = 'Expenses:Shopping'
            elif '消费' in final_narration and ('财付通' in final_narration or '支付宝' in final_narration or '微信' in final_narration):
                account = 'Expenses:Misc'  # 第三方支付消费
            source_account = 'Assets:Bank:ICBC'

        # 创建交易记录
        payee = f"【工商银行】{final_narration[:20]}"
        transaction = Transaction(date, payee, final_narration, amount, account,
                                is_income, source_account, is_transfer,
                                time=None, source_type='icbc')

        # 为可能的转账添加标签
        if is_transfer_like:
            transaction.add_tag('#transfer')

        return transaction

    def to_beancount(self, output_file: Optional[str] = None) -> str:
        """转换为Beancount格式"""
        if not self.transactions:
            self.parse()

        # 按日期分组
        transactions_by_date = {}
        for trans in self.transactions:
            if trans.date not in transactions_by_date:
                transactions_by_date[trans.date] = []
            transactions_by_date[trans.date].append(trans)

        # 生成Beancount内容
        lines = [
            '; ' + '='*78,
            '; 工商银行账单补录文件',
            f'; 生成时间: {datetime.now().strftime("%Y-%m-%d %H:%M:%S")}',
            f'; 交易记录数: {len(self.transactions)}',
            '; 说明：所有交易通过Equity:HistoricalAdjustment平衡',
            '; 带 #transfer 标签的交易可能与其他账户重复',
            '; ' + '='*78,
            ''
        ]

        # 按日期排序
        for date in sorted(transactions_by_date.keys(), reverse=True):
            lines.append(f'; {"-"*30} {date} 交易 {"-"*30}')
            for trans in transactions_by_date[date]:
                lines.append(trans.to_beancount())

        content = '\n'.join(lines)

        # 写入文件
        if output_file:
            with open(output_file, 'w', encoding='utf-8') as f:
                f.write(content)
            print(f"已生成Beancount文件: {output_file}")

        return content


def main():
    """主函数"""
    if len(sys.argv) < 3:
        print(__doc__)
        sys.exit(1)

    bill_type = sys.argv[1].lower()
    input_file = sys.argv[2]
    output_file = sys.argv[3] if len(sys.argv) > 3 else None

    # 检查输入文件是否存在
    if not os.path.exists(input_file):
        print(f"错误: 文件不存在 - {input_file}")
        sys.exit(1)

    # 如果没有指定输出文件，自动生成
    if not output_file:
        base_name = os.path.splitext(os.path.basename(input_file))[0]
        output_file = f"{base_name}_converted.bean"

    try:
        if bill_type == 'alipay':
            converter = AlipayConverter(input_file)
            converter.to_beancount(output_file)
        elif bill_type == 'wechat':
            converter = WechatConverter(input_file)
            converter.to_beancount(output_file)
        elif bill_type == 'icbc':
            converter = ICBCConverter(input_file)
            converter.to_beancount(output_file)
        else:
            print(f"错误: 不支持的账单类型 - {bill_type}")
            print("支持的类型: alipay, wechat, icbc")
            sys.exit(1)

        print("\n转换完成!")

    except Exception as e:
        print(f"错误: {e}")
        import traceback
        traceback.print_exc()
        sys.exit(1)


if __name__ == '__main__':
    main()
