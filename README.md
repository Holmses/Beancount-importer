# Beancount 账单导入工具

一个用于将微信、支付宝、工商银行账单转换为 Beancount 格式的自动化工具，支持智能去重和账单合并。

## 功能特性

### 📥 多平台账单导入
- **微信支付**: 支持 Excel 格式账单（.xlsx）
- **支付宝**: 支持 CSV 格式账单（.csv）
- **工商银行**: 支持 PDF 格式账单（.pdf）*注意使用去水印版本*

### 🔄 智能去重
- 以微信和支付宝为基准，自动去除工商银行中的重复记录
- 匹配规则：金额完全相同 + 日期差异≤1天（可调整）
- 避免同一笔交易在不同平台重复记账

### 🎯 自动分类
- 自动识别资产转移交易（基金、黄金、理财、转账等）
- 智能分类收入和支出
- 自动标记可能重复的转账交易（#transfer 标签）

### 🛠️ 强大的解析能力
- 支持带水印的 PDF（自动处理乱码）
- 支持多种日期格式（标准格式、空格分割、乱码分割）
- 自动过滤金额为0的无效交易
- 支持 OCR 识别纯图像 PDF（需要安装 Tesseract）

## 安装

### 依赖要求

```bash
pip install -r requirements.txt
```

**requirements.txt**:
```
pdfplumber>=0.9.0
openpyxl>=3.0.0
```

### 可选依赖（OCR 支持）

如果需要处理纯图像 PDF：

```bash
pip install pytesseract pillow pdf2image
```

并安装 Tesseract OCR 引擎：
- Windows: https://github.com/UB-Mannheim/tesseract/wiki
- Linux: `sudo apt-get install tesseract-ocr tesseract-ocr-chi-sim`
- macOS: `brew install tesseract tesseract-lang`

## 使用方法

### 1. 单个账单转换

#### 微信支付
```bash
python bill_converter.py wechat 微信支付账单.xlsx output.bean
```

#### 支付宝
```bash
python bill_converter.py alipay 支付宝交易明细.csv output.bean
```

#### 工商银行
```bash
python bill_converter.py icbc 工商银行历史明细.pdf output.bean
```

### 2. 批量去重合并

将所有账单文件放在同一目录下，文件名格式：
- 微信: `微信支付账单流水文件*_converted.bean`
- 支付宝: `支付宝交易明细*_converted.bean`
- 工商银行: `工商银行历史明细*_converted.bean`

运行合并工具：
```bash
python merge_all_bills.py
```

生成文件：
- `merged_2023-2025_deduplicated.bean` - 去重后的完整账单
- `duplicate_report_2023-2025.md` - 重复记录详细报告（如有）

### 3. 单次去重（调试用）

```bash
python deduplicate_bills.py
```

需要在脚本中指定文件路径。

## 配置

### 账户定义

编辑 `accounts.bean` 文件定义你的账户结构：

```beancount
; 资产账户
2020-01-01 open Assets:Cash                    ; 支付宝余额宝
2020-01-01 open Assets:Bank:ICBC               ; 工商银行
2020-01-01 open Assets:Stock                   ; 基金/股票

; 支出账户
2020-01-01 open Expenses:FoodAndDining         ; 餐饮
2020-01-01 open Expenses:AutoAndTransport      ; 交通
2020-01-01 open Expenses:Shopping              ; 购物
2020-01-01 open Expenses:Misc                  ; 其他

; 收入账户
2020-01-01 open Income:Salary                  ; 工资
2020-01-01 open Income:InterestIncome          ; 利息收入
2020-01-01 open Income:Reimbursement           ; 报销/退款
```

### 去重时间窗口

在 `merge_all_bills.py` 中调整：

```python
kept_icbc, duplicate_icbc, stats = deduplicate_transactions(
    base_trans, all_icbc, time_window=1  # 改为其他天数
)
```

## 输出格式

生成的 Beancount 文件格式：

```beancount
; ==============================================================================
; 2023-2025年完整账单（去重后）
; 生成时间: 2026-01-28 11:29:08
; 微信+支付宝交易: 3730 条
; 工商银行交易（去重后）: 806 条
; 总计: 4536 条
; ==============================================================================

; ------------------------------ 2023-01-01 交易 ------------------------------
2023-01-01 * "【微信支付】滴滴出行" "滴滴出行服务"
  Expenses:AutoAndTransport  12.10 CNY
  Assets:Bank:ICBC  -12.10 CNY

2023-01-01 * "【支付宝】余额宝-收益发放" "余额宝-收益发放"
  Assets:Cash  0.01 CNY
  Income:InterestIncome  -0.01 CNY
```

## 项目结构

```
.
├── bill_converter.py          # 主转换器（微信/支付宝/工商银行）
├── merge_all_bills.py         # 批量去重合并工具
├── deduplicate_bills.py       # 单次去重工具
├── icbc_ocr_converter.py      # OCR转换器（纯图像PDF）
├── accounts.bean              # 账户定义
├── requirements.txt           # Python依赖
├── README.md                  # 项目文档
└── cleanup.py                 # 清理脚本
```

## 常见问题

### Q: 为什么工商银行记录被大量去重？

A: 这是正常的。当你使用微信/支付宝通过工商银行卡支付时，会产生两条记录：
- 微信/支付宝记录支付行为
- 工商银行记录银行卡扣款

这两条记录是同一笔交易的不同视角，去重工具会保留微信/支付宝的记录（更详细），舍弃工商银行的记录。

### Q: 如何处理纯图像PDF？

A: 使用 OCR 转换器：

```bash
python icbc_ocr_converter.py 图像PDF.pdf output.bean
```

注意：需要先安装 Tesseract OCR 引擎。

### Q: 金额为0的记录为什么被过滤？

A: 金额为0的交易通常是系统测试记录或无效交易，对账本没有实际影响。如需保留，可以修改代码中的判断逻辑。

### Q: 如何验证生成的账单？

A: 使用 Beancount 工具：

```bash
# 检查语法
bean-check merged_2023-2025_deduplicated.bean

# 启动Web界面
fava merged_2023-2025_deduplicated.bean
```

## 技术细节

### 日期解析

支持多种日期格式：
1. 标准格式: `2024-01-21 10:29:30`
2. 空格分割: `202 4-01-21 23:05:54`
3. 乱码分割: `� 2�025-01-05 14:30:55`

### 去重算法

```python
def is_duplicate(trans1, trans2, time_window=1):
    # 1. 金额必须完全相同（误差<0.01元）
    if abs(trans1.amount - trans2.amount) > 0.01:
        return False

    # 2. 日期在time_window天内
    days_diff = abs((trans1.date - trans2.date).days)
    return days_diff <= time_window
```

### 资产转移识别

自动识别以下关键词：
- 转账、提现、充值
- 基金、理财、黄金
- 余额宝、零钱通
- 还款、还信用卡

## 贡献

欢迎提交 Issue 和 Pull Request！

## 许可证

MIT License

## 作者

个人自用工具，欢迎使用和改进。

## 更新日志

### v1.0.0 (2026-01-28)
- ✅ 支持微信、支付宝、工商银行账单导入
- ✅ 智能去重功能
- ✅ 多种日期格式支持
- ✅ 自动分类和标记
- ✅ OCR 支持（可选）
