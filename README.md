# sheet-doctor

**A zero-dependency CLI for cleaning and reconciling messy CSV sheets.**
Points at the row where the numbers stop matching, instead of making you eyeball two spreadsheets.

脏表格清洗与对账命令行工具。三个子命令：去重、统一格式、两表核对。**只用 Python 标准库，不需要 pip install 任何东西。**

---

## 它解决什么

电商月结很常见的一幕：

> 四单运费预估合计 28 元，实扣也是 28 元，但逐单比：＋2、−2、＋4、−4。

总额对得上，逐单对不上，肉眼查半小时。这个工具做的就是这件事——按主键（订单号、手机号、日期）把两张表分组求和，逐条列出差额，最后给总差额。

同时顺手处理脏数据：手机号带 `+86`、空格、括号；日期有 `2024/1/5` `2024.1.6` `2024年1月7日` `20240108` 四种写法；金额带 `¥` `￥` 千分位逗号、用括号表示负数。

## 用法

```bash
# 1. 统一格式（自动识别手机号/日期/金额列）
python sheet_doctor.py normalize samples/shipments.csv -o out/clean.csv

# 2. 按订单号去重（不填 -k 就整行比对）
python sheet_doctor.py dedupe out/clean.csv -k 订单号 -o out/dedup.csv

# 3. 两表对账（右表列名不同时用 --amount-right）
python sheet_doctor.py reconcile out/dedup.csv samples/payments.csv \
    --key 订单号 --amount 运费 --amount-right 实扣运费 -o out/report.md

# 自测
python sheet_doctor.py --selftest
```

`normalize` 的输出会逐条告诉你改了什么，不是黑盒：

```
处理 6 行，改动 19 处 -> out/clean.csv
  第2行 客户手机号: '+86 175-0902-9779' -> '17509029779'
  第2行 下单日期: '2024/1/5' -> '2024-01-05'
  第2行 商品金额: '¥1,234.50' -> '1234.50'
  ...
```

`reconcile` 的输出是一份 Markdown 报告：

```markdown
- 左表 5 行，合计 25.00
- 右表 6 行，合计 42.00
- 差异条目 **2** 条

| 主键 | 左表 | 右表 | 差额 |
| --- | ---: | ---: | ---: |
| A1003 | 8.00 | 10.00 | +2.00 |
| A1006 | 0.00 | 15.00 | +15.00 |

**总差额 +17.00**
```

## 几个刻意的设计取舍

- **金额用 `Decimal`，不用 float。** `0.1 + 0.2 != 0.3` 在对账里是灾难。所有金额计算走十进制，最后统一 `quantize` 到两位。
- **列名靠关键词猜，但只猜有把握的。** `手机号/电话/phone` → 手机号，`日期/时间/date` → 日期，`金额/运费/amount/total` → 金额。猜不到就原样不动，绝不乱改。
- **改了什么要说得出来。** 不静默修改：每一处改动都打印行号和前后值，方便人复核。这是给人用的工具，不是给人添麻烦的工具。
- **遇到列错位就报警。** CSV 里金额写了 `¥1,234.50` 却没加引号，会导致整行右移；工具会明确提示"第 N 行列数超过表头"，而不是把错数据当对的算完。
- **输出带 BOM。** `utf-8-sig`，Excel 双击打开不乱码。

## 不做什么

- 不读 `.xlsx`（只处理 CSV / TSV）。要 Excel 请先另存为 CSV，勾选"带引号"。
- 不做多表 join、不做透视表。这是对账工具，不是 BI。
- 不猜业务规则。哪些算重复、哪列是金额、哪些行该排除，必须由人指定。

## 环境

Python 3.9+。无第三方依赖。Windows / macOS / Linux 均可。

## License

MIT
