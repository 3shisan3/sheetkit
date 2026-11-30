# 示例数据：复制粘贴即可验证

这 4 个 CSV 是最小可运行样例，故意埋了几个真实场景里的坑：金额带货币符号和千分位、重复单号、列名不一致、单边缺漏。
不需要先准备自己的数据，克隆仓库后直接跑下面的命令。

> 命令在仓库根目录执行。需要 Python 3.7+；加 `--xlsx` 才需要 `pip install openpyxl`，没装也能正常出 csv。
> 输出目录 `out-demo/` 和 `out-demo-merge/` 已被 `.gitignore` 排除，不会污染仓库。

## 1. 订单 vs 收款对账

文件：`orders.csv`（左表，6 行）、`payments.csv`（右表，5 行）。
注意左表主键叫 `订单号`、右表叫 `对应订单号`，金额列也不同名。

```bash
python tool/sheetkit.py recon \
  --left examples/orders.csv --right examples/payments.csv \
  --left-key 订单号 --right-key 对应订单号 \
  --left-amount 应收金额 --right-amount 到账金额 \
  --out-dir out-demo --xlsx
```

终端应输出：

```
OK recon: 匹配 4 仅左 1 仅右 1 差异 2 -> out-demo
```

`out-demo/summary.md` 要点：

- 左表 6 行 / 5 个唯一主键，右表 5 行 / 5 个唯一主键
- 匹配 4 个；仅左表 1 个；仅右表 1 个；金额不一致 2 个；主键重复 1 个

`out-demo/` 里的明细：

| 文件 | 内容 | 本例结果 |
| --- | --- | --- |
| `matched.csv` | 匹配上的主键与双方金额 | 4 行 |
| `amount_diff.csv` | 金额对不上的 | A002 差 -2.00；A003 差 1,500.00 |
| `only_left.csv` | 只有订单、没有收款 | A005（钱七 660） |
| `only_right.csv` | 只有收款、没有订单 | A006（200.00） |
| `dup_keys.csv` | 重复单号 | 左表 A003 出现 2 次 |
| `对账结果.xlsx` | 以上全部汇总成一个带样式的 Excel | 需 openpyxl |

**为什么要看 `dup_keys.csv`**：A003 在订单表里重复了一次，金额被累加成 3,000.00，于是和收款的 1,500.00 差出一笔「假差额」。
工具不会替你决定该合并还是该删，它把重复单号单独列出来让你和客户确认口径。

## 2. 多门店合并

文件：`store_a.csv`（列名 `门店 / 单号 / 营业额`）、`store_b.csv`（列名 `店名 / 单号 / 销售额`）。
用 `--map` 把两套列名对齐，用 `--dedupe-by` 按单号去重。

```bash
python tool/sheetkit.py merge \
  --inputs examples/store_a.csv examples/store_b.csv \
  --map 店名=门店 --map 销售额=营业额 \
  --dedupe-by 单号 --amount-cols 营业额 \
  --out-dir out-demo-merge --xlsx
```

终端应输出：

```
OK merge: 3 行 -> out-demo-merge\merged.csv （问题 1 条 -> issues.csv）
```

`out-demo-merge/merged.csv`：

```
_source,门店,单号,营业额,日期
store_a.csv,北京店,001,"1,200.00",2026-01-05
store_a.csv,北京店,002,880.00,2026-01-06
store_b.csv,上海店,003,"1,500.00",2026-01-07
```

`out-demo-merge/issues.csv`：

```
问题,来源,门店,单号,营业额,日期
重复主键 001,store_b.csv,上海店,001,999,2026-01-08
```

`store_b.csv` 的单号 001 与 `store_a.csv` 撞号，工具保留首次出现的那条，把后出现的写进 `issues.csv`。
金额列经 `--amount-cols 营业额` 规范化成两位小数，`¥1,200.00` 和 `1,500` 都被正确识别。

## 换成自己的数据

把 CSV 另存为 UTF-8（工具也支持 gb18030），保证第一行是列名，然后照上面的参数改文件路径和列名即可。
读 `.xlsx` 需先 `pip install openpyxl`，其余用法相同。
