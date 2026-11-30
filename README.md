# sheetkit · 把表格对账 / 合并从一下午压缩到几十秒

[![License: MIT](https://img.shields.io/badge/license-MIT-green.svg)](https://opensource.org/licenses/MIT)
[![Python](https://img.shields.io/badge/python-3.7%2B-blue.svg)](https://www.python.org/)
[![Platform](https://img.shields.io/badge/platform-Windows%20%7C%20macOS%20%7C%20Linux-lightgrey.svg)](https://github.com/3shisan3/sheetkit)

**一句话价值：读 csv / xlsx，自动完成多表合并、双表对账、分组汇总，输出带样式的 Excel 和可逐条核对的明细。**

它能做什么：

- **十几张表合成一张**：列名不一致自动对齐（门店 / 店名、营业额 / 销售额），按单号去重，问题行单独导出。
- **订单对收款**：按主键匹配，找出单边缺漏、金额差额、重复单号，绝不静默合并成一个数。
- **按门店 / 地区 / 月份汇总**：一行命令出分组统计，结果直接能发给客户。

> 收费的是「省事」，不是「功能」：源码和命令行永久免费（MIT）；不想折腾环境的人，可以买 Windows 免安装双击版。

## 免费 CLI vs 付费免安装 GUI

| 对比项 | sheetkit 免费版（CLI / MIT） | 表格急救包（Windows 免安装 GUI，¥29.9） |
| --- | --- | --- |
| 价格 | 免费，可商用 | 一次性 ¥29.9 |
| 使用方式 | 命令行，需自备 Python 环境 | 双击即用，无需装环境 |
| 多表合并 / 列名对齐 | 支持（`merge --map`） | 支持（界面点选） |
| 双表对账 / 差额明细 | 支持（`recon`） | 支持 |
| 分组汇总 | 支持（`report`） | 支持 |
| 输出 Excel | 装 openpyxl 后用 `--xlsx` | 内置，开箱即用 |
| 模板与示例 | 仓库 `examples/` | 内置模板 |
| 适合谁 | 会配环境、想自己改代码 | 只想把今天的活交掉 |

详情与购买：[爱发电 · 3shisan3](https://ifdian.net/a/3shisan3) ｜ 站点：[sszc.space](https://sszc.space)

## 30 秒上手

仓库自带最小示例数据，克隆后可直接复制粘贴验证：

```bash
git clone https://github.com/3shisan3/sheetkit.git
cd sheetkit

# 1) 订单 vs 收款对账
python tool/sheetkit.py recon \
  --left examples/orders.csv --right examples/payments.csv \
  --left-key 订单号 --right-key 对应订单号 \
  --left-amount 应收金额 --right-amount 到账金额 \
  --out-dir out-demo --xlsx

# 2) 多门店合并（列名不一致 + 重复单号）
python tool/sheetkit.py merge \
  --inputs examples/store_a.csv examples/store_b.csv \
  --map 店名=门店 --map 销售额=营业额 \
  --dedupe-by 单号 --amount-cols 营业额 \
  --out-dir out-demo-merge --xlsx
```

打开 `out-demo/summary.md` 看人话结论，明细在 `matched.csv` / `amount_diff.csv` / `only_left.csv` / `only_right.csv` / `dup_keys.csv`。
逐步预期输出见 [examples/README.md](examples/README.md)。

## 不想装环境？

如果你只是想把今晚的对账交掉，不想安装 Python 和 openpyxl：
Windows 免安装「表格急救包」¥29.9，双击运行，带图形界面和现成模板 → [爱发电购买页](https://ifdian.net/a/3shisan3)。
功能与本工具一致，付的是省下的环境配置和排错时间。

## 安装（源码版）

```bash
git clone https://github.com/3shisan3/sheetkit.git
cd sheetkit
pip install openpyxl   # 只有读 xlsx 或输出 --xlsx 才需要
```

Windows 用户也可以双击 `install.bat` 安装 openpyxl。没有 openpyxl 时 csv 全流程仍可用，只会跳过 xlsx 输出。

## 用法

```bash
# 多表合并（列名不一致就加映射，重复单号单独出 issues.csv）
python tool/sheetkit.py merge --inputs A.csv B.csv C.csv \
  --map 门店=店名 --map 营业额=销售额 --dedupe-by 单号 --out-dir out

# 双表对账（订单 vs 收款）
python tool/sheetkit.py recon --left 订单.xlsx --right 流水.xlsx \
  --left-key 订单号 --right-key 订单编号 \
  --left-amount 应收金额 --right-amount 到账金额 --out-dir out --xlsx

# 分组汇总（按地区 / 按月份）
python tool/sheetkit.py report --input data.csv --group 地区 --value 金额 --out-dir out
python tool/sheetkit.py report --input data.csv --group 门店 --value 金额 --date 日期 --month --out-dir out
```

## 输出文件

- `recon`：`summary.md`（匹配多少、差多少、问题在哪）、`matched.csv`、`amount_diff.csv`、`only_left.csv`、`only_right.csv`、`dup_keys.csv`
- `merge`：`summary.md`、`merged.csv`、`issues.csv`（重复主键、缺主键、金额解析失败）
- `report`：`summary.md`、`report.csv`
- 加 `--xlsx` 会把上述内容写进一个带表头样式、冻结首行、带筛选的 Excel，可直接交付

## FAQ

**Q：重复单号会怎样？**
A：不会静默合并。对账时重复主键会归到同一个键下（`dup_keys.csv` 记录表名、主键、次数），金额按出现次数累加——这正是差额的常见来源，先和客户确认口径。合并时 `--dedupe-by 单号` 保留首次出现，后续重复行写入 `issues.csv`。

**Q：金额格式乱（「¥1,234.00元」/「1,234」/「 1234 」/「(50)」）怎么办？**
A：内置清洗：全角转半角，去掉 `¥ ￥ Y 元 , 空格 _`，识别括号和前后负号，统一按数值比较。容差默认 0.01，可用 `--tolerance` 调整。解析失败不会静默当成 0：`merge` 写入 `issues.csv`；`recon` / `report` 跳过该金额，建议先跑一次 `merge` 体检。

**Q：支持 xlsx 吗？**
A：支持读取 `.xlsx` / `.xlsm` 的第一个工作表，需要 `pip install openpyxl`。`--xlsx` 输出同样依赖它；未安装时只输出 csv，不会中断。旧版 `.xls` 请先另存为 `.xlsx` 或 `.csv`。csv 会依次尝试 utf-8-sig / gb18030 / utf-8 编码。

## 授权

MIT。随便用，包括商用。
