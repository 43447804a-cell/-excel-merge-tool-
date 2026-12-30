# Excel 多表合并工具 / Excel Multi-File Merge Tool

把一个文件夹里的多个 Excel / CSV 文件一键合并成一个总表。
每个月的销售表、每个门店的报表、每个员工的考勤表——不用再手动复制粘贴。

Merge many Excel/CSV files in a folder into one master sheet in seconds.

## 功能 Features

- 自动对齐列名：各文件列顺序不同也能合并 / Aligns columns by header name
- 支持 .xlsx / .xlsm / .csv，CSV 自动识别 UTF-8 / GBK 编码
- `--dedupe` 删除完全重复的行 / Remove duplicate rows
- `--sum 列名` 对金额、数量等列自动汇总 / Sum numeric columns
- 输出带筛选、冻结首行，并附「汇总」页（每个文件行数 + 合计）
- 每行标注来源文件，方便追溯 / Source file tracked per row

## 用法 Usage

```bash
pip install openpyxl
python excel_merge.py ./reports -o 合并结果.xlsx --dedupe --sum 金额 数量
```

## 定制服务 Custom work

需要按你的报表格式定制（多表关联、自动算利润、定时生成日报/月报）？
欢迎联系：Fiverr @jszstudio，或在 GitHub 提 Issue。

Custom automation (report templates, scheduled daily/monthly reports,
data cleanup) available — open an issue or find me on Fiverr @jszstudio.
