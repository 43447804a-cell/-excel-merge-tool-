#!/usr/bin/env python3
"""Excel 多表合并工具 / Excel Multi-File Merge Tool

把一个文件夹里的多个 Excel/CSV 文件（比如每个月的销售表、每个门店的报表）
一键合并成一个总表，自动对齐列名、去重、生成汇总。

Merge many Excel/CSV files in a folder into one master sheet:
aligns columns by header name, removes duplicates, adds a summary sheet.

用法 / Usage:
    python excel_merge.py 输入文件夹 -o 合并结果.xlsx
    python excel_merge.py ./reports -o merged.xlsx --dedupe
    python excel_merge.py ./reports -o merged.xlsx --sum 金额 数量
"""
import argparse
import csv
import sys
from pathlib import Path

try:
    from openpyxl import Workbook, load_workbook
except ImportError:
    sys.exit("缺少 openpyxl，请先运行: pip install openpyxl")


def read_csv(path: Path):
    for enc in ("utf-8-sig", "gbk", "utf-8"):
        try:
            with path.open(newline="", encoding=enc) as f:
                rows = list(csv.reader(f))
            return rows
        except UnicodeDecodeError:
            continue
    raise ValueError(f"无法识别编码: {path}")


def read_xlsx(path: Path):
    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb.active
    rows = [[("" if c is None else c) for c in row] for row in ws.iter_rows(values_only=True)]
    wb.close()
    return rows


def load_table(path: Path):
    rows = read_csv(path) if path.suffix.lower() == ".csv" else read_xlsx(path)
    rows = [r for r in rows if any(str(c).strip() for c in r)]
    if not rows:
        return [], []
    header = [str(c).strip() for c in rows[0]]
    return header, rows[1:]


def merge(folder: Path, dedupe: bool):
    files = sorted(
        p for p in folder.iterdir()
        if p.suffix.lower() in (".xlsx", ".xlsm", ".csv") and not p.name.startswith("~$")
    )
    if not files:
        sys.exit(f"文件夹里没有 Excel/CSV 文件: {folder}")

    all_headers, records, stats = [], [], []
    for path in files:
        header, rows = load_table(path)
        if not header:
            stats.append((path.name, 0))
            continue
        for h in header:
            if h and h not in all_headers:
                all_headers.append(h)
        for row in rows:
            rec = {header[i]: (row[i] if i < len(row) else "") for i in range(len(header))}
            rec["来源文件"] = path.name
            records.append(rec)
        stats.append((path.name, len(rows)))

    columns = all_headers + ["来源文件"]
    if dedupe:
        seen, unique = set(), []
        for rec in records:
            key = tuple(str(rec.get(c, "")) for c in all_headers)
            if key not in seen:
                seen.add(key)
                unique.append(rec)
        records = unique
    return columns, records, stats


def write_output(out: Path, columns, records, stats, sum_cols):
    wb = Workbook()
    ws = wb.active
    ws.title = "合并结果"
    ws.append(columns)
    for rec in records:
        ws.append([rec.get(c, "") for c in columns])
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for col in ws.columns:
        width = max(len(str(c.value or "")) for c in col) + 2
        ws.column_dimensions[col[0].column_letter].width = min(max(width, 10), 40)

    summary = wb.create_sheet("汇总")
    summary.append(["文件", "行数"])
    for name, count in stats:
        summary.append([name, count])
    summary.append(["合计（合并后）", len(records)])
    for col in sum_cols:
        if col in columns:
            total = 0.0
            for rec in records:
                try:
                    total += float(str(rec.get(col, "")).replace(",", ""))
                except ValueError:
                    pass
            summary.append([f"{col} 总计", total])
    wb.save(out)


def main():
    parser = argparse.ArgumentParser(description="Excel 多表合并工具")
    parser.add_argument("folder", help="放 Excel/CSV 文件的文件夹")
    parser.add_argument("-o", "--output", default="合并结果.xlsx", help="输出文件")
    parser.add_argument("--dedupe", action="store_true", help="删除完全重复的行")
    parser.add_argument("--sum", nargs="*", default=[], metavar="列名", help="要汇总求和的列名")
    args = parser.parse_args()

    columns, records, stats = merge(Path(args.folder), args.dedupe)
    write_output(Path(args.output), columns, records, stats, args.sum)
    print(f"完成: {len(stats)} 个文件, 合并 {len(records)} 行 -> {args.output}")


if __name__ == "__main__":
    main()
