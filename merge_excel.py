#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Excel 合并工具
==============

把一个文件夹里的多个 Excel 合并成一个，规则如下：

1. 所有文件纵向堆叠到同一张表；
2. 新增一列“来源文件”，记录每行来自哪个 Excel（可用 --source-col 改名）；
3. 列名不一样的原样保留，不做任何列名映射；
4. 少列的文件的列留空，多列的文件的列保留；
5. 以“列数最多”的那个文件的列顺序作为基准列顺序，
   其它文件多出来的列按出现顺序追加在基准列后面。

用法示例
--------
    # 合并当前文件夹下所有 Excel
    python merge_excel.py

    # 合并指定文件夹（递归子文件夹）
    python merge_excel.py ./reports -r

    # 合并指定文件，自定义输出名和来源列列名
    python merge_excel.py a.xlsx b.xlsx c.xlsx -o 汇总.xlsx --source-col 备注

依赖
----
    pip install pandas openpyxl xlrd
"""

import argparse
import sys
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

EXCEL_SUFFIXES = {".xlsx", ".xlsm", ".xls"}
HEADER_BG = "1F4E79"
HEADER_FG = "FFFFFF"
ALT_ROW_BG = "D6E4F0"
BORDER_CLR = "A9C4D8"


def find_excel_files(inputs, recursive=False, exclude_names=()):
    """把输入参数解析成 Excel 文件列表。"""
    files = []
    exclude_names = {str(n).lower() for n in exclude_names}

    def is_valid(p):
        return (
            p.suffix.lower() in EXCEL_SUFFIXES
            and not p.name.startswith("~$")
            and p.name.lower() not in exclude_names
        )

    if not inputs:
        candidates = Path(".").glob("**/*" if recursive else "*")
        files = [p for p in candidates if p.is_file() and is_valid(p)]
    elif len(inputs) == 1 and Path(inputs[0]).is_dir():
        folder = Path(inputs[0])
        candidates = folder.glob("**/*" if recursive else "*")
        files = [p for p in candidates if p.is_file() and is_valid(p)]
    else:
        for item in inputs:
            p = Path(item)
            if not p.exists():
                print(f"  [跳过] 文件不存在: {p}")
                continue
            if not is_valid(p):
                print(f"  [跳过] 不是可处理的 Excel: {p}")
                continue
            files.append(p)

    return sorted(set(files), key=lambda x: str(x).lower())


def read_excel(path, sheet=0):
    """读取单个 Excel，删除全空行，原样保留列名。"""
    df = pd.read_excel(path, sheet_name=sheet)
    df = df.dropna(how="all")
    return df


def choose_source_col(frames, preferred):
    """选一个不与现有列冲突的来源列名。"""
    existing = set()
    for _, df in frames:
        existing.update(df.columns)
    if preferred not in existing:
        return preferred
    i = 2
    while f"{preferred}_{i}" in existing:
        i += 1
    return f"{preferred}_{i}"


def merge_frames(frames, source_col):
    """
    核心合并逻辑。

    - 以“列数最多”（不含来源列）的文件为基准列顺序；
    - 其它文件多出来的列按出现顺序追加；
    - 用 reindex 对齐列，缺失列自然留空；
    - 来源列放在第一列。
    """
    if not frames:
        raise ValueError("没有可合并的数据")

    def data_cols(df):
        return [c for c in df.columns if c != source_col]

    base_df = max((df for _, df in frames), key=lambda d: len(data_cols(d)))
    base_cols = data_cols(base_df)

    extra_cols = []
    for _, df in frames:
        for col in data_cols(df):
            if col not in base_cols and col not in extra_cols:
                extra_cols.append(col)

    final_cols = [source_col] + base_cols + extra_cols
    aligned = [df.reindex(columns=final_cols) for _, df in frames]
    merged = pd.concat(aligned, ignore_index=True, sort=False)
    return merged, base_cols, extra_cols


def style_worksheet(ws, df):
    """轻量样式：表头、隔行底色、边框、冻结首行、自动列宽。"""
    thin = Side(style="thin", color=BORDER_CLR)
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for idx, col_name in enumerate(df.columns, start=1):
        cell = ws.cell(row=1, column=idx, value=col_name)
        cell.font = Font(bold=True, color=HEADER_FG, name="Calibri", size=11)
        cell.fill = PatternFill("solid", fgColor=HEADER_BG)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border

    for row_idx, row in enumerate(df.itertuples(index=False), start=2):
        bg = ALT_ROW_BG if row_idx % 2 == 0 else "FFFFFF"
        for col_idx, value in enumerate(row, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.fill = PatternFill("solid", fgColor=bg)
            cell.alignment = Alignment(horizontal="left", vertical="center")
            cell.border = border
            cell.font = Font(name="Calibri", size=10)

    for idx, col in enumerate(df.columns, start=1):
        letter = get_column_letter(idx)
        col_values = df.iloc[:, idx - 1]
        max_len = int(col_values.astype(str).str.len().max()) if len(col_values) else 0
        ws.column_dimensions[letter].width = min(max(len(str(col)), max_len) + 4, 50)

    ws.freeze_panes = "A2"
    ws.row_dimensions[1].height = 22


def main():
    parser = argparse.ArgumentParser(
        description="把多个 Excel 合并成一个，加来源列，列数最多的文件作基准。",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
示例:
  python merge_excel.py                       合并当前文件夹所有 Excel
  python merge_excel.py ./reports -r          合并文件夹（含子文件夹）
  python merge_excel.py a.xlsx b.xlsx         合并指定文件
  python merge_excel.py ./reports -o 汇总.xlsx --source-col 备注
        """,
    )
    parser.add_argument("inputs", nargs="*", help="文件夹或 Excel 文件列表；留空表示当前文件夹")
    parser.add_argument("-o", "--output", default="合并结果.xlsx", help="输出文件名（默认：合并结果.xlsx）")
    parser.add_argument("-r", "--recursive", action="store_true", help="递归扫描子文件夹")
    parser.add_argument("--sheet", default="0", help="读取的工作表，名字或序号（默认第一个）")
    parser.add_argument("--source-col", default="来源文件", help="来源列名（默认：来源文件）")
    parser.add_argument("--no-style", action="store_true", help="不套用表格样式")
    args = parser.parse_args()

    output_path = Path(args.output)
    files = find_excel_files(args.inputs, args.recursive, exclude_names=[output_path.name])

    print("\nExcel 合并工具")
    print("-" * 50)
    if not files:
        print("  没有找到可处理的 Excel 文件。")
        sys.exit(0)

    print(f"  找到 {len(files)} 个文件：")
    frames = []
    for path in files:
        try:
            sheet = int(args.sheet) if args.sheet.isdigit() else args.sheet
            df = read_excel(path, sheet=sheet)
            frames.append((path.name, df))
            print(f"    ✓ {path.name}: {len(df)} 行 × {len(df.columns)} 列")
        except Exception as exc:
            print(f"    ✗ {path.name}: 读取失败（{exc}）")

    if not frames:
        print("\n  没有成功读取任何文件，退出。")
        sys.exit(1)

    source_col = choose_source_col(frames, args.source_col)
    for name, df in frames:
        df.insert(0, source_col, name)

    merged, base_cols, extra_cols = merge_frames(frames, source_col)

    print("-" * 50)
    print(f"  基准列（{len(base_cols)} 列，来自列数最多的文件）: {', '.join(map(str, base_cols))}")
    if extra_cols:
        print(f"  追加列（{len(extra_cols)} 列，来自其它文件）: {', '.join(map(str, extra_cols))}")
    print(f"  合并结果: {len(merged)} 行 × {len(merged.columns)} 列")
    print(f"  正在写入: {output_path} ...")

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        merged.to_excel(writer, sheet_name="合并结果", index=False)

    if not args.no_style:
        wb = load_workbook(output_path)
        style_worksheet(wb["合并结果"], merged)
        wb.save(output_path)

    print(f"  完成: {output_path.resolve()}")
    print("-" * 50 + "\n")


if __name__ == "__main__":
    main()
