#!/usr/bin/env python3
"""
industry_tree_analyzer - 行业树状结构分析脚本
将包含 单位/父级/顶级 列的Excel表格整理为树状结构，并按单位路径判断层级（省级/市级/区级）。

用法:
    python analyze.py <excel_path> [output_path] [--sheet SHEET_NAME]

输出:
    默认输出 <excel_path>_树状结果.xlsx（同目录）
"""

import sys
import os
import argparse
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter


def get_unit_level(unit_path: str) -> str:
    """
    根据单位路径判断省/市/区级别。
    规则：
      - 路径中不含"地市"，且不含区级关键词 → 省级单位
      - 路径中含"地市"，不含区级关键词 → 市级单位
      - 路径中含"地市"且含区级关键词 → 区级单位
    
    区级关键词（两组，满足任一即区级）：
      - 第一组：区、区县、区县市、区市、镇街
      - 第二组：东莞市各园区、街镇（作为完整字符串）
    """
    parts = set(unit_path.split("/"))
    has_dishi = "地市" in parts
    
    # 第一组关键词
    group1 = {"区", "区县", "区县市", "区市", "镇街"}
    # 第二组关键词（完整匹配）
    group2 = {"东莞市各园区、街镇", "街镇"}
    
    has_qu = bool(parts & group1) or bool(parts & group2)

    if has_dishi and has_qu:
        return "区级"
    elif has_dishi:
        return "市级"
    else:
        return "省级"


def build_tree(df: pd.DataFrame):
    """
    构建树状结构。
    - 一级节点：顶级（唯一去重）
    - 二级节点：顶级+父级相同的组（去重，父级 != 顶级 时才有二级）
    - 三级节点：顶级+父级+单位都不同的叶子节点
    返回有序列表，每项为 dict: {level, 顶级, 父级, 单位, 单位级别}
    """
    rows = []

    # 按顶级分组
    for top, group_top in df.groupby("顶级", sort=False):
        rows.append({"层级": 1, "顶级": top, "父级": "", "单位": top, "单位级别": get_unit_level(top)})

        # 按父级分组
        for parent, group_parent in group_top.groupby("父级", sort=False):
            # 若父级等于顶级，不额外生成二级节点，直接归入三级
            if parent != top:
                rows.append({"层级": 2, "顶级": top, "父级": parent, "单位": parent, "单位级别": get_unit_level(parent)})

            # 三级：单位去重（排除与父级相同的行）
            units_seen = set()
            for _, row in group_parent.iterrows():
                unit = row["单位"]
                if unit not in units_seen and unit != parent and unit != top:
                    units_seen.add(unit)
                    rows.append({"层级": 3, "顶级": top, "父级": parent, "单位": unit, "单位级别": get_unit_level(unit)})

    return rows


def write_excel(rows: list, output_path: str, df=None):
    wb = Workbook()
    ws = wb.active
    ws.title = "树状结构"

    # ── 颜色定义 ──
    COLOR_L1_BG = "1F4E79"   # 深蓝 - 一级
    COLOR_L2_BG = "2E75B6"   # 中蓝 - 二级
    COLOR_L3_BG = "DEEAF1"   # 浅蓝 - 三级
    COLOR_PROV  = "70AD47"   # 绿色 - 省级标签
    COLOR_CITY  = "ED7D31"   # 橙色 - 市级标签
    COLOR_DIST  = "9E480E"   # 棕色 - 区级标签
    FONT_WHITE  = "FFFFFF"
    FONT_DARK   = "263238"

    LEVEL_COLOR_MAP = {
        "省级": COLOR_PROV,
        "市级": COLOR_CITY,
        "区级": COLOR_DIST,
    }

    thin = Side(style="thin", color="BDD7EE")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    # ── 表头 ──
    headers = ["层级", "单位（树状展示）", "顶级路径", "父级路径", "单位路径", "单位级别"]
    for col, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=h)
        cell.font = Font(bold=True, color=FONT_WHITE, name="Arial", size=10)
        cell.fill = PatternFill("solid", fgColor="1F4E79")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border

    ws.row_dimensions[1].height = 30

    # ── 数据行 ──
    for row_idx, item in enumerate(rows, 2):
        level = item["层级"]
        unit = item["单位"]
        unit_level = item["单位级别"]

        # 树状缩进显示（列B）
        indent = "　　" * (level - 1)
        prefix = {1: "▶ ", 2: "├─ ", 3: "└── "}[level]
        display_name = indent + prefix + unit.split("/")[-1]  # 只显示最末节点名

        # 背景色
        if level == 1:
            bg = COLOR_L1_BG
            font_color = FONT_WHITE
            font_bold = True
        elif level == 2:
            bg = COLOR_L2_BG
            font_color = FONT_WHITE
            font_bold = True
        else:
            bg = COLOR_L3_BG
            font_color = FONT_DARK
            font_bold = False

        fill = PatternFill("solid", fgColor=bg)

        values = [level, display_name, item["顶级"], item["父级"], unit, unit_level]
        for col, val in enumerate(values, 1):
            cell = ws.cell(row=row_idx, column=col, value=val)
            cell.fill = fill
            cell.border = border
            cell.alignment = Alignment(vertical="center", wrap_text=False)

            if col == 6:  # 单位级别列 - 特殊颜色
                tag_color = LEVEL_COLOR_MAP.get(unit_level, "888888")
                cell.font = Font(bold=True, color=tag_color, name="Arial", size=9)
            else:
                cell.font = Font(bold=font_bold, color=font_color, name="Arial", size=9)

    # ── 列宽 ──
    col_widths = [8, 45, 55, 55, 55, 12]
    for col, width in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(col)].width = width

    # ── 冻结首行 ──
    ws.freeze_panes = "A2"

    # ── 统计汇总Sheet（以顶级单位为行，省/市/区数量为列） ──
    ws2 = wb.create_sheet("统计汇总")

    # 表头
    summary_headers = ["序号", "行业树（顶级单位）", "行业树下单位数量（省级）", "行业树下单位数量（市级）", "行业树下单位数量（区级）", "行业树单位总数"]
    header_fill = PatternFill("solid", fgColor="1F4E79")
    thin2 = Side(style="thin", color="BFBFBF")
    border2 = Border(left=thin2, right=thin2, top=thin2, bottom=thin2)

    for col, h in enumerate(summary_headers, 1):
        cell = ws2.cell(row=1, column=col, value=h)
        cell.font = Font(bold=True, color=FONT_WHITE, name="Arial", size=10)
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border2
    ws2.row_dimensions[1].height = 36

    # 直接从原始df按顶级聚合（保证省级等所有单位都被统计）
    # 同时统计顶级本身的级别 + 子单位（单位列）的级别
    from collections import defaultdict
    top_stats = defaultdict(lambda: {"省级": 0, "市级": 0, "区级": 0})
    top_order = []
    seen_tops = set()
    
    for _, row_df in df.iterrows():
        top = row_df["顶级"]
        unit = row_df["单位"]
        if top not in seen_tops:
            top_order.append(top)
            seen_tops.add(top)
            # 统计顶级本身的级别
            top_level = get_unit_level(top)
            top_stats[top][top_level] += 1
        # 统计子单位（单位列）的级别
        level = get_unit_level(unit)
        top_stats[top][level] += 1

    # 行背景色（浅黄，参考截图）
    row_fill_odd  = PatternFill("solid", fgColor="FFFACD")   # 浅黄
    row_fill_even = PatternFill("solid", fgColor="FFFFFF")   # 白色

    total_prov = total_city = total_dist = 0
    for seq, top in enumerate(top_order, 1):
        stats = top_stats[top]
        prov_cnt = stats["省级"]
        city_cnt = stats["市级"]
        dist_cnt = stats["区级"]
        total_cnt = prov_cnt + city_cnt + dist_cnt
        total_prov += prov_cnt
        total_city += city_cnt
        total_dist += dist_cnt

        row_fill = row_fill_odd if seq % 2 == 1 else row_fill_even
        row_data = [seq, top.split("/")[-1], prov_cnt, city_cnt, dist_cnt, total_cnt]
        r_idx = seq + 1
        for col, val in enumerate(row_data, 1):
            cell = ws2.cell(row=r_idx, column=col, value=val)
            cell.fill = row_fill
            cell.border = border2
            cell.font = Font(name="Arial", size=9)
            if col == 1:
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif col == 2:
                cell.alignment = Alignment(horizontal="left", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="right", vertical="center")

    # 合计行
    total_row = len(top_order) + 2
    total_data = ["", "合计", total_prov, total_city, total_dist, total_prov + total_city + total_dist]
    total_fill = PatternFill("solid", fgColor="BDD7EE")
    for col, val in enumerate(total_data, 1):
        cell = ws2.cell(row=total_row, column=col, value=val)
        cell.fill = total_fill
        cell.border = border2
        cell.font = Font(bold=True, name="Arial", size=9)
        cell.alignment = Alignment(horizontal="center" if col <= 2 else "right", vertical="center")

    # 列宽
    ws2.column_dimensions["A"].width = 8
    ws2.column_dimensions["B"].width = 40
    ws2.column_dimensions["C"].width = 22
    ws2.column_dimensions["D"].width = 22
    ws2.column_dimensions["E"].width = 22
    ws2.column_dimensions["F"].width = 16
    ws2.freeze_panes = "A2"

    wb.save(output_path)

    l1 = sum(1 for r in rows if r["层级"] == 1)
    l2 = sum(1 for r in rows if r["层级"] == 2)
    l3 = sum(1 for r in rows if r["层级"] == 3)
    print(f"✅ 输出文件: {output_path}")
    print(f"   树状总行数: {len(rows)} | 一级:{l1} | 二级:{l2} | 三级:{l3}")
    print(f"   统计汇总: {len(top_order)} 个顶级单位 | 省级:{total_prov} | 市级:{total_city} | 区级:{total_dist}")


def main():
    parser = argparse.ArgumentParser(description="行业树状结构分析工具")
    parser.add_argument("excel_path", help="输入Excel文件路径")
    parser.add_argument("output_path", nargs="?", help="输出文件路径（可选）")
    parser.add_argument("--sheet", default=0, help="Sheet名称或索引（默认第一个）")
    args = parser.parse_args()

    # 读取数据
    print(f"📖 读取: {args.excel_path}")
    try:
        sheet = int(args.sheet)
    except ValueError:
        sheet = args.sheet

    df = pd.read_excel(args.excel_path, sheet_name=sheet)

    # 列名规范化
    col_map = {}
    for col in df.columns:
        col_lower = str(col).strip()
        if col_lower in ("单位", "unit"):
            col_map[col] = "单位"
        elif col_lower in ("父级", "parent"):
            col_map[col] = "父级"
        elif col_lower in ("顶级", "top"):
            col_map[col] = "顶级"
    df = df.rename(columns=col_map)

    required = {"单位", "父级", "顶级"}
    missing = required - set(df.columns)
    if missing:
        print(f"❌ 缺少必要列: {missing}")
        print(f"   现有列: {list(df.columns)}")
        sys.exit(1)

    # 去除空行
    df = df.dropna(subset=["单位", "父级", "顶级"]).reset_index(drop=True)
    print(f"   有效数据行: {len(df)}")

    # 构建树
    print("🌳 构建树状结构...")
    rows = build_tree(df)

    # 输出路径
    if args.output_path:
        output_path = args.output_path
    else:
        base, _ = os.path.splitext(args.excel_path)
        output_path = base + "_树状结果.xlsx"

    # 写出Excel
    write_excel(rows, output_path, df=df)


if __name__ == "__main__":
    main()
