# -*- coding: utf-8 -*-
"""
探索脚本：陕西（2026届）高考志愿填报大数据专家版最新.xlsx
功能：
  1. 列出所有 Sheet 名 + 每个 Sheet 维度（行数/列数）
  2. 每个 Sheet 前 12 行原始内容（看清表头结构 / 合并单元格 / 说明行）
  3. 用 pandas 读取列名（自动尝试 header=0/1/2）
  4. 关键词列扫描（转专业 / 学费 / 中外 / 合作 / 宿舍 / 校区 / 学制 / 计划数 / 录取分 / 位次 / 选科 / 批次 / 科类）
只读操作，不修改原文件。
"""
import sys
import io
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')

import warnings
warnings.filterwarnings("ignore")

from openpyxl import load_workbook
import pandas as pd

PATH = r"C:\Users\fuyes\Desktop\zhiyuan\陕西（2026届）高考志愿填报大数据专家版最新.xlsx"

KEYWORDS = ["转专业", "分流", "转出", "绩点", "GPA", "考核",
            "学费", "住宿费", "中外", "合作", "外方", "2+2", "3+1", "4+0",
            "宿舍", "公寓", "几人间", "独卫", "空调", "卫浴",
            "校区", "办学地点", "就读地点", "办学地址",
            "学制", "年限", "计划数", "计划", "录取", "分数", "位次", "最低",
            "选科", "选考", "科目要求", "批次", "科类", "物理", "历史",
            "院校", "专业", "代号", "代码", "性质", "公办", "民办",
            "985", "211", "双一流", "部委", "直属",
            "奖学金", "助学金", "保研", "考研", "就业"]

# ============ 1. 用 openpyxl 探查 Sheet 列表与维度 ============
print("=" * 90)
print("【陕西志愿填报大数据专家版】结构探查")
print(f"文件: {PATH}")
print("=" * 90)

wb = load_workbook(PATH, read_only=True, data_only=True)
sheets = wb.sheetnames
print(f"Sheet 数量: {len(sheets)}")
print(f"Sheet 名称: {sheets}")
print()

for sh in sheets:
    ws = wb[sh]
    print("-" * 80)
    print(f"[Sheet] {sh}")
    print(f"  维度: max_row={ws.max_row}, max_col={ws.max_column}")
    print(f"  前 12 行原始内容（每单元格截断 35 字符）:")
    r = 0
    for row in ws.iter_rows(min_row=1, max_row=min(12, ws.max_row), values_only=True):
        r += 1
        cells = []
        for v in row:
            if v is None:
                cells.append("·")
            else:
                s = str(v).replace("\n", " ").strip()
                cells.append(s[:35])
        print(f"    行{r:>2}: " + " | ".join(cells))
    print()
wb.close()


# ============ 2. 用 pandas 读取每个 Sheet 的列名 ============
print("=" * 90)
print("【pandas 读取列名】")
print("=" * 90)

for sh in sheets:
    print("-" * 80)
    print(f"[Sheet] {sh}")
    # 尝试不同的 header 行
    for h in [0, 1, 2]:
        try:
            df = pd.read_excel(PATH, sheet_name=sh, header=h, nrows=5)
            cols = [str(c) for c in df.columns]
            # 判断表头是否合理：非空、Unnamed 占比低
            unnamed_cnt = sum(1 for c in cols if c.startswith("Unnamed"))
            valid_ratio = 1 - unnamed_cnt / max(len(cols), 1)
            print(f"  header={h}: 列数={len(cols)}, Unnamed占比={unnamed_cnt}/{len(cols)} (有效比{valid_ratio:.0%})")
            if valid_ratio >= 0.6:
                print(f"    >>> 列名（header={h}）:")
                for i, c in enumerate(cols):
                    print(f"      [{i}] {c}")
                # 关键词命中
                hit = []
                for kw in KEYWORDS:
                    for c in cols:
                        if kw in c:
                            hit.append((kw, c))
                            break
                if hit:
                    print(f"    >>> 关键词命中的列:")
                    for kw, c in hit:
                        print(f"      [{kw}] -> {c}")
                else:
                    print(f"    >>> 关键词命中: 无")
                break  # 选定合理 header 后不再尝试更深的 header
        except Exception as e:
            print(f"  header={h} 读取失败: {type(e).__name__}: {e}")
    print()
