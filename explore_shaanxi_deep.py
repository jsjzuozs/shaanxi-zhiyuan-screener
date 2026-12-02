# -*- coding: utf-8 -*-
"""
深入探查：陕西志愿填报大数据 —— 关键字段填充率与样例
重点验证三个补缺字段：转专业情况 / 学费 / 学制
以及中外合作识别（专业备注 / 公私性质 / 学费分布）
并测试关键院校匹配（宁波诺丁汉 / 杭电 / 浙农林 / 武大 / 华科 / 西财 / 上大 / 三峡）
"""
import sys, io
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')
import warnings; warnings.filterwarnings("ignore")
import pandas as pd

PATH = r"C:\Users\fuyes\Desktop\zhiyuan\陕西（2026届）高考志愿填报大数据专家版最新.xlsx"
df = pd.read_excel(PATH, sheet_name="陕西专家版", header=2)
print(f"总行数: {len(df)}, 列数: {len(df.columns)}")
print()

# ============ 1. 关键字段填充率 ============
print("=" * 90)
print("【关键字段填充率】（非空行数 / 总行数）")
print("=" * 90)
focus = ["院校名称", "专业组名称", "专业全称", "专业备注", "选科要求",
         "学制", "学费", "公私性质", "院校标签", "保研率", "转专业情况",
         "2025招生章程", "软科评级", "学科评估", "本专业硕士点", "本专业博士点"]
for c in focus:
    if c in df.columns:
        nn = df[c].notna().sum()
        # 把空字符串、纯空格、单个点号也算空
        real_nn = df[c].astype(str).str.strip().replace({"·": None, "nan": None, "": None, "None": None}).notna().sum()
        print(f"  {c:>16}: 非空={nn:>6} ({nn/len(df):.1%})  实质非空={real_nn:>6} ({real_nn/len(df):.1%})")
print()

# ============ 2. 转专业情况 —— 非空样例 ============
print("=" * 90)
print("【转专业情况】字段 —— 非空样例（前 20 条去重）")
print("=" * 90)
col = "转专业情况"
s_raw = df[col]
# 先 dropna 去掉真 NaN，再转字符串，避免 unique 里混入 float
s = s_raw.dropna().astype(str).str.strip()
s = s[~s.isin(["·", "nan", "", "None"])]
print(f"实质非空行数: {len(s)}")
uniq = [str(v) for v in s.unique()]
print(f"去重后唯一值数量: {len(uniq)}")
for i, v in enumerate(uniq[:20]):
    print(f"  [{i}] {v[:200]}")
print()

# ============ 3. 学费 —— 分布与中外合作高学费样例 ============
print("=" * 90)
print("【学费】字段 —— 分布与中外合作高学费样例")
print("=" * 90)
df["学费_num"] = pd.to_numeric(df["学费"], errors="coerce")
print(f"学费可转数值的行数: {df['学费_num'].notna().sum()}")
print(f"学费数值分布（分位数）:")
print(df["学费_num"].quantile([0.1, 0.25, 0.5, 0.75, 0.9, 0.95, 0.99]).to_string())
print()
print("学费 > 30000 的样例（前 15 条，可能是中外合作）:")
hi = df[df["学费_num"] > 30000][["院校名称", "专业组名称", "专业全称", "专业备注", "学制", "学费"]].head(15)
with pd.option_context('display.max_colwidth', 45, 'display.width', 220):
    print(hi.to_string(index=False))
print()

# ============ 4. 中外合作识别 —— 专业备注 / 公私性质 / 院校标签 ============
print("=" * 90)
print("【中外合作识别】三渠道样例")
print("=" * 90)
# 渠道A：公私性质
print("公私性质 取值分布:")
print(df["公私性质"].value_counts().to_string())
print()
# 渠道B：专业备注含"中外"/"合作"
mask_coop = df["专业备注"].astype(str).str.contains("中外|合作", na=False)
print(f"专业备注含'中外/合作'的行数: {mask_coop.sum()}")
print("样例（前 10 条）:")
sm = df[mask_coop][["院校名称", "专业组名称", "专业全称", "专业备注", "学制", "学费"]].head(10)
with pd.option_context('display.max_colwidth', 35, 'display.width', 220):
    print(sm.to_string(index=False))
print()

# ============ 5. 关键院校匹配测试 ============
print("=" * 90)
print("【关键院校匹配测试】")
print("=" * 90)
tests = ["宁波诺丁汉", "杭州电子科技", "浙江农林", "武汉大学", "华中科技",
         "西安财经", "上海大学", "三峡大学", "西安交通", "中国石油"]
for kw in tests:
    mask = df["院校名称"].astype(str).str.contains(kw, na=False)
    cnt = mask.sum()
    if cnt > 0:
        sub = df[mask]
        schools = sub["院校名称"].unique().tolist()
        groups = sub[["专业组名称"]].drop_duplicates()["专业组名称"].tolist()
        # 转专业情况
        tp = sub["转专业情况"].astype(str).str.strip()
        tp = tp[~tp.isin(["·", "nan", "", "None"])]
        tp_uniq = tp.unique().tolist()[:2]
        # 学费
        tuition = sub["学费_num"].dropna().unique().tolist()[:5]
        print(f"  '{kw}' -> 命中 {cnt} 行, 院校: {schools[:3]}")
        print(f"    专业组(前5): {groups[:5]}")
        print(f"    转专业情况(去重前2): {tp_uniq}")
        print(f"    学费(前5): {tuition}")
    else:
        print(f"  '{kw}' -> 未命中")
print()

# ============ 6. 宁波诺丁汉完整样例 ============
print("=" * 90)
print("【宁波诺丁汉大学】完整行样例（前 3 行，关键字段）")
print("=" * 90)
mask = df["院校名称"].astype(str).str.contains("宁波诺丁汉", na=False)
cols = ["年份", "批次", "科类", "院校名称", "专业组名称", "专业全称", "专业备注",
        "选科要求", "学制", "学费", "计划人数", "专业组最低分", "专业组最低位次",
        "最低分", "最低位次", "公私性质", "院校标签", "保研率", "转专业情况",
        "软科评级", "本专业硕士点", "本专业博士点"]
with pd.option_context('display.max_colwidth', 30, 'display.width', 250):
    print(df[mask][cols].head(3).to_string(index=False))
