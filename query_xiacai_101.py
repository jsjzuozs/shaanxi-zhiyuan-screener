# -*- coding: utf-8 -*-
"""
查询脚本：西安财经大学 101专业组
三源联合提取：文件C(陕西志愿大数据,主源) + 文件A(宿舍表) + 文件B(中外合作清单)
输出：Markdown 报告（宿舍/中外合作/转专业三段，缺失项标"无获取"）
"""
import sys, io
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')
import warnings; warnings.filterwarnings("ignore")
import pandas as pd

SCHOOL = "西安财经大学"          # 精确匹配，排除"行知学院"
GROUP = "101组"                  # 专业组名称

PATH_C = r"C:\Users\fuyes\Desktop\zhiyuan\陕西（2026届）高考志愿填报大数据专家版最新.xlsx"
PATH_A = r"C:\Users\fuyes\Desktop\zhiyuan\大学宿舍生活信息汇总表.xlsx"
PATH_B = r"C:\Users\fuyes\Desktop\zhiyuan\中外合作办学项目清单（2026版）.xlsx"
OUT_MD = r"C:\Users\fuyes\Desktop\zhiyuan\查询报告_西安财经大学_101组.md"

def clean(v):
    """清洗单元格：NaN/空/点号 -> 空串"""
    if v is None: return ""
    s = str(v).strip()
    if s in ("", "·", "nan", "None", "NaT"): return ""
    return s

# ============ 文件C：主源 ============
print("加载文件C...")
dfC = pd.read_excel(PATH_C, sheet_name="陕西专家版", header=2)
# 精确匹配院校名称 == 西安财经大学（排除行知学院）
mask_school = dfC["院校名称"].astype(str).str.strip() == SCHOOL
mask_group = dfC["专业组名称"].astype(str).str.strip() == GROUP
sub = dfC[mask_school & mask_group].copy()
print(f"  院校={SCHOOL} 专业组={GROUP} 命中行数: {len(sub)}")
school_all = dfC[mask_school].copy()  # 该校全部行（用于取院校级信息）

lines = []
def w(s=""): lines.append(s)

w(f"# 📘 {SCHOOL} - {GROUP}")
w()
w("---")
w()

# ---- 院校基础信息（取该校第一行非空值） ----
def first_nonblank(col):
    if col not in school_all.columns: return ""
    for v in school_all[col].tolist():
        c = clean(v)
        if c: return c
    return ""

base = {
    "院校代码": first_nonblank("院校代码"),
    "院校名称": SCHOOL,
    "批次": first_nonblank("批次"),
    "科类": first_nonblank("科类"),
    "所在省": first_nonblank("所在省"),
    "城市": first_nonblank("城市"),
    "城市水平标签": first_nonblank("城市水平标签"),
    "院校标签": first_nonblank("院校标签"),
    "院校水平": first_nonblank("院校水平"),
    "隶属单位": first_nonblank("隶属单位"),
    "类型": first_nonblank("类型"),
    "公私性质": first_nonblank("公私性质"),
    "本科/专科": first_nonblank("本科/专科"),
    "保研率": first_nonblank("保研率"),
    "院校排名": first_nonblank("院校排名"),
    "软科评级": first_nonblank("软科评级"),
    "转专业情况": first_nonblank("转专业情况"),
    "全校硕士专业数": first_nonblank("全校硕士专业数"),
    "全校博士专业数": first_nonblank("全校博士专业数"),
    "2025招生章程": first_nonblank("2025招生章程"),
    "更名合并转设": first_nonblank("更名合并转设"),
}

# ============ 🏠 1. 宿舍条件（文件A） ============
w("## 🏠 1. 宿舍条件")
w()
dfA = pd.read_excel(PATH_A, sheet_name="信息汇总，一定要看注意事项说明", header=0)
mask_a = dfA["院校名称"].astype(str).str.strip() == SCHOOL
hit_a = dfA[mask_a]
if len(hit_a) == 0:
    w("> ⚠️ 文件A（宿舍表）未命中「西安财经大学」，以下宿舍信息标注为「无获取」。")
    w()
    w("- **基本情况**：无获取")
    w("- **配套设施**：无获取")
    w("- **备注**：无获取")
else:
    r = hit_a.iloc[0]
    # 宿舍相关字段
    dorm_fields = {
        "院校地址": "院校地址",
        "⭐存在多校区": "多校区情况",
        "上床下桌": "上床下桌",
        "几人间": "几人间",
        "宿舍空调": "宿舍空调",
        "教室空调": "教室空调",
        "独立卫浴": "独立卫浴",
        "洗澡热水时段": "洗澡热水时段",
        "洗衣机": "洗衣机",
        "通宵自习室": "通宵自习室",
        "宿舍限电瓦数": "宿舍限电瓦数",
        "夜间断电": "夜间断电",
        "夜间断网": "夜间断网",
        "校园网速度": "校园网速度",
        "校园网价格": "校园网价格",
        "大一带电脑": "大一带电脑",
        "查寝情况": "查寝情况",
        "晚归门禁时间": "晚归门禁时间",
        "早晚自习": "早晚自习",
        "晨跑要求": "晨跑要求",
        "跑步打卡要求": "跑步打卡要求",
        "地铁": "地铁",
        "⭐市区距离": "距市区距离",
        "学校交通便利": "交通便利",
        "点外卖": "点外卖",
        "食堂价格感受": "食堂价格",
        "超市价格感受": "超市价格",
        "收发快递": "收发快递",
        "共享单车": "共享单车",
    }
    # 基本情况
    w(f"- **院校地址**：{clean(r.get('院校地址')) or '无获取'}")
    w(f"- **多校区情况**：{clean(r.get('⭐存在多校区')) or '无获取'}")
    w(f"- **几人间**：{clean(r.get('几人间')) or '无获取'}")
    w(f"- **上床下桌**：{clean(r.get('上床下桌')) or '无获取'}")
    w()
    w("**配套设施：**")
    for col, label in [("宿舍空调","宿舍空调"),("教室空调","教室空调"),("独立卫浴","独立卫浴"),
                       ("洗澡热水时段","洗澡热水时段"),("洗衣机","洗衣机"),("通宵自习室","通宵自习室"),
                       ("宿舍限电瓦数","宿舍限电瓦数"),("夜间断电","夜间断电"),("夜间断网","夜间断网"),
                       ("校园网速度","校园网速度"),("校园网价格","校园网价格"),("大一带电脑","大一带电脑")]:
        w(f"- {label}：{clean(r.get(col)) or '无获取'}")
    w()
    w("**生活管理：**")
    for col, label in [("查寝情况","查寝情况"),("晚归门禁时间","晚归门禁时间"),("早晚自习","早晚自习"),
                       ("晨跑要求","晨跑要求"),("跑步打卡要求","跑步打卡要求")]:
        w(f"- {label}：{clean(r.get(col)) or '无获取'}")
    w()
    w("**周边与便利：**")
    for col, label in [("地铁","地铁"),("⭐市区距离","距市区距离"),("学校交通便利","交通便利"),
                       ("点外卖","点外卖"),("食堂价格感受","食堂价格"),("超市价格感受","超市价格"),
                       ("收发快递","收发快递"),("共享单车","共享单车")]:
        w(f"- {label}：{clean(r.get(col)) or '无获取'}")
w()
w("---")
w()

# ============ 🌍 2. 中外合作办学项目 ============
w("## 🌍 2. 中外合作办学项目")
w()
# 判断该校101组是否涉及中外合作
coop_in_C = []
if len(sub) > 0:
    # 公私性质
    pub = base.get("公私性质", "")
    # 专业组名称是否含中外合作
    grp_name = clean(sub.iloc[0].get("专业组名称"))
    # 专业备注是否含中外/合作
    has_coop_major = sub["专业备注"].astype(str).str.contains("中外|合作", na=False).any()
    if "中外合作" in pub or "港澳台" in pub or "境外" in pub:
        coop_in_C.append(f"公私性质标识为「{pub}」")
    if "中外合作" in grp_name:
        coop_in_C.append(f"专业组名称含「{grp_name}」")
    if has_coop_major:
        coop_in_C.append("部分专业备注含'中外/合作'")

if coop_in_C:
    w(f"**文件C识别**：{SCHOOL} 涉及中外合作办学（{'；'.join(coop_in_C)}）")
else:
    w(f"**文件C识别**：{SCHOOL} 的 {GROUP} 未识别为中外合作办学（公私性质={base.get('公私性质','无获取')}，专业组名称={grp_name if len(sub)>0 else '无获取'}）")
w()

# 文件B：中外合作项目清单
dfB = pd.read_excel(PATH_B, sheet_name="本科阶段", header=4)
dfB.columns = ["地区", "项目类型", "名称"]
dfB = dfB[dfB["地区"] != "地区"].reset_index(drop=True)
dfB["地区"] = dfB["地区"].ffill()
dfB["项目类型"] = dfB["项目类型"].ffill()
dfB = dfB.dropna(subset=["名称"]).reset_index(drop=True)
mask_b = dfB["名称"].astype(str).str.contains(SCHOOL, na=False)
hit_b = dfB[mask_b]
w(f"**文件B（中外合作办学项目清单）**：本科阶段命中 {len(hit_b)} 条")
if len(hit_b) > 0:
    for _, row in hit_b.iterrows():
        w(f"- [{clean(row['地区'])} / {clean(row['项目类型'])}] {clean(row['名称'])}")
else:
    w("- 无获取（本科阶段清单中未收录该校中外合作项目）")
w()

# 文件C中该校所有中外合作专业组概览
coop_groups = school_all[school_all["专业组名称"].astype(str).str.contains("中外合作", na=False)]
if len(coop_groups) > 0:
    w(f"**文件C：{SCHOOL} 全部中外合作专业组**（共 {coop_groups['专业组名称'].nunique()} 个）")
    for g in coop_groups["专业组名称"].unique():
        gsub = coop_groups[coop_groups["专业组名称"]==g]
        tuition = gsub["学费"].dropna().unique().tolist()
        w(f"- {g}｜学费：{tuition[0] if tuition else '无获取'}｜含 {gsub['专业全称'].nunique()} 个专业")
else:
    w(f"**文件C：{SCHOOL} 无中外合作专业组**")
w()
w("---")
w()

# ============ 🔄 3. 转专业条件 ============
w("## 🔄 3. 转专业条件")
w()
tp = base.get("转专业情况", "")
if not tp:
    w("> ⚠️ 文件C「转专业情况」字段为空，标注为「无获取」。")
    w()
    w("- **转专业政策**：无获取（该校在数据表中未录入转专业情况）")
elif tp == "无":
    w(f"**文件C「转专业情况」字段值**：`无`")
    w()
    w(f"> ⚠️ 该字段值为「无」，通常表示**该校不可转专业**或无转专业政策。建议进一步核实（数据来源为第三方整理，可能滞后）。")
    w()
    w("- **转专业政策**：无（数据表标注，疑似不可转专业，请以学校最新教务规定为准）")
else:
    w("**文件C「转专业情况」字段原文**：")
    w()
    w("```")
    w(tp)
    w("```")
    w()
    # 尝试提取关键信息
    hints = []
    if "大一" in tp or "第一" in tp or "第二学期" in tp or "一学期" in tp:
        hints.append("申请时间：大一/第一学年相关学期（见原文）")
    if "绩点" in tp or "成绩" in tp or "排名" in tp or "前" in tp or "%" in tp:
        hints.append("成绩要求：见原文（涉及绩点/排名/成绩门槛）")
    if "挂科" in tp or "不合格" in tp:
        hints.append("限制：涉及挂科限制")
    if "一次" in tp or "两次" in tp or "机会" in tp:
        hints.append("机会次数：见原文")
    if "文科" in tp or "理科" in tp or "不可转" in tp or "不能转" in tp:
        hints.append("特殊限制：涉及文理限制或不可转方向")
    if hints:
        w("**关键要点提炼**：")
        for h in hints:
            w(f"- {h}")
w()
w("---")
w()

# ============ 附录：101专业组详细数据 ============
w("## 📋 附录A：101专业组招生与录取数据（文件C）")
w()
if len(sub) == 0:
    w(f"> ⚠️ 文件C未命中 {SCHOOL} 的 {GROUP}，可能专业组代码不同。以下是该校全部专业组列表：")
    w()
    for g in school_all["专业组名称"].unique():
        w(f"- {g}")
else:
    # 专业组概览
    r0 = sub.iloc[0]
    w(f"**专业组概览**：")
    w(f"- 院校代码：{clean(r0.get('院校代码')) or '无获取'}")
    w(f"- 院校专业组代码：{clean(r0.get('院校专业组代码')) or '无获取'}")
    w(f"- 专业组名称：{clean(r0.get('专业组名称')) or '无获取'}")
    w(f"- 专业组代码：{clean(r0.get('专业组代码')) or '无获取'}")
    w(f"- 选科要求：{clean(r0.get('选科要求')) or '无获取'}")
    w(f"- 专业组计划人数：{clean(r0.get('专业组计划人数')) or '无获取'}")
    w(f"- 专业组录取人数：{clean(r0.get('专业组录取人数')) or '无获取'}")
    w(f"- 专业组最低分：{clean(r0.get('专业组最低分')) or '无获取'}")
    w(f"- 专业组最低位次：{clean(r0.get('专业组最低位次')) or '无获取'}")
    w()
    w(f"**101组下设专业（共 {len(sub)} 个）**：")
    w()
    w("| 专业代码 | 专业全称 | 选科 | 学制 | 学费 | 计划 | 2025最低分 | 2025最低位次 | 2024最低分 | 2024最低位次 | 2023最低分 | 2023最低位次 |")
    w("|---|---|---|---|---|---|---|---|---|---|---|---|")
    for _, r in sub.iterrows():
        w("| " + " | ".join([
            clean(r.get("专业代码")) or "-",
            clean(r.get("专业全称")) or "-",
            clean(r.get("选科要求")) or "-",
            clean(r.get("学制")) or "-",
            clean(r.get("学费")) or "-",
            clean(r.get("计划人数")) or "-",
            clean(r.get("最低分")) or "-",
            clean(r.get("最低位次")) or "-",
            clean(r.get("最低分.1")) or "-",
            clean(r.get("最低位次.1")) or "-",
            clean(r.get("最低分.2")) or "-",
            clean(r.get("最低位次.2")) or "-",
        ]) + " |")
w()
w("---")
w()

# ============ 附录B：院校基础信息 ============
w("## 📋 附录B：院校基础信息（文件C）")
w()
w(f"- **院校代码**：{base['院校代码'] or '无获取'}")
w(f"- **批次/科类**：{base['批次'] or '无获取'} / {base['科类'] or '无获取'}")
w(f"- **所在省/市**：{base['所在省'] or '无获取'} / {base['城市'] or '无获取'}（{base['城市水平标签'] or '无获取'}）")
w(f"- **公私性质**：{base['公私性质'] or '无获取'}")
w(f"- **类型**：{base['类型'] or '无获取'}")
w(f"- **隶属单位**：{base['隶属单位'] or '无获取'}")
w(f"- **本科/专科**：{base['本科/专科'] or '无获取'}")
w(f"- **院校标签**：{base['院校标签'] or '无获取'}")
w(f"- **院校水平**：{base['院校水平'] or '无获取'}")
w(f"- **保研率**：{base['保研率'] or '无获取'}")
w(f"- **院校排名**：{base['院校排名'] or '无获取'}")
w(f"- **软科评级**：{base['软科评级'] or '无获取'}")
w(f"- **全校硕士专业数**：{base['全校硕士专业数'] or '无获取'}")
w(f"- **全校博士专业数**：{base['全校博士专业数'] or '无获取'}")
w(f"- **更名合并转设**：{base['更名合并转设'] or '无获取'}")
w(f"- **2025招生章程**：{base['2025招生章程'] or '无获取'}")
w()

# ============ 写出文件 ============
report = "\n".join(lines)
with open(OUT_MD, "w", encoding="utf-8") as f:
    f.write(report)
print(f"\n报告已保存：{OUT_MD}")
print("=" * 80)
print(report)
