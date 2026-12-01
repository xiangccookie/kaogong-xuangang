# -*- coding: utf-8 -*-
"""
47：统一国考/省考 Excel 的第一个页面 + 拆专业代码表 + 省级竞争参考
============================================================
三个改动：
  1) ①填条件 两个产品用完全相同的行位置（B5–B23）
  2) 专业代码拆成两个独立 Sheet：本科 / 研究生（避免 0830 这类同码异义）
  3) 新增「省级竞争参考」Sheet：
     块A 2027 已公布的省级数字（来源明确、标注时点）
     块B 2026 由逐岗数据自算（仅覆盖率≥90% 的省才给平均竞争比）
"""
import os
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

OUT_DIR = r"E:\download\考公选岗"
DELIVER = os.path.join(OUT_DIR, "交付_最终")

MEN = {"01": "哲学", "02": "经济学", "03": "法学", "04": "教育学", "05": "文学",
       "06": "历史学", "07": "理学", "08": "工学", "09": "农学", "10": "医学",
       "11": "军事学", "12": "管理学", "13": "艺术学", "14": "交叉学科"}

HF = PatternFill("solid", fgColor="1F4E79")
HFONT = Font(color="FFFFFF", bold=True, size=10)
FILL_IN = PatternFill("solid", fgColor="FFF2CC")
FILL_CALC = PatternFill("solid", fgColor="EDEDED")
FILL_HEAD = PatternFill("solid", fgColor="DDEBF7")
FILL_WARN = PatternFill("solid", fgColor="FCE4D6")
THIN = Side(style="thin", color="D9D9D9")
BD = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

# 统一条件行位置（两个产品完全一致）
R = {"省份": 5, "学历": 6, "专业": 7, "层次": 8, "代码": 9, "门类": 10, "放宽": 11,
     "视力": 12, "公安": 13, "边境": 14, "体能": 15, "英语": 16, "应届": 17,
     "年限": 18, "项目": 19, "政治": 20, "报录比": 21, "进面分": 22, "新增": 23}


def 省级竞争参考():
    """块A：2027 已公布；块B：2026 本地逐岗自算（仅高覆盖省）"""
    A = [
        ["省份", "年度", "招录人数", "报名/缴费人数", "平均竞争比", "数据时点", "来源", "备注"],
        ["江苏", 2027, 8149, 443389, "", "报名结束后（11月13日16时）",
         "中公教育报名人数统计", "最高竞争比 1675:1；含 2 个「千里挑一」岗"],
        ["广东", 2027, 10293, 166573, "", "报名期间（11月4日12时）",
         "中公教育报名人数统计", "非最终数；报名 11.2–11.6，结束后未再公布汇总"],
        ["浙江", 2027, 4511, 257299, "", "报名结束后（缴费口径）",
         "考生社区统计（qzzn）", "缴费人数；公告 4511 含山区海岛县专项预留"],
    ]
    # 块B
    csv = os.path.join(OUT_DIR, "选岗表_省考_2026_全部省份.csv")
    B = [["省份", "年度", "职位数", "有报名数据的职位", "覆盖率", "招录合计", "报名合计", "平均竞争比", "说明"]]
    if os.path.exists(csv):
        d = pd.read_csv(csv, dtype=str).fillna("")
        d["招录人数"] = pd.to_numeric(d["招录人数"], errors="coerce")
        d["报考人数"] = pd.to_numeric(d["报考人数"], errors="coerce")
        for p, g in d.groupby("省份"):
            n = len(g)
            k = g["报考人数"].notna().sum()
            cov = k / n if n else 0
            if cov >= 0.90:
                hc = int(g["招录人数"].sum())
                ap = int(g["报考人数"].sum())
                B.append([p, 2026, n, int(k), f"{cov*100:.1f}%", hc, ap,
                          f"{ap/hc:.2f}:1" if hc else "", "逐岗数据齐全，可算真实平均"])
            elif k > 0:
                B.append([p, 2026, n, int(k), f"{cov*100:.1f}%", "", "", "",
                          "覆盖不足，平均竞争比会失真，不予计算"])
    return A, B


def 专业代码数据():
    bk = pd.read_csv(os.path.join(OUT_DIR, "专业代码_本科.csv"), dtype=str).fillna("")
    yj = pd.read_csv(os.path.join(OUT_DIR, "专业代码_研究生.csv"), dtype=str).fillna("")
    B = pd.DataFrame({"门类代码": bk["门类"], "门类名称": bk["门类"].map(MEN).fillna(""),
                      "专业类": bk["专业类"], "专业代码": bk["专业代码"],
                      "专业名称": bk["专业名称"], "学位授予门类": bk["学位授予门类"]})
    Y = pd.DataFrame({"门类代码": yj["门类代码"], "门类名称": yj["门类名称"],
                      "学科/专业学位代码": yj["类别代码"], "学科/专业学位名称": yj["类别名称"],
                      "性质": yj["类别性质"]})
    # 同码异义清单：比较「本科 4 位专业类码」与「研究生 4 位学科/专业学位码」
    冲突 = []
    bmap = {}
    for _, r in B.iterrows():
        cat = str(r["专业代码"])[:4]          # 专业代码前 4 位 = 专业类码
        bmap.setdefault(cat, set()).add(str(r["专业类"]))
    ymap = {}
    for _, r in Y.iterrows():
        ymap.setdefault(str(r["学科/专业学位代码"]), set()).add(str(r["学科/专业学位名称"]))
    for code in sorted(set(bmap) & set(ymap)):
        bl = sorted(bmap[code])
        yl = sorted(ymap[code])
        良性 = any((y in b) or (b.replace("类", "") in y) for b in bl for y in yl)
        冲突.append([code, "、".join(bl), "、".join(yl),
                    "含义基本一致（同名不同层）" if 良性 else
                    "★ 同码异义，选错层次会报错岗"])
    return B, Y, 冲突


def 出Excel(d, out_path, 标题, 有代码查询, 竞争A, 竞争B, B本科, Y研究, 冲突, 基准名="较2026"):
    d = d.copy()
    # 列名归一：国考与省考两套 CSV 用了不同列名，这里统一
    d = d.rename(columns={
        "招考人数": "招录人数",
        "服务基层项目工作经历": "服务基层项目",
        "2026进面分": "上年进面分",
        "是否限应届": "限应届",
    })
    for c in ["招录人数", "报考人数", "过审人数", "报录比", "上年进面分",
              "基层年限_数值", "限制叠加"]:
        if c not in d.columns:
            d[c] = ""
        d[c] = pd.to_numeric(d[c], errors="coerce")
    for c in ["省份", "服务基层项目", "限应届", "较2026", "基层年限_数值", "限制叠加"]:
        if c not in d.columns:
            d[c] = 0 if c in ("基层年限_数值", "限制叠加") else ""

    d["h_硕"] = d["学历"].apply(lambda s: 0 if any(k in str(s) for k in ("仅限本科", "仅限大专", "仅限博士"))
                              else (1 if ("硕士" in str(s) or "研究生" in str(s) or "及以上" in str(s)) else 0))
    d["h_本"] = d["学历"].apply(lambda s: 0 if any(k in str(s) for k in ("仅限硕士", "仅限博士"))
                              else (1 if ("本科" in str(s) or "大专" in str(s) or "及以上" in str(s)) else 0))
    d["h_博"] = d["学历"].apply(lambda s: 1 if ("博士" in str(s) or "及以上" in str(s)) else 0)
    d["h_视力"] = (d["视力要求"] == "未提及").astype(int)
    d["h_公安"] = (d["是否公安序列"] == "否").astype(int)
    d["h_边境"] = (d["是否边境地区"] != "边境").astype(int)
    d["h_体能"] = (d["体能测评"] == "无").astype(int)
    d["h_英无"] = (d["英语最低要求"] == "无").astype(int)
    d["h_英425"] = d["英语最低要求"].apply(lambda s: 0 if ("550" in str(s) or "专八" in str(s)) else 1)
    d["h_项目"] = (d["服务基层项目"] == "无限制").astype(int)
    d["h_非党"] = d["政治面貌"].apply(lambda s: 0 if ("中共党员" in str(s) and "或" not in str(s)) else 1)
    d["h_应届"] = (d["限应届"] == "不限").astype(int)
    d["h_新增"] = d[基准名].eq("新增").astype(int) if 基准名 in d.columns else 1

    HELP = [c for c in d.columns if c.startswith("h_")]
    COLS = ["省份", "部门名称", "用人司局", "职位", "工作地点", "命中", 基准名, "招录人数",
            "报考人数", "过审人数", "报录比", "上年进面分",
            "专业", "学历", "学位", "政治面貌", "限应届",
            "基层工作最低年限", "基层年限_数值", "服务基层项目",
            "是否公安序列", "是否边境地区", "视力要求", "体能测评", "限性别",
            "英语最低要求", "限制叠加", "备注"] + HELP
    for c in COLS:
        if c not in d.columns:
            d[c] = ""
    d = d.reindex(columns=COLS)
    d["命中"] = ""
    HD = {"报考人数": "报考人数〔报名期更新〕", "报录比": "报录比〔报名期更新〕",
          "上年进面分": "上年进面分〔事前可得〕", 基准名: f"{基准名}〔事前可得〕"}
    HEAD = [HD.get(c, c) for c in COLS]

    wb = Workbook()
    ws = wb.active
    ws.title = "筛选总表"
    ws.append(HEAD)
    for row in d.itertuples(index=False):
        ws.append([None if (isinstance(v, float) and pd.isna(v)) else v for v in row])
    col = {n: get_column_letter(i) for i, n in enumerate(COLS, start=1)}
    SH = "'①填条件'!"

    def C(n):
        return col[n]

    专业式 = (f'IF({SH}$B${R["专业"]}="",1,OR('
            f'ISNUMBER(SEARCH({SH}$B${R["专业"]},{C("专业")}{{r}})),'
            f'IF({SH}$B${R["代码"]}="",0,ISNUMBER(SEARCH({SH}$B${R["代码"]},{C("专业")}{{r}}))),'
            f'IF({SH}$B${R["放宽"]}="是",IF({SH}$B${R["门类"]}="",0,'
            f'ISNUMBER(SEARCH({SH}$B${R["门类"]},{C("专业")}{{r}}))),0)))'
            ) if 有代码查询 else (
            f'IF({SH}$B${R["专业"]}="",1,ISNUMBER(SEARCH({SH}$B${R["专业"]},{C("专业")}{{r}})))')

    式 = (
        f'=IF(AND('
        f'OR({SH}$B${R["省份"]}="不限",{C("省份")}{{r}}={SH}$B${R["省份"]}),'
        f'OR({SH}$B${R["学历"]}="不限",AND({SH}$B${R["学历"]}="硕士",{C("h_硕")}{{r}}=1),'
        f'AND({SH}$B${R["学历"]}="本科",{C("h_本")}{{r}}=1),'
        f'AND({SH}$B${R["学历"]}="博士",{C("h_博")}{{r}}=1)),'
        + 专业式 + ','
        f'OR({SH}$B${R["视力"]}="不限",{SH}$B${R["视力"]}="我视力正常",{C("h_视力")}{{r}}=1),'
        f'OR({SH}$B${R["公安"]}="接受",{C("h_公安")}{{r}}=1),'
        f'OR({SH}$B${R["边境"]}="接受",{C("h_边境")}{{r}}=1),'
        f'OR({SH}$B${R["体能"]}="能练",{C("h_体能")}{{r}}=1),'
        f'OR({SH}$B${R["英语"]}="不限",{SH}$B${R["英语"]}="六级550以上",'
        f'AND({SH}$B${R["英语"]}="六级425-549",{C("h_英425")}{{r}}=1),'
        f'AND({SH}$B${R["英语"]}="没考过六级",{C("h_英无")}{{r}}=1)),'
        f'IF({SH}$B${R["应届"]}="是",1,{C("h_应届")}{{r}}=1),'
        f'IF({SH}$B${R["年限"]}="",1,{C("基层年限_数值")}{{r}}<=VALUE({SH}$B${R["年限"]})),'
        f'IF({SH}$B${R["项目"]}="无",{C("h_项目")}{{r}}=1,1),'
        f'OR({SH}$B${R["政治"]}="不限",{SH}$B${R["政治"]}="党员",{C("h_非党")}{{r}}=1),'
        f'IF({SH}$B${R["报录比"]}="",1,IFERROR({C("报录比")}{{r}}<=VALUE({SH}$B${R["报录比"]}),0)),'
        f'IF({SH}$B${R["进面分"]}="",1,IFERROR({C("上年进面分")}{{r}}<=VALUE({SH}$B${R["进面分"]}),0)),'
        f'IF({SH}$B${R["新增"]}="否",1,{C("h_新增")}{{r}}=1)'
        f'),"★","")'
    )
    cE = COLS.index("命中") + 1
    for r in range(2, len(d) + 2):
        ws.cell(row=r, column=cE, value=式.replace("{r}", str(r)))

    for c in ws[1]:
        c.fill = HF
        c.font = HFONT
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.freeze_panes = "F2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(COLS))}{len(d)+1}"
    W = {"部门名称": 26, "用人司局": 22, "职位": 28, "工作地点": 14, "专业": 34,
         "备注": 40, "命中": 6, "省份": 8, "较2026": 10}
    for i, h in enumerate(HEAD, start=1):
        ws.column_dimensions[get_column_letter(i)].width = W.get(h, 11)
    ws.column_dimensions["F"].font = Font(bold=True, color="C00000")
    for h in HELP:
        ws.column_dimensions[col[h]].hidden = True

    # ---------------- ①填条件（两个产品完全相同的布局） ----------------
    ws1 = wb.create_sheet("①填条件", 0)
    ws1["A1"] = f"{标题} · 填条件自动筛岗"
    ws1["A1"].font = Font(bold=True, size=16, color="1F4E79")
    ws1["A2"] = f"共 {len(d)} 个职位。填黄色格子 → 右侧显示命中数 → 到「筛选总表」把「命中」筛成 ★"
    ws1["A2"].font = Font(size=11)
    for c in ["A4", "B4", "C4"]:
        ws1[c].fill = FILL_HEAD
    ws1["A4"], ws1["B4"], ws1["C4"] = "条件", "我的选择", "可选值 / 说明"

    省列 = sorted([str(x) for x in d["省份"].unique() if str(x).strip()])
    行 = [
        (5, "省份", "不限", ("不限 / " + "/".join(省列[:8]) + ("…" if len(省列) > 8 else "")) if 省列 else "不限（本表未分省）", True),
        (6, "学历", "硕士", "不限 / 本科 / 硕士 / 博士", True),
        (7, "我的专业名称", "", "填专业名称，如 生物工程；留空=不筛", True),
        (8, "我的学历层次", "研究生", "本科 / 研究生（决定查哪张目录）", True),
        (9, "自动识别出的专业代码", None, "", False),
        (10, "自动识别出的门类", None, "", False),
        (11, "是否放宽门类（不严格限定专业）", "是", "是 / 否", True),
        (12, "视力", "我视力不好", "不限 / 我视力正常 / 我视力不好", True),
        (13, "是否接受公安系统", "不接受", "接受 / 不接受", True),
        (14, "是否接受边境地区", "不接受", "接受 / 不接受", True),
        (15, "体能测评", "能练", "能练 / 不能", True),
        (16, "英语水平", "没考过六级", "不限 / 六级550以上 / 六级425-549 / 没考过六级", True),
        (17, "是否应届毕业生", "是", "是 / 否", True),
        (18, "基层工作年限（整数，0=无）", 0, "0、1、2、3、5", True),
        (19, "服务基层项目经历", "无", "无 / 四项目人员 / 退役士兵", True),
        (20, "政治面貌", "非党员", "不限 / 非党员 / 党员", True),
        (21, "报录比上限（留空=不限）", None, "填数字，如 50", True),
        (22, "上年进面分上限（留空=不限）", None, "填数字；各省口径不同", True),
        (23, "只看新增岗位（相对上年度）", "否", "是 / 否", True),
    ]
    for r, a, b, cc, ed in 行:
        ws1.cell(row=r, column=1, value=a).font = Font(size=11, bold=a.startswith("自动"))
        cell = ws1.cell(row=r, column=2)
        if b is not None:
            cell.value = b
        cell.fill = FILL_IN if ed else FILL_CALC
        cell.font = Font(bold=True, size=11)
        cell.alignment = Alignment(horizontal="center")
        ws1.cell(row=r, column=3, value=cc).font = Font(size=9, color="808080")

    if 有代码查询:
        ws1["B9"] = f'=IFERROR(INDEX(专业代码_本科!$D:$D,MATCH($B$7,专业代码_本科!$E:$E,0)),IFERROR(INDEX(专业代码_研究生!$C:$C,MATCH($B$7,专业代码_研究生!$D:$D,0)),"未找到"))'
        ws1["B10"] = f'=IFERROR(INDEX(专业代码_本科!$B:$B,MATCH($B$7,专业代码_本科!$E:$E,0)),IFERROR(INDEX(专业代码_研究生!$B:$B,MATCH($B$7,专业代码_研究生!$D:$D,0)),"未找到"))'
        ws1["C9"] = "灰格自动算，不用填"
        ws1["C10"] = "灰格自动算，不用填"
    else:
        ws1["B9"] = "不适用"
        ws1["B10"] = "不适用"
        for c in ("B9", "B10", "B11"):
            ws1[c].fill = FILL_WARN
        ws1["C9"] = "★ 省考各省专业编码不同（如广东 A01/B 类），不做代码匹配"
        ws1["C10"] = "★ 只按专业名称匹配，见右侧说明"
        ws1["C11"] = "不适用"
        ws1["C11"].fill = FILL_WARN

    下拉 = {"B5": '"不限,' + ",".join(省列) + '"' if 省列 else '"不限"',
            "B6": '"不限,本科,硕士,博士"', "B8": '"本科,研究生"',
            "B11": '"是,否"', "B12": '"不限,我视力正常,我视力不好"',
            "B13": '"接受,不接受"', "B14": '"接受,不接受"', "B15": '"能练,不能"',
            "B16": '"不限,六级550以上,六级425-549,没考过六级"', "B17": '"是,否"',
            "B19": '"无,四项目人员,退役士兵"', "B20": '"不限,非党员,党员"', "B23": '"是,否"'}
    for cell, fm in 下拉.items():
        dv = DataValidation(type="list", formula1=fm, allow_blank=False, showDropDown=False)
        dv.errorTitle = "只能从下拉里选"
        dv.error = "请点单元格右侧箭头选一个"
        ws1.add_data_validation(dv)
        dv.add(cell)
    dv = DataValidation(type="whole", operator="greaterThanOrEqual", formula1="0", allow_blank=True)
    dv.errorTitle = "要填整数"; dv.error = "如 0、1、2、3、5"
    ws1.add_data_validation(dv); dv.add("B18")
    for cell in ("B21", "B22"):
        dv = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True)
        dv.errorTitle = "要填数字"; dv.error = "填不小于 0 的数字，留空=不限"
        ws1.add_data_validation(dv); dv.add(cell)

    ws1["E4"] = "筛选结果（自动计算）"
    ws1["E4"].font = Font(bold=True, size=12, color="1F4E79")
    for c in ("E4", "F4"):
        ws1[c].fill = FILL_HEAD
    for r, lab, fm in [
        (5, "命中岗位数", '=COUNTIF(筛选总表!$F:$F,"★")'),
        (6, "合计招录人数", f'=SUMIF(筛选总表!$F:$F,"★",筛选总表!${C("招录人数")}:${C("招录人数")})'),
        (7, "其中 有报录比", f'=COUNTIFS(筛选总表!$F:$F,"★",筛选总表!${C("报录比")}:${C("报录比")},">=0")'),
        (8, "其中 有上年进面分", f'=COUNTIFS(筛选总表!$F:$F,"★",筛选总表!${C("上年进面分")}:${C("上年进面分")},">=0")'),
        (9, "其中 报录比≤50", f'=COUNTIFS(筛选总表!$F:$F,"★",筛选总表!${C("报录比")}:${C("报录比")},"<=50")'),
        (10, "其中 新增岗位", f'=COUNTIFS(筛选总表!$F:$F,"★",筛选总表!${C(基准名)}:${C(基准名)},"新增")'),
    ]:
        ws1.cell(row=r, column=5, value=lab).font = Font(size=11)
        c = ws1.cell(row=r, column=6, value=fm)
        c.font = Font(bold=True, size=13, color="C00000")
        c.alignment = Alignment(horizontal="center")

    ws1["H4"] = "注意事项"
    ws1["H4"].font = Font(bold=True, size=12, color="1F4E79")
    ws1["H4"].fill = FILL_HEAD
    tips = [
        "【怎么用】",
        "1. 填黄色格子 → 看 F5 命中岗位数",
        "2. 到「筛选总表」，点 F1「命中」筛选箭头，只勾 ★",
        "3. 剩下的按「上年进面分」升序排 —— 最上面最可能够得着",
        "",
        "【为什么按进面分排、不按报录比排】",
        "· 实测二者相关系数只有 0.137，几乎无关",
        "· 例：某岗 8:1 要 140.20 分；另一岗 3174:1 只要 140.10 分",
        "· 报录比差近 400 倍，进面分只差 0.1 分",
        "",
        "【三个身份判据，互不替代】",
        "· 应届毕业生：身份。工作过再读研，毕业仍算应届。",
        "· 基层工作年限：企业上班算，在校实习不算，省级以上机关借调不算。",
        "· 服务基层项目：村官/三支一扶/西部计划/退役士兵，需服务满2年考核合格。",
        "",
        "【视力三个值】",
        "· 明确要求 / 公安隐含 / 未提及",
        "· 「公安隐含」= 备注没写视力，但属公安序列，按特殊标准体检仍有视力要求",
        "",
        "【数据边界】",
        "· 视力/体能/英语/性别靠备注关键词判定，不是官方结构化字段",
        "· 身高、体重、色盲色弱：职位表不写，本表不覆盖，需自行核对体检标准",
        "· 「是否边境地区」按边境地州地名匹配，属近似口径",
        "· 上年进面分是上一年度同岗位最低分；各省计分口径不同，不要跨省比",
        "",
        "【能/不能】能告诉谁被条件挡在门外；不能告诉你会被谁打败。",
        "数据整理，不构成报考建议。最终以当年公告与招录单位答复为准。",
    ]
    if not 有代码查询:
        tips.insert(tips.index("【数据边界】"),
                    "【★ 省考为什么没有逐岗报名人数】")
        tips.insert(tips.index("【★ 省考为什么没有逐岗报名人数】") + 1,
                    "· 国考由国家公务员局统一组织，专题网站每天公布全部岗位的报名人数。")
        tips.insert(tips.index("【★ 省考为什么没有逐岗报名人数】") + 2,
                    "· 省考由各省独立组织，多数省只公布三类汇总：①每日累计总人数 "
                    "②报名最多/最少的前N个职位 ③报名结束后的总人数+最高竞争比。")
        tips.insert(tips.index("【★ 省考为什么没有逐岗报名人数】") + 3,
                    "· 所以省考表里「报考人数/报录比」大面积为空，是公布制度限制，不是数据缺失。")
        tips.insert(tips.index("【★ 省考为什么没有逐岗报名人数】") + 4,
                    "· 替代指标：见「省级竞争参考」Sheet + 上年进面分。")
        tips.insert(tips.index("【★ 省考为什么没有逐岗报名人数】") + 5, "")
    for i, t in enumerate(tips, start=5):
        ws1.cell(row=i, column=8, value=t).font = Font(size=10, bold=t.startswith("【"))
    for c, w in {"A": 40, "B": 16, "C": 50, "D": 3, "E": 22, "F": 14, "G": 3, "H": 84}.items():
        ws1.column_dimensions[c].width = w

    # ---------------- 省级竞争参考 ----------------
    ws2 = wb.create_sheet("省级竞争参考")
    ws2["A1"] = "省级竞争参考（注意数据时点，不要混用不同年度）"
    ws2["A1"].font = Font(bold=True, size=14, color="1F4E79")
    r = 3
    ws2.cell(row=r, column=1, value="块A · 2027 年度已公布的省级数字（官方/机构统计）").font = Font(bold=True, size=12)
    r += 1
    for row in 竞争A:
        for j, v in enumerate(row, start=1):
            c = ws2.cell(row=r, column=j, value=v)
            if r == 4:
                c.fill = HF
                c.font = HFONT
                c.alignment = Alignment(horizontal="center", wrap_text=True)
            c.border = BD
        r += 1
    r += 1
    ws2.cell(row=r, column=1, value="块B · 2026 年度（由逐岗数据自算，仅覆盖率≥90% 的省给平均值）").font = Font(bold=True, size=12)
    r += 1
    for row in 竞争B:
        for j, v in enumerate(row, start=1):
            c = ws2.cell(row=r, column=j, value=v)
            if r == len(竞争A) + 6:
                c.fill = HF
                c.font = HFONT
                c.alignment = Alignment(horizontal="center", wrap_text=True)
            c.border = BD
        r += 1
    r += 1
    note = [
        "说明：",
        "1. 省考没有统一的全国公布渠道，各省自己发稿，口径与时点都不同。",
        "   块A 里广东的数字是报名期间（11月4日12时）的中间值，不是最终数。",
        "2. 块B 只用覆盖率≥90% 的省算平均竞争比。覆盖率不足的省如果硬算，",
        "   分母只含部分岗位，结果会严重失真，所以本表故意不给数字。",
        "3. 想判断某个具体岗位的难度，请用「上年进面分」，不要用省级平均值——",
        "   省级平均只能说明这个省整体有多热，不能说明某个岗位好不好考。",
    ]
    for t in note:
        ws2.cell(row=r, column=1, value=t).font = Font(size=10)
        r += 1
    for i, w in enumerate([12, 10, 12, 16, 14, 26, 30, 44], start=1):
        ws2.column_dimensions[get_column_letter(i)].width = w

    # ---------------- 专业代码：本科 / 研究生 两张独立表 ----------------
    ws3 = wb.create_sheet("专业代码_本科")
    ws3["A1"] = "【仅适用于本科专业】本表代码与研究生目录的同名数字含义不同，别混用"
    ws3["A1"].font = Font(bold=True, size=11, color="C00000")
    ws3.append([])
    ws3.append(list(B本科.columns))
    for row in B本科.itertuples(index=False):
        ws3.append(list(row))
    for c in ws3[3]:
        c.fill = HF
        c.font = HFONT
        c.alignment = Alignment(horizontal="center", vertical="center")
    ws3.freeze_panes = "A4"
    ws3.auto_filter.ref = f"A3:F{len(B本科)+3}"
    for i, w in enumerate([12, 12, 20, 12, 30, 14], start=1):
        ws3.column_dimensions[get_column_letter(i)].width = w

    ws4 = wb.create_sheet("专业代码_研究生")
    ws4["A1"] = "【仅适用于研究生学科/专业学位】第三位≥5 的是专业学位类别，否则是一级学科"
    ws4["A1"].font = Font(bold=True, size=11, color="C00000")
    ws4.append([])
    ws4.append(list(Y研究.columns))
    for row in Y研究.itertuples(index=False):
        ws4.append(list(row))
    for c in ws4[3]:
        c.fill = HF
        c.font = HFONT
        c.alignment = Alignment(horizontal="center", vertical="center")
    ws4.freeze_panes = "A4"
    ws4.auto_filter.ref = f"A3:E{len(Y研究)+3}"
    for i, w in enumerate([12, 12, 18, 34, 16], start=1):
        ws4.column_dimensions[get_column_letter(i)].width = w

    ws5 = wb.create_sheet("专业代码_同码异义")
    ws5["A1"] = "★ 同一个数字在本科/研究生两张目录里指不同专业 —— 报名前必须确认层次"
    ws5["A1"].font = Font(bold=True, size=12, color="C00000")
    ws5.append([])
    ws5.append(["代码", "本科含义", "研究生含义", "说明"])
    for row in 冲突:
        ws5.append(row)
    for c in ws5[3]:
        c.fill = HF
        c.font = HFONT
        c.alignment = Alignment(horizontal="center")
    ws5.freeze_panes = "A4"
    ws5.auto_filter.ref = f"A3:D{len(冲突)+3}"
    for i, w in enumerate([10, 34, 40, 40], start=1):
        ws5.column_dimensions[get_column_letter(i)].width = w

    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    tmp = out_path + ".tmp"
    wb.save(tmp)
    try:
        os.replace(tmp, out_path)
        final = out_path
    except PermissionError:
        # 目标被别的进程占用（Excel/索引/同步服务），退到带时间戳的新文件
        import datetime as _dt
        final = out_path.replace(".xlsx", f"_{_dt.datetime.now():%H%M%S}.xlsx")
        os.replace(tmp, final)
        print(f"  ⚠ 目标被占用，已改存为：{os.path.basename(final)}")
    return final, len(冲突)


def 派生(df):
    """两个 CSV 里已含派生列，这里只补齐缺失列，避免重复计算"""
    for cc in ["是否公安序列", "是否边境地区", "视力要求", "体能测评",
               "限性别", "英语最低要求"]:
        if cc not in df.columns:
            df[cc] = ""
    for cc in ["限制叠加", "基层年限_数值"]:
        if cc not in df.columns:
            df[cc] = 0
    return df


def run():
    A, B = 省级竞争参考()
    B本科, Y研究, 冲突 = 专业代码数据()
    print(f"冲突码 {len(冲突)} 个；省级参考 块A {len(A)-1} 条 / 块B {len(B)-1} 条")

    # 国考：补 省份 与 较2026（原 CSV 没有这两列）
    gk = pd.read_csv(os.path.join(OUT_DIR, "国考选岗总表_2027.csv"), dtype=str).fillna("")
    gk = 派生(gk)
    省名 = ['北京', '天津', '河北', '山西', '内蒙古', '辽宁', '吉林', '黑龙江', '上海',
           '江苏', '浙江', '安徽', '福建', '江西', '山东', '河南', '湖北', '湖南',
           '广东', '广西', '海南', '重庆', '四川', '贵州', '云南', '西藏', '陕西',
           '甘肃', '青海', '宁夏', '新疆']

    def 提省(s):
        for p in 省名:
            if p in str(s):
                return p
        return ""
    gk["省份"] = gk["工作地点"].apply(提省)

    # 较2026：与上年岗位键比对
    import glob as _g
    import re as _re

    def 规范化职位(s):
        return _re.sub(r"[（(][^）)]*[）)]\s*$", "", str(s)).strip()

    def _load(y):
        fs = sorted(_g.glob(os.path.join(OUT_DIR, f"{y}gkzw", "*.xlsx")))
        t = pd.concat([pd.read_excel(f, header=0, dtype=str) for f in fs], ignore_index=True)
        t.columns = [str(x).strip() for x in t.columns]
        for x in t.columns:
            t[x] = t[x].fillna("").astype(str).str.strip()
        return t

    t26 = _load(2026)
    k26 = set(t26["部门名称"] + "||" + t26["用人司局"] + "||" + t26["招考职位"].apply(规范化职位))
    gk["较2026"] = (gk["部门名称"] + "||" + gk["用人司局"] + "||" +
                  gk["职位"].apply(规范化职位)).apply(lambda k: "延续" if k in k26 else "新增")
    print("国考 省份分布前5:", gk["省份"].value_counts().head(5).to_dict())
    print("国考 较2026:", gk["较2026"].value_counts().to_dict())
    p1, n1 = 出Excel(gk, os.path.join(DELIVER, "国考选岗总表_2027年度.xlsx"),
                    "国考 2027 年度", True, A, B, B本科, Y研究, 冲突, 基准名="较2026")
    print("国考 ->", p1)

    # 省考：补算 较2025（省考 CSV 里没有这一列）
    sk = pd.read_csv(os.path.join(OUT_DIR, "选岗表_省考_2026_全部省份.csv"), dtype=str).fillna("")
    sk = 派生(sk)
    import gzip as _gz
    import json as _json

    KD = None
    for pat in [os.path.join(os.environ.get("LOCALAPPDATA", ""), "npm-cache", "_npx", "*",
                             "node_modules", "@ha7ch", "kaogong-pro", "data")]:
        hit = _g.glob(pat)
        if hit:
            KD = hit[0]
            break
    if KD and os.path.exists(os.path.join(KD, "positions", "2025.json.gz")):
        with _gz.open(os.path.join(KD, "positions", "2025.json.gz"), "rt", encoding="utf-8") as f:
            p25 = [x for x in _json.load(f)["positions"] if x.get("exam") == "shengkao"]
        k25 = set((x.get("province", ""), x.get("dept_name", ""), x.get("position_name", ""))
                  for x in p25)
        sk["较2026"] = [(("延续" if (r["省份"], r["部门名称"], r["职位"]) in k25 else "新增"))
                      for _, r in sk.iterrows()]
        sk = sk.rename(columns={"较2026": "较2025"})
        print("省考 较2025:", sk["较2025"].value_counts().to_dict())
    else:
        sk["较2026"] = ""
        print("  ⚠ 找不到 2025 年省考数据，省考表的新增标记留空")
    p2, n2 = 出Excel(sk, os.path.join(DELIVER, "省考选岗总表_2026年度_26省.xlsx"),
                    "省考 2026 年度 · 全部省份", False, A, B, B本科, Y研究, 冲突, 基准名="较2025")
    print("省考 ->", p2)


if __name__ == "__main__":
    run()









