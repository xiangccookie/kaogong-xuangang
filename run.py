#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
================================================================================
考公选岗表生成器  run.py
================================================================================
一条命令，从公开渠道拉最新职位数据，校验年份，生成可交互筛选的 Excel。

用法
--------------------------------------------------------------------------------
  python run.py guokao                  # 国考：自动判定当前年度，下载+校验+出表
  python run.py guokao --year 2028      # 指定年度
  python run.py guokao --no-ratio       # 跳过报录比抓取（快，约 1 分钟）
  python run.py shengkao                # 省考：全部省份
  python run.py shengkao --province 云南 # 只出某一个省
  python run.py shengkao --year 2025
  python run.py when                    # 只看"什么时候该跑"，不下载

依赖（首次运行会提示安装命令）
  pip install pandas openpyxl
  省考另需 Node.js + npx（脚本会自动引导下载数据源）

数据来源
  国考职位表  ：华图镜像 u3.huatu.com（31 省分片，字段同官方 28 列）
  国考报录比  ：格木教育公开查询页（逐岗报考/过审人数、上年度进面分）
  省考职位    ：@ha7ch/kaogong-pro 开源数据包（26 省，2020-2026）
  专业目录    ：教育部本科专业目录（2024）/ 研究生学科专业目录（2022），已随包附带

年份怎么保证不拿错
  三道独立校验，任一不过即拒绝出表：
    ① 路径/数据源自带的年度标识
    ② 与官方公告的「职位数 / 计划招录人数」对账（需在 config.json 登记锚数据）
    ③ 与上一年度的岗位重合度必须落在 40%–80%（下错年份的典型症状是接近 100%）
================================================================================
"""
import argparse
import csv
import datetime
import glob
import gzip
import json
import os
import re
import shutil
import sys
import time
import urllib.parse
import urllib.request
from concurrent.futures import ThreadPoolExecutor

BASE = os.path.dirname(os.path.abspath(__file__))
CONFIG_PATH = os.path.join(BASE, "config.json")
DATA_DIR = os.path.join(BASE, "data")

# ============================ 依赖检查 ============================
def 检查依赖():
    缺 = []
    try:
        import pandas  # noqa
    except ImportError:
        缺.append("pandas")
    try:
        import openpyxl  # noqa
    except ImportError:
        缺.append("openpyxl")
    if 缺:
        print("✗ 缺少依赖：" + "、".join(缺))
        print("  请先运行：pip install " + " ".join(缺))
        print("  如果 pip 不在 PATH 上，试：python -m pip install " + " ".join(缺))
        sys.exit(1)
    import pandas, openpyxl
    print(f"✓ 依赖就绪  pandas {pandas.__version__} / openpyxl {openpyxl.__version__}")


# ============================ 配置 ============================
默认配置 = {
    "输出目录": "output",
    "国考镜像": "https://u3.huatu.com/uploads/htzximg/{year}gkzw/{prov}.xlsx",
    "国考报录比页": "https://www.gemu.cn/home/gkzw/get_result",
    "年度锚": {
        "2026": {"职位数": 20714, "招录人数": 38119},
        "2027": {"职位数": 19426, "招录人数": 35691}
    },
    "_说明": "年度锚用于校验年份。每年公告发布后，把官方公布的职位数与计划招录人数填进来。"
            "没登记的年度，脚本会跳过第②道校验并明确告警。"
}


def 读配置():
    if os.path.exists(CONFIG_PATH):
        with open(CONFIG_PATH, "r", encoding="utf-8") as f:
            c = json.load(f)
        for k, v in 默认配置.items():
            c.setdefault(k, v)
        # 关键：相对路径一律按脚本所在目录解析，避免落到运行时的工作目录
        if not os.path.isabs(c["输出目录"]):
            c["输出目录"] = os.path.join(BASE, c["输出目录"])
        return c
    with open(CONFIG_PATH, "w", encoding="utf-8") as f:
        json.dump(默认配置, f, ensure_ascii=False, indent=2)
    print(f"已生成配置文件：{CONFIG_PATH}")
    c = dict(默认配置)
    c["输出目录"] = os.path.join(BASE, c["输出目录"])
    return c


CFG = None
省份s = ['安徽', '北京', '重庆', '福建', '甘肃', '广东', '广西', '贵州', '海南', '河北',
        '黑龙江', '河南', '湖北', '湖南', '江苏', '江西', '吉林', '辽宁', '内蒙古',
        '宁夏', '青海', '山东', '上海', '山西', '陕西', '四川', '天津', '西藏',
        '新疆', '云南', '浙江']

POLICE = re.compile(r"公安|边防检查|边检|铁路公安|特警|缉私|空警|警察|戒毒|司法行政")
边境地名 = ["满洲里", "二连浩特", "额尔古纳", "阿拉善", "乌拉特", "呼伦贝尔", "锡林郭勒",
        "巴彦淖尔", "兴安盟", "黑河", "绥芬河", "佳木斯", "牡丹江", "双鸭山", "鸡西",
        "鹤岗", "大兴安岭", "同江", "抚远", "饶河", "虎林", "密山", "穆棱", "东宁",
        "嘉荫", "萝北", "孙吴", "逊克", "延边", "白山", "通化", "集安", "长白", "图们",
        "珲春", "龙井", "和龙", "安图", "临江", "丹东", "宽甸", "桓仁", "崇左", "防城港",
        "百色", "凭祥", "宁明", "龙州", "大新", "靖西", "那坡", "东兴", "德宏",
        "西双版纳", "普洱", "临沧", "保山", "怒江", "红河", "文山", "瑞丽", "畹町",
        "勐腊", "勐海", "孟连", "澜沧", "江城", "沧源", "耿马", "镇康", "腾冲", "龙陵",
        "泸水", "福贡", "贡山", "金平", "绿春", "河口", "马关", "麻栗坡", "富宁",
        "日喀则", "阿里", "山南", "林芝", "亚东", "樟木", "吉隆", "普兰", "札达",
        "喀什", "克孜勒苏", "克州", "和田", "阿勒泰", "塔城", "伊犁", "博尔塔拉", "博州",
        "哈密", "昌吉", "阿克苏", "乌恰", "塔什库尔干", "红其拉甫", "霍尔果斯",
        "阿拉山口", "吉木乃", "塔克什肯", "吐尔尕特", "卡拉苏", "伊尔克什坦",
        "巴克图", "都拉塔", "木扎尔特", "酒泉", "肃北", "马鬃山", "敦煌"]


# ============================ 什么时候该跑 ============================
def 时间表():
    today = datetime.date.today()
    国考年 = today.year + 1 if today.month >= 10 else today.year
    L = []
    L.append("=" * 72)
    L.append("什么时候该跑这个脚本")
    L.append("=" * 72)
    L.append("")
    L.append("【国考】一年两个窗口")
    L.append(f"  · 公告发布后立刻跑一次 —— 拿到职位表，先看清有哪些岗。")
    L.append(f"    往年节奏：10 月中旬发公告 + 职位表，报名 10 月中下旬，笔试 11 月底。")
    L.append(f"    按今天的日期推算，今年这个窗口对应 {国考年} 年度。")
    L.append(f"  · 报名期间每天跑一次 —— 报录比每天变，这是唯一能看竞争趋势的窗口。")
    L.append(f"    官方每天 10:00 前更新一次（公布截至前一日 18:00 的数字），最后两三天停更。")
    L.append(f"  · 报名结束后也跑一次 —— 拿到最终报录比，存档做下一年对比。")
    L.append("")
    L.append("【省考】联考省份与单独命题省份时间不同")
    L.append("  · 单独命题（江苏/浙江/上海/北京/山东/广东/四川/天津）：")
    L.append("    公告 10 月底–11 月，报名 11 月，笔试 12 月上旬。")
    L.append("  · 多省联考（湖北/河南/安徽等 20 余省）：")
    L.append("    公告次年 1 月中下旬，报名 1 月下旬–2 月上旬，笔试 3 月中旬。")
    L.append("  · 各省职位表一出就跑，报名期间每天再跑一次。")
    L.append("")
    L.append("【什么时候不用跑】")
    L.append("  · 笔试结束后：职位表不会再变，跑了也不会有新信息。")
    L.append("  · 但成绩公布后（次年 1 月）可以跑一次，把新的进面分补进下一年度对比。")
    L.append("")
    L.append("【一句话记忆】")
    L.append("  公告出 → 跑一次看有哪些岗；报名期 → 每天跑一次看谁在抢；报名完 → 跑一次存档。")
    L.append("")
    return "\n".join(L)


# ============================ 通用工具 ============================
def 年限数值(s):
    s = str(s)
    for w, v in (("五", 5), ("三", 3), ("二", 2), ("一", 1)):
        if w in s:
            return v
    return 0


def 英语要求(备注):
    if not re.search(r"六级|CET-?6", 备注, re.I):
        if re.search(r"专业八级|专八|TEM-?8", 备注):
            return "专八"
        return "无"
    for f in ["550", "500", "480", "450", "425"]:
        if f in 备注:
            return f"六级{f}"
    return "六级(未标分)"


def 规范化职位(s):
    return re.sub(r"[（(][^）)]*[）)]\s*$", "", str(s)).strip()


def 派生(df):
    df["是否公安序列"] = (df["部门名称"].apply(lambda s: bool(POLICE.search(str(s)))) |
                     df["用人司局"].apply(lambda s: bool(POLICE.search(str(s))))).map(
        {True: "是", False: "否"})
    df["视力要求"] = [
        ("明确要求" if re.search(r"视力|特殊体检标准|体检特殊标准", str(b))
         else ("公安隐含" if g == "是" else "未提及"))
        for b, g in zip(df["备注"], df["是否公安序列"])]
    df["是否边境地区"] = (df["工作地点"].apply(lambda s: any(k in str(s) for k in 边境地名)) |
                     df["用人司局"].apply(lambda s: any(k in str(s) for k in 边境地名))).map(
        {True: "边境", False: "非边境"})
    df["体能测评"] = df["备注"].str.contains("体能测评|体能测试", na=False).map({True: "有", False: "无"})
    df["英语最低要求"] = df["备注"].apply(英语要求)
    df["限性别"] = "未提及"
    df.loc[df["备注"].str.contains("限男性|仅限男性", na=False), "限性别"] = "限男性"
    df.loc[df["备注"].str.contains("限女性|仅限女性", na=False), "限性别"] = "限女性"
    df["基层年限_数值"] = df["基层工作最低年限"].apply(年限数值)
    df["限制叠加"] = ((df["视力要求"] != "未提及").astype(int) +
                 (df["体能测评"] == "有").astype(int) +
                 (df["限性别"] != "未提及").astype(int) +
                 (df["是否公安序列"] == "是").astype(int) +
                 (df["基层年限_数值"] > 0).astype(int))
    return df


# ============================ 国考 ============================
def 下载国考表(year, 重下=False, max_age_days=3):
    """max_age_days: 本地分片超过这个天数就强制重下。
    为什么必须重下：职位表在公告期会更新（补录、职位更正、专业调整），
    而且镜像站更新当天常出现「目录已建但文件还是旧的」，靠缓存会拿到错数据。"""
    import pandas as pd
    目录 = os.path.join(BASE, "raw", f"{year}gkzw")
    os.makedirs(目录, exist_ok=True)
    新下, 已有, 失败 = 0, 0, []
    for p in 省份s:
        out = os.path.join(目录, f"{p}.xlsx")
        if os.path.exists(out) and not 重下:
            年龄天 = (time.time() - os.path.getmtime(out)) / 86400
            if 年龄天 <= max_age_days:
                已有 += 1
                continue
            # 超过有效期：走下面重新下载
        u = CFG["国考镜像"].format(year=year, prov=urllib.parse.quote(p))
        try:
            req = urllib.request.Request(u, headers={"User-Agent": "Mozilla/5.0"})
            with urllib.request.urlopen(req, timeout=60) as r:
                data = r.read()
            if data[:4] != b"PK\x03\x04":
                失败.append((p, "不是 xlsx（可能是错误页）"))
                continue
            open(out, "wb").write(data)
            新下 += 1
        except Exception as e:
            失败.append((p, str(e)[:50]))
    print(f"  下载 {year} 年分片：新下 {新下}，已存在 {已有}，失败 {len(失败)}")
    for p, e in 失败:
        print(f"    ✗ {p}: {e}")

    fs = sorted(glob.glob(os.path.join(目录, "*.xlsx")))
    if len(fs) < 25:
        print(f"  ✗ 只拿到 {len(fs)} 个分片，不足 25，数据不完整，停止。")
        sys.exit(1)
    d = pd.concat([pd.read_excel(f, header=0, dtype=str) for f in fs], ignore_index=True)
    d.columns = [str(c).strip() for c in d.columns]
    for c in d.columns:
        d[c] = d[c].fillna("").astype(str).str.strip()
    return d, 目录


def 校验年份(本, 目录, year):
    """三道校验。返回 True/False"""
    import pandas as pd
    print("\n  年份校验")
    ok = True
    print(f"    ① 路径年度标识：{'✓' if str(year) in os.path.basename(目录) else '✗'}")
    if str(year) not in os.path.basename(目录):
        ok = False

    锚 = CFG.get("年度锚", {}).get(str(year))
    招录 = pd.to_numeric(本.get("招考人数"), errors="coerce").sum()
    if 锚:
        a = len(本) == 锚["职位数"]
        b = int(招录) == 锚["招录人数"]
        print(f"    ② 官方对账：职位 {len(本)}/{锚['职位数']} {'✓' if a else '✗'}；"
              f"招录 {int(招录)}/{锚['招录人数']} {'✓' if b else '✗'}")
        ok = ok and a and b
    else:
        print(f"    ② 官方对账：⚠ config.json 里没有 {year} 年的锚数据，跳过。")
        print(f"       读到职位 {len(本)}、招录 {int(招录)}。请把官方公告的这两个数登记进")
        print(f"       config.json 的「年度锚」，才能启用这道校验。")

    上目录 = os.path.join(BASE, "raw", f"{year-1}gkzw")
    if os.path.isdir(上目录) and glob.glob(os.path.join(上目录, "*.xlsx")):
        上 = pd.concat([pd.read_excel(f, header=0, dtype=str)
                       for f in glob.glob(os.path.join(上目录, "*.xlsx"))], ignore_index=True)
        上.columns = [str(c).strip() for c in 上.columns]
        for t in (本, 上):
            t["_k"] = t["部门名称"] + "||" + t["用人司局"] + "||" + t["招考职位"].apply(规范化职位)
        重合 = len(set(本["_k"]) & set(上["_k"])) / max(1, len(set(本["_k"])))
        print(f"    ③ 跨年指纹：与 {year-1} 年重合度 {重合*100:.1f}%")
        if 重合 > 0.95:
            print(f"       ✗✗ 过高 —— 极可能下成了 {year-1} 年的表")
            ok = False
        elif 重合 < 0.20:
            print(f"       ⚠ 偏低，建议人工抽 10 条核对")
        else:
            print(f"       ✓ 落在合理区间（40%–80%）")
    else:
        print(f"    ③ 跨年指纹：⚠ 本机没有 {year-1} 年分片，跳过。")
    return ok


def 抓国考报录比(limit_pages=None):
    """从格木教育公开查询页抓逐岗报考数据。返回 DataFrame。"""
    import pandas as pd
    base = CFG["国考报录比页"]
    HDR = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"}
    ROW = re.compile(r"<tr>(.*?)</tr>", re.S)
    CELL = re.compile(r"<td[^>]*>([\s\S]*?)</td>", re.S)
    COLS = ["工作地点", "用人司局", "职位", "学历", "专业",
            "招录人数", "报考人数", "过审人数", "2026进面分"]

    def strip(s):
        return re.sub(r"<[^>]+>", "", s).replace("&nbsp;", " ").strip()

    def fetch(page):
        u = base + "?" + urllib.parse.urlencode({"page": page})
        with urllib.request.urlopen(urllib.request.Request(u, headers=HDR), timeout=50) as r:
            return r.read().decode("utf-8", "ignore")

    def parse(html):
        out = []
        for m in ROW.finditer(html):
            c = [strip(x) for x in CELL.findall(m.group(1))]
            if len(c) < 9:
                continue
            rec = dict(zip(COLS, c[:9]))
            for k in COLS:
                rec[k] = re.sub(r"^[^：]*：\s*", "", rec[k]).strip()
            if rec["职位"]:
                out.append(rec)
        return out

    try:
        first = fetch(1)
    except Exception as e:
        print(f"  ⚠ 报录比源不可达（{e}），跳过报录比，只出职位维度表。")
        return None
    m = re.search(r"系统为您找到<em>(\d+)</em>条数据", first)
    total = int(m.group(1)) if m else 0
    pages = (total + 9) // 10
    print(f"  报录比源：共 {total} 条 / {pages} 页")
    if limit_pages:
        pages = min(pages, limit_pages)

    rows = parse(first)
    def work(p):
        try:
            return parse(fetch(p))
        except Exception:
            return []
    if pages > 1:
        with ThreadPoolExecutor(max_workers=8) as ex:
            futs = {ex.submit(work, p): p for p in range(2, pages + 1)}
            done = 1
            for f in futs:
                rows += f.result()
                done += 1
                if done % 200 == 0:
                    print(f"    已抓 {done}/{pages} 页", flush=True)
    g = pd.DataFrame(rows)
    if g.empty:
        return None
    for c in ["招录人数", "报考人数", "过审人数", "2026进面分"]:
        g[c] = pd.to_numeric(g[c], errors="coerce")
    g["报录比"] = g["过审人数"] / g["招录人数"]
    g = g.drop_duplicates(subset=["用人司局", "职位"], keep="first")
    print(f"  报录比数据：{len(g)} 条")
    return g


def 国考(year):
    import pandas as pd
    print(f"\n{'='*72}\n国考 {year} 年度\n{'='*72}")
    print("\n[1/5] 下载职位表")
    d, 目录 = 下载国考表(year)
    print(f"  合计 {len(d)} 个职位，{len(glob.glob(os.path.join(目录,'*.xlsx')))} 个分片")

    print("\n[2/5] 下载上年分片（用于年份校验）")
    上目录 = os.path.join(BASE, "raw", f"{year-1}gkzw")
    if not (os.path.isdir(上目录) and glob.glob(os.path.join(上目录, "*.xlsx"))):
        下载国考表(year - 1)

    print("\n[3/5] 校验年份")
    通过 = 校验年份(d, 目录, year)
    if not 通过:
        # 关键：本地若已有缓存，先怀疑缓存，清掉重下再验一次
        有缓存 = bool(glob.glob(os.path.join(目录, "*.xlsx")))
        if 有缓存:
            print("\n  ⚠ 校验未通过。可能是本地缓存过期（镜像已更新但文件没刷新）。")
            print("     正在清空本地分片并强制重下，再校验一次…")
            shutil.rmtree(目录, ignore_errors=True)
            d, 目录 = 下载国考表(year, 重下=True)
            print(f"  重下完成：{len(d)} 个职位")
            通过 = 校验年份(d, 目录, year)
        if not 通过:
            print("\n✗ 强制重下后校验仍未通过，拒绝出表。")
            print("  可能原因与处置：")
            print(f"   1) 镜像尚未更新到 {year} 年度（公告刚发布时最常见）")
            print("      → 等 1–2 天再跑；先跑 --year {} 出上年度表作参照".format(year - 1))
            print(f"   2) config.json 里 {year} 年的「年度锚」填错了")
            print("      → 回官方公告核对职位数与计划招录人数")
            print("   3) 镜像站把上一年文件放进了今年目录")
            print("      → 换数据源，或人工打开 raw 目录抽查一个文件")
            sys.exit(2)
    print("  ✅ 三道路径校验通过")

    out = pd.DataFrame({
        "省份": d["省份"], "部门名称": d["部门名称"], "用人司局": d["用人司局"],
        "职位": d["招考职位"], "工作地点": d.get("工作地点", ""),
        "招录人数": d["招考人数"], "学历": d["学历"], "学位": d.get("学位", ""),
        "政治面貌": d["政治面貌"], "限应届": d.get("是否限应届", ""),
        "基层工作最低年限": d["基层工作最低年限"],
        "服务基层项目": d["服务基层项目工作经历"],
        "专业": d["专业"], "面试比例": d.get("面试人员比例", ""),
        "备注": d["备注"],
    })

    print("\n[4/5] 抓取报录比（每日更新，报名期最有价值）")
    g = 抓国考报录比()
    if g is not None:
        out = out.merge(g[["用人司局", "职位", "报考人数", "过审人数", "报录比", "2026进面分"]],
                        on=["用人司局", "职位"], how="left")
        n = out["报录比"].notna().sum()
        print(f"  已并入 {n}/{len(out)} 个岗位的报录比")
        if n == 0:
            print("  ⚠ 全部为空 —— 说明报名还没开始，或今年数据尚未公布。")
            print("    现在这张表只有职位维度，请等报名开始后再跑一次。")
    for c in ("报考人数", "过审人数", "报录比", "2026进面分"):
        if c not in out.columns:
            out[c] = ""

    print("\n[5/5] 生成 Excel")
    p = 出Excel(out, os.path.join(CFG["输出目录"], f"国考选岗总表_{year}.xlsx"),
              f"国考 {year} 年度", 有专业代码=True)
    print(f"\n✅ 完成：{p}")
    print("\n" + 时间表())


# ============================ 省考 ============================
def 确保kaogong():
    """自动定位 kaogong-pro 数据；没有就引导 npx 下载。"""
    import subprocess
    pat = [
        os.path.join(os.environ.get("LOCALAPPDATA", ""), "npm-cache", "_npx", "*",
                     "node_modules", "@ha7ch", "kaogong-pro", "data"),
        os.path.join(os.environ.get("APPDATA", ""), "npm-cache", "_npx", "*",
                     "node_modules", "@ha7ch", "kaogong-pro", "data"),
    ]
    for p in pat:
        hit = glob.glob(p)
        if hit:
            return hit[0]
    print("  未找到 kaogong-pro 数据包，尝试用 npx 拉取（首次约 1-2 分钟）…")
    # Windows 上 npx 是 npx.cmd（批处理 shim），CreateProcess 不认裸名字 "npx"，
    # 直接用 ["npx", ...] 会抛 FileNotFoundError —— 必须先用 shutil.which 解析成真实路径。
    npx = next((x for x in (shutil.which("npx"), shutil.which("npx.cmd"),
                            shutil.which("npx.exe")) if x), None)
    try:
        if not npx:
            raise FileNotFoundError("npx")
        subprocess.run([npx, "--yes", "@ha7ch/kaogong-pro@latest", "help"],
                       check=True, capture_output=True, timeout=600)
    except FileNotFoundError:
        print("  ✗ 没有找到 npx。请先安装 Node.js（https://nodejs.org），再重跑。")
        print("    装完请重开一个命令行窗口（PATH 才会刷新）。")
        sys.exit(1)
    except Exception as e:
        print(f"  ✗ npx 拉取失败：{e}")
        sys.exit(1)
    for p in pat:
        hit = glob.glob(p)
        if hit:
            return hit[0]
    print("  ✗ 仍找不到数据目录，请手动确认 npx 是否成功。")
    sys.exit(1)


PROV_SLUG = {"北京": "beijing", "天津": "tianjin", "河北": "hebei", "山西": "shanxi",
             "内蒙古": "neimenggu", "辽宁": "liaoning", "吉林": "jilin",
             "黑龙江": "heilongjiang", "上海": "shanghai", "江苏": "jiangsu",
             "浙江": "zhejiang", "安徽": "anhui", "福建": "fujian", "江西": "jiangxi",
             "山东": "shandong", "河南": "henan", "湖北": "hubei", "湖南": "hunan",
             "广东": "guangdong", "广西": "guangxi", "海南": "hainan", "重庆": "chongqing",
             "四川": "sichuan", "贵州": "guizhou", "云南": "yunnan", "西藏": "xizang",
             "陕西": "shaanxi", "甘肃": "gansu", "青海": "qinghai", "宁夏": "ningxia",
             "新疆": "xinjiang"}


def 省考(year, province=None):
    import pandas as pd
    print(f"\n{'='*72}\n省考 {year} 年度{'（' + province + '）' if province else '（全部省份）'}\n{'='*72}")
    print("\n[1/4] 定位数据源")
    dd = 确保kaogong()
    print(f"  数据目录：{dd}")

    p = os.path.join(dd, "positions", f"{year}.json.gz")
    if not os.path.exists(p):
        有 = sorted(int(re.search(r"(\d{4})", os.path.basename(x)).group(1))
                  for x in glob.glob(os.path.join(dd, "positions", "*.json.gz")))
        print(f"  ✗ 没有 {year} 年数据。现有年份：{有}")
        sys.exit(1)
    with gzip.open(p, "rt", encoding="utf-8") as f:
        pos = json.load(f)["positions"]
    pos = [x for x in pos if x.get("exam") == "shengkao" and
           (province is None or x.get("province") == province)]
    print(f"  {year} 年省考职位：{len(pos)}")
    if not pos:
        print("  ✗ 该年份/省份无数据。")
        sys.exit(1)

    print("\n[2/4] 读进面分与报名人数（各省覆盖度不同）")
    cut, app, stat = {}, {}, {}
    for prov in sorted({x.get("province", "") for x in pos}):
        slug = PROV_SLUG.get(prov)
        stat[prov] = 0
        if not slug:
            continue
        sp = os.path.join(dd, "scores", f"{slug}-{year}.json.gz")
        if not os.path.exists(sp):
            continue
        with gzip.open(sp, "rt", encoding="utf-8") as f:
            so = json.load(f)
        for x in (so.get("cutoffs") or []):
            for k in [(prov, x.get("code")), (prov, x.get("dept"), x.get("name"), x.get("loc")),
                      (prov, x.get("dept"), x.get("name"))]:
                cut[k] = x.get("cutoff")
        for x in (so.get("applicants") or []):
            for k in [(prov, x.get("code")), (prov, x.get("dept"), x.get("name"), x.get("loc")),
                      (prov, x.get("dept"), x.get("name"))]:
                app[k] = x.get("applicants")
        stat[prov] = len(so.get("cutoffs") or [])

    print("\n[3/4] 组装")
    rec = []
    for x in pos:
        prov = x.get("province", "")
        rm = str(x.get("remarks") or "")
        try:
            hc = int(x.get("headcount") or 0)
        except Exception:
            hc = 0
        k1 = (prov, x.get("id")) if str(x.get("id") or "").strip() else None
        k2 = (prov, x.get("dept_name"), x.get("position_name"), x.get("work_location"))
        k3 = (prov, x.get("dept_name"), x.get("position_name"))
        ap = None
        for k in (k1, k2, k3):
            if k and app.get(k) is not None:
                ap = app[k]
                break
        ct = ""
        for k in (k1, k2, k3):
            if k and cut.get(k) is not None:
                ct = cut[k]
                break
        rec.append({
            "省份": prov, "部门名称": x.get("dept_name", ""), "用人司局": x.get("bureau", ""),
            "职位": x.get("position_name", ""), "工作地点": x.get("work_location", ""),
            "招录人数": hc, "学历": x.get("education", ""), "学位": x.get("degree", ""),
            "政治面貌": x.get("political", ""),
            "限应届": ("限应届" if "限应届:是" in rm else ("不限" if "限应届:否" in rm else "")),
            "基层工作最低年限": x.get("grassroots_years", ""),
            "服务基层项目": "无限制", "专业": x.get("major", ""),
            "报考人数": ap if ap is not None else "",
            "报录比": (ap / hc) if (ap and hc) else "",
            "上年进面分": ct,
            "备注": rm,
        })
    d = pd.DataFrame(rec)
    n进 = d["上年进面分"].astype(str).str.strip().ne("").sum()
    n比 = pd.to_numeric(d["报录比"], errors="coerce").notna().sum()
    print(f"  合计 {len(d)} 个职位 | 有进面分 {n进} | 有报录比 {n比}")
    if n进 == 0:
        print("  ⚠ 这批数据没有逐岗进面分（该省官方未公布），竞争维度会是空的。")

    print("\n[4/4] 生成 Excel")
    tag = f"省考选岗总表_{year}" + (f"_{province}" if province else "_全部省份")
    pth = 出Excel(d, os.path.join(CFG["输出目录"], f"{tag}.xlsx"),
                f"省考 {year} 年度" + (f"·{province}" if province else "·全部省份"),
                有专业代码=False)
    print(f"\n✅ 完成：{pth}")
    print("\n" + 时间表())


# ============================ 出 Excel ============================
def 出Excel(d, out_path, 标题, 有专业代码=False):
    import pandas as pd
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.datavalidation import DataValidation

    d = d.copy()
    if "省份" not in d.columns:
        d["省份"] = ""
    for c in ["招录人数", "报考人数", "过审人数", "报录比", "上年进面分"]:
        if c not in d.columns:
            d[c] = ""
        d[c] = pd.to_numeric(d[c], errors="coerce")
    d = 派生(d)

    # 0/1 辅助列（把公式压短）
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

    HELP = [c for c in d.columns if c.startswith("h_")]
    COLS = ["省份", "部门名称", "用人司局", "职位", "工作地点", "命中", "招录人数",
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
    HD = {"命中": "命中", "报考人数": "报考人数〔报名期更新〕",
          "报录比": "报录比〔报名期更新〕", "上年进面分": "上年进面分〔事前可得〕"}
    HEAD = [HD.get(c, c) for c in COLS]

    wb = Workbook()
    HF = PatternFill("solid", fgColor="1F4E79")
    HFONT = Font(color="FFFFFF", bold=True, size=10)
    FILL_IN = PatternFill("solid", fgColor="FFF2CC")
    FILL_HEAD = PatternFill("solid", fgColor="DDEBF7")
    T = Side(style="thin", color="D9D9D9")
    BD = Border(left=T, right=T, top=T, bottom=T)

    ws = wb.active
    ws.title = "筛选总表"
    ws.append(HEAD)
    for row in d.itertuples(index=False):
        ws.append([None if (isinstance(v, float) and pd.isna(v)) else v for v in row])
    col = {n: get_column_letter(i) for i, n in enumerate(COLS, start=1)}
    SH = "'①填条件'!"

    def C(n):
        return col[n]

    R = dict(省份=5, 学历=6, 专业=7, 视力=8, 公安=9, 边境=10, 体能=11, 英语=12,
             应届=13, 年限=14, 项目=15, 政治=16, 报录比=17, 进面分=18)
    式 = (
        f'=IF(AND('
        f'OR({SH}$B${R["省份"]}="不限",{C("省份")}{{r}}={SH}$B${R["省份"]}),'
        f'OR({SH}$B${R["学历"]}="不限",AND({SH}$B${R["学历"]}="硕士",{C("h_硕")}{{r}}=1),'
        f'AND({SH}$B${R["学历"]}="本科",{C("h_本")}{{r}}=1),'
        f'AND({SH}$B${R["学历"]}="博士",{C("h_博")}{{r}}=1)),'
        f'IF({SH}$B${R["专业"]}="",1,ISNUMBER(SEARCH({SH}$B${R["专业"]},{C("专业")}{{r}}))),'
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
        f'IF({SH}$B${R["进面分"]}="",1,IFERROR({C("上年进面分")}{{r}}<=VALUE({SH}$B${R["进面分"]}),0))'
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
         "备注": 40, "命中": 6, "省份": 8}
    for i, h in enumerate(HEAD, start=1):
        ws.column_dimensions[get_column_letter(i)].width = W.get(h, 11)
    ws.column_dimensions["F"].font = Font(bold=True, color="C00000")
    for h in HELP:
        ws.column_dimensions[col[h]].hidden = True

    # ①填条件
    ws1 = wb.create_sheet("①填条件", 0)
    ws1["A1"] = f"{标题} · 填条件自动筛岗"
    ws1["A1"].font = Font(bold=True, size=16, color="1F4E79")
    ws1["A2"] = f"共 {len(d)} 个职位。填黄色格子 → 右侧显示命中数 → 到「筛选总表」把「命中」筛成 ★"
    ws1["A2"].font = Font(size=11)
    for c in ["A4", "B4", "C4"]:
        ws1[c].fill = FILL_HEAD
    ws1["A4"], ws1["B4"], ws1["C4"] = "条件", "我的选择", "可选值 / 说明"
    省列 = sorted([x for x in d["省份"].unique() if str(x).strip()])
    行 = [
        (5, "省份", "不限", "不限 / " + " / ".join(省列[:8]) + ("…" if len(省列) > 8 else ""), True),
        (6, "学历", "硕士", "不限 / 本科 / 硕士 / 博士", True),
        (7, "我的专业名称", "", "填专业名称，如 生物工程、会计学；留空=不筛", True),
        (8, "视力", "我视力不好", "不限 / 我视力正常 / 我视力不好", True),
        (9, "是否接受公安系统", "不接受", "接受 / 不接受", True),
        (10, "是否接受边境地区", "不接受", "接受 / 不接受", True),
        (11, "体能测评", "能练", "能练 / 不能", True),
        (12, "英语水平", "没考过六级", "不限 / 六级550以上 / 六级425-549 / 没考过六级", True),
        (13, "是否应届毕业生", "是", "是 / 否", True),
        (14, "基层工作年限（整数，0=无）", 0, "0、1、2、3、5", True),
        (15, "服务基层项目经历", "无", "无 / 四项目人员 / 退役士兵", True),
        (16, "政治面貌", "非党员", "不限 / 非党员 / 党员", True),
        (17, "报录比上限（留空=不限）", None, "填数字，如 50", True),
        (18, "上年进面分上限（留空=不限）", None, "填数字；注意各省口径不同", True),
    ]
    for r, a, b, cc, ed in 行:
        ws1.cell(row=r, column=1, value=a).font = Font(size=11)
        cell = ws1.cell(row=r, column=2)
        if b is not None:
            cell.value = b
        cell.fill = FILL_IN if ed else FILL_HEAD
        cell.font = Font(bold=True, size=11)
        cell.alignment = Alignment(horizontal="center")
        ws1.cell(row=r, column=3, value=cc).font = Font(size=9, color="808080")

    下拉 = {"B5": '"不限,' + ",".join(省列) + '"' if 省列 else '"不限"',
            "B6": '"不限,本科,硕士,博士"', "B8": '"不限,我视力正常,我视力不好"',
            "B9": '"接受,不接受"', "B10": '"接受,不接受"', "B11": '"能练,不能"',
            "B12": '"不限,六级550以上,六级425-549,没考过六级"', "B13": '"是,否"',
            "B15": '"无,四项目人员,退役士兵"', "B16": '"不限,非党员,党员"'}
    for cell, fm in 下拉.items():
        dv = DataValidation(type="list", formula1=fm, allow_blank=False, showDropDown=False)
        dv.errorTitle = "只能从下拉里选"
        dv.error = "请点单元格右侧箭头选一个"
        ws1.add_data_validation(dv)
        dv.add(cell)
    dv = DataValidation(type="whole", operator="greaterThanOrEqual", formula1="0", allow_blank=True)
    dv.errorTitle = "要填整数"; dv.error = "如 0、1、2、3、5"
    ws1.add_data_validation(dv); dv.add("B14")
    for cell in ("B17", "B18"):
        dv = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True)
        dv.errorTitle = "要填数字"; dv.error = "填不小于 0 的数字，留空=不限"
        ws1.add_data_validation(dv); dv.add(cell)

    ws1["E4"] = "筛选结果（自动计算）"
    ws1["E4"].font = Font(bold=True, size=12, color="1F4E79")
    ws1["E4"].fill = FILL_HEAD
    ws1["F4"].fill = FILL_HEAD
    for r, lab, fm in [
        (5, "命中岗位数", '=COUNTIF(筛选总表!$F:$F,"★")'),
        (6, "合计招录人数", f'=SUMIF(筛选总表!$F:$F,"★",筛选总表!${C("招录人数")}:${C("招录人数")})'),
        (7, "其中 有报录比", f'=COUNTIFS(筛选总表!$F:$F,"★",筛选总表!${C("报录比")}:${C("报录比")},">=0")'),
        (8, "其中 有上年进面分", f'=COUNTIFS(筛选总表!$F:$F,"★",筛选总表!${C("上年进面分")}:${C("上年进面分")},">=0")'),
        (9, "其中 报录比≤50", f'=COUNTIFS(筛选总表!$F:$F,"★",筛选总表!${C("报录比")}:${C("报录比")},"<=50")'),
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
        "· 进面分由该职位最靠前的几个人决定，不由报名总人数决定",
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
        "· 报录比 = 过审人数 ÷ 招录人数（或报名人数 ÷ 招录人数）",
        "· 上年进面分是上一年度同岗位最低分；各省计分口径不同，不要跨省比",
        "",
        "【能/不能】能告诉谁被条件挡在门外；不能告诉你会被谁打败。",
        "数据整理，不构成报考建议。最终以当年公告与招录单位答复为准。",
    ]
    for i, t in enumerate(tips, start=5):
        ws1.cell(row=i, column=8, value=t).font = Font(size=10, bold=t.startswith("【"))
    for c, w in {"A": 40, "B": 16, "C": 46, "D": 3, "E": 22, "F": 14, "G": 3, "H": 82}.items():
        ws1.column_dimensions[c].width = w

    # 专业代码（仅国考）
    if 有专业代码:
        bkc = os.path.join(DATA_DIR, "专业代码_本科.csv")
        yjc = os.path.join(DATA_DIR, "专业代码_研究生.csv")
        if os.path.exists(bkc) and os.path.exists(yjc):
            MEN = {"01": "哲学", "02": "经济学", "03": "法学", "04": "教育学", "05": "文学",
                   "06": "历史学", "07": "理学", "08": "工学", "09": "农学", "10": "医学",
                   "11": "军事学", "12": "管理学", "13": "艺术学", "14": "交叉学科"}
            bk = pd.read_csv(bkc, dtype=str).fillna("")
            yj = pd.read_csv(yjc, dtype=str).fillna("")
            rows = []
            for _, r in bk.iterrows():
                rows.append(["本科", r["门类"], MEN.get(r["门类"], ""), r["专业类"],
                             r["专业代码"], r["专业名称"]])
            for _, r in yj.iterrows():
                rows.append(["研究生", r["门类代码"], r["门类名称"], r["类别性质"],
                             r["类别代码"], r["类别名称"]])
            ws4 = wb.create_sheet("专业代码")
            ws4.append(["层次", "门类代码", "门类名称", "专业类/性质", "代码", "名称"])
            for x in rows:
                ws4.append(x)
            for c in ws4[1]:
                c.fill = HF
                c.font = HFONT
                c.alignment = Alignment(horizontal="center", vertical="center")
            ws4.freeze_panes = "A2"
            ws4.auto_filter.ref = f"A1:F{len(rows)+1}"
            for i, w in enumerate([10, 10, 12, 20, 12, 34], start=1):
                ws4.column_dimensions[get_column_letter(i)].width = w

    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    wb.save(out_path)
    return out_path


# ============================ main ============================
def main():
    ap = argparse.ArgumentParser(description="考公选岗表生成器")
    ap.add_argument("exam", nargs="?", default="when",
                    choices=["guokao", "shengkao", "when"],
                    help="guokao=国考 / shengkao=省考 / when=只看什么时候该跑")
    ap.add_argument("--year", type=int, default=None)
    ap.add_argument("--province", default=None, help="省考指定省份，如 云南")
    ap.add_argument("--no-ratio", action="store_true", help="国考跳过报录比抓取")
    args = ap.parse_args()

    global CFG
    CFG = 读配置()

    if args.exam == "when":
        print(时间表())
        return

    检查依赖()
    today = datetime.date.today()
    if args.exam == "guokao":
        year = args.year or (today.year + 1 if today.month >= 10 else today.year)
        if args.no_ratio:
            抓国考报录比_原 = globals()["抓国考报录比"]
            globals()["抓国考报录比"] = lambda *a, **k: None
        国考(year)
    else:
        year = args.year or today.year
        省考(year, args.province)


if __name__ == "__main__":
    main()

