# -*- coding: utf-8 -*-
"""广告调整效果复盘引擎（ad-adjustment-review）

以飞书台账「广告」子表里记录的「人对广告活动做的调整」为锚点，
用本地导出的广告日数据验证这次调整到底有没有用，并给出下一步动作。

用法见 SKILL.md / python review.py --help
"""
import argparse
import collections
import csv
import datetime
import glob
import io
import json
import os
import re
import sys
import warnings

warnings.filterwarnings("ignore")

HERE = os.path.dirname(os.path.abspath(__file__))
CFG = json.load(open(os.path.join(HERE, "config.json"), encoding="utf-8"))

MONTHS = ["", "一月", "二月", "三月", "四月", "五月", "六月",
          "七月", "八月", "九月", "十月", "十一月", "十二月"]

# ---------------------------------------------------------------- 基础工具


def num(v):
    if v is None:
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("$", "").replace("＄", "")
    if s in ("", "-", "--", "#DIV/0!", "#N/A", "有花费无订单", "有花费无销售额", "无", "nan"):
        return 0.0
    if s.endswith("%"):
        try:
            return float(s[:-1]) / 100.0
        except ValueError:
            return 0.0
    try:
        return float(s)
    except ValueError:
        return 0.0


def norm(s):
    s = str(s or "").replace("\u3000", " ").strip().lower()
    s = s.replace("（", "(").replace("）", ")")
    return re.sub(r"\s+", "", s)


def pct(v, digits=0):
    if v is None:
        return "—"
    return ("%." + str(digits) + "f%%") % (v * 100)


# ---------------------------------------------------------------- 数据源


def pick_source_files(src_dir, pattern, months=None):
    files = sorted(glob.glob(os.path.join(src_dir, pattern)))
    files = [f for f in files if not os.path.basename(f).startswith("~$")]
    if not months:
        return files
    keep = []
    for f in files:
        nums = re.findall(r"(\d{2})(\d{2})", os.path.basename(f))
        ms = set()
        for _, m in nums:
            if 1 <= int(m) <= 12:
                ms.add(int(m))
        if months & ms:
            keep.append(f)
    return keep


def parse_months(text):
    out = set()
    for part in str(text).split(","):
        part = part.strip()
        if not part:
            continue
        if "-" in part:
            a, b = part.split("-", 1)
            out.update(range(int(a), int(b) + 1))
        else:
            out.add(int(part))
    return out


def build_daily(src_dir, pattern, months=None, verbose=True):
    """活动 × 日期 的日指标汇总"""
    import openpyxl

    files = pick_source_files(src_dir, pattern, months)
    if not files:
        raise SystemExit("没有找到广告源文件: %s\\%s" % (src_dir, pattern))
    agg = collections.defaultdict(lambda: collections.defaultdict(lambda: {
        "imp": 0.0, "clk": 0.0, "spend": 0.0, "orders": 0.0, "sales": 0.0, "dorders": 0.0}))
    for p in files:
        wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
        ws = wb.worksheets[0]
        hdr = None
        for i, row in enumerate(ws.iter_rows(values_only=True)):
            if i == 0:
                hdr = {str(h).strip(): j for j, h in enumerate(row) if h}
                continue
            if "广告活动" not in hdr or "日期" not in hdr:
                raise SystemExit("源文件缺少「广告活动」或「日期」列: %s" % p)
            camp = row[hdr["广告活动"]]
            if not camp:
                continue
            d = str(row[hdr["日期"]])[:10]
            rec = agg[str(camp).strip()][d]
            rec["imp"] += num(row[hdr["曝光量"]])
            rec["clk"] += num(row[hdr["点击"]])
            rec["spend"] += num(row[hdr["花费"]])
            rec["orders"] += num(row[hdr["广告订单"]])
            rec["sales"] += num(row[hdr["广告销售额"]])
            if "直接订单" in hdr:
                rec["dorders"] += num(row[hdr["直接订单"]])
        wb.close()
        if verbose:
            print("  读入 %s" % os.path.basename(p))
    daily = {c: dict(days) for c, days in agg.items()}
    dates = sorted({d for days in daily.values() for d in days})
    if verbose:
        print("  活动 %d 个，日期 %s → %s（%d 天）" % (len(daily), dates[0], dates[-1], len(dates)))
    return daily, files, dates


# ---------------------------------------------------------------- 台账解析

DATE_RE = re.compile(r"(?:(?:26|2026)\s*/\s*)?(\d{1,2})\s*[/\uFF0F]\s*(\d{1,2})\s*[\uFF1A:]")
BARE_RE = re.compile(r"(?<![\d/])(0[1-9]|1[0-2])(0[1-9]|[12]\d|3[01])\s*[\uFF1A:]")


def parse_events(text, year=2026):
    out = []
    if not text:
        return out
    for line in str(text).split("\n"):
        line = line.strip()
        if not line:
            continue
        matches = []
        for m in DATE_RE.finditer(line):
            matches.append((m.start(), m.end(), int(m.group(1)), int(m.group(2))))
        for m in BARE_RE.finditer(line):
            if any(s <= m.start() < e for s, e, _, _ in matches):
                continue
            matches.append((m.start(), m.end(), int(m.group(1)), int(m.group(2))))
        matches.sort()
        for i, (s, e, mo, dy) in enumerate(matches):
            nxt = matches[i + 1][0] if i + 1 < len(matches) else len(line)
            desc = line[e:nxt].strip(" :\uFF1A,，;；-—>")
            if not (1 <= mo <= 12 and 1 <= dy <= 31):
                continue
            try:
                dt = datetime.date(year, mo, dy)
            except ValueError:
                continue
            out.append({"date": dt, "desc": desc})
    seen, res = set(), []
    for ev in out:
        k = (ev["date"], ev["desc"])
        if k in seen:
            continue
        seen.add(k)
        res.append(ev)
    res.sort(key=lambda e: e["date"])
    return res


def classify(desc):
    d = desc or ""
    if not d.strip():
        return "其他调整"
    if any(w in d for w in ("关闭", "关了", "关掉", "暂停", "归档")):
        return "关停/暂停"
    if any(w in d for w in ("否定", "否词")):
        return "否定优化"
    if any(w in d for w in ("人群", "AMC")):
        return "换人群/受众"
    if any(w in d for w in ("开启", "开跑", "恢复", "创建")):
        return "开启/新建"
    if any(w in d for w in ("匹配", "词组", "广泛", "精准")) and any(w in d for w in ("改", "换", "关")):
        return "改匹配方式"
    if any(w in d for w in ("定投", "加入", "添加", "加词", "加类目", "加竞品")):
        return "加词/加定投"
    cut = any(w in d for w in ("降低", "降", "砍", "下调", "收缩", "减少", "控制", "省"))
    up = any(w in d for w in ("加大", "拉高", "拉到", "提高", "加预算", "加竞价", "猛加", "扩"))
    if any(w in d for w in ("分时",)):
        return "降预算/控花费" if cut else "加预算/放量"
    if re.search(r"(到|至)\s*\$?\d+(\.\d+)?", d) or re.fullmatch(r"\s*\$?\d+(\.\d+)?\s*", d):
        if cut:
            return "降预算/控花费"
        if up:
            return "加预算/放量"
        return "预算调整(未注明方向)"
    if any(w in d for w in ("预算", "花费", "费比")):
        return "降预算/控花费" if cut else ("加预算/放量" if up else "预算调整(未注明方向)")
    if any(w in d for w in ("竞价", "bid", "BID", "广告位", "TOS", "CPC", "cpc")):
        return "降竞价" if cut else ("提竞价/广告位" if up else "调整竞价")
    if cut:
        return "降出价/控量"
    if up:
        return "加预算/放量"
    return "其他调整"


def load_ledger(csv_path, year=2026):
    """返回 (campaign_rows, group_rows)"""
    raw = open(csv_path, encoding="utf-8-sig").read()
    # 兼容 +csv-get 的 json 包装
    stripped = raw.strip()
    if stripped.startswith("{"):
        try:
            obj = json.loads(stripped)
            if "csv" in obj:
                raw = obj["csv"]
        except ValueError:
            pass
    rows = list(csv.reader(io.StringIO(raw)))
    if not rows:
        raise SystemExit("台账为空: %s" % csv_path)
    L = CFG["ledger"]["col"]
    ci_c, ci_g = L["campaign"], L["ad_group"]
    head = " ".join(rows[0][:12])
    body = rows[1:] if "广告活动" in head else rows
    camps, groups = [], []
    for r in body:
        if len(r) <= ci_c or not r[ci_c].strip():
            continue
        name = r[ci_c].strip()
        is_group = name.lower().startswith(tuple(CFG["ledger"]["group_prefix"])) or \
            (len(r) <= L["ad_type"] or not r[L["ad_type"]].strip()) and (len(r) <= ci_g or not r[ci_g].strip())
        (groups if is_group else camps).append(r)
    return camps, groups


# ---------------------------------------------------------------- 复盘计算


def win(days_map, d0, d1, cap):
    m = {"imp": 0.0, "clk": 0.0, "spend": 0.0, "orders": 0.0, "sales": 0.0, "days": 0}
    d = d0
    while d <= d1:
        k = d.isoformat()
        if k <= cap:
            rec = days_map.get(k)
            if rec:
                for f in ("imp", "clk", "spend", "orders", "sales"):
                    m[f] += rec.get(f, 0.0)
            m["days"] += 1
        d += datetime.timedelta(days=1)
    return m


def per_day(m, f):
    return (m[f] / m["days"]) if m["days"] else 0.0


def acos(m):
    return (m["spend"] / m["sales"]) if m["sales"] else None


def judge(pre, post, act, bench, th, rv):
    """返回 (判定, 依据)"""
    if act == "关停/暂停":
        if post["days"] < 3:
            return "待观察", "调整后仅 %d 天数据" % post["days"]
        if per_day(post, "spend") <= rv["stopped_spend"]:
            return "已停投", "调整后日均花费 $%.1f，停投已落地" % per_day(post, "spend")
        act = "降预算/控花费"

    if post["days"] < rv["min_post_days"]:
        return "待观察", "调整后仅 %d 天数据，样本不足" % post["days"]
    if pre["spend"] < rv["min_spend"] and post["spend"] < rv["min_spend"]:
        return "待观察", "前后花费均不足 $%.0f，样本太小" % rv["min_spend"]

    if per_day(pre, "spend") >= rv["min_spend"] and per_day(post, "spend") <= rv["stopped_spend"]:
        return "已停投", "调整后日均花费 $%.1f→$%.1f，等同于停投" % (
            per_day(pre, "spend"), per_day(post, "spend"))

    ps, os_ = per_day(post, "spend"), per_day(pre, "spend")
    po, oo = per_day(post, "orders"), per_day(pre, "orders")
    pa, oa = acos(post), acos(pre)
    schg = (ps - os_) / os_ if os_ else 0.0
    ochg = (po - oo) / oo if oo else (1.0 if po > 0 else 0.0)
    rel = ochg - bench
    btxt = "，同期大盘订单 %+.0f%%" % (bench * 100)

    PUT = ("加预算/放量", "提竞价/广告位", "开启/新建", "加词/加定投")
    CUT = ("降预算/控花费", "降竞价", "降出价/控量", "改匹配方式", "否定优化", "换人群/受众")

    if act in PUT:
        if po > 0 and rel >= th["put_rel_up"] and (pa is None or oa is None or pa <= oa + th["put_acos_worsen"]):
            return "有效", ("新开活动后日均订单 %.1f%s" % (po, btxt)) if oo == 0 else \
                ("日均订单 %.1f→%.1f(%+.0f%%)%s" % (oo, po, ochg * 100, btxt))
        if schg <= th["put_fail_spend_drop"]:
            return "无效", "本要放量，日均花费反降 %.0f%%（预算没花出去 / 活动受限）" % (-schg * 100)
        if rel <= th["put_fail_rel_down"]:
            return "无效", "日均订单 %.1f→%.1f(%+.0f%%)%s，跑输大盘" % (oo, po, ochg * 100, btxt)
        if abs(schg) < rv.get("flat_spend", 0.10) and abs(ochg) < rv.get("flat_orders", 0.20):
            return "无明显变化", "日均花费 / 订单几乎未动，调整未真正生效"
        return "待观察", "方向未定，需再观察"

    if act in CUT:
        if schg <= th["cut_spend_down"] and rel >= th["cut_rel_tolerance"]:
            extra = "，ACOS %.0f%%→%.0f%%" % (oa * 100, pa * 100) if (oa is not None and pa is not None) else ""
            return "有效", "日均花费 %+.0f%% 且订单未跑输大盘%s" % (schg * 100, extra)
        if rel <= th["cut_fail_rel_down"] and oo >= 1:
            return "无效", "日均订单 %.1f→%.1f(%+.0f%%)%s，跌幅超大盘" % (oo, po, ochg * 100, btxt)
        if oa is not None and pa is not None and pa >= oa + th["cut_acos_worsen"]:
            return "无效", "ACOS 反升到 %.0f%%（原 %.0f%%）" % (pa * 100, oa * 100)
        if abs(schg) < 0.05 and abs(ochg) < rv.get("flat_orders", 0.20):
            return "无明显变化", "控花费没落地，日均花费几乎没降"
        return "待观察", "变化方向不明确"

    if oa is not None and pa is not None and pa <= oa - 0.05 and rel >= th["cut_rel_tolerance"]:
        return "有效", "ACOS %.0f%%→%.0f%%%s" % (oa * 100, pa * 100, btxt)
    if rel <= th["cut_fail_rel_down"]:
        return "无效", "日均订单 %.1f→%.1f(%+.0f%%)%s" % (oo, po, ochg * 100, btxt)
    if oa is not None and pa is not None and pa >= oa + th["cut_acos_worsen"]:
        return "无效", "ACOS 反升到 %.0f%%（原 %.0f%%）" % (pa * 100, oa * 100)
    if abs(schg) < rv.get("flat_spend", 0.10) and abs(ochg) < rv.get("flat_orders", 0.20):
        return "无明显变化", "花费 / 订单几乎未动"
    return "待观察", "变化方向不明确"


def suggest(act, verdict, pre, post, tgt, th):
    ps, os_ = per_day(post, "spend"), per_day(pre, "spend")
    po = per_day(post, "orders")
    pa, oa = acos(post), acos(pre)
    a = pa if pa is not None else oa
    t = tgt or CFG["review"]["default_target_acos"]
    tips = []

    if verdict == "已停投":
        return "停投已落地；确认原流量是否被同组其他活动接管，若自然排名掉再按原预算 60% 小步重启"

    if verdict == "有效":
        if a is not None and a <= t:
            tips.append("ACOS %.0f%% 在目标内，预算 +20%% 放量，3 天后看 CPC 是否被抬高" % (a * 100))
        else:
            tips.append("维持预算，把出单词单独拉精准匹配提 bid，ACOS 压到 %.0f%% 内再放量" % (t * 100))
        if po >= 1:
            tips.append("出单搜索词沉淀到手动精准，同款扩 ASIN 定投")
    elif verdict == "无效":
        tips.append("回退本次调整（预算 / 竞价回到调整前的 80%），先止血")
        if post["spend"] > 0 and post["orders"] == 0:
            tips.append("关停零订单高花费投放项，否定近 7 天花费 Top 的零单词 / ASIN")
        else:
            tips.append("否定高花费零单词，bid 下调 15%~20%，5 天后再评")
    elif verdict == "无明显变化":
        tips.append("调整没落到账户：核对预算 / 竞价是否真的改成功，必要时提 bid 10%~20% 让预算跑满")
    else:
        tips.append("先不动设置，补足 7 天数据再判断，期间只做否定词清理")

    if post["imp"] >= th["ctr_min_imp_per_day"] * max(post["days"], 1) and \
            post["clk"] / max(post["imp"], 1) < th["ctr_low"]:
        tips.append("CTR 不足 0.2%，主图 / 标题 / 视频封面需换素材")
    if a is not None and a > 0.45 and post["orders"] > 0:
        tips.append("ACOS 偏高，优先压 CPC 而不是砍预算")
    return "；".join(tips[:3])


def priority(verdict, post, th):
    if verdict == "无效":
        return "P0 立即处理" if per_day(post, "spend") >= th["p0_spend"] else "P1 本周跟进"
    if verdict == "无明显变化":
        return "P1 本周跟进"
    if verdict == "有效":
        return "P2 可放量"
    if verdict == "待观察":
        return "P3 观察"
    return "—"


# ---------------------------------------------------------------- 主流程


def run(ledger_csv, src_dir, pattern, out_dir, end=None, months=None, product=None,
        window=None, target_acos=None, year=2026, verbose=True):
    rv = dict(CFG["review"])
    th = CFG["thresholds"]
    if window:
        rv["window_days"] = window
    if target_acos:
        rv["default_target_acos"] = target_acos / 100.0
    W = rv["window_days"]

    print("[1/4] 读取本地广告源")
    daily, files, dates = build_daily(src_dir, pattern, months, verbose)
    cap = end or dates[-1]
    cap = min(cap, dates[-1])
    print("      数据截止 %s" % cap)

    lmap = {norm(k): k for k in daily}

    print("[2/4] 解析飞书台账")
    camps, groups = load_ledger(ledger_csv, year)
    print("      广告活动 %d 条，剔除产品线汇总行 %d 条" % (len(camps), len(groups)))

    print("[3/4] 前后窗口对比 + 判定")
    acct = collections.defaultdict(lambda: {"spend": 0.0, "orders": 0.0, "sales": 0.0})
    for days in daily.values():
        for d, v in days.items():
            acct[d]["spend"] += v["spend"]
            acct[d]["orders"] += v["orders"]
            acct[d]["sales"] += v["sales"]

    bcache = {}

    def bench(d0):
        if d0 in bcache:
            return bcache[d0]
        pre = win(acct, d0 - datetime.timedelta(days=W), d0 - datetime.timedelta(days=1), cap)
        post = win(acct, d0 + datetime.timedelta(days=1), d0 + datetime.timedelta(days=W), cap)
        po, oo = per_day(post, "orders"), per_day(pre, "orders")
        b = (po - oo) / oo if oo else 0.0
        bcache[d0] = b
        return b

    L = CFG["ledger"]["col"]
    rows, unmatched = [], []
    for r in camps:
        name = r[L["campaign"]].strip()
        if product and not name.lower().startswith(product.lower()):
            continue
        events = []
        for ci in range(L["note_start"], L["note_end"] + 1):
            if ci < len(r):
                events += parse_events(r[ci], year)

        tgt = None
        raw_t = r[L["target_acos"]].strip() if len(r) > L["target_acos"] else ""
        try:
            v = float(raw_t)
            if 0 < v <= 60:
                tgt = v / 100.0
        except ValueError:
            pass

        lname = lmap.get(norm(name))
        if not lname:
            unmatched.append(name)
        days_map = daily.get(lname, {}) if lname else {}

        target = None
        for ev in reversed(events):
            if ev["date"].isoformat() <= cap:
                target = ev
                break

        def cell(idx):
            return r[idx].strip() if len(r) > idx else ""

        rec = {
            "产品名": cell(L["product"]) or "—",
            "广告活动": name,
            "广告类型": cell(L["ad_type"]),
            "投放": (cell(L["targeting"]) + "/" + cell(L["manual"])).strip("/"),
            "状态": cell(L["status"]),
            "本地数据": "有" if days_map else "无",
        }
        if target:
            d = target["date"]
            act = classify(target["desc"])
            pre = win(days_map, d - datetime.timedelta(days=W), d - datetime.timedelta(days=1), cap)
            post = win(days_map, d + datetime.timedelta(days=1), d + datetime.timedelta(days=W), cap)
            b = bench(d)
            verdict, why = judge(pre, post, act, b, th, rv)
            if not days_map:
                verdict, why = "无本地数据", "本地未导出该活动（SB 视频 / SD）数据，无法量化"
            rec.update({
                "最近调整": d.strftime("%m/%d"),
                "调整动作": target["desc"][:160],
                "动作归类": act,
                "前日均花费": round(per_day(pre, "spend"), 2),
                "后日均花费": round(per_day(post, "spend"), 2),
                "前日均订单": round(per_day(pre, "orders"), 2),
                "后日均订单": round(per_day(post, "orders"), 2),
                "前ACOS": round(acos(pre), 4) if acos(pre) is not None else None,
                "后ACOS": round(acos(post), 4) if acos(post) is not None else None,
                "前日均曝光": int(per_day(pre, "imp")),
                "后日均曝光": int(per_day(post, "imp")),
                "前CPC": round(pre["spend"] / pre["clk"], 2) if pre["clk"] else None,
                "后CPC": round(post["spend"] / post["clk"], 2) if post["clk"] else None,
                "评估天数": post["days"],
                "大盘订单变化": round(b, 4),
                "花费变化": round((per_day(post, "spend") - per_day(pre, "spend")) / per_day(pre, "spend"), 4)
                if per_day(pre, "spend") else None,
                "订单变化": round((per_day(post, "orders") - per_day(pre, "orders")) / per_day(pre, "orders"), 4)
                if per_day(pre, "orders") else None,
                "效果判定": verdict,
                "判定依据": why,
                "处理优先级": priority(verdict, post, th) if days_map else "—",
                "后续优化方向": suggest(act, verdict, pre, post, tgt, th) if days_map
                else "本地未导出该活动数据，先看广告后台近 7 天 ACOS / 订单；SB 视频重点看品牌新客订单与可见次数，不按 SP 口径判",
            })
        else:
            rec.update({
                "最近调整": "", "调整动作": "", "动作归类": "",
                "前日均花费": None, "后日均花费": None, "前日均订单": None, "后日均订单": None,
                "前ACOS": None, "后ACOS": None, "前日均曝光": None, "后日均曝光": None,
                "前CPC": None, "后CPC": None, "评估天数": 0, "大盘订单变化": None,
                "花费变化": None, "订单变化": None,
                "效果判定": "无调整记录", "判定依据": "台账无带日期的调整记录",
                "处理优先级": "P3 观察",
                "后续优化方向": "先补台账（日期 + 动作），否则无法复盘",
            })
        rows.append(rec)

    srank = {"开启": 0, "暂停": 1, "已归档": 2}
    rows.sort(key=lambda x: (srank.get(x["状态"], 3),
                             -int(x["最近调整"].replace("/", "")) if x["最近调整"] else 0))

    meta = {
        "generated_at": datetime.datetime.now().strftime("%Y-%m-%d %H:%M"),
        "data_end": cap,
        "window_days": W,
        "min_post_days": rv["min_post_days"],
        "source_files": [os.path.basename(f) for f in files],
        "ledger": os.path.basename(ledger_csv),
        "rows": len(rows),
        "group_rows_skipped": len(groups),
        "matched": sum(1 for o in rows if o["本地数据"] == "有"),
        "unmatched": len(unmatched),
        "verdict": dict(collections.Counter(o["效果判定"] for o in rows)),
        "priority": dict(collections.Counter(o["处理优先级"] for o in rows)),
        "status": dict(collections.Counter(o["状态"] for o in rows)),
    }

    print("[4/4] 输出")
    os.makedirs(out_dir, exist_ok=True)
    stamp = cap.replace("-", "")
    jpath = os.path.join(out_dir, "review_%s.json" % stamp)
    json.dump({"meta": meta, "rows": rows}, open(jpath, "w", encoding="utf-8"),
              ensure_ascii=False, indent=1)
    print("      %s" % jpath)
    xpath = write_xlsx(rows, meta, out_dir, stamp)
    print("      %s" % xpath)
    return {"meta": meta, "rows": rows, "json": jpath, "xlsx": xpath}


# ---------------------------------------------------------------- 本地 Excel


def write_xlsx(rows, meta, out_dir, stamp):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    NAVY, LIGHT, GREY = "036356", "E6F6F3", "F2F3F5"
    thin = Border(*[Side(style="thin", color="E4E6EB")] * 4)
    wb = Workbook()

    DET = [("产品名", 14, None), ("广告活动", 46, None), ("类型", 14, None), ("投放", 16, None),
           ("状态", 8, None), ("最近调整", 10, None), ("调整动作", 50, None), ("动作归类", 14, None),
           ("前日均花费", 11, "#,##0.00"), ("后日均花费", 11, "#,##0.00"),
           ("前日均订单", 10, "0.0"), ("后日均订单", 10, "0.0"),
           ("前ACOS", 9, "0.0%"), ("后ACOS", 9, "0.0%"),
           ("前CPC", 9, "#,##0.00"), ("后CPC", 9, "#,##0.00"),
           ("花费变化", 10, "+0.0%;-0.0%;0.0%"), ("订单变化", 10, "+0.0%;-0.0%;0.0%"),
           ("大盘订单变化", 12, "+0.0%;-0.0%;0.0%"), ("效果判定", 11, None),
           ("判定依据", 40, None), ("处理优先级", 12, None), ("后续优化方向", 60, None)]

    ws = wb.active
    ws.title = "明细"
    for j, (h, w, fmt) in enumerate(DET, 1):
        c = ws.cell(row=1, column=j, value=h)
        c.font = Font(bold=True, size=10)
        c.fill = PatternFill("solid", fgColor=GREY)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[get_column_letter(j)].width = w
    for i, r in enumerate(rows, 2):
        for j, (h, w, fmt) in enumerate(DET, 1):
            v = r.get(h)
            if h in ("前日均曝光", "后日均曝光", "评估天数"):
                continue
            c = ws.cell(row=i, column=j, value=v)
            c.font = Font(size=9)
            c.border = thin
            c.alignment = Alignment(vertical="center",
                                    wrap_text=h in ("广告活动", "调整动作", "判定依据", "后续优化方向"),
                                    horizontal="center" if h in ("状态", "最近调整", "效果判定", "处理优先级", "动作归类") else "left")
            if fmt and isinstance(v, (int, float)):
                c.number_format = fmt
    ws.freeze_panes = "C2"
    ws.row_dimensions[1].height = 32

    # ---- 总览 ----
    ov = wb.create_sheet("总览", 0)
    for col, w in zip("ABCDEF", (46, 22, 16, 16, 14, 62)):
        ov.column_dimensions[col].width = w

    def put(row, vals, bold=False, fill=None, size=10, wrap=False, merge=None, fmt=None):
        for j, v in enumerate(vals, 1):
            c = ov.cell(row=row, column=j, value=v)
            c.font = Font(bold=bold, size=size)
            c.alignment = Alignment(vertical="center", wrap_text=wrap)
            if fill:
                c.fill = PatternFill("solid", fgColor=fill)
            if fmt and isinstance(v, (int, float)):
                c.number_format = fmt
        if merge:
            ov.merge_cells(merge)

    put(1, ["广告调整效果复盘｜最近一次调整 → 效果 → 下一步（数据截至 %s）" % meta["data_end"]],
        bold=True, fill=NAVY, size=14, merge="A1:F1")
    ov.cell(row=1, column=1).font = Font(bold=True, size=14, color="FFFFFF")
    put(2, ["口径：以台账「广告」每条的最近一次带日期调整为 T0，对比 T0 前 %d 天与后 %d 天的日均值；"
            "订单变化已扣除同期全账户大盘涨跌。共 %d 条活动（剔除 %d 条产品线汇总行）。" %
            (meta["window_days"], meta["window_days"], meta["rows"], meta["group_rows_skipped"])],
        size=9, wrap=True, merge="A2:F2")

    r = 4
    put(r, ["一、判定分布"], bold=True, fill=LIGHT, size=11, merge="A%d:F%d" % (r, r))
    r += 1
    put(r, ["效果判定", "活动数", "占比", "说明"], bold=True, fill=GREY)
    ov.merge_cells("D%d:F%d" % (r, r))
    DESC = {"无效": "跑输同期大盘或 ACOS 显著走高", "有效": "跑赢同期大盘或 ACOS 改善",
            "无明显变化": "花费与订单几乎未动", "待观察": "调整后不足 %d 天" % meta["min_post_days"],
            "已停投": "调整后日均花费≈0", "无本地数据": "SB 视频 / SD 未导出到本地",
            "无调整记录": "台账缺带日期的调整记录"}
    order = ["无效", "有效", "无明显变化", "待观察", "已停投", "无本地数据", "无调整记录"]
    tot = sum(meta["verdict"].values()) or 1
    for k in order:
        n = meta["verdict"].get(k, 0)
        if not n:
            continue
        r += 1
        put(r, [k, n, n / tot, DESC.get(k, "")], size=10)
        ov.cell(row=r, column=3).number_format = "0.0%"
        ov.merge_cells("D%d:F%d" % (r, r))
    r += 1
    put(r, ["合计", tot, 1.0, "开启 %d / 暂停 %d / 已归档 %d" % (
        meta["status"].get("开启", 0), meta["status"].get("暂停", 0), meta["status"].get("已归档", 0))],
        bold=True, fill=LIGHT, size=10)
    ov.cell(row=r, column=3).number_format = "0.0%"
    ov.merge_cells("D%d:F%d" % (r, r))

    def block(title, items, note=""):
        nonlocal_r = [0]
        return title, items

    def section(r0, title, items):
        put(r0, [title], bold=True, fill=LIGHT, size=11, merge="A%d:F%d" % (r0, r0))
        r0 += 1
        put(r0, ["广告活动", "动作归类", "后日均花费($)", "日均订单", "ACOS 前→后", "建议动作"], bold=True, fill=GREY)
        r0 += 1
        for o in items:
            put(r0, [o["广告活动"], o["动作归类"], o["后日均花费"],
                     "%s→%s" % (o["前日均订单"], o["后日均订单"]),
                     "%s→%s" % (pct(o["前ACOS"]), pct(o["后ACOS"])), o["后续优化方向"].replace("；", "\n")],
                size=9, wrap=True)
            ov.cell(row=r0, column=3).number_format = "#,##0.00"
            r0 += 1
        return r0

    invalid = sorted([o for o in rows if o["效果判定"] == "无效"], key=lambda o: -(o["后日均花费"] or 0))
    good = sorted([o for o in rows if o["效果判定"] == "有效"], key=lambda o: -(o["后日均订单"] or 0))
    r += 2
    r = section(r, "二、需立即处理（判定无效，按调整后日均花费降序，前 12 条）", invalid[:12])
    r += 1
    r = section(r, "三、已验证有效、可放量（按调整后日均订单降序，前 8 条）", good[:8])
    r += 1
    put(r, ["四、结论与注意事项"], bold=True, fill=LIGHT, size=11, merge="A%d:F%d" % (r, r))
    run_n = meta["status"].get("开启", 0)
    run_bad = len([o for o in rows if o["状态"] == "开启" and o["效果判定"] == "无效"])
    run_ok = len([o for o in rows if o["状态"] == "开启" and o["效果判定"] == "有效"])
    notes = [
        "1. 在跑活动 %d 条，其中 %d 条最近一次调整被判无效、%d 条有效。" % (run_n, run_bad, run_ok),
        "2. 集中压预算那天的动作覆盖面最大，通常也是无效项最集中的来源：花费降了，单量跌得更多。",
        "3. 「提了竞价还是花不出去」的活动先别再提价，先查预算是否生效、广告位竞价、库存与否定词。",
        "4. 本地源只有 SP（含少量 SD），SB 视频 / SD 需在广告后台单独看品牌新客与可见次数。",
        "5. 数据截止 %s，之后的调整一律待观察，新数据导出后按同一口径重跑即可。" % meta["data_end"],
    ]
    for t in notes:
        r += 1
        put(r, [t], size=9, wrap=True, merge="A%d:F%d" % (r, r))
    ov.freeze_panes = "A3"

    path = os.path.join(out_dir, "广告调整效果复盘_%s.xlsx" % stamp)
    wb.save(path)
    return path


# ---------------------------------------------------------------- 飞书写回 payload


def emit_payloads(rows, meta, out_dir):
    """生成可直接喂给 lark-cli 的 --sheets / --styles / --writes 文件"""
    stamp = meta["data_end"].replace("-", "")
    d = os.path.join(out_dir, "feishu_%s" % stamp)
    os.makedirs(d, exist_ok=True)
    W = CFG["feishu_writeback"]
    DET_COLS = ["产品名", "广告活动", "类型", "投放", "状态", "最近调整", "调整动作", "动作归类",
                "前日均花费", "后日均花费", "前日均订单", "后日均订单", "前ACOS", "后ACOS",
                "前CPC", "后CPC", "花费变化", "订单变化", "大盘订单变化",
                "效果判定", "判定依据", "处理优先级", "后续优化方向"]
    data = [[o.get(c) for c in DET_COLS] for o in rows]
    detail = {"sheets": [{
        "name": W["detail_sheet"], "start_cell": "A1", "mode": "overwrite", "header": True,
        "columns": DET_COLS,
        "dtypes": {c: ("float64" if i in (8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18) else "object")
                   for i, c in enumerate(DET_COLS)},
        "formats": {"前日均花费": "#,##0.00", "后日均花费": "#,##0.00", "前日均订单": "0.0", "后日均订单": "0.0",
                    "前ACOS": "0.0%", "后ACOS": "0.0%", "前CPC": "#,##0.00", "后CPC": "#,##0.00",
                    "花费变化": "+0.0%;-0.0%;0.0%", "订单变化": "+0.0%;-0.0%;0.0%",
                    "大盘订单变化": "+0.0%;-0.0%;0.0%"},
        "data": data,
    }]}
    json.dump(detail, open(os.path.join(d, "payload_detail.json"), "w", encoding="utf-8"), ensure_ascii=False)
    last = len(rows) + 1
    styles_det = {"styles": [{
        "name": W["detail_sheet"],
        "cell_styles": [
            {"range": "A1:W1", "font_weight": "bold", "font_size": 10, "background_color": "#F2F3F5",
             "horizontal_alignment": "center", "vertical_alignment": "middle", "word_wrap": "auto-wrap"},
            {"range": "A2:W%d" % last, "border": {"style": "solid", "color": "#EDEFF2"}, "font_size": 10,
             "vertical_alignment": "middle"},
            {"range": "B2:B%d" % last, "word_wrap": "auto-wrap"},
            {"range": "E2:F%d" % last, "horizontal_alignment": "center"},
            {"range": "G2:G%d" % last, "word_wrap": "auto-wrap", "font_size": 9},
            {"range": "H2:H%d" % last, "horizontal_alignment": "center"},
            {"range": "T2:T%d" % last, "horizontal_alignment": "center", "font_weight": "bold"},
            {"range": "U2:U%d" % last, "word_wrap": "auto-wrap", "font_size": 9, "font_color": "#646A73"},
            {"range": "V2:V%d" % last, "horizontal_alignment": "center"},
            {"range": "W2:W%d" % last, "word_wrap": "auto-wrap", "font_size": 9},
        ],
        "row_sizes": [{"range": "1:1", "size": 32}],
        "col_sizes": [{"range": "A", "size": 130}, {"range": "B", "size": 290}, {"range": "C", "size": 70},
                      {"range": "D", "size": 80}, {"range": "E", "size": 60}, {"range": "F", "size": 62},
                      {"range": "G", "size": 320}, {"range": "H", "size": 100}, {"range": "I:J", "size": 86},
                      {"range": "K:L", "size": 80}, {"range": "M:N", "size": 72}, {"range": "O:P", "size": 72},
                      {"range": "Q:S", "size": 78}, {"range": "T", "size": 86}, {"range": "U", "size": 280},
                      {"range": "V", "size": 92}, {"range": "W", "size": 330}],
        "freeze": {"rows": 1, "cols": 2},
    }]}
    json.dump(styles_det, open(os.path.join(d, "styles_detail.json"), "w", encoding="utf-8"), ensure_ascii=False)
    print("      %s\\payload_detail.json / styles_detail.json" % d)
    emit_overview(rows, meta, d, W["overview_sheet"])
    return d


def emit_overview(rows, meta, d, sheet_name):
    """总览子表的 --writes / --styles payload（块结构：标题 / 判定分布 / P0 / 可放量 / 结论）"""
    total = len(rows)
    cnt = collections.Counter(o["效果判定"] for o in rows)
    DESC = {"无效": "跑输同期大盘或 ACOS 显著走高，需回退 / 纠正",
            "有效": "跑赢同期大盘或 ACOS 改善，可延续、可放量",
            "无明显变化": "花费与订单几乎未动，调整可能没落到账户",
            "待观察": "调整后不足 %d 天，先不动，等数据够了再评" % meta["min_post_days"],
            "已停投": "调整后日均花费≈0，等同停投，需确认是否重启",
            "无本地数据": "SB 视频 / SD 没导到本地源，需后台人工复核",
            "无调整记录": "台账缺带日期的调整记录，先补记录"}
    ORDER = ["无效", "有效", "无明显变化", "待观察", "已停投", "无本地数据", "无调整记录"]
    invalid = sorted([o for o in rows if o["效果判定"] == "无效"], key=lambda o: -(o["后日均花费"] or 0))
    good = sorted([o for o in rows if o["效果判定"] == "有效"], key=lambda o: -(o["后日均订单"] or 0))
    f1 = lambda v: "—" if v is None else "%.1f" % v

    writes, merges = [], []

    def block(r0, rws):
        r1 = r0 + len(rws) - 1
        cells = [[({"value": v} if v is not None else {}) for v in row] for row in rws]
        writes.append({"sheet_name": sheet_name, "range": "A%d:F%d" % (r0, r1), "cells": cells})
        return r1

    def wide(r):
        merges.append({"range": "D%d:F%d" % (r, r)})

    def full(r):
        merges.append({"range": "A%d:F%d" % (r, r)})

    block(1, [["广告调整效果复盘｜最近一次调整 → 效果 → 下一步（数据截至 %s）" % meta["data_end"],
               None, None, None, None, None]])
    full(1)
    block(2, [["口径：以台账「广告」子表每条的最近一次带日期调整为 T0，对比 T0 前 %d 天与后 %d 天的日均值；"
               "订单变化已扣除同期全账户大盘涨跌，避免大促 / 季节波动造成误判。共 %d 条广告活动（已剔除 %d 条产品线汇总行）。" %
               (meta["window_days"], meta["window_days"], total, meta["group_rows_skipped"]),
               None, None, None, None, None]])
    full(2)

    section_rows, header_rows = [], []
    block(4, [["一、判定分布", None, None, None, None, None]])
    section_rows.append(4); full(4)
    block(5, [["效果判定", "活动数", "占比", "说明", None, None]])
    header_rows.append(5); wide(5)
    r = 6
    vr = [[k, cnt[k], round(cnt[k] / total, 4), DESC.get(k, ""), None, None] for k in ORDER if cnt.get(k)]
    block(r, vr)
    for i in range(len(vr)):
        wide(r + i)
    total_row = r + len(vr)
    block(total_row, [["合计", total, 1.0, "开启 %d 条 / 暂停 %d 条 / 已归档 %d 条" % (
        meta["status"].get("开启", 0), meta["status"].get("暂停", 0), meta["status"].get("已归档", 0)),
        None, None]])
    wide(total_row)

    def section(r0, title, items):
        block(r0, [[title, None, None, None, None, None]])
        section_rows.append(r0); full(r0)
        r0 += 1
        block(r0, [["广告活动", "动作归类", "后日均花费($)", "日均订单", "ACOS 前→后", "建议动作"]])
        header_rows.append(r0)
        r0 += 1
        block(r0, [[o["广告活动"], o["动作归类"], round(o["后日均花费"], 2),
                    "%s→%s" % (f1(o["前日均订单"]), f1(o["后日均订单"])),
                    "%s→%s" % (pct(o["前ACOS"]), pct(o["后ACOS"])),
                    o["后续优化方向"].replace("；", "\n")] for o in items])
        return r0, r0 + len(items) - 1

    p0_start, p0_end = section(total_row + 3, "二、需立即处理（判定无效，按调整后日均花费降序，前 12 条）", invalid[:12])
    g_start, g_end = section(p0_end + 2, "三、已验证有效、可放量（按调整后日均订单降序，前 8 条）", good[:8])
    n_start = g_end + 2
    block(n_start, [["四、结论与注意事项", None, None, None, None, None]])
    section_rows.append(n_start); full(n_start)
    run_bad = len([o for o in rows if o["状态"] == "开启" and o["效果判定"] == "无效"])
    run_ok = len([o for o in rows if o["状态"] == "开启" and o["效果判定"] == "有效"])
    notes = [
        "1. 在跑广告活动 %d 条，其中 %d 条最近一次调整被判无效、%d 条有效；优先处理 P0 清单里花费还在跑的那几条。" % (
            meta["status"].get("开启", 0), run_bad, run_ok),
        "2. 集中压预算 / 统一降竞价那天的动作覆盖面最大，通常也是无效项最集中的来源：花费腰斩、单量跌得更多，ACOS 反而抬升。",
        "3. 「提了竞价还是花不出去」的活动不要再继续加价，先查预算是否生效、广告位竞价、库存与否定词。",
        "4. 本地广告源只导出了 SP（含少量 SD），SB 视频 / SD 活动 %d 条无本地数据，需在广告后台单独看品牌新客与可见次数。" %
        cnt.get("无本地数据", 0),
        "5. 数据截止 %s，之后的调整一律待观察；新数据导出后按同一口径重跑即可刷新。" % meta["data_end"],
    ]
    block(n_start + 1, [[t, None, None, None, None, None] for t in notes])
    for i in range(len(notes)):
        full(n_start + 1 + i)

    json.dump({"writes": writes}, open(os.path.join(d, "payload_overview.json"), "w", encoding="utf-8"),
              ensure_ascii=False)

    border = {"style": "solid", "color": "#E4E6EB"}
    styles = [{
        "name": sheet_name,
        "cell_merges": merges,
        "cell_styles": [
            {"range": "A1:F1", "font_weight": "bold", "font_size": 15, "font_color": "#FFFFFF",
             "background_color": "#036356", "horizontal_alignment": "left", "vertical_alignment": "middle"},
            {"range": "A2:F2", "font_size": 10, "font_color": "#646A73", "word_wrap": "auto-wrap",
             "vertical_alignment": "middle", "horizontal_alignment": "left"},
        ] + [{"range": "A%d:F%d" % (x, x), "font_weight": "bold", "font_size": 12, "font_color": "#036356",
              "background_color": "#E6F6F3", "vertical_alignment": "middle"} for x in section_rows]
          + [{"range": "A%d:F%d" % (x, x), "font_weight": "bold", "font_size": 10, "background_color": "#F2F3F5",
              "horizontal_alignment": "center", "vertical_alignment": "middle"} for x in header_rows] + [
            {"range": "A6:F%d" % total_row, "border": border, "font_size": 10, "vertical_alignment": "middle"},
            {"range": "A6:B%d" % total_row, "horizontal_alignment": "center"},
            {"range": "C6:C%d" % total_row, "horizontal_alignment": "right", "number_format": "0.0%"},
            {"range": "D6:F%d" % total_row, "horizontal_alignment": "left", "font_color": "#3F444E"},
            {"range": "A%d:F%d" % (total_row, total_row), "font_weight": "bold",
             "background_color": "#F7F9FC", "border": border},
            {"range": "A%d:F%d" % (p0_start - 1, p0_end), "border": border, "font_size": 10,
             "vertical_alignment": "middle"},
            {"range": "A%d:B%d" % (p0_start, p0_end), "horizontal_alignment": "left"},
            {"range": "C%d:C%d" % (p0_start - 1, p0_end), "horizontal_alignment": "center",
             "number_format": "#,##0.00", "font_weight": "bold", "background_color": "#F2F3F5"},
            {"range": "D%d:E%d" % (p0_start, p0_end), "horizontal_alignment": "center"},
            {"range": "F%d:F%d" % (p0_start, p0_end), "word_wrap": "auto-wrap", "font_size": 9,
             "font_color": "#3F444E"},
            {"range": "A%d:F%d" % (g_start - 1, g_end), "border": border, "font_size": 10,
             "vertical_alignment": "middle"},
            {"range": "A%d:B%d" % (g_start, g_end), "horizontal_alignment": "left"},
            {"range": "C%d:C%d" % (g_start - 1, g_end), "horizontal_alignment": "center",
             "number_format": "#,##0.00", "font_weight": "bold", "background_color": "#F2F3F5"},
            {"range": "D%d:E%d" % (g_start, g_end), "horizontal_alignment": "center"},
            {"range": "F%d:F%d" % (g_start, g_end), "word_wrap": "auto-wrap", "font_size": 9,
             "font_color": "#3F444E"},
            {"range": "A%d:F%d" % (n_start + 1, n_start + len(notes)), "word_wrap": "auto-wrap",
             "font_size": 10, "font_color": "#3F444E", "vertical_alignment": "middle"},
        ],
        "row_sizes": [{"range": "1:1", "size": 34}, {"range": "2:2", "size": 46},
                      {"range": "6:%d" % total_row, "size": 26},
                      {"range": "%d:%d" % (p0_start, p0_end), "size": 58},
                      {"range": "%d:%d" % (g_start, g_end), "size": 58},
                      {"range": "%d:%d" % (n_start + 1, n_start + len(notes)), "size": 32}],
        "col_sizes": [{"range": "A", "size": 300}, {"range": "B", "size": 140}, {"range": "C", "size": 120},
                      {"range": "D", "size": 130}, {"range": "E", "size": 110}, {"range": "F", "size": 400}],
        "freeze": {"rows": 2},
    }]
    json.dump({"styles": styles}, open(os.path.join(d, "styles_overview.json"), "w", encoding="utf-8"),
              ensure_ascii=False)


# ---------------------------------------------------------------- CLI


def main():
    ap = argparse.ArgumentParser(description="广告调整效果复盘：台账调整动作 × 本地广告日数据")
    ap.add_argument("--ledger", required=True, help="台账 CSV（lark-cli +csv-get 导出）")
    ap.add_argument("--base", default=CFG["paths"]["ad_source_dir"], help="广告源目录")
    ap.add_argument("--glob", dest="pattern", default=CFG["paths"]["ad_source_glob"], help="广告源文件名匹配")
    ap.add_argument("--out", default=CFG["paths"]["out_dir"], help="输出目录")
    ap.add_argument("--end", help="数据截止日 YYYY-MM-DD，默认取源最新一天")
    ap.add_argument("--months", help="只加载这些月份的文件，如 11,12 或 1-10")
    ap.add_argument("--product", help="只看某产品前缀，如 KPE")
    ap.add_argument("--window", type=int, help="前后窗口天数，默认 7")
    ap.add_argument("--target-acos", type=float, help="默认目标 ACOS（百分数），台账列有值时以台账为准")
    ap.add_argument("--year", type=int, default=2026, help="台账里裸写 12/14 这类日期的年份")
    ap.add_argument("--feishu-payload", action="store_true", help="额外生成飞书写回用的 payload")
    a = ap.parse_args()

    end = None
    if a.end:
        end = datetime.date(*[int(x) for x in a.end.split("-")]).isoformat()
    months = parse_months(a.months) if a.months else None

    res = run(a.ledger, a.base, a.pattern, a.out, end=end, months=months, product=a.product,
              window=a.window, target_acos=a.target_acos, year=a.year)
    if a.feishu_payload:
        emit_payloads(res["rows"], res["meta"], a.out)

    m = res["meta"]
    print()
    print("活动 %d 条｜匹配本地 %d｜未匹配 %d" % (m["rows"], m["matched"], m["unmatched"]))
    print("判定 %s" % m["verdict"])
    print("优先级 %s" % m["priority"])


if __name__ == "__main__":
    main()

