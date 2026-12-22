# -*- coding: utf-8 -*-
"""
parse_cas2001.py —— 2001 企业会计制度（2001–2006 旧会计准则）独立报表解析器

设计原则：
  · 与 2007+ 新准则解析器（parse_statements / parse_bank）完全解耦，零侵入 2007–2025 主干。
  · 仅复用底层 PDF 读文本、数字/字形清洗与路径匹配基础设施（pdftext / item_paths / parse_text_helper）。
  · 优先框线表解析（多行合并表头向右前向填充，原生识别附注列/合并列/母公司列/期初期末顺序），
    无框线表时回退到 x 坐标标定词行解析。
  · 严格按旧会计准则结构与恒等式校验（绝不靠公式倒推补齐缺失数字）：
      1. 资产总计 = 负债合计 + 少数股东权益(若独立列示) + 股东权益合计
      2. 利润总额 = 营业利润 + 投资收益 + 补贴收入 + 营业外收入 - 营业外支出 (+ 期货损益/以前年度损益调整)
      3. 净利润 = 利润总额 - 所得税 - 少数股东损益 (+ 未确认投资损失)
"""
import os
import re
import sys

import pandas as pd
import pdfplumber


from . import item_paths  # noqa: E402
from . import pdftext  # noqa: E402
from .config_loader import load_config  # noqa: E402
from .parse_text_helper import (  # noqa: E402
    PROV_COLS, _financial_page, clean, detect_report_period,
    fix_glyphs, fmt_raw_val, name_cell, page_unit, split_t_account_pages, tonum,
)

def _clean_cas2001(s):
    """在通用 clean() 前先剥离 2001–2006 常见的无标点空格前缀（如「一 主营业务收入」「减 主营业务成本」「加 投资收益」）、未闭合换行括号说明及末尾冒号。"""
    if s is None:
        return ""
    t = fix_glyphs(str(s)).replace("\u3000", " ").replace("\xa0", " ").replace("\n", "").strip()
    t = re.sub(r"^[一二三四五六七八九十]+\s+(?=[主营利净投补其所经筹])", "", t)
    t = re.sub(r"^(?:加|减)\s+(?=[\u4e00-\u9fa5])", "", t)
    t = re.sub(r"[（(](?:亏损|损失|净亏损|亏损总额|减少|负|以|其中|合并)[^）)]*$", "", t)
    t = t.rstrip(":：")
    return clean(t).rstrip(":：")

_CFG = load_config("item_paths_cas2001")
PER_SHARE_ITEMS = frozenset(_CFG["PER_SHARE_ITEMS"])
TITLES = {k: list(v) for k, v in _CFG["TITLES"].items()}
PARENT_TITLES = list(_CFG["PARENT_TITLES"])
ALL_OWN_TITLES = [t for vs in TITLES.values() for t in vs]
ALL_BOUNDARY_TITLES = list(dict.fromkeys(ALL_OWN_TITLES + PARENT_TITLES))
RESOLVER = item_paths.PathResolver(_CFG["PATHS"])

_CAS2001_CUR_KEYS = (
    "期末数", "期末余额", "本年累计数", "本年累计", "本期数", "本期金额",
    "本年数", "本年金额", "本年发生额", "本期发生额", "年末数", "年末余额", "本年实际",
    "年未数", "期未数", "年未余额", "期未余额",
    "期末", "年末", "期未", "年未", "本期", "本年",
)
_CAS2001_PRV_KEYS = (
    "年初数", "期初数", "年初余额", "期初余额", "上年累计数", "上年同期",
    "上年数", "上年金额", "上期数", "上期金额", "上年发生额", "上期发生额", "上年实际",
    "年初", "期初", "上年", "上期",
)
_AMT_TOK_RE = re.compile(r"^\(?-?(?:\d{1,3}(?:,\d{3})+(?:\.\d+)?|\d+\.\d{2})\)?$")
_SMALL_INT_RE = re.compile(r"^\d{1,3}$")


_CN_DIGITS = str.maketrans("〇○零O一二三四五六七八九", "0000123456789")
_CN_YR_RE = re.compile(
    r"(?:二\s*[〇○零O0]\s*[〇○零O0]\s*[〇○零O0一二三四五六七八九]|一\s*九\s*九\s*[〇○零O0一二三四五六七八九])"
)


def _norm_cn_years(s):
    """将中文年份写法（含中间空格，如 二○○一 / 二 00 六 / 一九九九）转为阿拉伯 4 位年份。"""
    if not s:
        return ""
    return _CN_YR_RE.sub(lambda m: re.sub(r"\s+", "", m.group(0)).translate(_CN_DIGITS), s)


def _norm_hdr(line):
    s = _norm_cn_years(fix_glyphs(line or ""))
    s = re.sub(r"\s+", "", s)
    s = re.sub(r"(?:金额|货币)?单位[:：].*$", "", s)
    s = re.sub(r"^\d+(?:\.\d+)+[、.．]?", "", s)
    s = re.sub(r"^(?:20\d{2}|199\d)年?(?:\d{1,2}月\d{1,2}日|度|1[-—至]12月)?", "", s)
    s = re.sub(r"^[（(]?[一二三四五六七八九十\d]+[）)、.．]?(?!\d{2}|年)", "", s)
    s = re.sub(r"(?:20\d{2}|199\d)年?(?:\d{1,2}月\d{1,2}日|度|1[-—至]12月)?$", "", s)
    s = re.sub(r"[（(]续[一二三四\d]*[)）]$", "", s)
    s = re.sub(r"续表?$", "", s)
    return s.strip()


def _match_title(line, candidates=None):
    """行级标题匹配 → 命中的标准标题或 None（支持全半角括号归一）"""
    s = _norm_hdr(line)
    if not s or len(s) > 32:
        return None
    s_half = s.replace("（", "(").replace("）", ")")
    cands = candidates if candidates is not None else ALL_BOUNDARY_TITLES
    for t in cands:
        th = t.replace("（", "(").replace("）", ")")
        if s == t or s_half == th:
            return t
    return None


def _cover_report_year(src):
    ps = pdftext.pages(src) if src else None
    if not ps:
        return None
    head = []
    for i in range(min(6, len(ps))):
        t = _norm_cn_years(pdftext.text(src, i) or "")
        head.append(t)
    top = "\n".join(head)
    ys = [int(y) for y in re.findall(r"(20\d{2})\s*年\s*(?:年度报告|度报告|年报)", top)]
    if ys:
        return max(ys)
    return None


def is_cas2001(path_or_pdf):
    """快速判断 PDF 是否属于 2001 企业会计制度（2001–2006 旧准则）。
    中国新会计准则自 2007-01-01 起执行，因此 2001–2006 年报均属旧准则体系；
    同时用报表指纹兜底（即使封面无字也能准确识别），且绝不误杀 2007+ 年报。"""
    src = path_or_pdf if isinstance(path_or_pdf, str) else getattr(path_or_pdf, "path", None)
    ps = pdftext.pages(src) if src else None
    if not ps:
        return False
    cov_yr = _cover_report_year(src)
    if cov_yr is not None:
        if cov_yr <= 2006:
            return True
        if cov_yr >= 2007:
            return False

    n = len(ps)
    has_zy_rev = False
    has_zy_profit = False
    has_new_rev = False
    for i in range(max(0, min(5, n - 1)), n):
        txt = pdftext.text(src, i) or ""
        if len(txt) < 80:
            continue
        flat = re.sub(r"\s+", "", fix_glyphs(txt))
        if ("一、主营业务收入" in flat or "一.主营业务收入" in flat) and len(re.findall(r"\d,\d{3}", txt)) >= 4:
            has_zy_rev = True
        if "二、主营业务利润" in flat or "二.主营业务利润" in flat:
            has_zy_profit = True
        if ("一、营业总收入" in flat or "一、营业收入" in flat) and "非流动资产" in flat:
            has_new_rev = True
    return has_zy_rev and has_zy_profit and not has_new_rev


def _detect_unit_cas2001(txt):
    u = page_unit(txt)
    if u is not None:
        return u
    flat = re.sub(r"\s+", "", txt or "")
    if re.search(r"(?:金额)?单位[:：为]?(?:人民币)?[（(]?人民币[）)]?元", flat):
        return 1
    if re.search(r"(?:金额)?单位[:：]人民币(?!千|万|百万|亿)", flat):
        return 1
    return None


def _is_stmt_data_page(txt):
    return len(re.findall(r"\d,\d{3}", txt or "")) >= 4


def locate_cas2001(pdf):
    """定位 CAS 2001 三张主表页码 → ({报表: [页号]}, 全部边界页集合)"""
    src = getattr(pdf, "path", None)
    merged = {k: [] for k in TITLES}
    plain = {k: [] for k in TITLES}
    boundary = set()

    for i, pg in enumerate(pdf.pages):
        lines = (pdftext.lines(src, i) if src else None) or (pg.extract_text() or "").splitlines()
        full_txt = "\n".join(lines)
        flat = re.sub(r"\s+", "", fix_glyphs(full_txt))
        if "目录" in flat[:120] and not _is_stmt_data_page(full_txt):
            continue
        has_data = _is_stmt_data_page(full_txt)
        for idx_l, ln in enumerate(lines):
            raw_clean = re.sub(r"\s+", "", fix_glyphs(ln))
            if re.search(r"[（(]续[一二三四\d表]*[)）]$|续表$", raw_clean):
                # 续页标题（如「资产负债表（续）」「资产负债表(续表)」）不是新表起点，也不是切段边界
                continue
            hit = _match_title(ln)
            if not hit:
                continue
            if any(b in raw_clean for b in ("附表", "补充资料", "明细表", "变动表", "差异调节表")):
                boundary.add(i)
                continue
            if hit in PARENT_TITLES:
                boundary.add(i)
                continue
            if not has_data:
                continue
            if any(w in flat[:350] for w in ("变动幅度", "变动原因", "变动比例", "主要财务指标", "按国际会计准则", "按国际财务报告准则", "新旧会计准则差异调节表")):
                # 注意：申达股份 2006 p38 页眉印着「新旧会计准则差异调节表」但紧接着正文就是「利润及利润分配表」
                if "新旧会计准则差异调节表" in flat[:350] and "一、主营业务收入" in flat:
                    pass
                else:
                    continue
            if any(w in flat for w in ("折算为记账本位币", "外币会计报表折算", "外币报表折算方法")):
                continue
            for k, aliases in TITLES.items():
                if hit in aliases:
                    # 防止附注会计政策小节标题（如「2.20.2 现金流量表」）误判为报表页
                    if k == "资产负债表" and not any(w in flat for w in ("流动资产", "货币资金", "流动负债", "资产总计", "股东权益", "所有者权益")):
                        break
                    if k == "利润表" and not any(w in flat for w in ("主营业务收入", "营业收入", "营业利润", "利润总额", "利息收入")):
                        break
                    if k == "现金流量表" and not any(w in flat for w in ("经营活动", "营业活动", "投资活动", "筹资活动", "现金流入")):
                        break
                    boundary.add(i)
                    is_m = ("合并" in hit) or ("会合" in hit)
                    hdr_head = re.sub(r"\s+", "", "".join(lines[idx_l:idx_l + 10]))
                    has_cons_col = ("合并" in hdr_head and any(w in hdr_head for w in ("母公司", "公司", "年末", "期末", "年初", "期初", "本年")))
                    if is_m or has_cons_col:
                        if i not in merged[k]:
                            merged[k].append(i)
                    else:
                        if i not in plain[k]:
                            plain[k].append(i)
                    break

    res = {}
    for k in TITLES:
        res[k] = merged[k] if merged[k] else plain[k]

    # 内容锚点兜底（少数早期年报缺主表标题或标题被排版打断，如长城电工 2003、太极集团 2006）
    anchors = {
        "资产负债表": (r"流动资产", r"货币资金", r"资产总计|资产合计|流动资产合计"),
        "利润表": (r"主营业务收入|利息收入", r"主营业务利润|营业利润", r"利润总额"),
        "现金流量表": (r"经营活动产生的现金流量", r"销售商品.{0,4}提供劳务收到的现金|客户存款|利息.{0,4}手续费", r"经营活动产生的现金流量净额"),
    }
    for k, (p1, p2, p3) in anchors.items():
        if res[k]:
            continue
        for i, pg in enumerate(pdf.pages):
            txt = (pdftext.text(src, i) if src else None) or (pg.extract_text() or "")
            if not _is_stmt_data_page(txt):
                continue
            fl = re.sub(r"\s+", "", fix_glyphs(txt))
            if any(w in fl[:300] for w in ("变动幅度", "主要财务数据", "主要财务指标", "目录", "补充资料")):
                continue
            if re.search(p1, fl) and re.search(p2, fl) and re.search(p3, fl):
                res[k].append(i)
                boundary.add(i)
                if len(res[k]) >= 3:
                    break

    # 选最紧凑的三表区段（避免前文摘要表或后文重述/国际准则表干扰）
    non_empty = [k for k in TITLES if res[k]]
    if len(non_empty) == 3:
        bs_c, is_c, cf_c = res["资产负债表"], res["利润表"], res["现金流量表"]
        best = min(
            ((b, inc, cf) for b in bs_c for inc in is_c for cf in cf_c),
            key=lambda t: (max(t) - min(t), 0 if (t[0] <= t[1] <= t[2]) else 1, min(t)),
        )
        lo, hi = min(best) - 1, max(best) + 8
        # 多页资产负债表每页重复标题（含「（续）」）时，向前吞回紧邻资产页（间隔 <= 2 页）
        all_res_ps = sorted({p for vs in res.values() for p in vs})
        while True:
            prev_ps = [p for p in all_res_ps if lo - 2 <= p < lo]
            if not prev_ps:
                break
            lo = min(prev_ps)
        for k in res:
            kept = [p for p in res[k] if lo <= p <= hi]
            if kept:
                res[k] = kept
    elif len(non_empty) >= 2:
        p_all = sorted({p for k in non_empty for p in res[k]})
        best_win = (0, len(pdf.pages))
        best_score = (-1, 999)
        for p0 in p_all:
            kinds_in = sum(1 for k in non_empty if any(p0 <= p <= p0 + 16 for p in res[k]))
            span = max((p for k in non_empty for p in res[k] if p0 <= p <= p0 + 16), default=p0) - p0
            sc = (kinds_in, -span)
            if sc > best_score:
                best_score = sc
                best_win = (p0, p0 + 16)
        lo, hi = best_win
        for k in res:
            kept = [p for p in res[k] if lo <= p <= hi]
            if kept:
                res[k] = kept

    return res, sorted(boundary)


def _infer_cas2001_year(pdf, loc):
    src = getattr(pdf, "path", None)
    cov = _cover_report_year(src)
    ry, _per = detect_report_period(pdf)
    cand = []
    for ps in loc.values():
        for p in ps[:2]:
            lines = (pdftext.lines(src, p) if src else None) or (pdf.pages[p].extract_text() or "").splitlines()
            hdr = _norm_cn_years("\n".join(lines[:10]))
            for m in re.finditer(r"(200\d|199\d)\s*年\s*(?:12\s*月\s*31\s*日|十二月三十一日|度|1\s*[-—至]\s*12\s*月)", hdr):
                cand.append(int(m.group(1)))
    if cand:
        return max(cand)
    return cov or ry


def _classify_table_cols(tb, report_year, sheet_name):
    """解析框线表多行表头，横向合并单元格前向填充，精确识别合并列年份映射。
    返回 (header_end_idx, {col_idx: year}, is_single_year_cf) 或 (None, {}, False)。
    """
    if not tb or len(tb) < 2:
        return None, {}, False

    # 找到数据起始行：首行含已知科目或含 >=1 个真实千分位金额（非纯年份/行次）
    hdr_end = 0
    for ri in range(min(9, len(tb))):
        r = tb[ri] or []
        c0 = re.sub(r"\s+", "", fix_glyphs(str(r[0] or "")))
        has_amt = any(
            c is not None and _AMT_TOK_RE.match(re.sub(r"\s+", "", str(c)))
            and not re.fullmatch(r"20\d{2}", re.sub(r"\s+", "", str(c)))
            for c in r[1:]
        )
        if has_amt or (c0 and RESOLVER.has_leaf(sheet_name, _clean_cas2001(c0))):
            break
        hdr_end = ri + 1

    if hdr_end == 0:
        return None, {}, False

    hdr_rows = tb[:hdr_end]
    ncols = max(len(r or []) for r in hdr_rows)
    if ncols < 2:
        return None, {}, False

    # 横向前向填充每行合并单元格（仅数据列 j>0 允许向右侧 None 延续，避免 j=0 的跨表标题/日期行污染数据列）
    filled = []
    for ri, r in enumerate(hdr_rows):
        row = list(r or []) + [None] * (ncols - len(r or []))
        out = []
        last = ""
        for j, c in enumerate(row):
            if c is not None:
                s = _norm_cn_years(re.sub(r"\s+", "", fix_glyphs(str(c))))
                if s and j > 0:
                    last = s
                elif j == 0:
                    last = ""
                out.append(s)
            else:
                # 仅非首列且当前为 None（横向合并格延续）时前向填充
                if j > 0 and last and (
                    ri < hdr_end - 1
                    or re.search(r"200\d|199\d|合并|母公司|本集团|期末|期初|年末|年初|期未|年未|本期|上期|本年|上年", last)
                ):
                    out.append(last)
                else:
                    out.append("")
        filled.append(out)

    # 若首行表头在合并列左缘多出 1 列空串 ''，而下层表头从该列起为日期/期间且延续到合并列，向左回填合并标签
    if hdr_end >= 2:
        for j in range(1, ncols - 1):
            if not filled[0][j] and any(k in filled[0][j + 1] for k in ("合并", "本集团")):
                sub_j = "|".join(filled[ri][j] for ri in range(1, hdr_end) if filled[ri][j])
                if re.search(r"200\d|199\d|期末|期初|年末|年初|本期|上期|本年|上年", sub_j):
                    filled[0][j] = filled[0][j + 1]

    # 汇总每一列的表头标签序列
    col_tags = [[filled[ri][j] for ri in range(hdr_end)] for j in range(ncols)]
    col_join = ["|".join(t for t in tags if t) for tags in col_tags]

    # 判断列属性：项目列、行次/附注列、母公司列、合并列、本期/上期/年份
    skip_cols = {0}
    cons_cols = []
    par_cols = []
    for j in range(1, ncols):
        cj = col_join[j]
        # 附注/注释/行次列（包括「附注|合并」「附注|母公司」）一律排除；
        # 但若列头同时包含年份/期间词（如「2000年度|（重编后，附注三）」），则是带附注说明的数据列，不得误排！
        has_period_kw = bool(re.search(r"200\d|199\d|期末|期初|年末|年初|期未|年未|本期|上期|本年|上年", cj))
        if any(k in cj for k in ("附注", "注释", "行次", "行数", "项目")) and not has_period_kw:
            skip_cols.add(j)
            continue
        if any(k in cj for k in ("母公司", "本公司")) or re.search(r"(?:^|\|)公司(?:数)?(?:\||$)", cj):
            par_cols.append(j)
        elif any(k in cj for k in ("合并", "本集团")):
            cons_cols.append(j)

    # 确定有效候选数据列：有明确合并列则只用合并列，否则排除母公司列与附注列
    if cons_cols:
        cand_cols = cons_cols
    else:
        cand_cols = [j for j in range(1, ncols) if j not in skip_cols and j not in par_cols]

    if not cand_cols:
        return None, {}, False

    col_years = {}
    for j in cand_cols:
        cj = col_join[j]
        # 优先显式年份
        ym = re.search(r"(200\d|199\d)", cj)
        if ym:
            col_years[j] = int(ym.group(1))
            continue
        # 先判期初/上年再判期末/本年（避免「本年年初」误判为本年）
        if any(k in cj for k in _CAS2001_PRV_KEYS):
            col_years[j] = report_year - 1
        elif any(k in cj for k in _CAS2001_CUR_KEYS):
            col_years[j] = report_year

    # 若仅识别出 2 个候选数据列却全部映射到同一年：
    # - 现金流量表在 2001-2006 旧准则下常只有当年「合并 | 母公司」两列（无上期对比列），严禁把第 2 列母公司数误当上期合并数！
    # - 资产负债表/利润表常见于 T 字表右半侧「年初数」落在框线外导致前向填充覆盖两列，区分 [report_year, report_year - 1]
    if len(col_years) == 2 and len(set(col_years.values())) == 1:
        c_sorted = sorted(col_years.keys())
        y0 = col_years[c_sorted[0]]
        if sheet_name == "现金流量表":
            col_years = {c_sorted[0]: y0}
        elif y0 == report_year:
            col_years[c_sorted[1]] = report_year - 1
        elif y0 == report_year - 1:
            col_years[c_sorted[1]] = report_year

    # 单年现金流：合并列仅 1 列（如 `['项目', '附注', '合并', '母公司']` 或 `['项目', '行次', '金额']`）
    if not col_years and len(cand_cols) == 1 and sheet_name == "现金流量表":
        return hdr_end, {cand_cols[0]: report_year}, True

    # 若 cand_cols 有 1 列且标为合并/金额
    if len(col_years) == 1 and sheet_name == "现金流量表":
        return hdr_end, col_years, True

    if col_years:
        return hdr_end, col_years, (len(col_years) == 1 and sheet_name == "现金流量表")

    return None, {}, False


def _detect_col_spec(header_lines, report_year, sheet_name):
    """无框线表时的文本表头列结构解析 → (mode, col_years_list, is_single_year_cf)"""
    hdr_raw = _norm_cn_years("\n".join(header_lines[:18]))
    hdr = re.sub(r"\s+", " ", fix_glyphs(hdr_raw))
    hdr_flat = re.sub(r"\s+", "", hdr)

    cons_pos = [m.start() for m in re.finditer(r"合\s*并(?:数)?|本集团", hdr)]
    par_pos = [m.start() for m in re.finditer(r"母\s*公\s*司|本公司|(?<!母)公司(?:数)?", hdr)]
    par_pos = [p for p in par_pos if not re.search(r"有限|股份|编制单位|制表单位", hdr[max(0, p - 14):p])]

    cur_m = re.search("|".join(_CAS2001_CUR_KEYS), hdr_flat)
    prv_m = re.search("|".join(_CAS2001_PRV_KEYS), hdr_flat)
    yr_cur_m = re.search(rf"{report_year}\s*(?:年|[-/.])", hdr_flat) if report_year else None
    yr_prv_m = re.search(rf"{report_year - 1}\s*(?:年|[-/.])", hdr_flat) if report_year else None

    asc = False
    if yr_cur_m and yr_prv_m:
        asc = yr_prv_m.start() < yr_cur_m.start()
    elif cur_m and prv_m:
        asc = prv_m.start() < cur_m.start()

    pair = [report_year - 1, report_year] if asc else [report_year, report_year - 1]
    has_two_periods = bool((cur_m and prv_m) or (yr_cur_m and yr_prv_m))

    if len(cons_pos) >= 2 and par_pos and cons_pos[0] < par_pos[0] < cons_pos[1]:
        return "4col_interleaved", [pair[0], None, pair[1], None], False
    if len(par_pos) >= 2 and cons_pos and par_pos[0] < cons_pos[0] < par_pos[1]:
        return "4col_interleaved_par_first", [None, pair[0], None, pair[1]], False

    if cons_pos and par_pos and cons_pos[0] < par_pos[0]:
        if sheet_name == "现金流量表" and not has_two_periods:
            return "2col_cons_parent", [report_year, None], True
        if has_two_periods:
            n_cur = len(re.findall("|".join(_CAS2001_CUR_KEYS), hdr_flat))
            n_prv = len(re.findall("|".join(_CAS2001_PRV_KEYS), hdr_flat))
            if n_cur >= 2 or n_prv >= 2 or (yr_cur_m and yr_prv_m):
                return "4col_grouped", [pair[0], pair[1], None, None], False
    elif cons_pos and par_pos and par_pos[0] < cons_pos[0]:
        if sheet_name == "现金流量表" and not has_two_periods:
            return "2col_parent_cons", [None, report_year], True
        if has_two_periods:
            n_cur = len(re.findall("|".join(_CAS2001_CUR_KEYS), hdr_flat))
            n_prv = len(re.findall("|".join(_CAS2001_PRV_KEYS), hdr_flat))
            if n_cur >= 2 or n_prv >= 2 or (yr_cur_m and yr_prv_m):
                return "4col_grouped_par_first", [None, None, pair[0], pair[1]], False

    # 3 列重述版式（如「2001-12-31 | 2000-12-31 调整后 | 2000-12-31 调整前」）：取前两列（本期 + 调整后上期）
    if "调整后" in hdr_flat and "调整前" in hdr_flat and not (cons_pos and par_pos):
        return "3col_restated", [report_year, report_year - 1, None], False

    if sheet_name == "现金流量表" and not has_two_periods:
        return "1col", [report_year], True

    return "2col", pair, False


def _cluster_x_columns(words_rows, n_cols):
    buckets = [[] for _ in range(n_cols)]
    for wr in words_rows:
        amts = [w for w in wr if _AMT_TOK_RE.match(w["text"].strip())]
        if len(amts) == n_cols:
            if n_cols == 1 or all(amts[k + 1]["x1"] - amts[k]["x1"] > 26 for k in range(n_cols - 1)):
                for k in range(n_cols):
                    buckets[k].append(amts[k]["x1"])
    if not buckets[0] or len(buckets[0]) < 2:
        return None
    return [sorted(b)[len(b) // 2] for b in buckets]


_STICKY_AMT_RE = re.compile(r"\(?-?(?:\d{1,3}(?:,\d{3})+\.\d{2}|\d+\.\d{2}|\d{1,3}(?:,\d{3})+)\)?")


def _split_sticky_word(w):
    """拆分因列间距过窄粘连成单个词的多个金额（如 619,804.46-13,577,008.63 或 3,153,787,837.023,458,666,122.04）。"""
    wt = w["text"].strip()
    if not wt or _AMT_TOK_RE.match(wt) or len(wt) < 10:
        return [w]
    ms = list(_STICKY_AMT_RE.finditer(wt))
    if len(ms) >= 2 and "".join(m.group(0) for m in ms) == wt:
        x0, x1 = w["x0"], w["x1"]
        span = max(x1 - x0, 1.0)
        tot = len(wt)
        return [
            {**w, "text": m.group(0), "x0": x0 + span * (m.start() / tot), "x1": x0 + span * (m.end() / tot)}
            for m in ms
        ]
    return [w]


def _extract_words_rows(pg):
    try:
        ws = pg.extract_words(keep_blank_chars=False, use_text_flow=False) or []
    except Exception:
        ws = []
    if not ws:
        return []
    ws.sort(key=lambda w: (round(w["top"] / 3.5), w["x0"]))
    rows = []
    for w in ws:
        if rows and abs(w["top"] - rows[-1][0]["top"]) <= 3.5:
            rows[-1].append(w)
        else:
            rows.append([w])
    for r in rows:
        r.sort(key=lambda w: w["x0"])
    # 先拆分粘连金额，再合并被字符间距拆开的数字碎片（如 "2" + "6,292,000.24"、"-" + "72,925.94"）
    merged_rows = []
    for r in rows:
        exp = [sw for w in r for sw in _split_sticky_word(w)]
        mr = []
        for w in exp:
            wt = w["text"].strip()
            if mr:
                prev = mr[-1]
                pt = prev["text"].strip()
                gap = w["x0"] - prev["x1"]
                if gap <= 7.0 and (
                    (re.fullmatch(r"-?\d{1,3}", pt) and re.match(r"^(?:,\d{3}|\d{1,2},\d{3})", wt))
                    or (re.match(r"^\(?-?[\d,]+\.$", pt) and re.fullmatch(r"\d{1,2}\)?", wt))
                    or (pt == "-" and re.match(r"^\d[\d,.]+$", wt))
                    or (re.fullmatch(r"\(", pt) and re.match(r"^[\d,.]+\)?$", wt))
                ):
                    mr[-1] = {**prev, "text": pt + wt, "x1": max(prev["x1"], w["x1"])}
                    continue
            mr.append(w)
        merged_rows.append(mr)
    return merged_rows


def _split_t_account_tables(tbs, expected_half_width=0):
    """将横向左右并排 T 字型框线表（如 10/14 列：左资产 + 右负债权益）拆成独立子表。
    当续页无表头但列数恰好为 2 * expected_half_width 时，按中点对半拆开。
    """
    out = []
    _RIGHT_HDR = (
        "项目", "负债及股东权益", "负债和股东权益", "负债及所有者权益", "负债和所有者权益",
        "负债及权益", "负债和权益", "负债", "流动负债", "流动负债:", "流动负债：",
    )
    for tb in tbs:
        if not tb or len(tb) < 2:
            continue
        ncols = max(len(r or []) for r in tb)
        split_at = None
        if ncols >= 5:
            for ri in range(min(5, len(tb))):
                r = tb[ri] or []
                for j in range(2, len(r)):
                    s = re.sub(r"\s+", "", fix_glyphs(str(r[j] or "")))
                    if s in _RIGHT_HDR and (j >= 3 or "负债" in s):
                        split_at = j
                        break
                if split_at is not None:
                    break
        if split_at is None and expected_half_width >= 3 and ncols == expected_half_width * 2:
            split_at = expected_half_width
        if split_at is not None and ncols - split_at >= 3:
            left = [(r or [])[:split_at] for r in tb]
            right = [(r or [])[split_at:] for r in tb]
            out.append((left, True))
            out.append((right, False))
        else:
            out.append((tb, False))
    return out


def _is_wrapped_single_num(parts):
    """判断多行单元格是否实为单个数字被换行拆断（如 ['-', '382,994,864.93'] 或 ['15,573,421.7', '6']）。"""
    if len(parts) != 2:
        return False
    p0, p1 = parts[0], parts[1]
    if p0 in ("-", "－", "(") and re.match(r"^[\d,.]+\)?$", p1):
        return True
    if re.match(r"^-?[\d,]+\.\d$", p0) and re.fullmatch(r"\d", p1):
        return True
    if re.match(r"^-?[\d,]+$", p0) and re.match(r"^(?:,\d{3}|\.\d{2})", p1):
        return True
    return False


def _expand_multiline_rows(rows):
    """拆分 pdfplumber 合并进同一单元格的多行科目（如「少数股东损益\\n五、净利润」对齐对应多行数字），
    但绝不误拆「单个科目折行 + 单个负数折行（如 -\\n382,994,864.93）」。"""
    out = []
    for r in rows:
        if not r:
            continue
        # 先把行内被换行拆断的单个数字单元格拼回完整数字
        r_clean = list(r)
        for j in range(1, len(r_clean)):
            c = r_clean[j]
            if c is not None and "\n" in str(c):
                parts = [x.strip() for x in str(c).splitlines() if x.strip()]
                if _is_wrapped_single_num(parts):
                    r_clean[j] = "".join(parts)

        j0, lbl = name_cell(r_clean)
        if lbl is not None and "\n" in str(r_clean[j0] or ""):
            lbl_lines = [x.strip() for x in str(r_clean[j0]).splitlines() if x.strip()]
            n_lines = len(lbl_lines)
            if n_lines >= 2:
                val_splits = {}
                matched_cols = 0
                for j in range(j0 + 1, len(r_clean)):
                    c = r_clean[j]
                    if c is not None and "\n" in str(c):
                        parts = [x.strip() for x in str(c).splitlines() if x.strip()]
                        if len(parts) == n_lines and all(
                            _AMT_TOK_RE.match(p) or p in ("-", "—", "–", "－", "--") for p in parts
                        ):
                            val_splits[j] = parts
                            matched_cols += 1
                if matched_cols >= 1:
                    for k in range(n_lines):
                        nr = [""] * len(r_clean)
                        nr[j0] = lbl_lines[k]
                        for j, parts in val_splits.items():
                            nr[j] = parts[k]
                        out.append(nr)
                    continue
        out.append(r_clean)
    return out


def _is_unlined_blob_table(tb_body, col_years):
    """检测无内部横线的整块合并框线表（如全表 17 个科目塞进 1 个单元格但某列空行缺失导致行数不等），交回词坐标解析。"""
    if not tb_body or len(tb_body) > 5:
        return False
    for r in tb_body:
        if not r:
            continue
        _j, lbl = name_cell(r)
        if lbl and str(lbl).count("\n") >= 5:
            n_lbl = len([x for x in str(lbl).splitlines() if x.strip()])
            for col_i in col_years:
                if col_i < len(r) and r[col_i] is not None and "\n" in str(r[col_i]):
                    n_col = len([x for x in str(r[col_i]).splitlines() if x.strip()])
                    if n_col != n_lbl:
                        return True
    return False


def _extract_from_bordered_tables(pg, p_idx, sheet_name, report_year, tracker, mult, inherited_years, inherited_width):
    """优先从 pdfplumber 框线表抽取，返回 (facts, new_years, new_width, single_cf, stop_sheet)。"""
    try:
        half_w = inherited_width if (sheet_name == "资产负债表" and inherited_width) else 0
        tbs = _split_t_account_tables(pg.extract_tables() or [], expected_half_width=half_w)
    except Exception:
        return [], inherited_years, inherited_width, False, False

    out = []
    cur_years = inherited_years
    cur_width = inherited_width
    single_cf = False
    stop_sheet = False

    # 预分类各子表列映射；仅当同一张 T 字资产负债表拆出的左半表头落于框线外（缺 col_years）且右半同宽已识别时，借用右半列映射
    tb_metas = []
    for tb, is_t_left in tbs:
        if not tb or len(tb) < 2:
            continue
        ncols = max(len(r or []) for r in tb)
        if ncols < 2:
            continue
        hdr_end, col_years, is_scf = _classify_table_cols(tb, report_year, sheet_name)
        tb_metas.append([tb, ncols, hdr_end, col_years, is_scf, is_t_left])
    for idx_m in range(len(tb_metas) - 1):
        if (
            sheet_name == "资产负债表"
            and tb_metas[idx_m][5]
            and not tb_metas[idx_m][3]
            and tb_metas[idx_m + 1][3]
            and tb_metas[idx_m][1] == tb_metas[idx_m + 1][1]
        ):
            tb_metas[idx_m][2] = tb_metas[idx_m + 1][2]
            tb_metas[idx_m][3] = dict(tb_metas[idx_m + 1][3])
            tb_metas[idx_m][4] = tb_metas[idx_m + 1][4]

    for tb, ncols, hdr_end, col_years, is_scf, _is_tl in tb_metas:
        if col_years:
            cur_years = col_years
            cur_width = ncols
            if is_scf:
                single_cf = True
            body = tb[hdr_end:]
            if _is_unlined_blob_table(body, cur_years):
                continue
            data_rows = _expand_multiline_rows(body)
        elif cur_years and ncols == cur_width:
            if _is_unlined_blob_table(tb, cur_years):
                continue
            data_rows = _expand_multiline_rows(tb)
        else:
            continue

        tb_has_decimals = sum(
            1 for dr in data_rows for c in (dr or [])
            if c is not None and re.search(r"\d\.\d{2}(?:\D|$)", str(c))
        ) >= 3
        for ri, r in enumerate(data_rows):
            if not r:
                continue
            _j, raw_lbl = name_cell(r)
            if not raw_lbl:
                continue
            flat_lbl = re.sub(r"\s+", "", fix_glyphs(raw_lbl))
            if any(k in flat_lbl for k in ("法定代表人", "主管会计", "会计机构负责人", "现金流量表补充资料", "现金流量表附表")):
                if out:
                    if sheet_name == "资产负债表":
                        if any(x[1] in ("总负债", "所有者权益", "负债和权益总计") for x in out):
                            stop_sheet = True
                            break
                        continue
                    elif sheet_name == "利润表" and any(x[1] == "净利润" for x in out):
                        stop_sheet = True
                    elif sheet_name == "现金流量表":
                        stop_sheet = True
                    break
                continue
            if sheet_name == "利润表" and any(k in flat_lbl for k in ("可供分配的利润", "可供股东分配的利润", "年初未分配利润")):
                # 仅在利润表正文已开始抽取后才在利润分配区截断，避免同页上方权益变动表尾部的「年初未分配利润」提前截断
                if len(out) >= 3 or any(x[1] in ("营业收入", "营业利润", "利润总额", "净利润") for x in out):
                    stop_sheet = True
                    break
                continue
            std = tracker.step(raw_lbl, _clean_cas2001)
            if not std:
                continue
            eff_mult = 1 if std in PER_SHARE_ITEMS else mult
            row_use = r
            has_col_val = any(
                col_i < len(row_use) and row_use[col_i] is not None
                and str(row_use[col_i]).strip() != ""
                and tonum(str(row_use[col_i]).strip()) is not None
                for col_i in cur_years
            )
            # 边框微错位导致「科目名」与「金额」拆到相邻行（如资产总计在末行、金额在上一无名行，或名称换行居中、金额在下一行）
            if not has_col_val:
                for adj in (ri - 1, ri + 1):
                    if 0 <= adj < len(data_rows):
                        ar = data_rows[adj] or []
                        if not name_cell(ar)[1] and any(
                            col_i < len(ar) and ar[col_i] is not None
                            and str(ar[col_i]).strip() != ""
                            and tonum(str(ar[col_i]).strip()) is not None
                            for col_i in cur_years
                        ):
                            row_use = ar
                            break
            for col_i, yr in cur_years.items():
                if col_i >= len(row_use) or row_use[col_i] is None:
                    continue
                cell_s = str(row_use[col_i]).strip()
                if not cell_s:
                    continue
                v = tonum(cell_s)
                if v is not None:
                    if abs(v * eff_mult) > 1e14:
                        continue
                    if (eff_mult == 1 and tb_has_decimals and std not in PER_SHARE_ITEMS
                            and re.fullmatch(r"\d{1,3}", cell_s) and 1 <= v <= 200):
                        continue
                    out.append((
                        yr, std, v * eff_mult, p_idx + 1,
                        "合并" + sheet_name, flat_lbl[:40],
                        fmt_raw_val(cell_s, eff_mult), "",
                    ))
            if sheet_name == "资产负债表" and std == "负债和权益总计":
                stop_sheet = True
                break
            if sheet_name == "利润表" and std == "净利润":
                stop_sheet = True
                break
        if stop_sheet:
            break

    return out, cur_years, cur_width, single_cf, stop_sheet


def _extract_cas2001_sheet(pdf, pages, all_boundary, sheet_name, report_year, global_mult):
    """优先框线表抽取，无框线表时回退坐标标定词行抽取。"""
    facts = []
    if not pages or report_year is None:
        return facts, False

    total_pages = len(pdf.pages)
    seg_pages = []
    seen_p = set()
    own_set = set(pages)
    for s in sorted(pages):
        nxt = min([b for b in all_boundary if b > s and b not in own_set], default=total_pages)
        # 若两张表同页衔接（例如 p31 上半是 BS 尾部、下半是 IS 开头），把 nxt 也纳入扫描范围并靠起止行自然截断
        hi_end = min(nxt + 1, s + 5, total_pages) if nxt < total_pages else min(s + 5, total_pages)
        for p in range(s, hi_end):
            if p not in seen_p:
                seen_p.add(p)
                seg_pages.append(p)

    def _slice_from_title(lines):
        for idx, ln in enumerate(lines):
            if _match_title(ln, TITLES[sheet_name]):
                return lines[idx:], idx
        return lines, 0

    raw_first = (pdf.pages[seg_pages[0]].extract_text() or "").splitlines()
    first_lines, _ = _slice_from_title(raw_first)
    mode, col_years_w, single_cf_w = _detect_col_spec(first_lines, report_year, sheet_name)
    n_expected = len(col_years_w)

    tracker_tb = RESOLVER.new_tracker(sheet_name)
    tracker_wd = RESOLVER.new_tracker(sheet_name)
    mult = global_mult
    tb_years = None
    tb_width = 0
    cached_centers = None
    any_single_cf = False
    stop_tb = False
    stop_wd = False

    _NOTE_TOK_RE = re.compile(
        r"^(?:[（(]?[一二三四五六七八九十]+[）)]?(?:[、.．\-]|\(\d{1,3}\)|（\d{1,3}）)?\d{0,3}(?:[、,，/\-]?[（(]?[一二三四五六七八九十]*[）)]?(?:[、.．\-]|\(\d{1,3}\)|（\d{1,3}）)?\d{0,3})*[、,，]?"
        r"|\d{1,2}(?:\(\d{1,2}\)|（\d{1,2}）)(?:[、,，/]\d{1,2}(?:\(\d{1,2}\)|（\d{1,2}）)?)*"
        r"|\d{1,2}[、,，]\d{1,2}(?:\(\d{1,2}\)|（\d{1,2}）)?"
        r"|\d{1,2}[.\-]\d{1,2}"
        r"|\(\d{1,2}\)|（\d{1,2}）|注\d{1,3}|-\d{1,2})$"
    )
    _CN_NUM_ONLY_RE = re.compile(r"^[一二三四五六七八九十]{1,2}[、,，]?$")
    _MALFORMED_NUM_RE = re.compile(r"^\(?-?[\d,.]+\)?$")
    _CCY_TOKS = frozenset({"RMB", "HK$", "USD", "CNY", "￥", "¥", "$"})

    def _run_word_page(pg_sub, p_idx, is_t_split, existing_keys=None):
        nonlocal mode, col_years_w, n_expected, cached_centers, any_single_cf, stop_wd
        sub_facts = []
        txt_sub = pg_sub.extract_text() or ""
        p_lines_raw = txt_sub.splitlines()
        p_lines, title_line_idx = _slice_from_title(p_lines_raw)
        hdr_probe = _norm_cn_years("".join(p_lines[:8]))
        if p_idx == seg_pages[0] or any(w in hdr_probe for w in ("期末", "年初", "期初", "合并", "本集团", "200", "199")):
            m2, cy2, scf2 = _detect_col_spec(p_lines, report_year, sheet_name)
            if len(cy2) >= n_expected or p_idx == seg_pages[0]:
                mode, col_years_w = m2, cy2
                if scf2:
                    any_single_cf = True
                n_expected = len(col_years_w)

        wrows = _extract_words_rows(pg_sub)
        if not wrows:
            return sub_facts
        # 若首张表位于页面中下部（例如上方为审计报告/权益变动表或上一张主表尾部），仅在起始页从本表标题行起提取词行；
        # 续页中间出现「（续）」标题时，其上方仍属本表（如资产总计），严禁裁掉
        if p_idx == seg_pages[0] and title_line_idx >= 4 and not is_t_split:
            for w_i, wr in enumerate(wrows):
                ln_try = "".join(w["text"] for w in wr)
                if _match_title(ln_try, TITLES[sheet_name]):
                    wrows = wrows[w_i:]
                    break
        centers = _cluster_x_columns(wrows, n_expected)
        if centers is None and n_expected == 4:
            c2 = _cluster_x_columns(wrows, 2)
            if c2 is not None:
                centers = c2
                col_years_w = [y for y in col_years_w if y is not None][:2] or [report_year, report_year - 1]
                n_expected = 2
        if centers is None and n_expected >= 2 and sheet_name == "现金流量表":
            c1 = _cluster_x_columns(wrows, 1)
            if c1 is not None:
                centers = c1
                col_years_w = [report_year]
                n_expected = 1
                any_single_cf = True
        if centers is None:
            centers = cached_centers
        else:
            cached_centers = centers
        if not centers:
            return sub_facts

        col_tol = 42.0 if len(centers) == 4 else 65.0
        if len(centers) >= 2:
            min_gap = min(centers[k + 1] - centers[k] for k in range(len(centers) - 1))
            col_tol = max(25.0, min_gap * 0.52)
        amt_left_bound = centers[0] - min(col_tol, 48.0)

        pending_lbl = ""
        last_split_std = None  # (std, raw_lbl, top_y, used_cols) 用于相邻两行各落一列金额的错行合并
        for wr in wrows:
            wr_top = wr[0]["top"]
            line_txt = " ".join(w["text"] for w in wr)
            flat_ln = re.sub(r"\s+", "", fix_glyphs(line_txt))
            if not flat_ln:
                continue
            if any(k in flat_ln for k in ("法定代表人", "主管会计", "会计机构负责人", "现金流量表补充资料", "现金流量表附表")):
                if facts or sub_facts:
                    seen_stds = {x[1] for x in facts} | {x[1] for x in sub_facts}
                    if sheet_name == "资产负债表":
                        if any(k in seen_stds for k in ("总负债", "所有者权益", "负债和权益总计")):
                            stop_wd = True
                            break
                        continue
                    elif sheet_name == "利润表" and "净利润" in seen_stds:
                        stop_wd = True
                    elif sheet_name == "现金流量表":
                        stop_wd = True
                    break
                continue
            if sheet_name == "利润表" and any(k in flat_ln for k in ("可供分配的利润", "可供股东分配的利润", "年初未分配利润")):
                seen_stds = {x[1] for x in facts} | {x[1] for x in sub_facts}
                if len(facts) + len(sub_facts) >= 3 or any(k in seen_stds for k in ("营业收入", "营业利润", "利润总额", "净利润")):
                    stop_wd = True
                    break
                continue

            lbl_parts = []
            amt_words = []
            for w in wr:
                wt = w["text"].strip()
                if not wt:
                    continue
                if wt in _CCY_TOKS:
                    continue
                # 优先排除落在首列金额容差区左侧的附注号（如 5.36、五(25)），避免被当成两位小数金额
                if _NOTE_TOK_RE.match(wt) and not _CN_NUM_ONLY_RE.match(wt) and w["x1"] < centers[0] - min(col_tol * 0.65, 26.0):
                    continue
                if _AMT_TOK_RE.match(wt) and w["x1"] >= amt_left_bound:
                    amt_words.append(w)
                elif wt in ("-", "—", "–", "－", "--") and w["x1"] >= amt_left_bound:
                    continue
                elif w["x0"] < amt_left_bound:
                    if lbl_parts and (
                        _SMALL_INT_RE.match(wt)
                        or _CN_NUM_ONLY_RE.match(wt)
                        or _MALFORMED_NUM_RE.match(wt)
                        or (len(wt) == 1 and wt.isascii() and wt.isalpha())
                    ):
                        continue
                    if _NOTE_TOK_RE.match(wt) and not _CN_NUM_ONLY_RE.match(wt):
                        continue
                    lbl_parts.append(wt)

            raw_lbl = " ".join(lbl_parts)
            cln = _clean_cas2001(raw_lbl)
            if not amt_words:
                if cln:
                    tracker_wd.step(raw_lbl, _clean_cas2001)
                    if not _NOTE_TOK_RE.match(cln) and (
                        RESOLVER.has_leaf(sheet_name, cln)
                        or (len(cln) >= 2 and not raw_lbl.rstrip().endswith(("：", ":")))
                    ):
                        pending_lbl = raw_lbl
                    else:
                        pending_lbl = ""
                else:
                    pending_lbl = ""
                continue

            std = tracker_wd.step(raw_lbl, _clean_cas2001) if cln else None
            used_pending = False
            if not std and pending_lbl:
                comb = pending_lbl + " " + raw_lbl
                std = tracker_wd.step(comb, _clean_cas2001)
                if std:
                    raw_lbl = comb
                    used_pending = True
            if not std and not cln and last_split_std is not None and abs(wr_top - last_split_std[2]) <= 14.0:
                std = last_split_std[0]
                raw_lbl = last_split_std[1]
            pending_lbl = ""
            if not std:
                last_split_std = None
                continue

            assigned = {}
            for aw in amt_words:
                dists = [(abs(aw["x1"] - cx), idx) for idx, cx in enumerate(centers)]
                best_d, best_idx = min(dists)
                if best_d <= col_tol and best_idx not in assigned:
                    v = tonum(aw["text"])
                    if v is not None:
                        assigned[best_idx] = (v, aw["text"])

            if last_split_std is not None and last_split_std[0] == std and not cln:
                assigned = {k: v for k, v in assigned.items() if k not in last_split_std[3]}
                last_split_std = (std, raw_lbl, wr_top, last_split_std[3] | set(assigned.keys()))
            elif used_pending and len(assigned) < len(centers):
                last_split_std = (std, raw_lbl, wr_top, set(assigned.keys()))
            else:
                last_split_std = None

            eff_mult = 1 if std in PER_SHARE_ITEMS else mult
            for col_i, (val, raw_v) in assigned.items():
                if col_i >= len(col_years_w):
                    continue
                yr = col_years_w[col_i]
                if yr is None:
                    continue
                if existing_keys is not None and (yr, std) in existing_keys:
                    continue
                if abs(val * eff_mult) > 1e14:
                    continue
                sub_facts.append((
                    yr, std, val * eff_mult, p_idx + 1,
                    "合并" + sheet_name, re.sub(r"\s+", "", raw_lbl)[:40],
                    fmt_raw_val(raw_v, eff_mult), "",
                ))

            if sheet_name == "资产负债表" and std == "负债和权益总计":
                stop_wd = True
                break
            if sheet_name == "利润表" and std == "净利润":
                stop_wd = True
                break
        return sub_facts

    for p in seg_pages:
        if stop_tb and stop_wd:
            break
        # 资产负债表已同时取到总资产与负债和权益总计后，不再续扫下一页（防误扫紧邻的母公司资产负债表）
        if sheet_name == "资产负债表":
            got_stds = {x[1] for x in facts}
            if "总资产" in got_stds and "负债和权益总计" in got_stds:
                break
        base_pg = _financial_page(pdf.pages[p])
        txt = base_pg.extract_text() or ""
        u = _detect_unit_cas2001(txt)
        if u is not None:
            mult = u

        # 1) 框线表优先（先在未裁切的整页上抽取，避免 T 字表预裁切把左半最右侧年初数切掉）
        tb_facts = []
        if not stop_tb:
            tb_facts, tb_years, tb_width, is_scf_tb, stop_tb = _extract_from_bordered_tables(
                base_pg, p, sheet_name, report_year, tracker_tb, mult, tb_years, tb_width
            )
            if is_scf_tb:
                any_single_cf = True
            if tb_facts and len(tb_facts) >= 6:
                facts.extend(tb_facts)
                # 若为 T 字资产负债表且框线表仅识别出一侧（例如左侧科目列在框线外，只抽出了右侧负债/权益），
                # 用词坐标补抽缺失侧的科目，绝不覆盖已有框线值
                if sheet_name == "资产负债表":
                    tb_stds = {x[1] for x in tb_facts}
                    _txt_flat = re.sub(r"\s+", "", txt)
                    miss_left = ("总资产" not in tb_stds) and any(k in _txt_flat for k in ("资产总计", "资产合计", "资产总额"))
                    miss_right = ("总负债" not in tb_stds and "负债和权益总计" not in tb_stds) and any(k in _txt_flat for k in ("负债合计", "负债总计"))
                    if miss_left or miss_right:
                        ex_keys = {(x[0], x[1]) for x in facts}
                        sub_pgs_sup = split_t_account_pages(base_pg, "合并" + sheet_name)
                        for sp in sub_pgs_sup:
                            sup_fs = _run_word_page(sp, p, len(sub_pgs_sup) > 1, existing_keys=ex_keys)
                            if sup_fs:
                                facts.extend(sup_fs)
                                ex_keys.update((x[0], x[1]) for x in sup_fs)
                            stop_wd = False
                # 跨页续表顶行偶发缺上边框（如补贴收入落于框线表之外），仅用词坐标补漏缺失科目，绝不覆盖框线值
                if p > seg_pages[0] and not stop_wd and sheet_name in ("利润表", "资产负债表"):
                    ex_keys = {(x[0], x[1]) for x in facts}
                    head_lines = [ln.strip() for ln in txt.splitlines()[:4] if ln.strip()]
                    if any(RESOLVER.has_leaf(sheet_name, _clean_cas2001(ln.split()[0])) for ln in head_lines if ln.split()):
                        sup = _run_word_page(base_pg, p, False, existing_keys=ex_keys)
                        if sup:
                            facts.extend(sup)
                continue

        # 2) 无框线表（或框线表未识别出有效行）→ 回退词坐标标定模式（此时再对 T 字型资产负债表拆左右半页）
        if stop_wd:
            continue
        sub_pgs = split_t_account_pages(base_pg, "合并" + sheet_name) if sheet_name == "资产负债表" else [base_pg]
        for sp in sub_pgs:
            if stop_wd:
                break
            sub_fs = _run_word_page(sp, p, len(sub_pgs) > 1)
            if sub_fs:
                facts.extend(sub_fs)
            if len(sub_pgs) > 1:
                stop_wd = False
        if sheet_name == "资产负债表":
            got_stds = {x[1] for x in facts}
            if "负债和权益总计" in got_stds:
                stop_wd = True

    if sheet_name == "现金流量表":
        cf_yrs = {f[0] for f in facts}
        if len(cf_yrs) == 1 and report_year in cf_yrs:
            any_single_cf = True

    return facts, any_single_cf


class _PdfiumPage:
    """pypdfium2 页面适配层：仅在 pdfplumber 因空加密字典等 PdfminerException 打不开时启用。"""

    def __init__(self, doc, idx, bbox=None):
        self._doc = doc
        self._idx = idx
        pg = doc[idx]
        self._full_w = float(pg.get_width())
        self._full_h = float(pg.get_height())
        self._bbox = bbox or (0.0, 0.0, self._full_w, self._full_h)
        self.width = self._bbox[2] - self._bbox[0]
        self.height = self._bbox[3] - self._bbox[1]
        self.chars = []
        self._words_cache = None

    def crop(self, bbox):
        return _PdfiumPage(self._doc, self._idx, bbox=bbox)

    def extract_tables(self):
        return []

    def extract_words(self, keep_blank_chars=False, use_text_flow=False):
        if self._words_cache is None:
            pg = self._doc[self._idx]
            tp = pg.get_textpage()
            n = tp.count_chars()
            full_s = tp.get_text_range(0, n) if n > 0 else ""
            words = []
            cur = None
            h = self._full_h
            bx0, btop, bx1, bbot = self._bbox
            for i in range(min(n, len(full_s))):
                ch = full_s[i]
                if ch.isspace() or ord(ch) < 32:
                    if cur:
                        words.append(cur)
                        cur = None
                    continue
                l, b, r, t = tp.get_charbox(i)
                top, bot = h - t, h - b
                if r < bx0 or l > bx1 or bot < btop or top > bbot:
                    continue
                if cur and abs(bot - cur["bottom"]) <= 3.5 and -2.0 <= l - cur["x1"] <= 3.8:
                    cur["text"] += ch
                    cur["x1"] = max(cur["x1"], r)
                    cur["top"] = min(cur["top"], top)
                    cur["bottom"] = max(cur["bottom"], bot)
                else:
                    if cur:
                        words.append(cur)
                    cur = {"text": ch, "x0": l, "x1": r, "top": top, "bottom": bot}
            if cur:
                words.append(cur)
            self._words_cache = words
        return self._words_cache

    def extract_text(self):
        if self._bbox == (0.0, 0.0, self._full_w, self._full_h):
            return self._doc[self._idx].get_textpage().get_text_range() or ""
        ws = self.extract_words()
        if not ws:
            return ""
        ws = sorted(ws, key=lambda w: (round(w["top"] / 3.5), w["x0"]))
        lines, cur = [], [ws[0]]
        for w in ws[1:]:
            if abs(w["top"] - cur[0]["top"]) <= 3.5:
                cur.append(w)
            else:
                lines.append(" ".join(x["text"] for x in sorted(cur, key=lambda z: z["x0"])))
                cur = [w]
        lines.append(" ".join(x["text"] for x in sorted(cur, key=lambda z: z["x0"])))
        return "\n".join(lines)


class _PdfiumDoc:
    def __init__(self, path):
        import pypdfium2 as pdfium
        self.path = path
        self._doc = pdfium.PdfDocument(path)
        self.pages = [_PdfiumPage(self._doc, i) for i in range(len(self._doc))]

    def __enter__(self):
        return self

    def __exit__(self, *args):
        try:
            self._doc.close()
        except Exception:
            pass


def _open_pdf_safe(path):
    try:
        return pdfplumber.open(path)
    except Exception:
        return _PdfiumDoc(path)


def parse(path, company=None):
    """解析 CAS 2001 年报三大报表 → (DataFrame, report_lines)"""
    with _open_pdf_safe(path) as pdf:
        loc, all_boundary = locate_cas2001(pdf)
        report_year = _infer_cas2001_year(pdf, loc)
        if report_year is None:
            return pd.DataFrame(columns=["公司"] + PROV_COLS), ["未识别报告年度"]

        src = getattr(pdf, "path", None)
        global_mult = 1
        for ps in loc.values():
            for p in ps[:1]:
                t = (pdftext.text(src, p) if src else None) or (pdf.pages[p].extract_text() or "")
                u = _detect_unit_cas2001(t)
                if u is not None:
                    global_mult = u
                    break

        all_facts = []
        report = []
        cf_single = False
        for sheet_name in ("资产负债表", "利润表", "现金流量表"):
            pages = loc.get(sheet_name) or []
            if not pages:
                report.append(f"{sheet_name}: 未定位到标题")
                continue
            fs, is_scf = _extract_cas2001_sheet(pdf, pages, all_boundary, sheet_name, report_year, global_mult)
            if sheet_name == "现金流量表" and is_scf:
                cf_single = True
            all_facts.extend(fs)
            report.append(f"{sheet_name}: p{[p + 1 for p in pages]} 提取 {len(fs)} 条")

    if not company:
        company = os.path.splitext(os.path.basename(path))[0]
    if not all_facts:
        df = pd.DataFrame(columns=["公司"] + PROV_COLS)
        df.attrs["report_year"] = report_year
        df.attrs["period"] = "FY"
        df.attrs["standard"] = "CAS2001"
        return df, report

    df = pd.DataFrame(all_facts, columns=PROV_COLS)
    df.insert(0, "公司", company)
    df = df.drop_duplicates(subset=["公司", "年度", "标准项目"], keep="first").reset_index(drop=True)
    # 旧准则部分 H 股/中石油系年报将「减：主营业务成本/费用/税金/所得税」以括号负数填列，
    # 若同年「营业收入 > 0」且「营业成本 < 0」且原值为括号格式 `(...)`，统一按 A 股惯例转为正数口径。
    _DEDUCT_ITEMS = {"营业成本", "税金及附加", "销售费用", "管理费用", "营业外支出", "所得税费用"}
    for _y in df["年度"].dropna().unique():
        _m_y = df["年度"] == _y
        _rev = df.loc[_m_y & (df["标准项目"] == "营业收入"), "金额"]
        _cost = df.loc[_m_y & (df["标准项目"] == "营业成本")]
        if len(_rev) and float(_rev.iloc[0]) > 0 and len(_cost):
            _cv = float(_cost["金额"].iloc[0])
            _cr = str(_cost["原值"].iloc[0] or "").strip()
            if _cv < 0 and _cr.startswith("(") and _cr.endswith(")"):
                _mask = (
                    _m_y
                    & df["标准项目"].isin(_DEDUCT_ITEMS)
                    & (df["金额"] < 0)
                    & df["原值"].astype(str).str.strip().str.startswith("(")
                )
                df.loc[_mask, "金额"] = df.loc[_mask, "金额"].abs()
    df.attrs["report_year"] = report_year
    df.attrs["period"] = "FY"
    df.attrs["standard"] = "CAS2001"
    df.attrs["cf_single_year"] = cf_single
    return df, report


def finish(df):
    if df is None or df.empty:
        return df
    attrs = dict(df.attrs)
    df = df.sort_values(["年度", "标准项目"]).reset_index(drop=True)
    df.attrs.update(attrs)
    return df


def validate(df):
    """CAS 2001 专属三大恒等式硬校验 → [(说明, 是否通过, 差额)]"""
    if df is None or df.empty:
        return []
    checks = []
    for y in sorted(df["年度"].dropna().unique()):
        y = int(y)
        sub = df[df["年度"] == y]
        v = {r["标准项目"]: float(r["金额"]) for _, r in sub.iterrows() if pd.notna(r["金额"])}

        if "总资产" in v and "总负债" in v and "所有者权益" in v:
            a, l, e = v["总资产"], v["总负债"], v["所有者权益"]
            mi = v.get("少数股东权益", 0.0)
            unrec_eq = v.get("未确认投资损失_权益", 0.0)
            tol = max(100.0, abs(a) * 1e-4)
            cands = [
                a - (l + mi + e),
                a - (l + e),
                a - (l + mi + e + unrec_eq),
            ]
            diff = min(cands, key=abs)
            checks.append((f"{y} 资产 = 负债 + 少数股东权益 + 权益", abs(diff) <= tol, round(diff, 2)))
        elif "总资产" in v and "负债和权益总计" in v:
            a, le = v["总资产"], v["负债和权益总计"]
            tol = max(100.0, abs(a) * 1e-4)
            diff = a - le
            checks.append((f"{y} 资产总计 = 负债及权益总计", abs(diff) <= tol, round(diff, 2)))

        if "利润总额" in v and "营业利润" in v:
            pt, op = v["利润总额"], v["营业利润"]
            inv = v.get("投资收益", 0.0)
            sub_inc = v.get("补贴收入", 0.0)
            fut = v.get("期货损益", 0.0)
            prior = v.get("以前年度损益调整", 0.0)
            noi = v.get("营业外收入", 0.0)
            noe = v.get("营业外支出", 0.0)
            biz_tax = v.get("税金及附加", 0.0)
            tol = max(100.0, max(abs(pt), abs(op), 1.0) * 5e-4)
            cands = [
                pt - (op + inv + sub_inc + fut + prior + noi - abs(noe)),
                pt - (op + inv + sub_inc + fut + prior + noi - noe),
                pt - (op + inv + sub_inc + fut + prior + noi + noe),
                pt - (op + noi - abs(noe)),
                pt - (op + noi - noe),
                pt - (op + noi + noe),
                pt - (op - abs(biz_tax) + noi - abs(noe)),  # 旧金融企业会计制度：营业税金及附加在营业利润下方扣除
                pt - (op - abs(biz_tax) + noi + noe),
            ]
            diff = min(cands, key=abs)
            checks.append((f"{y} 利润总额 = 营业利润 + 投资/补贴/营业外净额", abs(diff) <= tol, round(diff, 2)))

        if "净利润" in v and "利润总额" in v:
            np_, pt = v["净利润"], v["利润总额"]
            pt_eff = v.get("扣除减值后利润总额", pt)
            imp = v.get("资产减值损失", 0.0)
            tax = v.get("所得税费用", 0.0)
            mi_pl = v.get("少数股东损益", 0.0)
            unrec = v.get("未确认投资损失", 0.0)
            other_adj = v.get("净利润前其他调整", 0.0)
            m_amort = v.get("合并价差摊销", 0.0)
            coop = v.get("应分配合作方利润", 0.0)
            tol = max(100.0, max(abs(pt), abs(pt_eff), abs(np_), 1.0) * 5e-4)
            cands = [
                np_ - (pt - tax - mi_pl + unrec),
                np_ - (pt - tax - mi_pl - unrec),
                np_ - (pt - tax - mi_pl + unrec + other_adj),
                np_ - (pt - tax - mi_pl + unrec - other_adj),
                np_ - (pt - tax - mi_pl - coop + unrec),
                np_ - (pt - tax - mi_pl + coop + unrec),
                np_ - (pt - tax + mi_pl + unrec),
                np_ - (pt - tax + mi_pl - unrec),
                np_ - (pt + tax + mi_pl + unrec),
                np_ - (pt + tax - mi_pl + unrec),
                np_ - (pt - tax - mi_pl + m_amort),
                np_ - (pt - tax - mi_pl - m_amort),
                np_ - (pt - tax),
                np_ - (pt + tax),
                np_ - (pt_eff - tax - mi_pl),
                np_ - (pt_eff - tax),
                np_ - (pt - imp - tax - mi_pl),
                np_ - (pt + imp - tax - mi_pl),
            ]
            diff = min(cands, key=abs)
            checks.append((f"{y} 净利润 = 利润总额 - 所得税 - 少数股东损益", abs(diff) <= tol, round(diff, 2)))

    return checks


def core_checks(df):
    """CAS 2001 核心 5 科目检查：若现金流量表为当年单列（cf_single_year=True），不强求上年经营现金流。"""
    if df is None or df.empty:
        return []
    rep_yr = df.attrs.get("report_year")
    cf_single = bool(df.attrs.get("cf_single_year"))
    out = []
    for y in sorted(df["年度"].dropna().unique()):
        y = int(y)
        have = set(df.loc[(df["年度"] == y) & df["金额"].notna(), "标准项目"])
        if "营业收入" not in have and "营业总收入" in have:
            have.add("营业收入")
        req = ["营业收入", "净利润", "总资产", "总负债", "经营现金流净额"]
        if cf_single and rep_yr is not None and y != int(rep_yr):
            req.remove("经营现金流净额")
        miss = [k for k in req if k not in have]
        out.append((
            f"{y} 核心科目齐全" if not miss else f"{y} 缺少核心科目：{'、'.join(miss)}",
            not miss,
            0.0,
        ))
    return out
