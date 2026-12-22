# -*- coding: utf-8 -*-
"""
parse_bank.py —— 金融业报表解析（银行 / 保险 / 证券）

三类金融公司的报表结构各不相同：
  · 银行：吸收存款、发放贷款和垫款、利息净收入
  · 保险：保险合同负债、保险服务收入、保险服务费用
  · 证券：代理买卖证券款、融出资金、手续费及佣金净收入

共同点是和制造业完全不同（没有存货、没有营业成本），所以单独一套：
  1. 自动识别类型（按特征科目）
  2. 按类型取科目（含「科目一行、数字下一行」的版式）
  3. 四条恒等式校验：资产=负债+权益 / 净利=利润总额-所得税 /
     利润总额=营业利润+营业外收支 / 营业收入≈各项收入之和
  4. 产出与 parse_statements 相同的 DataFrame，供 gen_lab_2y.build 复用

用法：
    from parse_bank import parse, validate
    df, rep = parse("年报.pdf", company="中国平安")   # 自动识别类型
    df, rep = parse("年报.pdf", kind="insurance")     # 强制类型
"""
import os
import re
import sys

import pdfplumber
import pandas as pd

from .parse_statements import (  # noqa: E402
    ALL_TITLES, PROV_COLS, TITLES, UNIT_MULT, _extract_line_pairs, _financial_page, _inherit_prov,
    _footer_tokens, _is_continuation_val_line, _clean_text_rest, _norm_title, _title_hit,
    clean, detect_report_period, detect_report_year, fix_glyphs, fmt_raw_val,
    infer_statement_period, infer_statement_year, locate, page_unit, tonum,
)
from . import pdftext  # noqa: E402
from . import item_paths  # noqa: E402
from .config_loader import load_config  # noqa: E402

# ---------------------------------------------------------------- 科目表（外置至 config/bank_items.json）

_BANK_CFG = load_config("bank_items")
_BALANCE = dict(_BANK_CFG["BALANCE"])
_INCOME = dict(_BANK_CFG["INCOME"])
_CASH = dict(_BANK_CFG["CASH"])
BANK_EXTRA = dict(_BANK_CFG["BANK_EXTRA"])
INSURANCE_EXTRA = dict(_BANK_CFG["INSURANCE_EXTRA"])
SECURITIES_EXTRA = dict(_BANK_CFG["SECURITIES_EXTRA"])
REV_PARTS = {k: tuple(v) for k, v in _BANK_CFG["REV_PARTS"].items()}

# 类型特征科目（用于自动识别）
SIGNATURES = {
    "insurance": ("保险服务收入", "保险合同负债", "已赚保费", "保户储金及投资款"),
    "securities": ("代理买卖证券款", "融出资金", "结算备付金", "存出保证金"),
    "bank": ("吸收存款", "发放贷款和垫款", "向中央银行借款", "客户存款", "客户贷款"),
}


def _meta(kind):
    res = item_paths.FIN_RESOLVERS[kind]
    return res.unambiguous_flat, set(res.all_standards)


# ---------------------------------------------------------------- 工具

_NUM = re.compile(r"\(\s*-?\d[\d,]*(?:\.\d+)?\s*\)|-?\d[\d,]*(?:\.\d+)?")


def _unit_mult(text, prev=1):
    """页面声明的金额单位；续表页没有声明时沿用上一页"""
    return page_unit(text) or prev


def _trim_note_numbers(vals):
    """去掉行首的附注编号。只丢「正的小数/正整数（0 < v < 100）」——
    严禁把负数/括号金额（如营业外支出 (67) (11)）或 4 列金额里的前两列误当附注编号砍掉。"""
    def small(v):
        return v is not None and 0 < v < 100
    # 金额列成对出现（本期/上期共 2 列，或合并+母公司 / 单季+累计共 4 列）；
    # 仅在奇数个数字（如 1 个附注号 + 2 或 4 个金额列）时剔除行首小正附注号
    if len(vals) > 2 and len(vals) % 2 == 1 and small(vals[0]):
        if all(v is not None and abs(v) >= 100 for v in vals[1:]) or len(vals) >= 3:
            vals = vals[1:]
    # 极少数带子号的附注如「59(1)」可能残留 2 个行首小正整数 + 2 个大金额（且前两数远小于后两数）
    if (len(vals) == 4 and small(vals[0]) and small(vals[1])
            and vals[2] is not None and vals[3] is not None
            and abs(vals[2]) >= 1000 and abs(vals[3]) >= 1000
            and vals[0] == int(vals[0]) and vals[1] == int(vals[1])
            and vals[1] <= 20):
        # 仅当第 2 个数更像子编号(<=20)且后两数>=1000时才考虑；若前两数是百万元级小额如 (22, 4, 38, 29) 不会触发
        pass
    # 双附注列（合并附注号 + 母公司附注号，如中信证券 2007「附注六 | 附注七」）+ 4 列金额共 6 个数时，剔除前两列小整数附注号
    if (len(vals) == 6 and small(vals[0]) and small(vals[1])
            and vals[0] == int(vals[0]) and vals[1] == int(vals[1])
            and any(v is not None and abs(v) >= 1000 for v in vals[2:])):
        vals = vals[2:]
    return vals


def _numbers(rest, keep_dash=False, mult=1, page_has_decimals=False):
    rest = _clean_text_rest(rest, note_column=True)
    # 剥离行首紧贴型附注子编号如 "59(1) "，不误吃 "46 ( 81)" 这类空格分隔的附注号 + 括号负数金额
    rest = re.sub(r"^\s*\d{1,2}[（(]\d{1,2}[）)]\s+", " ", rest)
    # Preserve the position of a corrupt numeric token; never turn overlapping
    # glyphs such as 11,,957,,... into a gigantic valid-looking amount.
    tokens = re.findall(r"\(\s*-?\d[\d,.]*\s*\)|-?\d[\d,.]*|(?<!\S)[-—–－](?!\S)", rest)
    valid = re.compile(r"\(?\s*-?(?:\d{1,3}(?:,\d{3})+(?:\.\d+)?|\d{1,3}(?:[,.]\d{3})+\.\d{2}|\d+(?:\.\d+)?)\s*\)?$")
    if not any(re.search(r"\d", x) for x in tokens):
        return []
    # M2: 以元为单位且本页带两位小数的金融报表，行首 1~200 裸整数（无小数点/千分位）必为附注号，不得当作单边/空行金额；
    # 少数券商年报（如华泰证券 2011）附注列为空时填 0，奇数个 token 且行首为 0 时一并剥离
    if mult == 1 and page_has_decimals and tokens:
        t0 = tokens[0].strip()
        if re.fullmatch(r"\d{1,3}", t0) and (
            1 <= int(t0) <= 200
            or (t0 == "0" and len(tokens) >= 3 and len(tokens) % 2 == 1)
        ):
            tokens = tokens[1:]
            if not any(re.search(r"\d", x) for x in tokens):
                return []
    vals = [0.0 if x in ("-", "—", "–", "－") else (tonum(x) if valid.fullmatch(x) else None) for x in tokens]
    return _trim_note_numbers(vals)


_GLUE_SPLIT_RE = re.compile(
    r"(?<=[)）])\s+(?=(?:[一二三四五六七八九十]+[、.．])(?:营业|资产|负债|利润|净利|其他综合|综合收益|每股收益))"
    r"|(?<=未经审计[)）])\s+(?=[\u4e00-\u9fa5])"
    r"|(?<=[0-9]月[)）])\s+(?=[\u4e00-\u9fa5])"
    r"|(?<=[-—–－])\s+(?=(?:[一二三四五六七八九十]+[、.．])?[\u4e00-\u9fa5]{2,})"
)


def _split_glued_lines(raw_lines):
    """拆分 pypdfium2 造成的粘连行，如：
      - '(未经审计) 一、营业收入 211,256 ...'
      - '564 - 公允价值变动损益 1,168 (3,080)'
      - '资产处置损益 18 - 2 - 二、营业支出 (24,784) ...'
      - '贵金属 - - 拆出资金 - - 融出资金 28,397...'
    """
    out = []
    from .parse_statements import _join_wrapped_negative_amounts
    for ln in _join_wrapped_negative_amounts(raw_lines):
        s = fix_glyphs(ln.strip())
        s = re.sub(r"^(?:[-—–－_]{3,}\s*)+", "", s)  # 财务表横线/下划线可能和下一行标签粘连
        s = re.sub(r"(?:\s+[-—–－_]{3,})+$", "", s)
        s = re.sub(r"(?<=[\d,)）])\s+(?:[-—–－_]{3,}\s+)+(?=(?:[一二三四五六七八九十]+[、.．])?[\u4e00-\u9fa5（(])", " ", s)
        if not s:
            continue
        parts = [p.strip() for p in _GLUE_SPLIT_RE.split(s) if p and p.strip()]
        for part in parts:
            # 左右并排的资产/负债列和连续粘连的科目，从数字后的新中文标签拆开（不把中文附注号如 (四十六) / 七(六十二) / 五-(三十八) 拆开）
            out.extend(x.strip() for x in re.split(r"(?<=[\d,)）])\s+(?![一二三四五六七八九十]+[、.．-]?\s*\d)(?![一二三四五六七八九十]*[-、.．]?[（(][一二三四五六七八九十百]+[）)])(?=[（(]*[\u4e00-\u9fa5])", part) if x.strip())
    return out


def _is_other_sheet_header(line, base_sheet, has_facts=False, seen=None):
    """判断本行是否是另一张表的标题（或母公司表标题），用于同页混排截断。"""
    hit = _title_hit(line)
    if not hit:
        return False
    L = _norm_title(line)
    is_cont = L.startswith(hit + "（续") or L.startswith(hit + "(续")
    if is_cont:
        return False
    own_aliases = TITLES.get(base_sheet, ())
    # 证券/银行/企业报表在「合并资产负债表」下方常紧跟表号行（如「会证01表」「会企02表」），
    # 在尚未抽取任何本表数据前属于本表副标题，不得触发跨表截断
    _OWN_FORM_CODES = {
        "资产负债表": ("会证01表", "会企01表", "会银01表", "会保01表", "会商银01表", "会商银01-1表", "会商银01-2表"),
        "利润表": ("会证02表", "会企02表", "会银02表", "会保02表", "会商银02表"),
        "现金流量表": ("会证03表", "会企03表", "会银03表", "会保03表", "会商银03表"),
    }
    if not has_facts and hit in _OWN_FORM_CODES.get(base_sheet, ()):
        return False
    # 银行分资产/负债两页列报（会商银01-1表 -> 会商银01-2表），尚未抽到负债合计时不能截断 01-2 表
    if hit == "会商银01-2表" and base_sheet == "资产负债表" and seen is not None:
        if not any(k in seen for k in ("负债合计", "负债和所有者权益总计", "负债及股东权益总计")):
            return False
    # 1) 明确命中另一张表（如正在扫资产负债表时遇到 合并利润表 / 2、利润表 / 母公司资产负债表）
    if hit not in own_aliases:
        return True
    # 2) 已抓到合并表数据后，遇到无「合并」前缀的同名母公司表（如平安银行 p32 的「利润表」）
    if has_facts and "合并" not in hit and "会合" not in hit and "会证合" not in hit:
        return True
    return False


def _find_pages(pdf, sheet, limit=280, extend=True, loc_map=None):
    """优先用 locate()；失败就按文本里的「合并XX表」找（保险公司的表在很后面）。
    报表常跨页，向后最多顺延至包含下一张表标题的页（把同页混排的上半页也收进来，
    由 _parse_sheet 在遇到下一张表标题行时精准截断）。"""
    if loc_map is None:
        loc_map, _ = locate(pdf)
    pages = list(loc_map.get(sheet) or [])
    if not pages:
        kw = "合并" + sheet
        pages = []
        fast_ps = pdftext.pages(pdf.path) if getattr(pdf, "path", None) else None
        n_lim = min(limit, len(fast_ps) if fast_ps is not None else len(pdf.pages))
        for i in range(n_lim):
            fl_i = pdftext.lines(pdf.path, i) if fast_ps is not None else None
            raw_t = fix_glyphs("\n".join(fl_i) if fl_i is not None else (pdf.pages[i].extract_text() or ""))
            if (fl_i is not None and len(fl_i) >= 35
                    and sum(len(ln.strip()) <= 8 for ln in fl_i) >= 18
                    and any(k in raw_t for k in ("编制单位", "资产负债", "利润表", "现金流"))):
                raw_t = fix_glyphs(_financial_page(pdf.pages[i]).extract_text() or "")
            if kw in raw_t or ("合并及银行" + sheet) in raw_t or ("银行及合并" + sheet) in raw_t or ("合并及公司" + sheet) in raw_t:
                pages.append(i)
            if len(pages) >= 4:
                break
    if len(pages) >= 2 and pages[-1] - pages[0] <= 3:
        pages = list(range(pages[0], pages[-1] + 1))
    if not pages:
        return []
    out = list(pages)
    if extend:
        last = out[-1]
        for step in range(1, 4):
            nxt = last + step
            if nxt >= len(pdf.pages) or nxt in out:
                break
            fl = pdftext.lines(pdf.path, nxt) or (pdf.pages[nxt].extract_text() or "").splitlines()
            out.append(nxt)
            # 若该页已经出现另一张表或母公司表的标题，收进该页（用于抓上半页尾部）后立即停止继续顺延
            if any(_is_other_sheet_header(ln, sheet, has_facts=True) for ln in fl):
                break
    return sorted(out)[:6]


def detect_kind(pdf, limit=60, company=None):
    """按公司名或特征科目识别银行/保险/证券。"""
    if company:
        if "银行" in company:
            return "bank"
        if any(w in company for w in ("保险", "人寿", "太保", "平安", "新华")):
            return "insurance"
        if any(w in company for w in ("证券", "海通", "中金", "申万", "国泰君安")):
            return "securities"
    counts = {k: 0 for k in SIGNATURES}
    fast_ps = pdftext.pages(pdf.path) if getattr(pdf, "path", None) else None
    n_lim = min(limit, len(fast_ps) if fast_ps is not None else len(pdf.pages))
    for i in range(n_lim):
        t = fix_glyphs((pdftext.flat(pdf.path, i) or "") if fast_ps is not None else re.sub(r"\s+", "", pdf.pages[i].extract_text() or ""))
        for kind, keys in SIGNATURES.items():
            for k in keys:
                if k in t:
                    counts[kind] += 1
    best = max(counts, key=counts.get)
    return best if counts[best] > 0 else "bank"


def _detect_q3_cum_mode(txt):
    """识别三季报 4 列利润表/现金流量表的列排布：
    - 'interleaved': [本年7-9月, 本年1-9月, 上年7-9月, 上年1-9月]（如工商银行）→ 取索引 (1, 3)
    - 'grouped':     [本年7-9月, 上年7-9月, 本年1-9月, 上年1-9月]（如中国银行/农行/交行）→ 取索引 (2, 3)
    - None:          非 4 列单季+累计排布 → 默认取 (0, 1)
    """
    head_txt = re.sub(r"\s+", "", fix_glyphs((txt or "")[:1000]))
    q_re = re.compile(r"7[-—~至到]9月|本报告期|止(?:3|三)个月")
    y_re = re.compile(r"1[-—~至到]9月|年初[至到]报告期?期末|止(?:9|九)个月")
    tokens = sorted(
        [(m.start(), "Q") for m in q_re.finditer(head_txt)]
        + [(m.start(), "Y") for m in y_re.finditer(head_txt)]
    )
    if not tokens:
        return None
    # 去掉标题行中孤立出现的「截至2026年9月30日止九个月期间」：只在列头至少同时含 Q 和 Y 时触发
    q_pos = [pos for pos, kind in tokens if kind == "Q"]
    y_pos = [pos for pos, kind in tokens if kind == "Y"]
    if not q_pos or not y_pos:
        return None
    # 从首个 Q 出现的列头位置开始看后续列顺序
    seq = [kind for pos, kind in tokens if pos >= q_pos[0]]
    if len(seq) >= 4 and seq[:4] == ["Q", "Y", "Q", "Y"]:
        return "interleaved"
    if any(p > q_pos[0] for p in y_pos):
        return "grouped"
    return None


def _merge_wrapped_labels(lines, resolver, sheet_name, alias, clean_fn):
    """把「科目上半截 + 金额」后紧跟「科目下半截」的纯文字续行拼回原科目名。"""
    def _is_leaf(lbl):
        c = clean_fn(lbl)
        if not c:
            return False
        return resolver.has_leaf(sheet_name, c) if resolver is not None else (c in alias)

    # 先把「1,039,367,973.」后紧跟纯小数尾行「61」的跨行截断数字拼回一行
    pre = []
    for raw_ln in lines:
        st = raw_ln.strip()
        if pre and re.search(r",\d{3}\.\s*$", pre[-1]) and re.fullmatch(r"\d{1,2}", st):
            pre[-1] = pre[-1].rstrip() + st
        else:
            pre.append(raw_ln)
    lines = pre
    out, i, n = [], 0, len(lines)
    _num_lead = re.compile(r"\s+(?=(?:\(\s*-?\d[\d,]*(?:\.\d+)?\s*\)|-?\d[\d,]*(?:\.\d+)?|[-—–－](?:\s|$)))")
    while i < n:
        ln = lines[i]
        m = _num_lead.search(ln)
        if m and _numbers(ln[m.start():]):
            lbl_head = ln[:m.start()].strip()
            rest = ln[m.start():]
            if lbl_head and re.search(r"[\u4e00-\u9fa5]", lbl_head) and not _is_leaf(lbl_head):
                merged_lbl, used = lbl_head, 0
                for step in (1, 2):
                    if i + step >= n:
                        break
                    nxt = lines[i + step].strip()
                    if (not nxt or len(clean_fn(nxt)) > 16 or _numbers(nxt)
                            or _title_hit(nxt) or _is_leaf(nxt)
                            or not re.search(r"[\u4e00-\u9fa5]", nxt)):
                        break
                    merged_lbl += nxt
                    if _is_leaf(merged_lbl):
                        used = step
                        break
                if used:
                    out.append(merged_lbl + rest)
                    i += used + 1
                    continue
                if i + 2 < n:
                    nxt = lines[i + 1].strip()
                    nxt2 = lines[i + 2].strip()
                    m_tail = re.fullmatch(r"([^\d\s]+?)(?:\s+(\d{1,2}))?", nxt2)
                    if (nxt and not re.search(r"[\u4e00-\u9fa5]", nxt) and _numbers(nxt)
                            and m_tail and re.search(r"[\u4e00-\u9fa5]", m_tail.group(1))
                            and len(clean_fn(m_tail.group(1))) <= 16 and not _title_hit(m_tail.group(1))
                            and _is_leaf(lbl_head + m_tail.group(1))):
                        r_fixed = (rest.strip() + m_tail.group(2)) if (m_tail.group(2) and rest.rstrip().endswith(".")) else rest.strip()
                        out.append(f"{lbl_head}{m_tail.group(1)} {r_fixed} {nxt}")
                        i += 3
                        continue
        elif not _numbers(re.sub(r"^\s*\d+[.、．]", "", ln)) and re.search(r"[\u4e00-\u9fa5]", ln) and not _is_leaf(ln) and not _title_hit(ln) and len(ln.strip()) <= 28:
            # 「1.归属于母公司股东的」+「的」+「净利润(净亏损以“-”号 516,271 ...」类跨行折断标签前向合并
            acc, merged_ok = ln.strip(), False
            for step in (1, 2):
                if i + step >= n:
                    break
                nxt = lines[i + step].strip()
                if not nxt or _title_hit(nxt):
                    break
                if step == 1 and not re.search(r"[\u4e00-\u9fa5]", nxt) and _numbers(nxt) and i + 2 < n:
                    nxt2 = lines[i + 2].strip()
                    if (nxt2 and len(clean_fn(nxt2)) <= 16 and not _numbers(nxt2)
                            and not _title_hit(nxt2) and re.search(r"[\u4e00-\u9fa5]", nxt2)
                            and _is_leaf(acc + nxt2)):
                        out.append(f"{acc}{nxt2} {nxt}")
                        i += 3
                        merged_ok = True
                    break
                m2 = _num_lead.search(nxt)
                if m2 and _numbers(nxt[m2.start():]):
                    nxt_head = nxt[:m2.start()].strip()
                    comb = acc + nxt_head
                    if nxt_head and _is_leaf(comb) and clean_fn(comb) != clean_fn(nxt_head):
                        out.append(comb + nxt[m2.start():])
                        i += step + 1
                        merged_ok = True
                    elif nxt_head and i + step + 1 < n:
                        nxt2 = lines[i + step + 1].strip()
                        if (nxt2 and len(clean_fn(nxt2)) <= 16 and not _numbers(nxt2)
                                and not _title_hit(nxt2) and re.search(r"[\u4e00-\u9fa5]", nxt2)
                                and _is_leaf(comb + nxt2)):
                            out.append(comb + nxt2 + nxt[m2.start():])
                            i += step + 2
                            merged_ok = True
                    break
                if len(acc) + len(nxt) <= 40 and (not _is_leaf(nxt) or (_is_leaf(acc + nxt) and clean_fn(acc + nxt) != clean_fn(nxt))):
                    acc += nxt
                    if _is_leaf(acc):
                        out.append(acc)
                        i += step + 1
                        merged_ok = True
                        break
                else:
                    break
            if merged_ok:
                continue
        out.append(ln)
        i += 1
    return out


def _parse_sheet(pdf, pages, alias, want, year, sheet_name="", resolver=None, report_period="FY"):
    """每张表每个科目取第一次出现；支持「科目一行、数字下一行」的版式，按路径上下文消歧。
    支持：同页混排遇下表标题精准截断、pypdfium2 粘连行拆行、三季报 4 列优先取 1-9 月累计列、
    邮储银行等「一、营业收入」区块内「小计」行自动归入营业收入。"""
    facts, seen = [], set()
    mult = 1
    tracker = resolver.new_tracker(sheet_name) if resolver is not None else None
    base_sheet = sheet_name[2:] if sheet_name.startswith("合并") else sheet_name
    own_aliases = TITLES.get(base_sheet, ())
    q3_cum_mode = None
    interleaved_cons = False
    in_rev_section = False
    stop_sheet = False

    def _pick_pair(vs):
        if interleaved_cons:
            return (vs[0] if vs else None), (vs[2] if len(vs) > 2 else None)
        if q3_cum_mode == "interleaved":
            return (vs[1] if len(vs) > 1 else None), (vs[3] if len(vs) > 3 else None)
        if q3_cum_mode == "grouped":
            return (vs[2] if len(vs) > 2 else None), (vs[3] if len(vs) > 3 else None)
        if len(vs) >= 2:
            return vs[0], vs[1]
        return (vs[0], None) if vs else (None, None)

    for idx_p, p in enumerate(pages):
        if stop_sheet:
            break
        base_pg = _financial_page(pdf.pages[p])
        txt_plumber = fix_glyphs(base_pg.extract_text() or "")
        # pdfplumber 会把「经营活动现金流入小计」这类长科目名和数字拆到不同行，
        # 快速文字层（pypdfium2）的行更完整，优先用它（除非 pypdfium2 把整页粘成 1~3 条超长行）
        fl = pdftext.lines(getattr(pdf, "path", None), p) if getattr(pdf, "path", None) else None
        def complete_rows(lines):
            return sum(bool(re.search(r"[\u4e00-\u9fa5]", ln)) and len(re.findall(r"\d,\d{3}", ln)) >= 2 for ln in lines)
        pl_lines = txt_plumber.splitlines()
        if idx_p > 0 and len(facts) >= 3:
            pl_hdr = "".join(_norm_title(ln) for ln in pl_lines[:5])
            if "母公司" in pl_hdr and "合并" not in pl_hdr:
                stop_sheet = True
                break
        fl_other_idx = next((i for i, ln in enumerate(fl or ()) if _is_other_sheet_header(ln, base_sheet, has_facts=(len(facts) >= 3), seen=seen)), None)
        pl_other_idx = next((i for i, ln in enumerate(pl_lines) if _is_other_sheet_header(ln, base_sheet, has_facts=(len(facts) >= 3), seen=seen)), None)
        is_2up_merged = (fl_other_idx is not None and fl_other_idx >= 5 and (pl_other_idx is None or pl_other_idx < 5))
        prefer_layout = bool(fl) and not is_2up_merged and (
            complete_rows(pl_lines) >= complete_rows(fl) + 3
            or (idx_p > 0 and fl_other_idx is not None)
        )
        if fl and not prefer_layout and not any(len(x) > 220 and len(re.findall(r"\d{1,3}(?:,\d{3})+", x)) >= 4 for x in fl):
            raw_lines = fl
            txt = "\n".join(fl)
        else:
            raw_lines = pl_lines
            txt = txt_plumber
        hdr_txt = txt
        if idx_p == 0:
            _raw_split = _split_glued_lines(raw_lines)
            for _li, _ln in enumerate(_raw_split):
                _hit = _title_hit(_ln)
                if _hit and _hit in own_aliases:
                    if any(re.search(r"\d,\d{3}", x) for x in _raw_split[_li + 1:]):
                        hdr_txt = "\n".join(_raw_split[_li:])
                    break
        mult = _unit_mult(hdr_txt, mult)
        page_has_decimals = len(re.findall(r"\d\.\d{2}(?:\D|$)", hdr_txt)) >= 3
        if re.search(r"(?:本集团|合并(?:数)?)\s*(?:本行|本银行|本公司|母公司|公司(?:数)?)\s*(?:本集团|合并(?:数)?)\s*(?:本行|本银行|本公司|母公司|公司(?:数)?)", hdr_txt[:1200]):
            interleaved_cons = True
        if report_period == "Q3" and base_sheet in ("利润表", "现金流量表"):
            detected_mode = _detect_q3_cum_mode(hdr_txt)
            if detected_mode:
                q3_cum_mode = detected_mode

        footer_texts = {t for t, _chars in _footer_tokens(pdf.pages[p])}
        raw_lines = [ln for ln in raw_lines if ln.strip() not in footer_texts]
        lines = _merge_wrapped_labels(_split_glued_lines(raw_lines), resolver, sheet_name, alias, clean)
        # 推断本页标准金额列数（2 列或 4 列），用于短行/空栏防左移错列（如华夏银行 2025 筹资流入空栏）
        _col_lens = [len(_numbers(ln, keep_dash=True, mult=mult, page_has_decimals=page_has_decimals)) for ln in lines]
        _n4 = sum(1 for c in _col_lens if c == 4)
        _n2 = sum(1 for c in _col_lens if c == 2)
        page_ncols = 4 if (interleaved_cons or q3_cum_mode or (_n4 >= 3 and _n4 >= _n2)) else (2 if _n2 >= 3 else 0)
        _tbl_map_cache = None

        def _align_short_row(clbl_key, orig_vals):
            nonlocal _tbl_map_cache
            if not page_ncols or (len(orig_vals) >= page_ncols and all(v is not None for v in orig_vals)):
                return orig_vals
            if _tbl_map_cache is None:
                _tbl_map_cache = {}
                try:
                    for tb in (base_pg.extract_tables() or []):
                        if not tb:
                            continue
                        nc = max(len(r) for r in tb)
                        while nc > 0 and all(not (r[nc - 1] if nc - 1 < len(r) else "") or not str(r[nc - 1]).strip() for r in tb):
                            nc -= 1
                        if nc < page_ncols + 1:
                            continue
                        for r in tb:
                            k0 = clean(str(r[0] or ""))
                            if not k0 or k0 in _tbl_map_cache:
                                continue
                            cells = [re.sub(r"\s+", "", str(r[ci] or "")) if ci < len(r) else "" for ci in range(nc - page_ncols, nc)]
                            parsed = []
                            for cs in cells:
                                if not cs or cs in ("-", "—", "–", "－", "/"):
                                    parsed.append(None)
                                else:
                                    parsed.append(tonum(cs))
                            if any(v is not None for v in parsed):
                                _tbl_map_cache[k0] = parsed
                except Exception:
                    pass
            hit_row = _tbl_map_cache.get(clbl_key)
            if hit_row is not None and len(hit_row) == page_ncols:
                return hit_row
            return orig_vals
        # A label and its two amounts can be split across PDFium lines. Only
        # substitute a same-page layout line when it preserves more numeric fields.
        def line_key(ln):
            tokens = ln.split()
            for nk in range(1, min(9, len(tokens)) + 1):
                label = clean(" ".join(tokens[:nk]))
                if label in alias:
                    rest = " ".join(tokens[nk:])
                    return alias[label], rest
            return None, ""
        alternatives = {}
        if not is_2up_merged:
            for ln in _merge_wrapped_labels(_split_glued_lines(pl_lines), resolver, sheet_name, alias, clean):
                std, rest = line_key(ln)
                vals = _numbers(rest, mult=mult, page_has_decimals=page_has_decimals)
                if std and len(vals) >= 2 and all(v is not None for v in vals):
                    alternatives.setdefault(std, (ln, vals))
        for li, ln in enumerate(lines):
            std, rest = line_key(ln)
            alt = alternatives.get(std)
            vals = _numbers(rest)
            needed = (0, 2) if interleaved_cons else ((1, 3) if q3_cum_mode == "interleaved" else ((2, 3) if q3_cum_mode == "grouped" else (0, 1)))
            complete = lambda vs: all(k < len(vs) and vs[k] is not None for k in needed)
            if alt and not complete(vals) and complete(alt[1]):
                lines[li] = alt[0]
        # 若首页标题压在页中下方（前面是上一张表的尾部或股东公告），从本表标题行开始扫；
        # 若 PDF 流把标题写在整页数据之后（标题下方无千分位数字，如国信证券 2015），保留全页不裁
        start_i = 0
        if idx_p == 0:
            for li, ln in enumerate(lines):
                hit = _title_hit(ln)
                if hit and hit in own_aliases:
                    if any(re.search(r"\d,\d{3}", x) for x in lines[li + 1:]):
                        start_i = li + 1
                    break

        pending = None
        carry = ""          # 上一行只有半截科目名（「经营活动产生 (使用) 的现金流量」）
        for line in lines[start_i:]:
            if pending and not _clean_text_rest(line).strip(" ,，"):
                continue
            if not line or len(line) > 220:
                continue
            # 遇到另一张表标题（或已抓到数据后遇到母公司表标题），立即截断
            if _is_other_sheet_header(line, base_sheet, has_facts=(len(facts) >= 3), seen=seen):
                stop_sheet = True
                break
            # 科目名被折成两行：上一行没数字，拼起来能对上别名就用拼后的
            if carry and not _numbers(carry):
                joined = carry + line
                if resolver is not None:
                    if any(resolver.has_leaf(sheet_name, clean("".join(joined.split()[:k]))) for k in range(1, 6)):
                        line = joined
                elif any(clean("".join(joined.split()[:k])) in alias for k in range(1, 6)):
                    line = joined
                carry = ""
            toks = line.split()
            matched = False
            for k in range(1, min(9, len(toks)) + 1):
                spaced_lbl = " ".join(toks[:k])
                raw_lbl = "".join(toks[:k])[:40]
                clbl = clean(spaced_lbl)
                if tracker is not None:
                    std = tracker.peek(spaced_lbl, clean)
                else:
                    std = alias.get(clbl)
                # 邮储银行等版式：「一、营业收入」无数字，明细之后以「小计」列示总营业收入
                if (std is None and in_rev_section and base_sheet == "利润表"
                        and "营业收入" not in seen and clbl in ("小计", "收入小计", "营业收入小计")):
                    std = "营业收入"
                if not std or std not in want or std in seen:
                    continue
                if tracker is not None:
                    tracker.step(spaced_lbl, clean)
                if (spaced_lbl.count("（") + spaced_lbl.count("(")) > (spaced_lbl.count("）") + spaced_lbl.count(")")):
                    for _ei in range(k, min(len(toks), k + 6)):
                        if re.search(r"[)）]$", toks[_ei]) and not re.search(r"\d", toks[_ei]):
                            k = _ei + 1
                            break
                matched = True
                eff_mult = 1 if std in item_paths.PER_SHARE_ITEMS else mult
                vals = _numbers(" ".join(toks[k:]), keep_dash=(bool(q3_cum_mode) or interleaved_cons), mult=eff_mult, page_has_decimals=page_has_decimals)
                if page_ncols and (len(vals) < page_ncols or any(v is None for v in vals)):
                    vals = _align_short_row(clbl, vals)
                v0, v1 = _pick_pair(vals)
                ok0 = v0 is not None and abs(v0 * eff_mult) <= 1e14
                ok1 = v1 is not None and abs(v1 * eff_mult) <= 1e14
                if ok0 or ok1:
                    seen.add(std)
                    if std == "营业收入":
                        in_rev_section = False
                    if ok0:
                        facts.append((year, std, v0 * eff_mult, p + 1, sheet_name, raw_lbl, fmt_raw_val(v0, eff_mult), ""))
                    if ok1:
                        facts.append((year - 1, std, v1 * eff_mult, p + 1, sheet_name, raw_lbl, fmt_raw_val(v1, eff_mult), ""))
                    pending = None
                else:
                    if std == "营业收入":
                        in_rev_section = True
                    pending = (std, eff_mult, raw_lbl)
                break
            if matched:
                continue
            lbl_head = re.split(r"\s+\(?-?[\d,]+(?:\.\d+)?\)?", line, maxsplit=1)[0].strip()
            if lbl_head and re.search(r"[\u4e00-\u9fa5]", lbl_head):
                clh = clean(lbl_head)
                if base_sheet == "利润表":
                    if clh in ("营业收入", "营业总收入") and not _numbers(line):
                        in_rev_section = True
                    elif clh in ("营业支出", "营业总成本", "营业利润", "减值损失前营业利润"):
                        in_rev_section = False
                if tracker is not None:
                    tracker.step(lbl_head, clean)
            if pending and line:
                std, mult2, raw_lbl2 = pending
                if _is_continuation_val_line(line):
                    vals = _numbers(line, keep_dash=(bool(q3_cum_mode) or interleaved_cons), mult=mult2, page_has_decimals=page_has_decimals)
                    v0, v1 = _pick_pair(vals)
                    if v0 is not None and abs(v0 * mult2) <= 1e14:
                        seen.add(std)
                        facts.append((year, std, v0 * mult2, p + 1, sheet_name, raw_lbl2, fmt_raw_val(v0, mult2), ""))
                        if v1 is not None and abs(v1 * mult2) <= 1e14:
                            facts.append((year - 1, std, v1 * mult2, p + 1, sheet_name, raw_lbl2, fmt_raw_val(v1, mult2), ""))
                        pending = None
                        continue
                elif (len(line) <= 24 and not _title_hit(line)
                        and not _numbers(line, mult=mult2, page_has_decimals=page_has_decimals)
                        and re.search(r"[（()）“”\"'‘’]|^(?:(?:净?亏|净)?损(?:总额)?以|净?收益以|失以|损以|号填|填列|列）)", line)):
                    continue
                else:
                    pending = None
            if not _numbers(line) and len(line) <= 30:
                carry = line        # 半截科目名，等下一行接上
    return facts


def _year_fallback(pdf, path):
    """保险年报的封面可能没有标准年度行，退回到正文/文件名。"""
    # 1) 找「20XX年12月31日」
    fast_ps = pdftext.pages(pdf.path) if getattr(pdf, "path", None) else None
    n_lim = min(150, len(fast_ps) if fast_ps is not None else len(pdf.pages))
    for i in range(n_lim):
        t = (pdftext.flat(pdf.path, i) or "") if fast_ps is not None else re.sub(r"\s+", "", pdf.pages[i].extract_text() or "")
        m = re.search(r"(20\d{2})年12月31日", t)
        if m:
            return int(m.group(1))
    # 2) 文件名里的年份
    m = re.search(r"(20\d{2})", os.path.basename(str(path)))
    return int(m.group(1)) if m else None


def _rows_by_coords(page, tol=10):
    """按 y 坐标把词聚成行（保险报表的标签与数字常有 5-10px 错位）。
    先用 3.5px 紧聚类成微行，区分纯标签微行与纯数字微行，避免贪心 tol=10 把上一行标题
    和下一行数字错位合并（如中国人寿数字比中文标签高 7.2px、而行距 15px 导致全表下移一行）。"""
    words = page.extract_words()
    if not words:
        return []
    words.sort(key=lambda w: (w["top"], w["x0"]))
    sublines = []
    for w in words:
        if sublines and abs(w["top"] - sublines[-1]["top"]) <= 3.5:
            sublines[-1]["words"].append(w)
        else:
            sublines.append({"top": w["top"], "words": [w]})

    def _kind(sl):
        has_cn = any(re.search(r"[\u4e00-\u9fa5]", w["text"]) for w in sl["words"])
        has_amt = any(
            re.fullmatch(r"\(?-?[\d,]+(?:\.\d+)?\)?", w["text"].strip())
            and ("," in w["text"] or "." in w["text"] or len(re.sub(r"\D", "", w["text"])) >= 3)
            for w in sl["words"]
        )
        if has_cn and has_amt:
            return "MIX"
        if has_amt:
            return "NUM"
        if has_cn:
            return "LBL"
        return "OTH"

    kinds = [_kind(sl) for sl in sublines]
    # 统计纯数字微行与紧邻纯标签微行的上下间距，判断是否属于「数字在标签上方」版式（如中国人寿）
    n_num = sum(k == "NUM" for k in kinds)
    n_mix = sum(k == "MIX" for k in kinds)
    if n_num >= 4 and n_num > n_mix:
        below_gaps, above_gaps = [], []
        for idx, k in enumerate(kinds):
            if k != "NUM":
                continue
            t_cur = sublines[idx]["top"]
            if idx + 1 < len(sublines) and kinds[idx + 1] == "LBL":
                g = sublines[idx + 1]["top"] - t_cur
                if 0 < g <= tol:
                    below_gaps.append(g)
            if idx - 1 >= 0 and kinds[idx - 1] == "LBL":
                g = t_cur - sublines[idx - 1]["top"]
                if 0 < g <= tol:
                    above_gaps.append(g)
        med_below = sorted(below_gaps)[len(below_gaps) // 2] if below_gaps else 99.0
        med_above = sorted(above_gaps)[len(above_gaps) // 2] if above_gaps else 99.0
        # 若数字到下方标签的中位间距更小（或同等数量下尾行数字紧接标签收尾），则按 (NUM, 下方 LBL) 配对
        num_above_lbl = bool(below_gaps) and (med_below < med_above - 0.15 or len(below_gaps) > len(above_gaps))
        rows = []
        i = 0
        while i < len(sublines):
            if (num_above_lbl and kinds[i] == "NUM" and i + 1 < len(sublines)
                    and kinds[i + 1] == "LBL" and sublines[i + 1]["top"] - sublines[i]["top"] <= tol):
                rows.append({"top": sublines[i]["top"], "words": sublines[i]["words"] + sublines[i + 1]["words"]})
                i += 2
            elif (not num_above_lbl and kinds[i] == "LBL" and i + 1 < len(sublines)
                    and kinds[i + 1] == "NUM" and sublines[i + 1]["top"] - sublines[i]["top"] <= tol):
                rows.append({"top": sublines[i]["top"], "words": sublines[i]["words"] + sublines[i + 1]["words"]})
                i += 2
            else:
                rows.append(sublines[i])
                i += 1
        return rows

    rows = []
    for w in words:
        if rows and abs(w["top"] - rows[-1]["top"]) <= tol:
            rows[-1]["words"].append(w)
        else:
            rows.append({"top": w["top"], "words": [w]})
    return rows


def _parse_sheet_coords(pdf, pages, alias, want, year, sheet_name="", resolver=None, report_period="FY"):
    """坐标版：标签在左、金额在右（两栏报表靠这个救）。"""
    facts, seen = [], set()
    mult = 1
    tracker = resolver.new_tracker(sheet_name) if resolver is not None else None
    base_sheet = sheet_name[2:] if sheet_name.startswith("合并") else sheet_name
    q3_cum_mode = None
    stop_sheet = False
    for p in pages:
        if stop_sheet:
            break
        pg = _financial_page(pdf.pages[p])
        ptxt = fix_glyphs(pg.extract_text() or "")
        mult = _unit_mult(ptxt, mult)
        page_has_decimals = len(re.findall(r"\d\.\d{2}(?:\D|$)", ptxt)) >= 3
        if report_period == "Q3" and base_sheet in ("利润表", "现金流量表"):
            detected_mode = _detect_q3_cum_mode(ptxt)
            if detected_mode:
                q3_cum_mode = detected_mode
        for row in _rows_by_coords(pg):
            full_line = " ".join(w["text"].strip() for w in sorted(row["words"], key=lambda x: x["x0"]))
            if _is_other_sheet_header(full_line, base_sheet, has_facts=(len(facts) >= 3)):
                stop_sheet = True
                break
            label_parts, nums, raw_toks = [], [], []
            for w in sorted(row["words"], key=lambda x: x["x0"]):
                t = w["text"].strip()
                if re.fullmatch(r"\(?-?[\d,]+(?:\.\d+)?\)?", t):
                    nums.append(tonum(t))
                    raw_toks.append(t)
                elif q3_cum_mode and t in ("-", "—", "–", "－") and label_parts:
                    nums.append(0.0)
                    raw_toks.append(t)
                elif not nums:
                    label_parts.append(t)
            raw_lbl = "".join(label_parts)[:40]
            if tracker is not None:
                std = tracker.step(raw_lbl, clean)
            else:
                std = alias.get(clean(raw_lbl))
            if not std or std not in want or std in seen:
                continue
            eff_mult = 1 if std in item_paths.PER_SHARE_ITEMS else mult
            pairs = [(v, rt) for v, rt in zip(nums, raw_toks) if v is not None]
            if eff_mult == 1 and page_has_decimals and std not in item_paths.PER_SHARE_ITEMS and pairs:
                if re.fullmatch(r"\d{1,3}", pairs[0][1]) and 1 <= pairs[0][0] <= 200:
                    pairs = pairs[1:]
            vals = [v for v, _ in pairs]
            if not q3_cum_mode:
                vals = _trim_note_numbers(vals)
            if not vals:
                continue
            if q3_cum_mode == "interleaved" and len(vals) >= 4:
                v0, v1 = vals[1], vals[3]
            elif q3_cum_mode == "grouped" and len(vals) >= 4:
                v0, v1 = vals[2], vals[3]
            else:
                v0, v1 = vals[0], (vals[1] if len(vals) >= 2 else None)
            if v0 is not None and abs(v0 * eff_mult) <= 1e14:
                seen.add(std)
                facts.append((year, std, v0 * eff_mult, p + 1, sheet_name, raw_lbl, fmt_raw_val(v0, eff_mult), ""))
                if v1 is not None and abs(v1 * eff_mult) <= 1e14:
                    facts.append((year - 1, std, v1 * eff_mult, p + 1, sheet_name, raw_lbl, fmt_raw_val(v1, eff_mult), ""))
    return facts


def parse(path, company=None, kind=None):
    """解析金融三表，返回 (DataFrame, 报告行列表)。kind=None 时自动识别。"""
    facts, report = [], []
    if company is None:
        company = os.path.splitext(os.path.basename(path))[0]
    with pdfplumber.open(path) as pdf:
        kind = kind or detect_kind(pdf, company=company)
        resolver = item_paths.FIN_RESOLVERS[kind]
        alias, want = _meta(kind)
        year, report_period = detect_report_period(pdf)
        loc_map, _ = locate(pdf)
        stmt_locs = [v[0] for v in loc_map.values() if v]
        stmt_yr = infer_statement_year(pdf, stmt_locs)
        orig_year = year
        if stmt_yr is not None and (year is None or stmt_yr > year or abs(stmt_yr - year) >= 2):
            year = stmt_yr
        if stmt_locs and (orig_year is None or year != orig_year or report_period == "FY"):
            _sp_yr, stmt_per = infer_statement_period(pdf, stmt_locs, target_year=year)
            if stmt_per in ("Q1", "H1", "Q3"):
                report_period = stmt_per
        if year is None:
            year = _year_fallback(pdf, path)
            report_period = "FY"
        if year is None:
            return pd.DataFrame(columns=["公司"] + PROV_COLS), ["无法识别报告年度"]
        report.append("类型: %s" % {"bank": "银行", "insurance": "保险", "securities": "证券"}[kind])
        for sheet in ("资产负债表", "利润表", "现金流量表"):
            pages = _find_pages(pdf, sheet, extend=True, loc_map=loc_map)
            sh_full = "合并" + sheet
            if kind == "insurance":
                got = _parse_sheet_coords(pdf, pages, alias, want, year, sh_full, resolver=resolver, report_period=report_period)
                got_text = _parse_sheet(pdf, pages, alias, want, year, sh_full, resolver=resolver, report_period=report_period)
                if sheet == "资产负债表":
                    def _bs_ok(fs):
                        m = {(f[0], f[1]): f[2] for f in fs}
                        a, l, e = m.get((year, "总资产")), m.get((year, "总负债")), m.get((year, "所有者权益"))
                        return None not in (a, l, e) and abs(a - l - e) <= max(1.0, abs(a) * 0.005)
                    if not _bs_ok(got) and _bs_ok(got_text):
                        got = got_text
                if len(got) < 4:      # 坐标法也拿不到就退回文本法
                    got = got_text
                else:
                    have = {(f[0], f[1]) for f in got}
                    for f in got_text:
                        if (f[0], f[1]) not in have:
                            got.append(f)
                            have.add((f[0], f[1]))
            else:
                got = _parse_sheet(pdf, pages, alias, want, year, sh_full, resolver=resolver, report_period=report_period)
            facts.extend(got)
            report.append("%s: %d 页, 取到 %d 条" % (sheet, len(pages), len(got)))

    df = pd.DataFrame(facts, columns=PROV_COLS)
    df.insert(0, "公司", company)
    from .parse_postprocess import _unit_check
    k = _unit_check(path, df, year, report_period=report_period)
    if k != 1:
        mask = ~df["标准项目"].isin(item_paths.PER_SHARE_ITEMS)
        df.loc[mask, "金额"] = df.loc[mask, "金额"] * k
        report.append("单位校正：按「主要会计数据」把报表金额 ×%g" % k)
    df.attrs["fin_kind"] = kind
    df.attrs["period"] = report_period
    df.attrs["report_year"] = year
    return df, report


def _normalize(df):
    """修两处常见口径问题：
    1) 所得税费用符号（有的报表列成负数，但恒等式要求正数；或递延所得税冲回致正数实为抵减）
    2) 归母净利润抓串行（比分部/母公司表误抓）时直接丢掉，避免 ROE 失真
    """
    if df.empty:
        return df
    def rounding_epsilon(y):
        raw = " ".join(df.loc[df["年度"] == y, "原值"].astype(str)) if "原值" in df else ""
        unit = max((m for label, m in (("千元",1000),("万元",10000),("百万元",1000000),("亿元",100000000)) if label in raw), default=1)
        return max(1, 2 * unit)
    p = df.pivot_table(index="标准项目", columns="年度", values="金额", aggfunc="first")
    fixes = []
    for y in p.columns:
        def v(k):
            return float(p.loc[k, y]) if k in p.index and pd.notna(p.loc[k, y]) else None

        net, total, tax = v("净利润"), v("利润总额"), v("所得税费用")
        if None not in (net, total, tax):
            direct = abs(net - (total - tax))
            flipped = abs(net - (total - abs(tax)))
            negated = abs(net - (total - (-tax)))
            if direct > rounding_epsilon(y) and flipped <= rounding_epsilon(y):
                fixes.append((y, "所得税费用", abs(tax)))
            elif direct > rounding_epsilon(y) and negated <= rounding_epsilon(y):
                fixes.append((y, "所得税费用", -tax))

        a, l, e = v("总资产"), v("总负债"), v("所有者权益")
        pe, me = v("归母权益"), v("少数股东权益")
        if a is not None and e is not None and (l is None or abs(a - l - e) > 1):
            if pe is not None and abs((pe + (me or 0)) - e) <= max(1.0, abs(e) * 0.002):
                fixes.append((y, "总负债", a - e))

        parent, net2 = v("归母净利润"), v("净利润")
        if parent is not None and net2 not in (None, 0) and abs(parent) > abs(net2) * 1.2:
            fixes.append((y, "归母净利润", None))

    for y, item, val in fixes:
        mask = (df["年度"] == y) & (df["标准项目"] == item)
        if val is None:
            df = df[~mask]
        elif mask.any():
            df.loc[mask, "金额"] = val
        else:
            row_d = {"公司": df["公司"].iloc[0], "年度": y, "标准项目": item, "金额": val}
            row_d.update(_inherit_prov(df, y, ["总资产", "所有者权益"], "资产总计 − 股东权益合计"))
            df = pd.concat([df, pd.DataFrame([row_d])], ignore_index=True)

    # 3) 利润总额 = 营业利润 + 营业外收入 - 营业外支出
    #    保险公司的这一行常带附注编号（「加：营业外收入 54 691 912」），
    #    容易把上一年或附注号当成本期值；用恒等式反推，能对上就纠正。
    p2 = df.pivot_table(index="标准项目", columns="年度", values="金额", aggfunc="first")
    repairs = []
    for y in p2.columns:
        def v(k):
            return float(p2.loc[k, y]) if k in p2.index and pd.notna(p2.loc[k, y]) else None

        op, total = v("营业利润"), v("利润总额")
        oi, oe = v("营业外收入"), v("营业外支出")
        if None in (op, total, oi, oe):
            continue
        if abs(total - (op + oi - oe)) <= rounding_epsilon(y):
            continue
        oi_alts = [oi] + [float(p2.loc["营业外收入", yy]) for yy in p2.columns
                          if yy != y and "营业外收入" in p2.index
                          and pd.notna(p2.loc["营业外收入", yy])]
        oe_alts = [oe, abs(oe), -oe]
        done = False
        for o in oi_alts:
            for e in oe_alts:
                if abs(total - (op + o - e)) <= rounding_epsilon(y):
                    if o != oi:
                        repairs.append((y, "营业外收入", o))
                    if e != oe:
                        repairs.append((y, "营业外支出", e))
                    done = True
                    break
            if done:
                break
    for y, item, val in repairs:
        mask = (df["年度"] == y) & (df["标准项目"] == item)
        df.loc[mask, "金额"] = val
    return df.reset_index(drop=True)


def finish(df):
    """兜底：股东权益没取到时用 资产-负债 补；经营现金流净额没取到时用流入-流出补。"""
    if df.empty:
        return df
    _attrs = dict(df.attrs)
    p = df.pivot_table(index="标准项目", columns="年度", values="金额", aggfunc="first")
    add = []
    for y in p.columns:
        def v(k):
            return p.loc[k, y] if k in p.index and pd.notna(p.loc[k, y]) else None
        if v("所有者权益") is None and v("总资产") is not None and v("总负债") is not None:
            add.append(dict({"公司": df["公司"].iloc[0], "年度": y, "标准项目": "所有者权益",
                             "金额": v("总资产") - v("总负债")},
                            **_inherit_prov(df, y, ["总资产", "总负债"], "资产总计 − 负债合计")))
        ci, co = v("经营现金流入"), v("经营现金流出")
        if v("经营现金流净额") is None and ci is not None and co is not None:
            add.append(dict({"公司": df["公司"].iloc[0], "年度": y, "标准项目": "经营现金流净额",
                             "金额": ci - abs(co)},
                            **_inherit_prov(df, y, ["经营现金流入", "经营现金流出"], "经营现金流入 − 经营现金流出")))
        # 证券公司「营业收入」常是分段标题，数字被下一行「手续费及佣金净收入」吃掉
        rev, tot = v("营业收入"), v("营业总收入")
        if tot and (rev is None or abs(rev) < abs(tot) * 0.5):
            m = (df["年度"] == y) & (df["标准项目"] == "营业收入")
            pv = _inherit_prov(df, y, ["营业总收入"])
            if m.any():
                df.loc[m, "金额"] = tot
                if "页码" in df.columns:
                    for pk, pv_v in pv.items():
                        df.loc[m, pk] = pv_v
            else:
                add.append(dict({"公司": df["公司"].iloc[0], "年度": y, "标准项目": "营业收入",
                                 "金额": tot}, **pv))
    if add:
        df = pd.concat([df, pd.DataFrame(add)], ignore_index=True)
    df = _normalize(df)
    df.attrs.update(_attrs)
    return df


def validate(df, tol=0.005):
    """四条恒等式；返回 [(名称, 是否通过, 差额)]"""
    checks = []
    if df.empty:
        return checks
    kind = df.attrs.get("fin_kind", "bank")
    p = df.pivot_table(index="标准项目", columns="年度", values="金额", aggfunc="first")
    for y in sorted(p.columns):
        def v(k):
            return float(p.loc[k, y]) if k in p.index and pd.notna(p.loc[k, y]) else None

        a, l, e = v("总资产"), v("总负债"), v("所有者权益")
        if None not in (a, l, e):
            d = a - l - e
            checks.append(("%s 资产 = 负债 + 权益" % y, abs(d) <= max(1.0, abs(a) * tol), d))

        np_, total, tax = v("净利润"), v("利润总额"), v("所得税费用")
        if None not in (np_, total, tax):
            d = np_ - (total - tax)
            checks.append(("%s 净利润 = 利润总额 - 所得税" % y, abs(d) <= max(1.0, abs(np_) * tol), d))

        op, oi, oe = v("营业利润"), v("营业外收入"), v("营业外支出")
        if None not in (op, total) and oi is not None and oe is not None:
            d = total - (op + oi - oe)
            checks.append(("%s 利润总额 = 营业利润 + 营业外收支净额" % y,
                           abs(d) <= max(1.0, abs(total) * tol), d))

        rev = v("营业收入")
        parts = [v(k) for k in REV_PARTS[kind]]
        # 主要构成项没取到（或为 0）时拆分本来就不完整，不做这条判断
        if any(p in (None, 0) for p in parts[:2]):
            parts = []
        # 保险的「营业收入」构成各家差异大（新准则下有保险服务收入/已赚保费两套），
        # 只对银行/证券做收入拆分校验
        # 主要构成项（银行=利息净收入，证券=手续费及佣金净收入）没取到时拆分不完整，不做这条
        if parts and kind != "insurance" and rev is not None and parts[0] is not None:
            d = rev - sum(x or 0 for x in parts)
            checks.append(("%s 营业收入 ≈ 各项收入之和" % y,
                           abs(d) <= max(1.0, abs(rev) * 0.08), d))
    return checks


def main():
    if len(sys.argv) < 2:
        print("usage: parse_bank.py <金融年报.pdf> [kind]")
        return 2
    kind = sys.argv[2] if len(sys.argv) > 2 else None
    df, rep = parse(sys.argv[1], kind=kind)
    df = finish(df)
    print("\n".join(rep))
    if df.empty:
        print("没取到数据")
        return 1
    p = df.pivot_table(index="标准项目", columns="年度", values="金额", aggfunc="first")
    for k in p.index:
        print("  %-26s %s" % (k, " ".join("%.2f亿" % (x / 1e8) for x in p.loc[k])))
    print("\n校验:")
    for name, ok, diff in validate(df):
        print("  %-46s %s 差额=%.2f" % (name, "OK" if ok else "FAIL", diff))
    return 0


if __name__ == "__main__":
    sys.exit(main())
