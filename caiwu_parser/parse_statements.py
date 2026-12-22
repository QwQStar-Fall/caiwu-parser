# -*- coding: utf-8 -*-
"""
parse_statements.py —— 三大财务报表定位与 PDF 表格主解析入口（兼容重导出层）
"""
import io
import os
import re
import sys
import pdfplumber
from . import pdftext
import pandas as pd
from . import item_paths
from .parse_text_helper import (  # noqa: F401
    ALL_TITLES, EXTRA_ALIAS, GLYPH_FIX, PROV_COLS, TITLES, UNIT_MULT, YEAR_RE,
    _clean_text_rest, _extract_line_pairs, _financial_page, _footer_tokens,
    _is_continuation_val_line, _join_wrapped_negative_amounts, _norm_title,
    _safe_crop, _title_hit, clean, crop_page_before_title, detect_report_period,
    detect_report_year, find_year_cols, fix_glyphs, fmt_raw_val,
    infer_statement_period, infer_statement_year, name_cell, page_unit, parse_text_pages,
    period_years, split_t_account_pages, title_cut, tonum,
)
from .parse_postprocess import (  # noqa: F401
    OFFICE_EXT, SIGN_POS, _fix_signs, _inherit_prov, _office_tables,
    _reported_rounding, _unit_check, _unit_check_cashflow, _unit_of, finish, parse_office, validate,
)

def locate(pdf):
	"""返回 ({报表: [合并表所在页]}, 全部报表标题页)
	· 行级精确匹配，避免正文里提到"资产负债表"就误命中
	· 优先"合并"表；没有合并版才退回无前缀版
	· 同时返回全部标题页，用于划段（防止母公司报表混入）
	"""
	merged = {k: [] for k in TITLES}
	plain = {k: [] for k in TITLES}
	all_pages = set()
	src = getattr(pdf, "path", None)
	fast_pages = pdftext.pages(src) if src else None
	num_pages = len(fast_pages) if fast_pages is not None else len(pdf.pages)
	for i in range(num_pages):
		fast = pdftext.lines(src, i) if fast_pages is not None else None
		# 少数 PDF（如三湘印象 P80、巨力索具 P36/38）pypdfium2 会将整页合并为 1~3 条超长行，导致按行标题匹配漏页；
		# 或将带假粗体/多栏的报表按列拆成大量短碎片行（如中信证券 2017H1），导致「合并资产负债表」被拆断。
		# 仅对满足触发条件的候选页改用 _financial_page(pdf.pages[i]) 逐行扫描（避免对 200 页正文页拖慢速度）
		_has_long = any(len(ln) > 80 and any(a in fix_glyphs(ln) for a in ALL_TITLES) for ln in fast) if fast is not None else False
		_has_frag = (
			fast is not None and not _has_long and len(fast) >= 35
			and sum(len(ln.strip()) <= 8 for ln in fast) >= 18
			and any(k in fix_glyphs("".join(fast)) for k in ("编制单位", "资产负债", "利润表", "现金流"))
		)
		_has_garbled = fast is not None and any(re.search(r"[\u1000-\u1fff\u2200-\u27ff]", ln) for ln in fast)
		if _has_long or _has_frag or _has_garbled:
			scan_lines = _join_split_dates(_financial_page(pdf.pages[i]).extract_text() or "")
		else:
			scan_lines = fast if fast is not None else (pdf.pages[i].extract_text() or "").splitlines()
		page_hits = []
		for line_index, line in enumerate(scan_lines):
			L = _norm_title(line)
			if not L or len(L) > 28:
				continue
			hit = None
			is_cont = False
			for a in ALL_TITLES:
				if L == a:
					hit = a
					break
				if L.startswith(a + "（续") or L.startswith(a + "(续"):
					hit = a
					is_cont = True
					break
			if hit:
				page_hits.append((line_index, hit, is_cont))
		has_desc_title = any(not re.match(r"^会(?:商银|[企合股证银保])", h) for _li, h, _ic in page_hits)
		for line_index, hit, is_cont in page_hits:
			if has_desc_title and re.match(r"^会(?:商银|[企合股证银保])", hit):
				continue
			if not is_cont:
				all_pages.add(i)
				# An opening-balance or policy-change adjustment table remains a section boundary,
				# but must never replace the current reporting-period statements.
				near_block = "".join(scan_lines[max(0, line_index - 6):line_index + 12])
				if ("调整数" in near_block
				    or "财务报表调整情况说明" in near_block
				    or "首次执行新" in near_block
				    or "调整首次执行当年年初" in near_block
				    or ("变更前" in near_block and "变更后" in near_block)
				    or ("更正前" in near_block and "更正后" in near_block)
				    or ("影响金额" in near_block and "重要会计政策" in near_block)):
					continue
			sub_hdr = re.sub(r"\s+", "", "".join(scan_lines[line_index:line_index + 4]))
			for k, aliases in TITLES.items():
				if hit in aliases:
					if ("合并" in hit or "会合" in hit or "会证合" in hit
							or (("（合并）" in sub_hdr or "(合并)" in sub_hdr) and "母公司" not in sub_hdr)):
						if i not in merged[k]:
							merged[k].append(i)
					else:
						if i not in plain[k]:
							plain[k].append(i)

	# 快速文字层会把表头单元格（如变动情况表里的「合并利润表」列）拆成独立一行，
	# 看起来像标题。命中的页很少，用 pdfplumber 的版面行再确认一次，同时剔除变动说明摘要页
	_STMT_BODY_CUES = (
		"流动资产", "非流动资产", "一、营业总收入", "一、营业收入",
		"经营活动产生的现金流量", "发放贷款和垫款", "保险合同负债", "代理买卖证券款",
	)
	_VAR_PAGE_CUES = ("变动幅度", "变动原因", "变动说明", "增减变动", "变动比例", "同比增减", "同比变化", "原因分析", "主要原因", "增减幅", "变动率", "变动的情况及原因")
	cand_pages = set(all_pages)
	for d in (merged, plain):
		for vs in d.values():
			cand_pages.update(vs)
	if src and pdftext.pages(src) is not None:
		def is_title_page(i):
			ptxt = _financial_page(pdf.pages[i]).extract_text() or ""
			pflat = fix_glyphs(re.sub(r"\s+", "", ptxt))
			body_lines = [re.sub(r"^[一二三四五六七八九十]+[、.．]", "", re.sub(r"\s+", "", fix_glyphs(ln))) for ln in ptxt.splitlines()]
			body = any(any(ln.startswith(c + ":") or ln.startswith(c + "：") or ln == c for c in _STMT_BODY_CUES) for ln in body_lines)
			if any(w in pflat for w in _VAR_PAGE_CUES) and not body:
				return False
			title_lines = _join_split_dates(ptxt)
			for li, line in enumerate(title_lines):
				L = _norm_title(line)
				if _title_hit(line) or (L and len(L) <= 32 and any(a in L for a in ALL_TITLES)):
					near = re.sub(r"\s+", "", "".join(title_lines[li:li + 5]))
					if any(cue in near for cue in _VAR_PAGE_CUES):
						continue
					return True
			# PDF character rotations can scramble the layout extractor into vertical fragments.
			fast_lines = pdftext.lines(src, i) or []
			if len(title_lines) > 100 and sum(len(x.strip()) <= 3 for x in title_lines) > len(title_lines) * 0.35:
				return any(_title_hit(ln) for ln in fast_lines) and not any(c in "".join(fast_lines) for c in _VAR_PAGE_CUES)
			return False
		bad = {i for i in cand_pages if not is_title_page(i)}
		if bad:
			all_pages -= bad
			for d in (merged, plain):
				for k in d:
					d[k] = [i for i in d[k] if i not in bad]

	def _is_data_heavy(idx):
		t = (pdftext.text(src, idx) if src else None) or (pdf.pages[idx].extract_text() or "")
		ls = t.splitlines()
		first_title = next((j for j, ln in enumerate(ls) if _title_hit(ln)), None)
		if first_title is not None:
			t = "\n".join(ls[first_title:])
		return len(re.findall(r"\d,\d{3}", t)) >= 5 and "目录" not in re.sub(r"\s+", "", t[:260])
	# 审计报告目录页常列「合并资产负债表/合并利润表/合并现金流量表」，而正文页仅写「资产负债表/利润表/现金流量表」；
	# 必须在「优先 merged 再退回 plain」之前先把目录页剔除，避免目录页抢占合并表槽位
	pre_claims = {}
	for d in (merged, plain):
		for k in TITLES:
			for i in d[k]:
				pre_claims.setdefault(i, set()).add(k)
	pre_toc = set()
	for i, ks in pre_claims.items():
		if len(ks) >= 2 and not _is_data_heavy(i):
			pre_toc.add(i)
		elif not _is_data_heavy(i):
			_pt = re.sub(r"\s+", "", (pdftext.text(src, i) if src else None) or (pdf.pages[i].extract_text() or ""))
			if "目录" in _pt[:260]:
				pre_toc.add(i)
	if pre_toc and len(pre_toc) < len(pre_claims):
		for d in (merged, plain):
			for k in d:
				d[k] = [i for i in d[k] if i not in pre_toc]
		all_pages -= pre_toc

	res = {}
	for k in TITLES:
		res[k] = merged[k] if merged[k] else plain[k]
	# Some published reports omit a statement heading entirely. Require a distinct
	# first body row, a real date/period header, and several amounts before locating it.
	anchors = {
		"资产负债表": r"^流动资产[:：]?$",
		"利润表": r"^一[、.]营业(?:总)?收入(?:\s|$)|其中[:：]\s*营业收入\s+[\d,]+",
		"现金流量表": r"^(?:一?[、.])?经营活动(?:产生|使用)(?:[/／][（(]使用[）)])?的现金流量[:：]?$|^销售商品[、,]提供劳务收到的现金\s+[\d,]+",
	}
	for k, pattern in anchors.items():
		candidates = range(max(0, res[k][0] - 3), res[k][0]) if res[k] else range(num_pages)
		for i in candidates:
			if i in all_pages:
				continue
			t_fast = pdftext.text(src, i) if fast_pages is not None else None
			if fast_pages is not None and not (t_fast and re.search(r"流动资产|营业(?:总)?收入|经营活动", t_fast)):
				continue
			t = fix_glyphs(t_fast if t_fast is not None else (pdf.pages[i].extract_text() or ""))
			ls = [ln.strip() for ln in t.splitlines()]
			if not any(re.search(pattern, ln) for ln in ls):
				continue
			if not re.search(r"20\d{2}\s*年|本期发生额|上期发生额|期末余额", t[:1400]):
				continue
			if len(re.findall(r"\d,\d{3}", t)) < 6 or any(c in t[:1400] for c in _VAR_PAGE_CUES + ("主要财务数据", "主要会计数据", "主要财务指标")):
				continue
			res[k] = sorted(set([i] + res[k]))
			all_pages.add(i)
			break
	# 目录页也会列出「合并资产负债表」「合并利润表」+ 页码，被当成标题。
	# 同一页出现 2 张以上不同报表的标题 → 仅当该页不是真实报表对开页（无大量千分位金额）时视为目录页丢掉
	claims = {}
	for k in TITLES:
		for i in res[k]:
			claims.setdefault(i, set()).add(k)
	toc = {i for i, ks in claims.items() if len(ks) >= 2 and not _is_data_heavy(i)}
	if toc and len(toc) < len(claims):
		for k in res:
			res[k] = [i for i in res[k] if i not in toc] or res[k]
		all_pages -= toc
	# 少数年报错印页眉（如青岛啤酒 2021 把审计报告与资产负债表页眉都印成「合并及公司利润表」）：
	# 若资产负债表为空且利润表命中多页，按正文特征踢掉审计报告页并把资产负债表页重归类
	if not res["资产负债表"] and len(res["利润表"]) >= 3:
		bs_re, is_keep, audit_drop = [], [], []
		for i in res["利润表"]:
			t = fix_glyphs((pdftext.text(src, i) if src else None) or (pdf.pages[i].extract_text() or ""))
			flat = re.sub(r"\s+", "", t)
			if ("注册会计师" in flat or "审字(" in flat or "关键审计事项" in flat) and "营业收入" not in flat and "资产总计" not in flat:
				audit_drop.append(i)
				continue
			if (any(w in flat for w in ("资产总计", "负债合计", "负债及股东权益", "负债和股东权益", "流动资产", "非流动资产"))
			    and "营业收入" not in flat and "营业利润" not in flat):
				bs_re.append(i)
			else:
				is_keep.append(i)
		if bs_re:
			res["资产负债表"] = bs_re
			res["利润表"] = is_keep or res["利润表"]
			all_pages -= set(audit_drop)
	# 报表正文是连续的一段（三张表前后相距几页）；离这段很远的同名标题
	# 是前文管理层摘要表或后文附注「会计政策变更调整表」等，选最紧凑的一组三表并剔除远端离群页
	if all(res.get(k) for k in TITLES):
		bs_c, is_c, cf_c = res["资产负债表"], res["利润表"], res["现金流量表"]
		def _is_parent_pg(pg_i):
			t_h = re.sub(r"\s+", "", fix_glyphs((pdftext.text(src, pg_i) if src else None) or (pdf.pages[pg_i].extract_text() or ""))[:320])
			return ("母公司" in t_h or "（母公司）" in t_h) and "合并" not in t_h
		best_t = min(
			((b, i, c) for b in bs_c for i in is_c for c in cf_c),
			key=lambda t: (
				sum(1 for pg_i in t if _is_parent_pg(pg_i)),
				0 if (t[0] <= t[1] <= t[2] and max(t) - min(t) <= 30) else 1,
				max(t) - min(t),
				-min(t),
			),
		)
		lo, hi = min(best_t), max(best_t) + 12
		# 多页资产负债表每页重复标题时，min(span) 会选到末页（负债页）从而裁掉前序资产页；向前延展吞回相邻页（间隔 <= 2 页）
		all_res_ps = sorted({p for vs in res.values() for p in vs})
		while True:
			prev_ps = [p for p in all_res_ps if lo - 2 <= p < lo]
			if not prev_ps:
				break
			lo = min(prev_ps)
		far = set()
		for k in res:
			far |= {i for i in res[k] if i > hi or i < lo}
			res[k] = [i for i in res[k] if lo <= i <= hi] or res[k]
		all_pages -= far
	return res, sorted(all_pages)


def _join_split_dates(text):
	"""pdfplumber 会把「2025年12月31日合并资产负债表」拆成
	「2025 12 31」「年 月 日合并资产负债表」两行，这里把纯日期碎片并回下一行"""
	out, buf = [], ""
	for line in text.splitlines():
		s = re.sub(r"\s+", "", line)
		if s and re.fullmatch(r"[0-9０-９年月日]{1,10}", s):
			buf += s
			continue
		out.append((buf + line) if buf else line)
		buf = ""
	return out



def _use(pdf, loc):
	"""若同时找到合并表和母公司表，只保留合并表所在段"""
	return loc



def _used_width(tb):
	"""表格实际用到的列数（忽略整列为空的尾列）"""
	used = {j for r in tb for j, c in enumerate(r or []) if c not in (None, "")}
	return max(used) + 1 if used else 0


def parse(path, company=None):
	if os.path.splitext(path)[1].lower() in OFFICE_EXT:
		return parse_office(path, company)
	with pdfplumber.open(path) as pdf:
		loc, all_title_pages = locate(pdf)
		report_year, report_period = detect_report_period(pdf)
		# 用已定位报表首页的表头年份与报告期校核封面（防封面纯图/英文封面/节首引用上年报导致的错位）
		stmt_locs = [v[0] for v in loc.values() if v]
		stmt_yr = infer_statement_year(pdf, stmt_locs)
		orig_year = report_year
		if stmt_yr is not None and (report_year is None or stmt_yr > report_year or abs(stmt_yr - report_year) >= 2):
			report_year = stmt_yr
		if stmt_locs and (orig_year is None or report_year != orig_year or report_period == "FY"):
			_sp_yr, stmt_per = infer_statement_period(pdf, stmt_locs, target_year=report_year)
			if stmt_per in ("Q1", "H1", "Q3"):
				report_period = stmt_per
		total_pages = len(pdf.pages)

		# 全局单位：优先看已定位的报表首页本身（如比亚迪 p.65「财务报表及附注的单位为：千元」），
		# 绝不让紧邻前一页的无关章节（如担保表「单位：万元」）抢先覆盖；
		# 仅当全部报表首页均未声明单位时，才在紧邻前 2 页或前 40 页查找显式「财务报表…单位」声明，默认回退元(=1)。
		global_mult = 1
		src = getattr(pdf, "path", None)
		first = min([p for v in loc.values() for p in v], default=None)
		stmt_pages = sorted({p for v in loc.values() for p in v})
		near_found = False
		for i in stmt_pages:
			t = pdftext.lines(src, i) if src else None
			u = page_unit("\n".join(t) if t is not None else (pdf.pages[i].extract_text() or ""))
			if u is not None:
				global_mult = u
				near_found = True
				break
		_stmt_unit_re = re.compile(
			r"财务(?:会计)?报表(?:及附注)?[^。\n]{0,18}(?:金额)?单位(?:均为|为)?[:：]?\s*(?:[（(]?人民币[）)]?)?\s*(百万元|亿元|万元|千元|元)"
		)
		if not near_found and first is not None:
			for i in range(first - 1, max(-1, first - 3), -1):
				t = pdftext.lines(src, i) if src else None
				txt_i = "\n".join(t) if t is not None else (pdf.pages[i].extract_text() or "")
				flat_i = re.sub(r"\s+", "", txt_i)
				m_su = _stmt_unit_re.search(flat_i)
				if m_su:
					global_mult = UNIT_MULT[m_su.group(1)]
					near_found = True
					break
				# 若紧邻前一页已经出现「财务报告/财务报表」章标题，只看标题之后的单位声明
				m_sec = re.search(r"财务(?:会计)?报告|二[、.]财务报表", flat_i)
				if m_sec:
					u = page_unit(flat_i[m_sec.start():])
					if u is not None:
						global_mult = u
						near_found = True
						break
		if not near_found:
			for i in range(min(40, len(pdf.pages))):
				t = pdftext.lines(src, i) if src else None
				flat_i = re.sub(r"\s+", "", "\n".join(t) if t is not None else (pdf.pages[i].extract_text() or ""))
				m_su = _stmt_unit_re.search(flat_i)
				if m_su:
					global_mult = UNIT_MULT[m_su.group(1)]
					break

		facts = []
		report = []
		for name in TITLES:
			pages = list(loc[name])
			if not pages:
				report.append("%s: 未定位到标题" % name)
				continue
			# 三季报少数公司（如中国石油）分别列示两张独立「合并利润表」：前一张为 7-9 月单季、后一张为 1-9 月累计；
			# 若同时存在明确单季页与明确累计页，剔除纯单季页避免先入为主覆盖累计口径
			if report_period == "Q3" and name == "利润表" and len(pages) >= 2:
				def _phead(pi, use_fp=False):
					ls = ((_financial_page(pdf.pages[pi]).extract_text() or "").splitlines()
					      if use_fp else ((pdftext.lines(src, pi) if src else None) or (pdf.pages[pi].extract_text() or "").splitlines()))
					hit_i = next((j for j, ln in enumerate(ls) if _title_hit(ln) in TITLES["利润表"]), 0)
					return re.sub(r"\s+", "", "".join(ls[hit_i:hit_i + 12]))
				def _split_q3_phead(use_fp=False):
					c_ps = [pi for pi in pages if re.search(r"1[-—~至到]9|年初[至到]报告期|止(?:9|九)个月", _phead(pi, use_fp))
					        and not re.search(r"7[-—~至到]9月|止(?:3|三)个月|本报告期", _phead(pi, use_fp))]
					q_ps = [pi for pi in pages if re.search(r"7[-—~至到]9月|止(?:3|三)个月|本报告期", _phead(pi, use_fp))
					        and not re.search(r"1[-—~至到]9|年初[至到]报告期|止(?:9|九)个月", _phead(pi, use_fp))]
					return c_ps, q_ps
				cum_ps, qtr_ps = _split_q3_phead(False)
				if not (cum_ps and qtr_ps):
					cum_ps, qtr_ps = _split_q3_phead(True)
				if cum_ps and qtr_ps:
					pages = [pi for pi in pages if pi not in qtr_ps]
			seg = {}
			for s in pages:
				# 段边界：下一个「任何报表标题」页。
				# 该页本身也收进来（合并表的尾部常常和母公司表标题同页），
				# 但只取标题以上的部分，避免把母公司数据混入。
				nxt = min([x for x in all_title_pages if x > s], default=total_pages)
				for p in range(s, min(nxt + 1, s + 7, total_pages)):
					seg[p] = (p == nxt and nxt != total_pages)
			seg = sorted(seg.items())

			n_rows = 0
			# 续表页往往没有表头：把首页的年份列映射、金额单位和路径上下文继承下来（左右分栏 T 型表各自独立记录）
			seg_state = {}
			seg_years = None
			seg_width = 0
			seg_4col = False
			mult = global_mult
			table_seen = set()  # 框线表已明确解析过的 (yr, std)（含值为 0/空格），防止文本兜底误填附注号或串列
			table_blank_4col = set()  # 4 列合并/母公司框线表中明确留空的 (yr, std)，严禁文本兜底反灌
			pending_neg = []    # 跨页断行的负号单元格：[(yr, std, col, eff_mult, page_no, sheet, raw_lbl)]
			tracker = item_paths.GENERAL_RESOLVER.new_tracker(name)
			own_titles = TITLES[name]
			other_titles = [t for t in ALL_TITLES if t not in own_titles] or ALL_TITLES
			used_seg = []
			stop_sheet = False
			skip_q3_single_is = False
			_RESTART_RE = {
				"资产负债表": re.compile(r"^流动资产[:：]?$"),
				"利润表": re.compile(r"^一[、.：:]?营业(?:总)?收入(?=$|[\d（(])"),
				"现金流量表": re.compile(r"^(?:一[、.])?经营活动(?:产生|使用).*?现金流量[:：]?$"),
			}[name]
			def _has_sheet_end():
				if name == "利润表":
					return any(f[1] == "净利润" and f[4] == "合并" + name for f in facts)
				if name == "资产负债表":
					return any(f[1] == "所有者权益" and f[4] == "合并" + name for f in facts) and any(f[1] == "总资产" and f[4] == "合并" + name for f in facts)
				return any(f[1] == "经营现金流净额" and f[4] == "合并" + name for f in facts)
			for idx_pg, (p, do_cut) in enumerate(seg):
				if stop_sheet:
					break
				base_pg = _financial_page(pdf.pages[p])
				if do_cut:
					cut_pg = crop_page_before_title(base_pg, names=other_titles) or crop_page_before_title(base_pg)
					if cut_pg is not None:
						base_pg = cut_pg
					else:
						continue      # 找不到标题位置，整页丢弃更安全
				elif idx_pg == 0:
					# 段首页也可能「上方是股东表或上一张表、标题压在页中/下半页」：
					# 例如前10名股东表在上、1、合并资产负债表在下，或利润表在上、现金流量表在下。
					# 这种情况只取本表标题以下的区域，避免无关表格混进本表。
					full_u = page_unit(base_pg.extract_text() or "")
					if full_u:
						mult = full_u
					cut = title_cut(base_pg, names=own_titles)
					_by0 = getattr(base_pg, "bbox", (0, 0, base_pg.width, base_pg.height))[1]
					if cut is not None and cut > _by0 + base_pg.height * 0.22:
						_cp = _safe_crop(base_pg, top=cut - 2)
						if _cp is not None:
							base_pg = _cp
				if idx_pg > 0 and _has_sheet_end():
					# 已取到本合并表结尾核心科目后，若后续页（含 do_cut 页）出现漏标标题的母公司表开头（如新起「一、营业收入」或「法定代表人」签字后的新表），截断防串表
					pg_txt_chk = base_pg.extract_text() or ""
					if any(_RESTART_RE.match(re.sub(r"\s+", "", fix_glyphs(ln))) for ln in pg_txt_chk.splitlines()):
						# 若同页上半截在「法定代表人」/新表开头之前还有尾项，仅裁切之前区域并立即止步
						sig_top = None
						try:
							for tl in base_pg.extract_text_lines():
								t_s = re.sub(r"\s+", "", fix_glyphs(tl["text"]))
								if "法定代表人" in t_s or _RESTART_RE.match(t_s):
									sig_top = tl["top"]
									break
						except Exception:
							pass
						stop_sheet = True
						_by0 = getattr(base_pg, "bbox", (0, 0, base_pg.width, base_pg.height))[1]
						if sig_top is not None and sig_top > _by0 + 60:
							_cp = _safe_crop(base_pg, bottom=sig_top - 2)
							if _cp is not None:
								base_pg = _cp
							else:
								break
						else:
							break
				if report_period == "Q3" and name == "利润表":
					_ht_pg = re.sub(r"\s+", "", fix_glyphs(base_pg.extract_text() or ""))
					_has_q_hdr = bool(re.search(r"7[-—~至到]9月|止(?:3|三)个月|本报告期利润表", _ht_pg))
					_has_c_hdr = bool(re.search(r"1[-—~至到]9|年初[至到]报告期|止(?:9|九)个月", _ht_pg))
					if _has_q_hdr and not _has_c_hdr:
						skip_q3_single_is = True
						continue
					if skip_q3_single_is:
						if _has_c_hdr:
							skip_q3_single_is = False
						else:
							continue
				used_seg.append((p, do_cut))
				split_pgs = split_t_account_pages(base_pg, "合并" + name)
				for t_idx, pg in enumerate(split_pgs):
					_st_key = t_idx if len(split_pgs) > 1 else 0
					seg_years, seg_width, seg_4col = seg_state.get(_st_key, (None, 0, False))
					txt = pg.extract_text() or ""
					if report_period == "Q3" and name == "利润表":
						_ht = re.sub(r"\s+", "", fix_glyphs(txt[:1000]))
						if re.search(r"7[-—~至到]9月|止(?:3|三)个月|本报告期利润表", _ht) and not re.search(r"1[-—~至到]9|年初[至到]报告期|止(?:9|九)个月", _ht):
							continue
					mult = page_unit(txt) or mult
					try:
						_tbs = pg.extract_tables() or []
					except Exception:
						_tbs = []       # 个别 PDF 的 MediaBox 畸形，pdfplumber 会抛负宽高
					for tb in _tbs:
						if not tb or len(tb) < 2:
							continue
						# 会计政策变更的调整表（上年末 / 本年初 / 调整数）不是报表本身；
						# 注意：深交所 2023 年报标准合并资产负债表常为「2023年12月31日 | 2023年1月1日」（无调整数），不能误跳过！
						head = "".join(str(c or "") for r in tb[:3] for c in (r or [])).replace(" ", "")
						m_jan1 = re.search(r"(20\d{2})年0?1月0?1日(?!至|[-—–~]|到)", head)
						if ("调整数" in head or ("更正前" in head and "更正后" in head)
						    or (m_jan1 and f"{int(m_jan1.group(1)) - 1}年12月31日" in head and f"{int(m_jan1.group(1))}年12月31日" not in head)):
							continue
						has_three_date_cols = len(re.findall(r"20\d{2}年(?:\d{1,2}月\d{1,2}日|度)", head)) >= 3
						mixed_amount_columns = False
						is_4col_cons = False
						years = find_year_cols(tb, report_period)
						if not years and tb[0]:
							# 表头没有年份（期末余额/期初余额）→ 用报告年度推断（兼容 4 列合并/公司及 Q3 4 列单季/累计表头）
							years = period_years(tb[0], report_year, rows=tb, report_period=report_period)
						if years:
							seg_years = years          # 本表自带表头 → 更新继承值
							seg_width = _used_width(tb)
							is_4col_cons = (
								len(years) == 2
									and (
										(
											any(k in head for k in ("合并", "本集团"))
											and any(k in head for k in ("母公司", "本公司", "公司"))
											and (max(years) - min(years) >= 2 or _used_width(tb) >= 5)
										)
										or ("调整前" in head and "调整后" in head)
										or (
										report_period == "Q3"
										and name == "利润表"
										and _used_width(tb) >= 5
										and (
											min(years) >= 3
											or (
												bool(re.search(r"7[-—~至到]9月|本报告期|止(?:3|三)个月", head))
												and bool(re.search(r"1[-—~至到]9月|年初[至到]报告期?期末|止(?:9|九)个月", head))
											)
										)
									)
								)
							)
							seg_4col = is_4col_cons
							seg_state[_st_key] = (seg_years, seg_width, seg_4col)
						else:
							years = seg_years          # 续表 → 用首页的表头
							is_4col_cons = seg_4col
							if years and _used_width(tb) != seg_width:
								# 续表列数不同（合并单元格拆法不一样）：按「数字列从左到右」重新对应年份
								# 只认金额列（附注号是小整数，排除）
								num_cols = sorted({j for r in tb for j, c in enumerate(r or [])
								                   if j > 0 and abs(tonum(c) or 0) >= 1000 and re.search(r"\d", str(c))})
								order = [yr for _c, yr in sorted(years.items())]
								if (is_4col_cons and report_period == "Q3" and name == "利润表"
										and len(num_cols) == 4 and min(years) >= 3):
									years = dict(zip(num_cols[2:4], order))
								else:
									if len(num_cols) > len(order):
										# Each row may use a different merged subcell. Match only
										# rows with a complete, unambiguous numeric pair below.
										mixed_amount_columns = True
									if not mixed_amount_columns and len(num_cols) >= len(order) and num_cols[:len(order)] != sorted(years):
										years = dict(zip(num_cols[:len(order)], order))
						if not years and report_year is not None:
							# 框线表首行直接是正文（如「一、营业总收入」，表头落在框线外或上一页页尾）：
							# 若表内存在明确金额列恰好 2 列，按 A 股惯例映射为 (report_year, report_year - 1)
							col_hits = {}
							for r in tb:
								_rj, _rt = name_cell(r)
								if _rt is None:
									continue
								for j, c in enumerate(r or []):
									if j <= _rj or c is None:
										continue
									cs = str(c)
									if re.search(r"[\u4e00-\u9fa5]", cs):
										continue
									vv = tonum(cs)
									if vv is not None and abs(vv) >= 1000:
										col_hits[j] = col_hits.get(j, 0) + 1
							num_cols = sorted(j for j, cnt in col_hits.items() if cnt >= 2)
							if len(num_cols) == 2:
								m_ys = [int(y) for y in re.findall(r"(20\d{2})\s*年", txt[:400]) if abs(int(y) - report_year) <= 1]
								asc = len(m_ys) >= 2 and m_ys[0] == report_year - 1 and m_ys[1] == report_year
								years = {num_cols[0]: report_year - 1, num_cols[1]: report_year} if asc else {num_cols[0]: report_year, num_cols[1]: report_year - 1}
								seg_years = years
								seg_width = _used_width(tb)
						if not years:
							continue
						# 若上一页最后一行存在断行负号，检查本表首行是否为空名称的续行数字
						if pending_neg and tb:
							r0 = tb[0] or []
							if name_cell(r0)[1] is None:
								for yr_p, std_p, col_p, em_p, pg_p, sh_p, lbl_p in pending_neg:
									if col_p < len(r0) and r0[col_p] is not None and re.search(r"\d", str(r0[col_p])):
										nv = tonum(r0[col_p])
										if nv is not None and nv > 0:
											neg_str = "-" + str(r0[col_p]).strip()
											table_seen.add((yr_p, std_p))
											facts.append((yr_p, std_p, -nv * em_p, pg_p, sh_p, lbl_p, fmt_raw_val(neg_str, em_p), ""))
											n_rows += 1
							pending_neg = []
						_yr_cols_have_nums = any(
							yc < len(_r) and _r[yc] is not None
							and not re.search(r"[\u4e00-\u9fa5]", str(_r[yc]))
							and re.search(r"\d", str(_r[yc])) and tonum(_r[yc]) is not None
							for _r in tb[1:] if _r for yc in years
						)
						tb_has_decimals = sum(
							1 for r in tb for c in (r or [])
							if c is not None and re.search(r"\d\.\d{2}(?:\D|$)", str(c))
						) >= 3
						skip_rows = set()
						for ri, row in enumerate(tb):
							if not row or ri in skip_rows:
								continue
							_j, _txt = name_cell(row)
							if _txt is None:
								continue
							std = tracker.step(_txt, clean)
							if not std and ri + 1 < len(tb):
								# 科目名跨两行拆格（如「经营活动产生」+下格「的现金流量净额」），且数字在本行
								nx_r = tb[ri + 1] or []
								_nj, _ntxt = name_cell(nx_r)
								nx_has_amt = any(
									c is not None and not re.search(r"[\u4e00-\u9fa5]", str(c))
									and tonum(c) is not None and re.search(r"\d", str(c))
									and (re.search(r"[,.]", str(c)) or abs(tonum(c)) >= 1000)
									for c in nx_r[(_nj or 0) + 1:]
								)
								cur_has_amt = any(
									c is not None and not re.search(r"[\u4e00-\u9fa5]", str(c))
									and tonum(c) is not None and re.search(r"\d", str(c))
									and (re.search(r"[,.]", str(c)) or abs(tonum(c)) >= 1000)
									for c in row[_j + 1:]
								)
								if _ntxt and cur_has_amt and not nx_has_amt:
									std = tracker.step(str(_txt) + str(_ntxt), clean)
									if std:
										_txt = str(_txt) + str(_ntxt)
										skip_rows.add(ri + 1)
								elif _ntxt and nx_has_amt and not cur_has_amt:
									std = tracker.step(str(_txt) + str(_ntxt), clean)
									if std:
										_txt = str(_txt) + str(_ntxt)
										row = nx_r
										_j = _nj
										skip_rows.add(ri + 1)
								elif not _ntxt and nx_has_amt and not cur_has_amt and ri + 2 < len(tb):
									# 3 行三明治拆格：ri=前半科目名、ri+1=[None, 金额...]、ri+2=后半科目名
									nx2_r = tb[ri + 2] or []
									_nj2, _ntxt2 = name_cell(nx2_r)
									if _ntxt2:
										std = tracker.step(str(_txt) + str(_ntxt2), clean)
										if std:
											_txt = str(_txt) + str(_ntxt2)
											row = nx_r
											skip_rows.add(ri + 2)
								elif _ntxt and not cur_has_amt and not nx_has_amt and ri > 0:
									# 金额在 ri-1 无名行、科目名拆在 ri + ri+1 两行（如北交所「所有者权益（或股东权益）合」+「计」）
									_pr = tb[ri - 1] or []
									if not "".join(str(c or "") for c in _pr[:_j + 1]).strip() and any(tonum(c) is not None for c in _pr[_j + 1:]):
										std = tracker.step(str(_txt) + str(_ntxt), clean)
										if std:
											_txt = str(_txt) + str(_ntxt)
											row = _pr
											skip_rows.add(ri + 1)
							if not std:
								continue
							amount_cols = [j for j, c in enumerate(row) if j > _j and c is not None
							               and not re.search(r"[\u4e00-\u9fa5]", str(c))
							               and tonum(c) is not None and re.search(r"\d", str(c))
							               and (re.search(r"[,.]", str(c)) or abs(tonum(c)) >= 1000)]
							# A vertically centered label may occupy a grid fragment below
							# its own amounts. Only inherit an immediately preceding
							# fragment when the current row itself carries no amounts.
							if ri > 0 and all(c >= len(row) or row[c] is None or not str(row[c]).strip() for c in years) and not amount_cols:
								pr = tb[ri - 1] or []
								left_empty = not "".join(str(c or "") for c in pr[:_j + 1]).strip()
								note = "".join(str(c or "") for c in pr[_j + 1:min(years)] if tonum(c) is None)
								_prev_has_own_amt = (
									ri >= 2
									and any(tonum(c) is not None for c in (tb[ri - 2] or [])[_j + 1:])
								)
								if left_empty and (
									re.search(r"附注|注释|[一二三四五六七八九十]+[、（(]", note)
									or (not note.strip() and (ri == 1 or _prev_has_own_amt))
								) and any(tonum(c) is not None for c in pr[_j + 1:]):
									row = pr
									if ri + 1 < len(tb) and any(c >= len(row) or row[c] is None or not str(row[c]).strip() for c in years):
										nx = tb[ri + 1] or []
										if (not "".join(str(c or "") for c in nx[:_j + 1]).strip()
												and any(c < len(nx) and nx[c] is not None and str(nx[c]).strip() and tonum(nx[c]) is not None
												        and (c >= len(row) or row[c] is None or not str(row[c]).strip()) for c in years)
												and not any(c < len(nx) and c < len(row) and nx[c] is not None and str(nx[c]).strip()
												            and row[c] is not None and str(row[c]).strip() for c in years)):
											row = [
												(nx[ci] if (ci in years and (ci >= len(row) or row[ci] is None or not str(row[ci]).strip())
												            and ci < len(nx) and nx[ci] is not None and str(nx[ci]).strip())
												 else (row[ci] if ci < len(row) else None))
												for ci in range(max(len(row), len(nx)))
											]
											skip_rows.add(ri + 1)
									amount_cols = [j for j, c in enumerate(row) if j > _j and c is not None
									               and not re.search(r"[\u4e00-\u9fa5]", str(c))
									               and tonum(c) is not None and re.search(r"\d", str(c))
									               and (re.search(r"[,.]", str(c)) or abs(tonum(c)) >= 1000)]
							elif ri > 0 and any(c < len(row) and (row[c] is None or not str(row[c]).strip()) for c in years):
								pr = tb[ri - 1] or []
								if (not "".join(str(c or "") for c in pr[:_j + 1]).strip()
										and any(c < len(pr) and pr[c] is not None and str(pr[c]).strip() and tonum(pr[c]) is not None
										        and (c >= len(row) or row[c] is None or not str(row[c]).strip()) for c in years)
										and not any(c < len(pr) and c < len(row) and pr[c] is not None and str(pr[c]).strip()
										            and row[c] is not None and str(row[c]).strip() for c in years)):
									row = [
										(pr[ci] if (ci in years and (ci >= len(row) or row[ci] is None or not str(row[ci]).strip())
										            and ci < len(pr) and pr[ci] is not None and str(pr[ci]).strip())
										 else (row[ci] if ci < len(row) else None))
										for ci in range(max(len(row), len(pr)))
									]
									amount_cols = [j for j, c in enumerate(row) if j > _j and c is not None
									               and not re.search(r"[\u4e00-\u9fa5]", str(c))
									               and tonum(c) is not None and re.search(r"\d", str(c))
									               and (re.search(r"[,.]", str(c)) or abs(tonum(c)) >= 1000)]
							row_years = years
							# 末行可能出现「本期金额 + 折行负号 '-'」，允许补入裸负号列参与对齐以便跨页续接
							if len(years) == 2 and len(amount_cols) == 1 and ri == len(tb) - 1:
								yr_cols_sorted = sorted(years.keys())
								minus_cols = [j for j, c in enumerate(row) if j > amount_cols[0]
								              and isinstance(c, str) and c.strip() in ("-", "－", "−")
								              and abs(j - yr_cols_sorted[1]) <= 2]
								if len(minus_cols) == 1:
									amount_cols.append(minus_cols[0])
								if len(years) == 2 and is_4col_cons:
									# 4 列并排「合并/母公司」或三季报「7-9月/1-9月」表绝不能把非目标 2 列强行 zip 成「本期+上期」；
									# 仅当表头合并单元格导致 years 指向的列全为空且该行确实存在列数错位（如山东路桥 2013、pdfplumber 拆出子空白列）时，按 +-1 列邻域对齐真实金额列
									row_years = _remap_4col_subcols(row, years, amount_cols) or row_years
							elif len(years) == 2 and len(amount_cols) == 2:
								yr_cols_sorted = sorted(years.keys())
								# 4 列并排「本期合并/本期母公司/上期合并/上期母公司」等宽表，若 years 两列间距>=2且在当前行均有单元格（非合并 None），
								# 绝不可将空本期+有数上期的两列（如 2008合并+2008母公司）重映射到本期/上期
								_wide_aligned = (
									_yr_cols_have_nums
									and yr_cols_sorted[-1] - yr_cols_sorted[0] >= 2
									and len(row) > yr_cols_sorted[-1]
									and (
										all(yc < len(row) and row[yc] is not None for yc in yr_cols_sorted)
										or any(yc in amount_cols for yc in yr_cols_sorted)
									)
								)
								if _wide_aligned:
									pass
								elif not has_three_date_cols or all(abs(ac - yc) <= 1 for ac, yc in zip(amount_cols, yr_cols_sorted)):
									row_years = dict(zip(amount_cols, [years[yc] for yc in yr_cols_sorted]))
								elif mixed_amount_columns:
									continue
							elif (len(years) == 2 and not is_4col_cons and len(amount_cols) == 1
									and all(yc >= len(row) or row[yc] is None for yc in years)):
								_ac = amount_cols[0]
								_near = [yc for yc in sorted(years.keys()) if abs(_ac - yc) <= 1]
								if len(_near) == 1:
									row_years = {_ac: years[_near[0]]}
							raw_lbl = re.sub(r"\s+", "", str(_txt or ""))[:40]
							# 垂直合并单元格「数字在上行、科目名在下行」（如 ST富通 2009 p.48：金额行无科目名，科目名行全部金额格为 None）
							if (all(row[c] is None for c in row_years if c < len(row))
									and not any(abs(tonum(c) or 0) > 0 for c in row[_j + 1:])
									and ri > 0):
								pr = tb[ri - 1] or []
								if (name_cell(pr)[1] is None
										and any(c < len(pr) and pr[c] is not None and re.search(r"\d", str(pr[c])) and tonum(pr[c]) is not None for c in row_years)):
									row = list(pr)
							# 科目名折行：本行没数字，数字在下一行（下一行必须无任何中文科目名，且非「金额在 ri+1、标签在 ri+2/ri+3」的下一科目垂直合并行，严禁窃取缩进的下一科目如「所有者权益合计」「负债合计」）
							elif (all(not str(row[c] or "").strip() for c in row_years if c < len(row)) and not any(abs(tonum(c) or 0) > 0 for c in row[_j + 1:]) and ri + 1 < len(tb)):
								nx = tb[ri + 1] or []
								_nx_j, _nx_lbl = name_cell(nx)
								if (std == "净利润" and _nx_lbl
										and re.match(r"^[（(]?[一二][）)]?\s*按(?:经营持续性|所有权归属)分类", re.sub(r"\s+", "", str(_nx_lbl)))
										and any(c < len(nx) and nx[c] is not None and re.search(r"\d", str(nx[c])) and tonum(nx[c]) is not None for c in row_years)):
									row = list(nx)
									skip_rows.add(ri + 1)
								else:
									_nx_belongs_to_next_lbl = False
									if ri + 2 < len(tb):
										_nx2 = tb[ri + 2] or []
										_n2j, _n2t = name_cell(_nx2)
										_unclosed = (str(_txt).count("（") + str(_txt).count("(")) > (str(_txt).count("）") + str(_txt).count(")"))
										_is_suffix = _unclosed or bool(_n2t and re.match(r"^(?:填列|号填列|以[\u201c\u2018\x22\x27－-]|亏损以|损失以|净额|）|\))", str(_n2t).strip()))
										if _n2t and not _is_suffix and all(c >= len(_nx2) or _nx2[c] is None for c in row_years):
											_nx_belongs_to_next_lbl = True
									if not _nx_belongs_to_next_lbl and not "".join(str(c or "") for c in nx[:_j + 1]).strip() and _nx_lbl is None:
										row = list(nx)
										# 负号悬在科目名上一行同列（如掌趣科技 p87: ['', '-', ''] / ['筹资...净额', None, None] / [None, '428,886,606.60', ...]）
										if ri > 0:
											pr = tb[ri - 1] or []
											if not "".join(str(c or "") for c in pr[:_j + 1]).strip():
												for ci in range(_j + 1, min(len(pr), len(row))):
													if isinstance(pr[ci], str) and pr[ci].strip() in ("-", "－", "−") and row[ci] is not None:
														_cs = str(row[ci]).strip()
														if _cs and not _cs.startswith(("-", "－", "−", "(", "（")) and re.search(r"\d", _cs):
															row[ci] = "-" + _cs
											nx_amts = [j for j, c in enumerate(row) if j > _j and c is not None
											           and not re.search(r"[\u4e00-\u9fa5]", str(c))
											           and tonum(c) is not None and re.search(r"\d", str(c))
											           and (re.search(r"[,.]", str(c)) or abs(tonum(c)) >= 1000)]
											if len(years) == 2 and len(nx_amts) == 2 and not has_three_date_cols and not is_4col_cons:
												_nx_yr_sorted = sorted(years.keys())
												if not (_yr_cols_have_nums and _nx_yr_sorted[-1] - _nx_yr_sorted[0] >= 2 and all(yc < len(row) and row[yc] is not None for yc in _nx_yr_sorted)):
													row_years = dict(zip(nx_amts, [y for _, y in sorted(years.items())]))
											elif len(years) == 2 and is_4col_cons:
												row_years = _remap_4col_subcols(row, years, nx_amts) or row_years
							eff_mult = 1 if std in item_paths.PER_SHARE_ITEMS else mult
							# 仅当本行在 row_years 映射的列中至少有一列非空，或整行其他列均无金额且单元格为明确空串（非合并单元格 None 偏移）时，
							# 才将空单元格记入 table_seen，防止深交所合并单元格列偏移锁死文本兜底，同时防止页脚/串列误填
							row_aligned = any(
								c < len(row) and row[c] is not None and str(row[c]).strip()
								for c in row_years
							)
							other_has_num = any(
								c not in row_years and c > _j and abs(tonum(row[c]) or 0) >= 100
								for c in range(len(row))
							)
							for col, yr in row_years.items():
								if col >= len(row):
									continue
								cell_val = row[col]
								if cell_val is None or (isinstance(cell_val, str) and not cell_val.strip()):
									if cell_val is not None and (is_4col_cons or not other_has_num):
										table_seen.add((yr, std))
										if is_4col_cons:
											table_blank_4col.add((yr, std))
										# 研发期未盈利公司（如科创板创新药）原文营业收入单元格留空，另一年度有数时记 0.0
										if std in ("营业收入", "营业总收入") and any(
											c != col and c < len(row) and row[c] is not None
											and re.search(r"\d", str(row[c])) and tonum(row[c]) is not None
											for c in row_years
										):
											facts.append((yr, std, 0.0, p + 1, "合并" + name, raw_lbl, "", ""))
											n_rows += 1
									continue
								# 单元格仅有负号「-」、数字折到下一行同列（或跨页到下页首行同列，如中设咨询 p.120->121 利润总额）
								if isinstance(cell_val, str) and cell_val.strip() in ("-", "－", "−"):
									if ri + 1 < len(tb):
										nx_r = tb[ri + 1] or []
										nx_lbl = "".join(str(c or "") for c in nx_r[:_j + 1]).strip()
										if not nx_lbl and col < len(nx_r) and nx_r[col] is not None:
											nv = tonum(nx_r[col])
											if nv is not None and nv > 0 and re.search(r"\d", str(nx_r[col])):
												cell_val = "-" + str(nx_r[col]).strip()
									elif ri == len(tb) - 1:
										pending_neg.append((yr, std, col, eff_mult, p + 1, "合并" + name, raw_lbl))
										continue
								v = tonum(cell_val)
								if v is None and isinstance(cell_val, str):
									_cs_raw = cell_val.strip().replace("，", ",").replace(" ", "")
									if re.fullmatch(r"[+-]?\d{1,4}(?:,\d{3,4})+\.\d{2}", _cs_raw) and len(re.sub(r"\D", "", _cs_raw)) <= 14:
										v = tonum(_cs_raw.replace(",", ""))
								if v is None or abs(v * eff_mult) > 1e14:
									continue
								if (eff_mult == 1 and tb_has_decimals and std not in item_paths.PER_SHARE_ITEMS
										and isinstance(cell_val, str) and re.fullmatch(r"\d{1,3}", cell_val.strip()) and 1 <= v <= 200):
									continue
								if (eff_mult == 1 and tb_has_decimals and isinstance(cell_val, str)
										and re.fullmatch(r"(?:199\d|20[0-3]\d)", cell_val.strip())):
									continue
								if std == "营业总收入" and isinstance(cell_val, str) and cell_val.strip() in ("-", "－", "−"):
									table_seen.add((yr, std))
									continue
								table_seen.add((yr, std))
								facts.append((yr, std, v * eff_mult, p + 1, "合并" + name, raw_lbl, fmt_raw_val(cell_val, eff_mult), ""))
								n_rows += 1
			# 文本行兜底：每张表运行一次，仅补表格未命中过的 (年度, 科目)，并严格遵守 do_cut 裁切与止步边界
			has = {(f[0], f[1]) for f in facts if f[2] != 0} | table_seen
			txt_facts = parse_text_pages(pdf, used_seg or seg, report_year, None, global_mult, "合并" + name, resolver=item_paths.GENERAL_RESOLVER, report_period=report_period)
			added = 0
			for f_row in txt_facts:
				k = (f_row[0], f_row[1])
				if k in has:
					# Broken grid rows can have a blank cell although the printed
					# amount sits on the next text baseline. Only fill it when the
					# same text row also reproduces the other year's table value.
					# 4 列合并/母公司表里空格明确代表当年合并无发生额，绝不可让文本兜底把另一年度或母公司列串填进来。
					if k in table_blank_4col:
						continue
					existing = [f for f in facts if (f[0], f[1]) == k]
					support = any(tf[0] != f_row[0] and tf[1] == f_row[1] and tf[3] == f_row[3]
					              and any(f[0] == tf[0] and f[1] == tf[1] and f[3] == tf[3]
					                      and abs(f[2] - tf[2]) < 0.001 for f in facts) for tf in txt_facts)
					if existing or not support:
						continue
				has.add(k)
				facts.append(f_row)
				added += 1
			if added:
				report.append("%s: 文本兜底补充 %d 条" % (name, added))
			report.append("%s: 定位 %d 页, 提取 %d 条" % (name, len(seg), n_rows))

	if company is None:
		company = os.path.splitext(os.path.basename(path))[0].split("：")[0]

	if report_year:
		facts = [f for f in facts if f[0] in (report_year, report_year - 1)]

	df = pd.DataFrame(facts, columns=PROV_COLS)
	df.insert(0, "公司", company)
	# 去重：同一 科目/年度 保留绝对值最大的一条（避免合计行/续页重复）
	keep = df.groupby(["公司", "年度", "标准项目"])["金额"].apply(lambda s: s.abs().idxmax())
	df = df.loc[keep.values].reset_index(drop=True)
	k = _unit_check(path, df, report_year, report_period=report_period)
	if k != 1:
		mask = ~df["标准项目"].isin(item_paths.PER_SHARE_ITEMS)
		df.loc[mask, "金额"] = df.loc[mask, "金额"] * k
		if "原值" in df.columns and k < 1:
			df.loc[mask, "原值"] = df.loc[mask, "原值"].astype(str).str.replace(r"（(?:千元|万元|百万元|亿元)）$", "", regex=True)
		report.append("单位校正：按「主要会计数据」把报表金额 ×%g" % k)
	else:
		k_cf = _unit_check_cashflow(path, df, report_year)
		if k_cf != 1 and "原表" in df.columns:
			cf_mask = df["原表"].astype(str).str.contains("现金流量", na=False) & (~df["标准项目"].isin(item_paths.PER_SHARE_ITEMS))
			df.loc[cf_mask, "金额"] = df.loc[cf_mask, "金额"] * k_cf
			report.append("现金流量表单位校正：按「主要会计数据」×%g" % k_cf)
	df.attrs["period"] = report_period
	df.attrs["report_year"] = report_year
	return df, report



def _remap_4col_subcols(row, years, amount_cols):
	"""4 列表遇到 pdfplumber 拆分出子空白列时，按 ±1 列邻域对齐真实金额列。"""
	yr_cols_sorted = sorted(years.keys())
	all_none = all(yc >= len(row) or row[yc] is None for yc in yr_cols_sorted)
	all_blank = all(yc >= len(row) or row[yc] is None or not str(row[yc]).strip() for yc in yr_cols_sorted)
	if not amount_cols or not all_blank:
		return None
	if not (len(amount_cols) >= 4 or (all_none and min(yr_cols_sorted) <= 2)):
		return None
	mapped = {}
	for yc in yr_cols_sorted:
		near_ac = [ac for ac in amount_cols if abs(ac - yc) <= 1 and ac not in mapped]
		if near_ac:
			mapped[near_ac[0]] = years[yc]
	return mapped or None


if __name__ == "__main__":
	p = sys.argv[1]
	df, rep = parse(p)
	print("\n".join(rep))
	print()
	print("总行数:", len(df))
	print("科目数:", df["标准项目"].nunique(), " 年度:", sorted(df["年度"].unique()))
	print()
	piv = df.pivot_table(index="标准项目", columns="年度", values="金额", aggfunc="first")
	cols = [c for c in ("总资产", "总负债", "所有者权益", "营业收入", "净利润", "经营现金流净额") if c in piv.index]
	print((piv.loc[cols] / 1e8).round(2).to_string())

