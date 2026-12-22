# -*- coding: utf-8 -*-
"""
parse_postprocess.py —— Office 表格解析、单位校正、符号修正与勾稽校验
"""
import os
import re
import pandas as pd
from . import pdftext
from . import item_paths
from .parse_text_helper import (
    PROV_COLS, UNIT_MULT, YEAR_RE, _norm_title, clean,
    find_year_cols, fix_glyphs, fmt_raw_val, name_cell, page_unit, period_years, tonum,
)

OFFICE_EXT = (".xlsx", ".xlsm", ".xls", ".docx")


def _office_tables(path):
	"""Excel / Word → [(表名, 上下文文字, 行列表)]；上下文用于识别单位、年份、母公司"""
	ext = os.path.splitext(path)[1].lower()
	out = []
	if ext in (".xlsx", ".xlsm"):
		import openpyxl
		wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
		for ws in wb.worksheets:
			rows = [list(r) for r in ws.iter_rows(values_only=True)]
			out.append((ws.title, ws.title, rows))
		wb.close()
	elif ext == ".xls":
		try:
			import xlrd
		except ImportError:
			raise ValueError("暂不支持 .xls（服务器缺少 xlrd），请在 Excel 里另存为 .xlsx 后再上传")
		book = xlrd.open_workbook(path)
		for sh in book.sheets():
			rows = [sh.row_values(i) for i in range(sh.nrows)]
			out.append((sh.name, sh.name, rows))
	elif ext == ".docx":
		import docx
		from docx.table import Table
		from docx.text.paragraph import Paragraph
		doc = docx.Document(path)
		recent = []
		n = 0
		for el in doc.element.body.iterchildren():
			tag = el.tag.rsplit("}", 1)[-1]
			if tag == "p":
				t = Paragraph(el, doc).text.strip()
				if t:
					recent = (recent + [t])[-3:]
			elif tag == "tbl":
				n += 1
				rows = [[c.text for c in r.cells] for r in Table(el, doc).rows]
				out.append(("表%d" % n, " ".join(recent), rows))
				recent = []
	else:
		raise ValueError("不支持的格式: " + ext)
	return out


def _unit_of(text):
	u = page_unit(text)
	if u is not None:
		return u
	if "单位" not in text:
		return None
	for k in ("百万元", "亿元", "万元", "千元", "元"):
		if k in text:
			return UNIT_MULT[k]
	return None


def parse_office(path, company=None, tables=None, file_year=None):
	"""Excel / Word 版财务报表：表头带年份（或期末/期初）、首列是科目名。
	tables 给定时直接用（扫描件识别出的表格），格式同 _office_tables 的返回值"""
	if tables is None:
		tables = _office_tables(path)
	report = []
	parsed = []                       # [(是否母公司, facts)]
	if file_year is None:
		m = YEAR_RE.search(os.path.basename(path))
		file_year = int(m.group(1)) if m else None
	for title, ctx, rows in tables:
		rows = [r for r in rows if r is not None]
		if len(rows) < 2:
			continue
		head = ctx + " " + " ".join(str(c) for r in rows[:4] for c in r if c not in (None, ""))
		mult = _unit_of(head) or 1
		hi, years = None, {}
		for i, r in enumerate(rows[:15]):
			y = {j: v for j, v in find_year_cols([r]).items()
			     if j > 0 and isinstance(r[j], str) and len(r[j]) <= 45
			     and (tonum(r[j]) is None or re.fullmatch(r"20\d{2}", r[j].strip()))}
			if len(y) > len(years):
				hi, years = i, y
		if not years:
			ym = re.search(r"(20\d{2})\s*年", head)
			ry = int(ym.group(1)) if ym else file_year
			for i, r in enumerate(rows[:15]):
				y = period_years([None] + list(r[1:]), ry)
				if y:
					hi, years = i, y
					break
		if not years:
			continue
		facts = []
		tracker = item_paths.GENERAL_RESOLVER.new_tracker(title)
		for r in rows[hi + 1:]:
			_j, txt = name_cell(r)
			if txt is None:
				continue
			std = tracker.step(txt, clean)
			if not std:
				continue
			meta = r[-1] if (r and isinstance(r[-1], dict)) else {}
			p_no = meta.get("_page")
			sh_name = meta.get("_sheet") or title
			y_box = meta.get("_y") or ""
			raw_lbl = re.sub(r"\s+", "", str(txt or ""))[:40]
			eff_mult = 1 if std in item_paths.PER_SHARE_ITEMS else mult
			for col, yr in years.items():
				if col >= len(r) or r[col] is None or (isinstance(r[col], str) and not r[col].strip()):
					continue
				v = tonum(r[col])
				if v is not None:
					facts.append((yr, std, v * eff_mult, p_no, sh_name, raw_lbl, fmt_raw_val(r[col], eff_mult), y_box))
		if facts:
			_p_ctx = re.sub(r"归属于母公司", "", title + " " + ctx + " " + " ".join(
				str(c) for r in rows[:3] for c in r if c not in (None, "") and not isinstance(c, dict)))
			is_parent = ("母公司" in _p_ctx) and ("合并" not in title)
			parsed.append((is_parent, facts))
			report.append("%s: %s提取 %d 条" % (title, "母公司表，" if is_parent else "", len(facts)))
	if any(not p for p, _ in parsed):
		parsed = [x for x in parsed if not x[0]]
	facts = [f for _, fs in parsed for f in fs]
	if not facts:
		raise ValueError("没有在 Excel/Word 里找到可识别的报表（需要表头含年份、首列为科目名）")

	if company is None:
		company = os.path.splitext(os.path.basename(path))[0].split("：")[0]
	df = pd.DataFrame(facts, columns=PROV_COLS)
	df.insert(0, "公司", company)
	keep = df.groupby(["公司", "年度", "标准项目"])["金额"].apply(lambda s: s.abs().idxmax())
	df = df.loc[keep.values].reset_index(drop=True)
	return df, report



_SUMMARY_START_RE = re.compile(r"主要会计数据|主要财务数据|财务摘要|会计数据和财务指标")
_SUMMARY_SOFT_END_RE = re.compile(r"(?<!扣除)非经常性损益(?:项目|明细|表)")
_SUMMARY_END_RE = re.compile(
	r"主要会计数据和财务指标的说明|主要财务指标的说明"
	r"|境内外会计准则|按(?:香港|国际|境外)(?:财务|会计)?(?:报告)?准则"
	r"|股东总数|前十名股东|第[三四五]节\s*(?:重要事项|股份变动|股东|经营情况|董事会报告|管理层讨论|公司业务)"
	r"|重要事项|委托理财|主营业务分析|经营情况的讨论"
)
_TOC_DOTS_RE = re.compile(r"[.…·]{4,}\s*\d+")
_SUMMARY_NUM_PAT = r"(-?(?:\d{1,3}(?:,\d{3})+(?:\.\d{1,2})?|\d{4,}(?:\.\d{1,2})?))(?![\d.,，%％])"


def _norm_summary_text(raw):
	"""折叠中文标签换行与空白，但保留数字列之间的空格，避免相邻两列数字粘连（如 -658 437 -> -658437）。"""
	s = re.sub(r"(?<=[\d%％\-])\s+(?=[-+\d])", "\x00", fix_glyphs(raw or ""))
	return re.sub(r"\s+", "", s).replace("\x00", " ")


def _summary_slices(path, max_pages=25):
	"""提取财报前部「主要会计数据 / 主要财务指标」正文片段。
	遇「非经常性损益」子表时仅跳过该子表（兼顾南京银行等将其置于可比期指标前的版式）；
	遇境外准则/股东总数/重要事项/第三四节等硬边界时立即终止。"""
	ps = pdftext.pages(path) or []
	in_summary = False
	started_once = False
	span = 0
	for i in range(min(max_pages, len(ps))):
		raw = fix_glyphs(pdftext.text(path, i) or pdftext.flat(path, i) or "")
		if not raw:
			continue
		if "目录" in raw[:120] or len(_TOC_DOTS_RE.findall(raw)) >= 3:
			continue
		if in_summary:
			span += 1
			if span > 2:
				return
		cursor = 0
		while cursor < len(raw):
			hard_m = _SUMMARY_END_RE.search(raw, cursor)
			if in_summary:
				soft_m = _SUMMARY_SOFT_END_RE.search(raw, cursor)
				if hard_m and (not soft_m or hard_m.start() <= soft_m.start()):
					if hard_m.start() > cursor:
						yield raw[cursor:hard_m.start()]
					return
				if soft_m:
					if soft_m.start() > cursor:
						yield raw[cursor:soft_m.start()]
					in_summary = False
					cursor = soft_m.end()
					continue
				yield raw[cursor:]
				break
			start_m = _SUMMARY_START_RE.search(raw, cursor)
			if hard_m and (started_once or start_m) and (not start_m or hard_m.start() < start_m.start()):
				return
			if not start_m:
				break
			cursor = max(cursor, start_m.start() - 100)
			in_summary = True
			started_once = True
			span = 0


def _unit_check(path, df, report_year, report_period="FY"):
	"""用前面「主要会计数据」表里的总资产 / 营业收入对照报表金额，
	支持双向校正（既纠漏乘 10^3~10^6，也纠误乘 10^-8~10^-1）→ 返回应乘的倍数"""
	if report_year is None or df.empty:
		return 1
	num_pat = r"((?:\d{1,3}(?:,\d{3})+(?:\.\d{1,2})?|\d{5,}(?:\.\d{1,2})?))(?![\d.,，%％])"
	check_specs = [
		(
			["总资产"],
			re.compile(r"(?:总资产|资产总计|资产总额)[（(](元|千元|万元|百万元|亿元)[）)](?:\s*[-—–－/]{2,6})*\s*" + num_pat),
			re.compile(r"(?:总资产|资产总计|资产总额)\s*" + num_pat),
		),
	]
	if report_period != "Q3":
		check_specs.insert(
			0,
			(
				["营业收入", "营业总收入"],
				re.compile(r"营业(?:总)?收入[（(](元|千元|万元|百万元|亿元)[）)](?:\s*[-—–－/]{2,6})*\s*" + num_pat),
				re.compile(r"营业(?:总)?收入\s*" + num_pat),
			),
		)
	max_amt = float(df.loc[~df["标准项目"].isin(item_paths.PER_SHARE_ITEMS), "金额"].abs().max()) if not df.empty else 0.0
	factors = (1000, 10000, 1000000, 0.1, 0.01, 0.001, 0.0001, 1e-6, 1e-8)
	sum_unit = None
	for raw_slice in _summary_slices(path, max_pages=25):
		u = page_unit(raw_slice)
		if u:
			sum_unit = u
		t = _norm_summary_text(raw_slice)
		for std_items, pat_in, pat_pl in check_specs:
			m = df[(df["年度"] == report_year) & (df["标准项目"].isin(std_items))]
			if m.empty:
				continue
			mine = float(m["金额"].abs().max())
			g = pat_in.search(t)
			if g:
				ref = (tonum(g.group(2)) or 0) * UNIT_MULT.get(g.group(1), 1)
			elif sum_unit:
				g2 = pat_pl.search(t)
				ref = (tonum(g2.group(1)) or 0) * sum_unit if g2 else 0
			else:
				ref = 0
			if not ref or not mine:
				continue
			if abs(mine / ref - 1) < 0.05:
				return 1
			for k in factors:
				if abs(mine * k / ref - 1) < 0.02:
					if k > 1 and max_amt * k > 1e14:
						continue
					return k
	return 1


def _unit_check_cashflow(path, df, report_year):
	"""单表兜底：当资产负债表/利润表量级正确、但现金流量表单独漏标或错标单位（如三一重能 2026Q1）时，
	用「主要会计数据」里的经营活动产生的现金流量净额交叉校正现金流量表倍数。"""
	if report_year is None or df.empty or "原表" not in df.columns:
		return 1
	m = df[(df["年度"] == report_year) & (df["标准项目"] == "经营现金流净额")]
	if m.empty:
		return 1
	mine = abs(float(m["金额"].iloc[0]))
	if not mine:
		return 1
	cf_mask = df["原表"].astype(str).str.contains("现金流量", na=False) & (~df["标准项目"].isin(item_paths.PER_SHARE_ITEMS))
	max_cf = float(df.loc[cf_mask, "金额"].abs().max()) if cf_mask.any() else mine
	factors = (1000, 10000, 1000000, 0.001, 0.0001, 1e-6)
	pat_inline = re.compile(
		r"经营活动产生的现金流量净额[（(](元|千元|万元|百万元|亿元)[）)](?:\s*[-—–－/]{2,6})*\s*" + _SUMMARY_NUM_PAT
	)
	pat_plain = re.compile(
		r"经营活动产生的现金流量净额(?:\s*[-—–－/]{2,6})*\s*" + _SUMMARY_NUM_PAT + r"\s*(亿元|百万元|万元|千元|元)?"
	)
	sum_unit = None
	for raw_slice in _summary_slices(path, max_pages=15):
		u = page_unit(raw_slice)
		if u:
			sum_unit = u
		t = _norm_summary_text(raw_slice)
		g = pat_inline.search(t)
		if g:
			ref = abs((tonum(g.group(2)) or 0) * UNIT_MULT.get(g.group(1), 1))
		else:
			g2 = pat_plain.search(t)
			if g2 and (g2.group(2) or sum_unit):
				mult = UNIT_MULT.get(g2.group(2), sum_unit)
				ref = abs((tonum(g2.group(1)) or 0) * mult)
			else:
				ref = 0
		if not ref:
			continue
		if abs(mine / ref - 1) < 0.05:
			return 1
		for k in factors:
			if abs(mine * k / ref - 1) < 0.02:
				if k > 1 and max_cf * k > 1e14:
					continue
				return k
		return 1
	return 1



SIGN_POS = ("营业外支出", "所得税费用", "营业成本", "销售费用", "管理费用", "研发费用", "利息费用")


def _fix_signs(df):
	"""港式/国际版式把费用列成「(1,234)」→ 解析成负数；按恒等式能对上时翻成正数"""
	p = df.pivot_table(index="标准项目", columns="年度", values="金额", aggfunc="first")
	for y in p.columns:
		def v(k):
			return float(p.loc[k, y]) if (k in p.index and pd.notna(p.loc[k, y])) else None
		flip = set()
		negate = set()
		tp, tax, npr = v("利润总额"), v("所得税费用"), v("净利润")
		if None not in (tp, tax, npr) and abs(tp - tax - npr) > 1:
			if tax < 0 and abs(tp - abs(tax) - npr) <= max(1.0, abs(npr) * 1e-6):
				flip.add("所得税费用")
			elif tax > 0 and abs(tp - (-tax) - npr) <= max(1.0, abs(npr) * 1e-6):
				negate.add("所得税费用")
		op, oi, oe = v("营业利润"), v("营业外收入"), v("营业外支出")
		if None not in (op, oi, oe, tp) and oe < 0 and abs(op + oi - abs(oe) - tp) <= max(1.0, abs(tp) * 1e-6):
			flip.add("营业外支出")
		rev = v("营业收入")
		for k in ("营业成本", "销售费用", "管理费用", "研发费用"):
			x = v(k)
			if x is not None and x < 0 and rev and rev > 0 and abs(x) <= rev * 1.5:
				flip.add(k)
		for k in flip:
			m = (df["年度"] == y) & (df["标准项目"] == k)
			df.loc[m, "金额"] = df.loc[m, "金额"].abs()
		for k in negate:
			m = (df["年度"] == y) & (df["标准项目"] == k)
			df.loc[m, "金额"] = -df.loc[m, "金额"].abs()
	return df


def _inherit_prov(df, y, items, raw_name=None, raw_val="由同表科目推算"):
	sub = df[(df["年度"] == y) & (df["标准项目"].isin(items))] if "页码" in df.columns else pd.DataFrame()
	if sub.empty:
		return {"页码": None, "原表": "", "原名": raw_name or "", "原值": raw_val, "行框": ""}
	r = sub.iloc[0]
	return {
		"页码": r.get("页码"),
		"原表": r.get("原表") or "",
		"原名": raw_name if raw_name is not None else (r.get("原名") or ""),
		"原值": (r.get("原值") or "") if raw_name is None else raw_val,
		"行框": r.get("行框") or "",
	}


def finish(df):
	"""兜底：所有者权益缺失时用 资产-负债 推导"""
	if df.empty:
		return df
	_attrs = dict(df.attrs)
	df = _fix_signs(df)
	# 单年错位兜底：若某可选损益项（营业外收入/营业外支出/所得税费用）在两年度中仅一年有值、另一年缺失，
	# 且将该值移至缺失年度后两个年度的对应恒等式均从不平变为精确闭合（误差<=1），则修正其归属年度。
	p_sh = df.pivot_table(index="标准项目", columns="年度", values="金额", aggfunc="first")
	ys_sh = sorted(p_sh.columns)
	if len(ys_sh) == 2:
		y0, y1 = ys_sh[0], ys_sh[1]
		def _pv(k, yy):
			return float(p_sh.loc[k, yy]) if (k in p_sh.index and pd.notna(p_sh.loc[k, yy])) else None
		for item_k, eq_kind in (("所得税费用", "tax"), ("营业外支出", "nonop"), ("营业外收入", "nonop")):
			v0, v1 = _pv(item_k, y0), _pv(item_k, y1)
			if (v0 is None) == (v1 is None):
				continue
			src_y, dst_y, val = (y1, y0, v1) if v0 is None else (y0, y1, v0)
			if not val:
				continue
			if eq_kind == "tax":
				tp_s, np_s = _pv("利润总额", src_y), _pv("净利润", src_y)
				tp_d, np_d = _pv("利润总额", dst_y), _pv("净利润", dst_y)
				if None in (tp_s, np_s, tp_d, np_d):
					continue
				if (abs((tp_s - val) - np_s) > 1.0 and abs(tp_s - np_s) <= 1.0
				    and abs((tp_d - val) - np_d) <= 1.0):
					df.loc[(df["年度"] == src_y) & (df["标准项目"] == item_k), "年度"] = dst_y
			else:
				op_s, tp_s = _pv("营业利润", src_y), _pv("利润总额", src_y)
				op_d, tp_d = _pv("营业利润", dst_y), _pv("利润总额", dst_y)
				other_k = "营业外收入" if item_k == "营业外支出" else "营业外支出"
				o_s, o_d = _pv(other_k, src_y) or 0.0, _pv(other_k, dst_y) or 0.0
				if None in (op_s, tp_s, op_d, tp_d):
					continue
				sgn = -1.0 if item_k == "营业外支出" else 1.0
				o_sgn = -sgn
				if (abs((op_s + sgn * val + o_sgn * o_s) - tp_s) > 1.0
				    and abs((op_s + o_sgn * o_s) - tp_s) <= 1.0
				    and abs((op_d + sgn * val + o_sgn * o_d) - tp_d) <= 1.0):
					df.loc[(df["年度"] == src_y) & (df["标准项目"] == item_k), "年度"] = dst_y
	# 「一、营业总收入 / 其中：营业收入」版式里没有单列营业收入时，营业收入可能抓到别处的小数字；
	# 明显小于营业成本时，用营业总收入替代
	p = df.pivot_table(index="标准项目", columns="年度", values="金额", aggfunc="first")
	for y in p.columns:
		def v(k):
			return float(p.loc[k, y]) if (k in p.index and pd.notna(p.loc[k, y])) else None
		rev, tot, cost = v("营业收入"), v("营业总收入"), v("营业成本")
		# 营业总收入不到营业收入一半、或营业收入不到营业总收入一半，都说明抓错了行
		# （证券公司「营业收入」是分段标题，数字被下一行的「手续费及佣金净收入」吃掉）
		if tot and tot > 0 and (rev is None or (cost and rev < cost * 0.5) or abs(rev) < abs(tot) * 0.5):
			m = (df["年度"] == y) & (df["标准项目"] == "营业收入")
			pv = _inherit_prov(df, y, ["营业总收入"])
			if m.any():
				df.loc[m, "金额"] = tot
				if "页码" in df.columns:
					for pk, pv_v in pv.items():
						df.loc[m, pk] = pv_v
			else:
				row_d = {"公司": df["公司"].iloc[0], "年度": y, "标准项目": "营业收入", "金额": tot}
				if "页码" in df.columns:
					row_d.update(pv)
				df = pd.concat([df, pd.DataFrame([row_d])], ignore_index=True)
	p = df.pivot_table(index="标准项目", columns="年度", values="金额", aggfunc="first")
	rows = []
	for y in p.columns:
		def v(k):
			return float(p.loc[k, y]) if (k in p.index and pd.notna(p.loc[k, y])) else None
		co = df["公司"].iloc[0]
		# 合计行折行 / 和别的列挤在一行没读到时，用同表的分项推出来
		if v("经营现金流净额") is None and None not in (v("经营现金流入"), v("经营现金流出")):
			rows.append(dict({"公司": co, "年度": y, "标准项目": "经营现金流净额",
			                  "金额": v("经营现金流入") - abs(v("经营现金流出"))},
			                 **_inherit_prov(df, y, ["经营现金流入", "经营现金流出"], "经营现金流入 − 经营现金流出")))
		# 净利润原格缺失时，只在归母+少数与利润总额-所得税两条独立路径一致时补算。
		np_parent, np_minority = v("归母净利润"), v("少数股东损益")
		tp, tax = v("利润总额"), v("所得税费用")
		if v("净利润") is None and None not in (np_parent, np_minority, tp, tax):
			np_sum = np_parent + np_minority
			if abs(np_sum - (tp - tax)) <= max(1.0, abs(np_sum) * 1e-6):
				rows.append(dict({"公司": co, "年度": y, "标准项目": "净利润", "金额": np_sum},
				                 **_inherit_prov(df, y, ["归母净利润", "少数股东损益"], "归母净利润 + 少数股东损益")))
		a, l, e = v("总资产"), v("总负债"), v("所有者权益")
		if l is None and None not in (v("流动负债"), v("非流动负债")):
			l = v("流动负债") + v("非流动负债")
			rows.append(dict({"公司": co, "年度": y, "标准项目": "总负债", "金额": l},
			                 **_inherit_prov(df, y, ["流动负债", "非流动负债"], "流动负债合计 + 非流动负债合计")))
		if l is None and a is not None and e is not None:
			l = a - e
			rows.append(dict({"公司": co, "年度": y, "标准项目": "总负债", "金额": l},
			                 **_inherit_prov(df, y, ["总资产", "所有者权益"], "资产总计 − 所有者权益合计")))
		if e is None and a is not None and l is not None:
			rows.append(dict({"公司": co, "年度": y, "标准项目": "所有者权益", "金额": a - l},
			                 **_inherit_prov(df, y, ["总资产", "总负债"], "资产总计 − 负债合计")))
	if rows:
		df = pd.concat([df, pd.DataFrame(rows)], ignore_index=True)

	# 「所有者权益」可能抓到别处的同名行（如权益变动表）；
	# 归母权益 + 少数股东权益 是同表相邻两行，更可靠，且能用资产-负债交叉验证
	p = df.pivot_table(index="标准项目", columns="年度", values="金额", aggfunc="first")
	fix = []
	for y in p.columns:
		def v(k):
			return float(p.loc[k, y]) if (k in p.index and pd.notna(p.loc[k, y])) else None
		a, l, e = v("总资产"), v("总负债"), v("所有者权益")
		parent, minority = v("归母权益"), v("少数股东权益")
		if parent is None or minority is None or a is None or l is None:
			continue
			derived = parent + minority
			err_d = abs(derived - (a - l))
			if err_d > max(1.0, abs(a) * 0.005):
				continue                      # 归母+少数 本身对不上资产负债表，不动
			if e is not None:
				err_e = abs(e - (a - l))
				# 原有「所有者权益」已经平账、或比 归母+少数 更接近 资产-负债 时，绝不覆写！
				if err_e <= max(1.0, abs(a) * 1e-4) or err_e <= err_d:
					continue
			if e is None or abs(e - derived) > 1:
				fix.append((y, derived))
	for y, val in fix:
		mask = (df["年度"] == y) & (df["标准项目"] == "所有者权益")
		pv = _inherit_prov(df, y, ["归母权益", "少数股东权益"], "归母股东权益 + 少数股东权益")
		if mask.any():
			df.loc[mask, "金额"] = val
			if "页码" in df.columns:
				for pk, pv_v in pv.items():
					df.loc[mask, pk] = pv_v
		else:
			row_d = {"公司": df["公司"].iloc[0], "年度": y, "标准项目": "所有者权益", "金额": val}
			if "页码" in df.columns:
				row_d.update(pv)
			df = pd.concat([df, pd.DataFrame([row_d])], ignore_index=True)
	df.attrs.update(_attrs)
	return df


def _reported_rounding(df, year, items):
    """Maximum addition error from the displayed precision of the actual operands."""
    if "原值" not in df.columns:
        return 1.0
    error = 0.0
    for item in items:
        rows = df.loc[(df["年度"] == year) & (df["标准项目"] == item), "原值"]
        if rows.empty:
            continue
        raw = str(rows.iloc[0])
        unit = max((v for k, v in UNIT_MULT.items() if k != "元" and k in raw), default=1)
        amount = re.search(r"-?\d[\d,]*(?:\.(\d+))?", raw)
        if amount:
            precision = len(amount.group(1) or "")
            error += unit * (10 ** -precision) / 2
    return max(1.0, error + 1e-5)


def validate(df):
	"""三大恒等式校验 -> [(说明, 是否通过, 差额)]"""
	p = df.pivot_table(index="标准项目", columns="年度", values="金额", aggfunc="first")
	out = []
	for y in p.columns:
		def v(k):
			return float(p.loc[k, y]) if (k in p.index and pd.notna(p.loc[k, y])) else None
		# 1) 资产 = 负债 + 所有者权益
		a, l, e = v("总资产"), v("总负债"), v("所有者权益")
		if None not in (a, l, e):
			d = a - l - e
			out.append(("%d 资产 = 负债 + 权益" % y, abs(d) <= max(1.0, abs(a) * 1e-6, _reported_rounding(df, y, ["总资产", "总负债", "所有者权益"])), d))
		# 2) 净利润 = 利润总额 - 所得税
		tp, tax, npr = v("利润总额"), v("所得税费用"), v("净利润")
		if None not in (tp, tax, npr):
			d = tp - tax - npr
			out.append(("%d 净利润 = 利润总额 - 所得税" % y, abs(d) <= max(1.0, abs(npr) * 1e-6, _reported_rounding(df, y, ["利润总额", "所得税费用", "净利润"])), d))
		# 3) 利润总额 = 营业利润 + 营业外收入 - 营业外支出
		op, oi, oe2, tp2 = v("营业利润"), v("营业外收入"), v("营业外支出"), v("利润总额")
		if None not in (op, oi, oe2, tp2):
			d = op + oi - oe2 - tp2
			out.append(("%d 利润总额 = 营业利润 + 营业外收支净额" % y, abs(d) <= max(1.0, abs(tp2) * 1e-6, _reported_rounding(df, y, ["利润总额", "营业利润", "营业外收入", "营业外支出"])), d))
	return out
