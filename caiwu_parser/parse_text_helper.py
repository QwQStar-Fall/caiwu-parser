# -*- coding: utf-8 -*-
"""
parse_text_helper.py —— 财报 PDF 文本行清理、日期/报告期识别与文本模式主表抽取
"""
import re
import unicodedata
from . import pdftext
from . import item_paths
from .config_loader import load_config
from .parse_line_utils import (  # noqa: F401
    _NEW_ITEM_LEAD_RE, _NOTE_REF_RE, _NUM_OR_DASH_RE, _TEXT_LINE,
    _clean_text_rest, _extract_line_pairs, _financial_page, _footer_tokens,
    _is_continuation_val_line, _join_wrapped_negative_amounts, tonum,
)

YEAR_RE = re.compile(r"(20\d{2})")
_TITLES_CFG = load_config("parse_titles")
TITLES = dict(_TITLES_CFG["TITLES"])
ALL_TITLES = list(_TITLES_CFG["ALL_TITLES"])

UNIT_MULT = {"元": 1, "千元": 1e3, "万元": 1e4, "百万元": 1e6, "亿元": 1e8}
_UNIT_EXPLICIT_RE = re.compile(
    r"(?:金额[单]?位|货币单位|单位)(?:均为|为)?[:：]?\s*(?:[（(]?人民币[）)]?)?\s*(百万元|亿元|万元|千元|元)"
    r"|币种[:：为]{0,2}\s*(?:[（(]?人民币[）)]?)?\s*(百万元|亿元|万元|千元|元)"
)
_UNIT_RE = re.compile(
    _UNIT_EXPLICIT_RE.pattern + r"|(?<![\d.])人民币\s*(百万元|亿元|万元|千元)(?!\d)|(?<![\d.])(百万元|亿元|万元|千元)\s*人民币"
)
_UNIT_PROSE_NOISE_RE = re.compile(r"注册资本|募集资金|投资|不超过|担保|授信|余额|合计|共计|约为|超过|人民币[\d,.]+|指人民币|元、万元|释义")

# 整行只写「人民币元」的版式（万科等）：不能把正文里零散出现的「人民币元」也算成单位声明
_UNIT_YUAN_LINE = re.compile(r"^[（(]?人民币[:：]?元[)）]?$")
_STMT_BODY_START_RE = re.compile(
    r"流动资产[:：]?|货币资金[\d,（(]|一[、.．]营业(?:总)?收入|一[、.．]主营业务收入"
    r"|经营活动产生的现金流量|利息净收入[\d,（(]|保险服务收入[\d,（(]"
)


def page_unit(txt):
	"""页面上声明的金额单位 → 倍数；没有声明返回 None（调用方沿用上一页）"""
	raw = fix_glyphs(txt or "")
	flat = re.sub(r"\s+", "", raw)
	# 优先在表体首行之前的表头区域查找单位声明，避免正文/附注中偶发「人民币万元/亿元」覆盖真实表头单位
	body_m = _STMT_BODY_START_RE.search(flat)
	head_flat = flat[:body_m.start()] if body_m else flat
	ms = []
	for m in _UNIT_RE.finditer(head_flat):
		is_explicit = bool(m.group(1) or m.group(2))
		if not is_explicit:
			ctx = head_flat[max(0, m.start() - 16):min(len(head_flat), m.end() + 16)]
			if _UNIT_PROSE_NOISE_RE.search(ctx):
				continue
		ms.append(m)
	if ms:
		# 一页里有多处单位声明（如前节表「单位：万元」+ 本表头「单位：元」）时，以表头内最后一处、紧挨表格的为准
		m = ms[-1]
		u = next((g for g in m.groups() if g), None)
		return UNIT_MULT[u] if u else None
	if body_m:
		# 若表头区域未找到，只在全文里查找显式「单位：xx」（不匹配正文行中孤立的「人民币万元」）
		ms_exp = list(_UNIT_EXPLICIT_RE.finditer(flat))
		if ms_exp:
			m = ms_exp[0]
			u = next((g for g in m.groups() if g), None)
			return UNIT_MULT[u] if u else None
	# 兜底：整行就是「人民币元」，或短行以「人民币元」结尾（迈瑞「2025年12月31日 人民币元」）
	for ln in raw.splitlines():
		s = re.sub(r"\s+", "", ln)
		if not s:
			continue
		if _UNIT_YUAN_LINE.match(s) or (s.endswith("人民币元") and len(s) <= 30):
			return 1
	return None


# 科目路径映射统一由 item_paths.GENERAL_PATHS / GENERAL_RESOLVER 管理（按「报表/区块/父科目/子科目」消歧）
# EXTRA_ALIAS 保留为兼容只读视图（仅含全局无歧义科目，不含 优先股/永续债/可转债/数据资源/利息收入 等歧义子项）
EXTRA_ALIAS = item_paths.GENERAL_RESOLVER.unambiguous_flat


def name_cell(row):
    """科目名不一定在第 0 列（有的报表前面有一列空列）。
    取前 3 列里第一个"像科目名"的单元格：含中文或字母、不是纯数字。"""
    for j in range(min(3, len(row))):
        v = row[j]
        if v is None:
            continue
        s = str(v).strip()
        if not s:
            continue
        if re.search(r"[\u4e00-\u9fa5A-Za-z]", s):
            return j, s
        return None, None      # 第一个非空单元格就是数字 → 不是科目行
    return None, None


# 部分年报的字体映射有问题，把「并」印成「幵」、「份」印成「仹」等，匹配前先纠正
GLYPH_FIX = str.maketrans({
	"幵": "并", "仹": "份", "陉": "限", "陋": "除",
	"劢": "动", "癿": "的", "殎": "母", "贶": "费", "仐": "他",
	"呾": "和", "巟": "工", "讣": "认",
	"兎": "入", "釐": "金", "叏": "取", "徇": "得",
	"俅": "保", "巫": "已", "敁": "效",
})
_GLYPH_MARKERS = set("幵仹陉陋劢癿殎贶仐呾巟讣兎釐叏徇俅巫敁")
_GLYPH_FIX_EXT = str.maketrans({"事": "二", "亏": "五", "丨": "中"})
_TRAD_CFG = load_config("trad_to_simp")
_TRAD_CHARS = set(_TRAD_CFG["CHARS"])
_TRAD_TRANS = str.maketrans({**_TRAD_CFG["CHARS"], **_TRAD_CFG["GLYPH_PUNCT"]})
_TRAD_PUNCT_TRANS = str.maketrans(_TRAD_CFG["TRAD_PUNCT"])


def _collapse_compat_radicals(s):
	"""Collapse PDF font-collision pairs where a Kangxi/compat char doubles an adjacent CJK char."""
	out = []
	i, n = 0, len(s)
	while i < n:
		norm_i = unicodedata.normalize("NFKC", s[i])
		has_compat = "\u2e80" <= s[i] <= "\u2fdf" or "\uf900" <= s[i] <= "\ufaff"
		j = i + 1
		while j < n and unicodedata.normalize("NFKC", s[j]) == norm_i:
			if "\u2e80" <= s[j] <= "\u2fdf" or "\uf900" <= s[j] <= "\ufaff":
				has_compat = True
			j += 1
		if j - i >= 2 and has_compat:
			out.append(norm_i)
		else:
			out.append(s[i:j])
		i = j
	return "".join(out)


def fix_glyphs(s):
	if not s:
		return s
	if any("\u2e80" <= ch <= "\u2fdf" or "\uf900" <= ch <= "\ufaff" for ch in s):
		s = _collapse_compat_radicals(s)
	s = s.replace("\u09dc", "合")
	s = unicodedata.normalize("NFKC", s)
	s = (
		s.replace("\u09a1\u09bc", "合")
		.replace("\x7f", "")
		.replace("卑位", "单位")
		.replace("\u00ad", "-")
		.replace("\u2010", "-")
		.replace("\u2011", "-")
		.replace("\u2012", "-")
		.replace("\u2212", "-")
	)
	if any(ch in _TRAD_CHARS for ch in s):
		s = s.translate(_TRAD_PUNCT_TRANS)
	s = s.translate(_TRAD_TRANS)
	if any(ch in _GLYPH_MARKERS for ch in s):
		return s.translate(GLYPH_FIX).translate(_GLYPH_FIX_EXT)
	return s.translate(GLYPH_FIX)


def clean(s):
	if s is None:
		return ""
	s = re.sub(r"([一二三四五六七八九十]+)\(cid:\d+\)", r"\1、", str(s))
	s = re.sub(r"\(cid:\d+\)", "", s)
	s = re.sub(r"环([^环世]{1,40})世", r"（\1）", s)
	s = re.sub(r"环(?=净亏损|亏损|损失)", "（", s)
	s = fix_glyphs(str(s)).replace("\u3000", " ").replace("\xa0", " ").replace("\n", "")
	# 剥离空格或无顿号分隔的中文大项序号（如申万宏源「一 营业收入」「一营业收入」「五 净利润」），不伤「一年内到期」
	s = re.sub(r"^\s*[一二三四五六七八九十]+\s+(?=[营业利润总净税股所经投筹])", "", s)
	s = re.sub(r"^\s*[一二三四五六七八九十]+(?=(?:营业总收入|营业收入|营业总成本|营业成本|营业支出|营业利润|利润总额|净利润))", "", s)
	s = re.sub(r"\s+", "", s)
	if len(s) >= 9:
		s = _dedup_faux_bold(s, ks=(4, 3))
	s = re.sub(r"^[（(]{2,}", "", s)  # 少数 PDF 把缩进空白映成重复开括号
	s = s.replace("归属二母公司", "归属于母公司").replace("归属二少数股东", "归属于少数股东")
	s = re.sub(r"^(一|二|三|四|五|六|七|八|九|十|亏|事)+[、.：:]", "", s)
	s = re.sub(r"^[（(][一二三四五六七八九十]+[）)]", "", s)
	s = re.sub(r"^(加|减)[：:]", "", s)
	s = re.sub(r"^(其中|其中：|其中:)", "", s)
	s = re.sub(r"^[：:、·・\-－—]+", "", s)   # 行首残留的冒号/顿号/项目符号
	# 少数 PDF 字库把左括号「（」错映成「三」（如「净利润三净亏损以“－”号填列」）
	s = re.sub(r"三(?:净亏损|亏损总额|亏损)以[“\"'‘]*[－\-—][”\"'’]*号填列[）)]?$", "", s)
	# 亏损年度的写法：营业亏损、利润(亏损)总额、(亏损)利润总额、营业(亏损)利润、净(亏损)利润
	s = re.sub(r"[（(]亏损[）)](?=利润)", "", s)
	s = re.sub(r"利润[（(]亏损[）)]总额|亏损总额", "利润总额", s)
	s = re.sub(r"营业亏损$", "营业利润", s)
	s = re.sub(r"少数股东净亏损$", "少数股东损益", s)
	s = re.sub(r"净亏损$", "净利润", s)
	s = re.sub(r"^(持续经营|终止经营)净利润$", r"\1净利润", s)
	# 港式写法：经营活动产生/(使用)的现金流量净额、所得税(费用)/贷项、投资收益╱（损失）
	s = re.sub(r"[/／╱][（(][^（）()]*[）)]", "", s)
	s = re.sub(r"[（(][^（）()]*[）)][/／╱]", "", s)
	s = re.sub(r"[（(](费用|收益|费用\)/贷项)[）)]", r"\1", s)
	s = re.sub(r"[（(](使用|或使用|使用或产生)[）)]", "", s)   # 经营活动产生（使用）的现金流量净额
	s = re.sub(r"(所得税)(费用)?[/／]?(贷项|抵免)$", "所得税费用", s)
	s = re.sub(r"附注.*$", "", s) if len(s) > 4 else s
	# 剥掉括号说明里嵌套的空括号符号（如 万科「净利润（净亏损以“()”号填列）」）及残留空引号
	s = re.sub(r'[“"‘\']\s*(?:\(\)|（）)?\s*[”"’\']', "", s)
	# 剥掉尾部的括号说明，如 营业利润（亏损以"－"号填列）
	for _ in range(3):
		t = re.sub(r"[（(][^（）()]*[）)]\s*$", "", s)
		if t == s:
			break
		s = t
	# 行尾被截断的未闭合括号：净利润（净亏损以"－"号
	s = re.sub(r"[（(][^（）()]*$", "", s)
	s = re.sub(r"^\d+[.．、]", "", s)   # 去掉 "1." 这类序号
	s = re.sub(r"^(投资|公允价值变动|汇兑)(?:净)?(?:收益|损失)(?:[/／](?:收益|损失))?$", r"\1收益", s)
	s = s.replace("营业总收入合计", "营业收入合计")
	# 剥离单元格末尾粘入的页脚页码（如「六、期末现金及现金等价物余额-38-」）
	s = re.sub(r"[-—–－]\d{1,4}[-—–－]$", "", s)
	return s.strip()


def find_year_cols(rows, report_period="FY"):
	"""在若干行里找年份列 → {列号: 年份}。三季报同时含 7-9月 与 1-9月 时优先取累计 1-9月。"""
	best = {}
	for r in rows[:6]:
		cur = {}
		row_flat = "".join(re.sub(r"\s+", "", str(c or "")) for c in (r or []))
		skip_jan1_yrs = {
			int(m.group(1))
			for m in re.finditer(r"(20\d{2})年0?1月0?1日(?!至|[-—–~]|到)", row_flat)
			if f"{m.group(1)}年12月31日" in row_flat and f"{int(m.group(1)) - 1}年12月31日" in row_flat
		}
		has_cum = report_period == "Q3" and any(
			c is not None and re.search(r"1\s*[-—~至到]\s*9\s*月|年初[至到]报告期?期末|止\s*(?:9|九)\s*个月", re.sub(r"\s+", "", str(c)))
			for c in (r or [])
		)
		for j, c in enumerate(r or []):
			if c is None:
				continue
			cs = re.sub(r"\s+", "", str(c))
			if has_cum and re.search(r"7\s*[-—~至到]\s*9\s*月|本报告期|止\s*(?:3|三)\s*个月", cs) and not re.search(r"1\s*[-—~至到]\s*9\s*月|年初[至到]报告期?期末|止\s*(?:9|九)\s*个月", cs):
				continue
			m = re.search(r"(?<![\d.,])(20\d{2})(?=年|$|[-/])", cs)
			if m:
				y = int(m.group(1))
				# 「2023年1月1日」是 2023 年期初数（即 2022 年末重述口径），归入 y - 1；
				# 若同表已并列「YYYY年12月31日 + YYYY年1月1日 + (YYYY-1)年12月31日」，跳过过渡列 YYYY年1月1日
				if re.search(r"20\d{2}\s*年\s*0?1\s*月\s*0?1\s*日(?!\s*(?:至|[-—–~]|到))", cs):
					if y in skip_jan1_yrs:
						continue
					y -= 1
				if 1990 <= y <= 2100 and y not in cur.values():
					cur[j] = y
		if len(cur) > len(best):
			best = cur
	return best


# 期末 / 期初 的常见叫法（表头里没有年份时用）
PERIOD_CUR = ("期末余额", "期末数", "本期金额", "本年金额", "本期发生额", "本年发生额",
              "本年累计", "本年累计数", "本期数", "本年年末", "年末余额", "年末数")
PERIOD_PRV = ("期初余额", "期初数", "上期金额", "上年金额", "上期发生额", "上年发生额",
              "上年同期", "上年累计数", "上期数", "上年年末", "年初余额", "年初数")

UNIT_NAME = {1: "", 1000: "千元", 10000: "万元", 1000000: "百万元", 100000000: "亿元"}
PROV_COLS = ["年度", "标准项目", "金额", "页码", "原表", "原名", "原值", "行框"]


def fmt_raw_val(cell, mult=1):
	if cell is None:
		return ""
	if isinstance(cell, float):
		s = ("%f" % cell).rstrip("0").rstrip(".") if abs(cell) < 1e15 else str(cell)
	else:
		s = re.sub(r"\s+", "", str(cell))
	u = UNIT_NAME.get(mult, "")
	return ("%s（%s）" % (s[:32], u)) if u and s else s[:32]


PERIOD_LABEL = {"Q1": "一季报", "H1": "半年报", "Q3": "三季报", "FY": "年报"}

_PERIOD_PATS = (
    ("Q1", re.compile(r"(20\d{2})\s*年\s*(?:第一(?:季度){1,2}报告|一季度报告|第一季度财务报告|一季报)")),
    ("H1", re.compile(r"(20\d{2})\s*年?\s*(?:半年度报告|半年度财务报告|中期报告|中报)")),
    ("Q3", re.compile(r"(20\d{2})\s*年\s*(?:第三(?:季度){1,2}报告|三季度报告|第三季度财务报告|三季报)")),
    ("FY", re.compile(r"(20\d{2})\s*年\s*(?:年度报告|度报告|年报)")),
)


_EN_FY_PAT = re.compile(r"(20\d{2})\s*ANNUAL\s*REPORT", re.I)


_CN_COVER_DIGITS = str.maketrans("〇○零ΟO０一二三四五六七八九", "000000123456789")
_CN_COVER_YR_RE = re.compile(r"[〇○零ΟO０一二三四五六七八九](?:\s*[〇○零ΟO０一二三四五六七八九]){3}(?=\s*年)")


def _dedup_faux_bold(line, ks=(4, 3, 2)):
    """还原假粗体整行叠印（每个字重复 2~4 次，如「二二二ΟΟΟ一一一一一一年年年度度度报报报告告告」→「二Ο一一年年度报告」）。"""
    s = re.sub(r"\s+", "", line or "")
    if len(s) < 6:
        return line
    runs = []
    for ch in s:
        if runs and runs[-1][0] == ch:
            runs[-1][1] += 1
        else:
            runs.append([ch, 1])
    if len(runs) < 3:
        return line
    for k in ks:
        ge_k = [n for _ch, n in runs if n >= k]
        if len(ge_k) >= 3 and len(ge_k) >= len(runs) * 0.7 and all(n % k == 0 for n in ge_k):
            return "".join(ch * max(1, n // k) for ch, n in runs)
    return line


def detect_report_period(pdf, limit=30):
    """推断 (报告年度, 报告期)。报告期 ∈ {'Q1', 'H1', 'Q3', 'FY'}。
    优先封面标题（前 5 页取最大年度，避免页眉引用上一年报被误判）。"""
    head = []
    src = getattr(pdf, "path", None)
    for i, pg in enumerate(pdf.pages):
        if i >= limit:
            break
        t = pdftext.text(src, i) if src else None
        text = fix_glyphs(t if t is not None else (pg.extract_text() or ""))
        if i < 2:
            text = "\n".join(_dedup_faux_bold(ln) for ln in text.splitlines())
        text = _CN_COVER_YR_RE.sub(lambda m: re.sub(r"\s+", "", m.group()).translate(_CN_COVER_DIGITS), text)
        head.append(text)
    # 正文可能提到未来年度业绩考核；封面/页眉的报告标题优先于全文最大年份。
    cover_hits = []
    for txt in head[:2]:
        for line in txt.splitlines()[:12]:
            for per, pat in _PERIOD_PATS:
                match = pat.search(line)
                if match:
                    cover_hits.append((int(match.group(1)), per))
            match = _EN_FY_PAT.search(line)
            if match:
                cover_hits.append((int(match.group(1)), "FY"))
    if not cover_hits and src:
        for i in range(min(2, len(pdf.pages))):
            fp = _financial_page(pdf.pages[i])
            ftxt = _CN_COVER_YR_RE.sub(lambda m: re.sub(r"\s+", "", m.group()).translate(_CN_COVER_DIGITS), fp.extract_text() or "")
            for line in ftxt.splitlines()[:12]:
                for per, pat in _PERIOD_PATS:
                    match = pat.search(line)
                    if match:
                        cover_hits.append((int(match.group(1)), per))
                match = _EN_FY_PAT.search(line)
                if match:
                    cover_hits.append((int(match.group(1)), "FY"))
    if cover_hits:
        _per_rank = {"Q1": 1, "H1": 2, "Q3": 3, "FY": 4}
        _cnt = {}
        for hp in cover_hits:
            _cnt[hp] = _cnt.get(hp, 0) + 1
        return max(_cnt, key=lambda hp: (hp[0], _cnt[hp], _per_rank.get(hp[1], 0)))
    # 封面标题是矢量图时，文字层可能只剩年份；下一页正式备查目录能明确年报类型。
    cover = re.fullmatch(r"\s*(20\d{2})\s*", head[0]) if head else None
    if cover and len(head) > 1 and "年度报告文本" in re.sub(r"\s+", "", head[1]):
        return int(cover.group(1)), "FY"
    # Image covers can leave only a page number. A quarterly-report declaration
    # and matching current end-date / YTD range independently identify the period.
    subst_head = [t for t in head[:15] if len(t.strip()) >= 30][:5] or head[:5]
    top_text = re.sub(r"\s+", "", "".join(subst_head))
    if "本季度报告" in top_text or "季度报告中财务报告" in top_text:
        for yr, month in sorted(set(re.findall(r"(20\d{2})年(?:0?)(3|9)月(?:31|30)日", top_text)), reverse=True):
            if re.search(yr + r"年0?1[-—至]0?" + month + r"月", top_text):
                return int(yr), "Q1" if month == "3" else "Q3"
    # A graphical cover can omit its year from the text layer. An explicit
    # half-year declaration plus the first balance-sheet date is independent
    # evidence; references to last year's annual report do not determine type.
    if "本半年度报告" in top_text or "保证半年度报告" in top_text:
        _all_stmt_titles = set(TITLES["资产负债表"] + TITLES["利润表"] + TITLES["现金流量表"])
        for i in range(len(pdf.pages)):
            tx = fix_glyphs((pdftext.text(src, i) if src else None) or "")
            if not any(_title_hit(ln) in _all_stmt_titles for ln in tx.splitlines()):
                continue
            m = re.search(r"(20\d{2})\s*年\s*(?:0?6\s*月\s*30\s*日|1\s*[-—~至到]\s*6\s*月|上半年度|半年度)", tx[:1600])
            if m:
                return int(m.group(1)), "H1"
        _h1_yrs = [
            int(y)
            for y in re.findall(r"(20\d{2})\s*年\s*(?:上半年度|半年度|1\s*[-—~至到]\s*6\s*月|0?6\s*月\s*30\s*日)", "".join(head[:15]))
            if 2000 <= int(y) <= 2035
        ]
        if _h1_yrs:
            return max(_h1_yrs), "H1"
    top_hits = []
    for txt in head[:5]:
        for per, pat in _PERIOD_PATS:
            for y in pat.findall(txt):
                yi = int(y)
                if 2000 <= yi <= 2035:
                    top_hits.append((yi, per))
        for y in _EN_FY_PAT.findall(txt):
            yi = int(y)
            if 2000 <= yi <= 2035:
                top_hits.append((yi, "FY"))
    has_fy_decl = any(k in top_text for k in ("保证年度报告", "年度报告中财务报告", "年度报告内容"))
    if top_hits:
        return max(top_hits, key=lambda x: (x[0], 1 if (has_fy_decl and x[1] == "FY") else 0))
    for txt in head[:5]:
        m = re.search(r"本公司\s*(20\d{2})\s*年度", txt)
        if m:
            return int(m.group(1)), "FY"
    hits = []
    for txt in head:
        for per, pat in _PERIOD_PATS:
            for y in pat.findall(txt):
                yi = int(y)
                if 2000 <= yi <= 2035:
                    hits.append((yi, per))
    if hits:
        return max(hits, key=lambda x: (x[0], 1 if (has_fy_decl and x[1] == "FY") else 0))
    for txt in head:
        for per, dpat in (
            ("FY", r"(20\d{2})\s*年\s*12\s*月\s*31\s*日"),
            ("Q3", r"(20\d{2})\s*年\s*0?9\s*月\s*30\s*日"),
            ("H1", r"(20\d{2})\s*年\s*0?6\s*月\s*30\s*日"),
            ("Q1", r"(20\d{2})\s*年\s*0?3\s*月\s*31\s*日"),
        ):
            m = re.search(dpat, txt)
            if m:
                return int(m.group(1)), per
    # 少数 PDF（如神火股份 2015）pypdfium2 字符映射损坏，回退用 pdfplumber 重读前 3 页
    if src:
        for i in range(min(3, len(pdf.pages))):
            pt = "\n".join(_dedup_faux_bold(ln) for ln in (pdf.pages[i].extract_text() or "").splitlines())
            pt = _CN_COVER_YR_RE.sub(lambda m: re.sub(r"\s+", "", m.group()).translate(_CN_COVER_DIGITS), pt)
            for per, pat in _PERIOD_PATS:
                m = pat.search(pt)
                if m:
                    return int(m.group(1)), per
    return None, "FY"


def infer_statement_year(pdf, loc_pages):
    """直接从已定位报表首页的标题附近抽取最大报告年度，纠正封面无文字/英文封面导致的年份误判。"""
    src = getattr(pdf, "path", None)
    cand = []
    seen = set()
    for p in loc_pages:
        if p in seen or p < 0 or p >= len(pdf.pages):
            continue
        seen.add(p)
        lines = (pdftext.lines(src, p) if src else None) or (pdf.pages[p].extract_text() or "").splitlines()
        # 若报表标题压在页中/页下（如季报上方为前10名股东表，或上方为次年签署的审计报告），从标题行起截取，
        # 避免审计报告签署日或页眉年份混入表头年份推断
        t_idx = next((idx for idx, ln in enumerate(lines) if _title_hit(ln) is not None), None)
        if t_idx is not None:
            hdr_lines = lines[t_idx: t_idx + 10]
        else:
            hdr_lines = lines[1:16] if len(lines) > 1 and "年度报告" in lines[0] else lines[:16]
        hdr = "\n".join(hdr_lines)
        for pat in (
            r"(20\d{2})\s*年\s*(?:12\s*月\s*31\s*日|0?9\s*月\s*30\s*日|0?6\s*月\s*30\s*日|0?3\s*月\s*31\s*日)",
            r"(20\d{2})\s*(?:年度|年半年度|年1[-—至]12月|年1[-—至]9月|年1[-—至]6月|年1[-—至]3月)",
        ):
            for y in re.findall(pat, hdr):
                yi = int(y)
                if 2005 <= yi <= 2035:
                    cand.append(yi)
        if not cand:
            # 兼容「附注五 2023 年 2022 年」双栏年头（必须在同一行出现双年，避免把签署日「2018年03月27日」与页眉「2017年」凑成双年）
            for hln in hdr_lines:
                if "年度报告" in hln:
                    continue
                ys = [int(y) for y in re.findall(r"(20\d{2})\s*年(?!\s*\d{1,2}\s*月)", hln) if 2005 <= int(y) <= 2035]
                if len(set(ys)) >= 2 and max(ys) - min(ys) <= 3:
                    cand.append(max(ys))
    return max(cand) if cand else None


def infer_statement_period(pdf, loc_pages, target_year=None):
    """从已定位报表首页的表头日期反推 (年度, 报告期)，兜底封面为空或节首误印上期报告标题的情况。"""
    src = getattr(pdf, "path", None)
    seen = set()
    hdrs = []
    yr_cand = []
    for p in loc_pages:
        if p in seen or p < 0 or p >= len(pdf.pages):
            continue
        seen.add(p)
        lines = (pdftext.lines(src, p) if src else None) or (pdf.pages[p].extract_text() or "").splitlines()
        t_idx = next((idx for idx, ln in enumerate(lines) if _title_hit(ln) is not None), None)
        hdr_lines = lines[t_idx: t_idx + 10] if t_idx is not None else (lines[1:16] if len(lines) > 1 and "年度报告" in lines[0] else lines[:16])
        hdr = re.sub(r"\s+", "", "\n".join(hdr_lines))
        hdrs.append(hdr)
        for y in re.findall(r"(20\d{2})年(?:12月31日|0?9月30日|0?6月30日|0?3月31日|年度|年半年度|1[-—至](?:12|9|6|3)月)", hdr):
            yi = int(y)
            if 2005 <= yi <= 2035:
                yr_cand.append(yi)
    yr = target_year or (max(yr_cand) if yr_cand else None)
    if yr is None:
        return None, None
    joined = "\n".join(hdrs)
    ys = str(yr)
    if re.search(ys + r"年(?:12月31日|度|1[-—至]12月)", joined):
        return yr, "FY"
    if re.search(ys + r"年(?:0?9月30日|1[-—至]9月|7[-—至]9月)", joined):
        return yr, "Q3"
    if re.search(ys + r"年(?:0?6月30日|1[-—至]6月|半年度)", joined):
        return yr, "H1"
    if re.search(ys + r"年(?:0?3月31日|1[-—至]3月)", joined):
        return yr, "Q1"
    return yr, None


def detect_report_year(pdf, limit=30):
    """推断报告年度（兼容旧接口）。"""
    return detect_report_period(pdf, limit)[0]


def period_years(header_row, report_year, rows=None, report_period="FY"):
    """表头是「期末余额/期初余额」这类时，映射成 {列号: 年份}。
    支持 4 列「期末余额(合并/公司) | 上年年末余额(合并/公司)」交错表头、「母公司 | 合并」/「合并 | 母公司」分组表头，
    以及 2016-2020 上交所三季报 4 列「本期(7-9月) | 上期(7-9月) | 年初至报告期期末(1-9月) | 上年年初至报告期期末(1-9月)」。"""
    if report_year is None or not header_row:
        return {}
    col_lo, col_hi = 0, 10**9
    if rows:
        for sub in rows[:4]:
            if not sub:
                continue
            mc = [j for j, c in enumerate(sub) if c and re.sub(r"\s+", "", str(c)) in ("合并", "本集团", "合并数")]
            cc = [j for j, c in enumerate(sub) if c and re.sub(r"\s+", "", str(c)) in ("公司", "本公司", "母公司", "公司数")]
            if len(mc) >= 2 and cc and mc[0] < cc[0] < mc[1]:
                return {mc[0]: report_year, mc[1]: report_year - 1}
            if len(mc) == 1 and len(cc) == 1:
                if cc[0] < mc[0]:
                    col_lo = mc[0]
                else:
                    col_hi = cc[0]
                break
    scan_rows = rows[:3] if rows else [header_row]
    if report_period == "Q3":
        col_hdr = {}
        for r in scan_rows:
            for j, c in enumerate(r or []):
                if c is None or j < col_lo or j >= col_hi:
                    continue
                col_hdr[j] = col_hdr.get(j, "") + re.sub(r"\s+", "", str(c))
        _cum_re = re.compile(r"1[-—~至到]9月|年初[至到]报告期?期末|止(?:9|九)个月|本年累计|上年累计")
        _qtr_re = re.compile(r"7[-—~至到]9月|本报告期|止(?:3|三)个月")
        cum_cols = [j for j, h in sorted(col_hdr.items()) if _cum_re.search(h) and not _qtr_re.search(h)]
        qtr_cols = [j for j, h in sorted(col_hdr.items()) if _qtr_re.search(h) and not _cum_re.search(h)]
        if len(cum_cols) == 2:
            c0, c1 = cum_cols[0], cum_cols[1]
            h0, h1 = col_hdr[c0], col_hdr[c1]
            if any(k in h0 for k in ("上年", "上期")) and not any(k in h1 for k in ("上年", "上期")):
                return {c1: report_year, c0: report_year - 1}
            return {c0: report_year, c1: report_year - 1}
        if len(cum_cols) == 1 and qtr_cols:
            if cum_cols[0] > qtr_cols[0]:
                col_lo = max(col_lo, cum_cols[0])
            else:
                col_hi = min(col_hi, qtr_cols[0])
    has_adj_after = any(
        c is not None and "调整后" in re.sub(r"\s+", "", str(c))
        for r in scan_rows for j, c in enumerate(r or []) if col_lo <= j < col_hi
    )
    cur_col = prv_col = None
    for r in scan_rows:
        for j, c in enumerate(r or []):
            if c is None or j < col_lo or j >= col_hi:
                continue
            s = str(c).replace(" ", "")
            if has_adj_after and "调整前" in s:
                continue
            if cur_col is None and any(k in s for k in PERIOD_CUR):
                cur_col = j
            elif prv_col is None and any(k in s for k in PERIOD_PRV):
                prv_col = j
        if cur_col is not None and prv_col is not None:
            break
    out = {}
    if cur_col is not None:
        out[cur_col] = report_year
    if prv_col is not None:
        out[prv_col] = report_year - 1
    return out


def title_cut(pg, names=None):
    """Return the first verified statement-title line's vertical position."""
    targets = names if names is not None else ALL_TITLES
    found = []
    try:
        for line in pg.extract_text_lines():
            if _title_hit(line["text"]) in targets:
                found.append(line["top"])
    except Exception:
        pass
    if found:
        return min(found)
    # A few originals omit the title but start an unambiguous statement body.
    # Use its preceding period header as the boundary on a shared page.
    patterns = {"资产负债表": r"^流动资产[:：]?$", "利润表": r"^一[、.]营业(?:总)?收入(?:\s|$)",
                "现金流量表": r"^(?:一?[、.])?经营活动(?:产生|使用)(?:[/／][（(]使用[）)])?的现金流量[:：]?$"}
    try:
        lines = pg.extract_text_lines()
        for kind, pattern in patterns.items():
            if not any(t in targets for t in TITLES[kind]):
                continue
            for i, line in enumerate(lines):
                if not re.search(pattern, fix_glyphs(line["text"]).strip()):
                    continue
                prior = lines[max(0, i - 5):i]
                headers = [ln for ln in prior if re.search(r"20\d{2}\s*年|本期发生额|上期发生额|期末余额", ln["text"])]
                if headers:
                    return min(ln["top"] for ln in headers)
    except Exception:
        pass
    return None


def _safe_crop(pg, x0=None, top=None, x1=None, bottom=None):
    """按页面实际 bbox 裁切，兼容 MediaBox/CropBox 存在非零偏移的旧版 PDF。"""
    bx0, by0, bx1, by1 = getattr(pg, "bbox", (0, 0, pg.width, pg.height))
    nx0 = max(bx0, bx0 if x0 is None else x0)
    ny0 = max(by0, by0 if top is None else top)
    nx1 = min(bx1, bx1 if x1 is None else x1)
    ny1 = min(by1, by1 if bottom is None else bottom)
    if nx1 - nx0 <= 2 or ny1 - ny0 <= 2:
        return None
    try:
        return pg.crop((nx0, ny0, nx1, ny1))
    except Exception:
        return None


def crop_page_before_title(pg, names=None):
    """裁切掉下一张报表标题及其后的区域。
    普通竖版页按标题纵坐标裁切上方；横版双页并排（如左半合并表、右半母公司表）按横坐标裁切左半。"""
    targets = names if names is not None else ALL_TITLES
    bx0, by0, bx1, by1 = getattr(pg, "bbox", (0, 0, pg.width, pg.height))
    hits = []
    try:
        for line in pg.extract_text_lines():
            if _title_hit(line["text"]) in targets:
                hits.append((line["top"], line["x0"]))
    except Exception:
        pass
    if hits:
        top, x0 = min(hits, key=lambda t: t[0])
        if pg.width > pg.height * 1.15 and x0 > bx0 + pg.width * 0.48 and top < by0 + pg.height * 0.30:
            try:
                above_wide = any(ln["top"] < top - 8 and ln["x1"] > x0 + 20 for ln in pg.extract_text_lines())
            except Exception:
                above_wide = False
            if not above_wide:
                return _safe_crop(pg, x1=x0 - 2)
        if top > by0 + 5:
            return _safe_crop(pg, bottom=top - 2)
        return None
    cut = title_cut(pg, names=names)
    if cut is not None and cut > by0 + 5:
        return _safe_crop(pg, bottom=cut - 2)
    return None


def split_t_account_pages(pg, sheet_name):
    """检测左右并列 T 字型资产负债表（左资产、右负债及权益），按中缝纵切为左右两半。"""
    if "资产负债表" not in (sheet_name or ""):
        return [pg]
    try:
        words = pg.extract_words() or []
    except Exception:
        return [pg]
    bx0, _by0, bx1, _by1 = getattr(pg, "bbox", (0, 0, pg.width, pg.height))
    w_mid_lo, w_mid_hi = bx0 + pg.width * 0.36, bx0 + pg.width * 0.64
    has_left = any(
        w["x0"] < w_mid_lo and any(k in w["text"] for k in ("流动资产", "货币资金", "资产总计"))
        for w in words
    )
    if not has_left:
        return [pg]
    right_xs = [
        w["x0"] for w in words
        if w_mid_lo <= w["x0"] <= w_mid_hi
        and not re.match(r"[\d,.\-−(（]", w["text"])
        and any(k in w["text"] for k in ("负债和所有者权益", "负债及所有者权益", "负债和股东权益", "流动负债", "负债合计"))
    ]
    if not right_xs:
        return [pg]
    split_x = min(right_xs) - 2
    if split_x <= bx0 + pg.width * 0.34 or split_x >= bx0 + pg.width * 0.66:
        return [pg]
    left_pg = _safe_crop(pg, x1=split_x)
    right_pg = _safe_crop(pg, x0=split_x)
    return [left_pg, right_pg] if (left_pg is not None and right_pg is not None) else [pg]


def parse_text_pages(pdf, pages, report_year, alias=None, base_mult=1, sheet_name="", resolver=None, report_period="FY"):
    """文本行兜底：表格对象不可靠时，直接从文字行取数。

    要处理的麻烦：
      · 科目名被空格拆开：  其 中 ： 营业收入 七、61 11,581,812,280.44
      · 名字在行尾、数字下一行：  五、净利润（净亏损以"－"号
      · 行首附注编号被当成数字：  七、76 175,864,151.39
      · 4 列「合并 公司 合并 公司」交错版式（取第 1、3 列而非第 1、2 列）
      · 三季报 4 列「7-9月 | 7-9月 | 1-9月 | 1-9月」版式（取第 3、4 列累计口径）
      · 单数行（本期空白仅上期有数）按 x 坐标判断归属列，防上期左移到本期
      · 同页尾部接母公司表（do_cut=True 严格裁切，杜绝母公司数字混入合并表）
    约定：第 1 个数字 = 本期，第 2 个 = 上期（交错 4 列时取第 1、3 个；三季报单季在前累计在后时取第 3、4 个）。
    """
    facts = []
    if report_year is None:
        return facts
    res = resolver or item_paths.GENERAL_RESOLVER
    tracker = res.new_tracker(sheet_name)
    mult = base_mult
    src = getattr(pdf, "path", None)
    note_column = False
    interleaved_cons = False  # 跨页继承 4 列「合并 公司 合并 公司」标志
    q3_cum_4col = False       # 跨页继承三季报 4 列「7-9月 | 7-9月 | 1-9月 | 1-9月」标志
    seg_x4_cols = None        # 跨页继承 4 列右边界 x 坐标（续页 4 列满行不足时沿用首页标定）
    base_name = sheet_name[2:] if sheet_name.startswith("合并") else sheet_name
    own_titles = TITLES.get(base_name, ALL_TITLES)
    other_titles = [t for t in ALL_TITLES if t not in own_titles] or ALL_TITLES
    expanded_pages = []
    for idx_pg, item in enumerate(pages):
        if isinstance(item, tuple):
            p, do_cut = item
        else:
            p, do_cut = item, False
        base_pg = _financial_page(pdf.pages[p])
        cropped = False
        if do_cut:
            cut_pg = crop_page_before_title(base_pg, names=other_titles) or crop_page_before_title(base_pg)
            if cut_pg is not None:
                base_pg = cut_pg
                cropped = True
            else:
                continue
        elif idx_pg == 0:
            # 裁切掉页眉/标题上方之前，先捕获节首声明（如「财务附注中报表的单位为：元」）
            full_u = page_unit(base_pg.extract_text() or "")
            if full_u:
                mult = full_u
            cut = title_cut(base_pg, names=own_titles)
            _by0 = getattr(base_pg, "bbox", (0, 0, base_pg.width, base_pg.height))[1]
            if cut is not None and cut > _by0 + base_pg.height * 0.22:
                _cp = _safe_crop(base_pg, top=cut - 2)
                if _cp is not None:
                    base_pg = _cp
                    cropped = True
        sub_pages = split_t_account_pages(base_pg, sheet_name)
        is_t_split = len(sub_pages) > 1
        for sp in sub_pages:
            expanded_pages.append((p, sp, cropped or is_t_split))

    for p, pg, cropped in expanded_pages:
        txt = pg.extract_text() or ""
        text_lines = txt.splitlines()
        if src and not cropped and (
            (len(text_lines) > 100 and sum(len(x.strip()) <= 3 for x in text_lines) > len(text_lines) * 0.35)
            or ("(cid:" in txt and "(cid:" not in (pdftext.text(src, p) or ""))
        ):
            _ft = pdftext.text(src, p) or ""
            _fl = _ft.splitlines()
            if _ft and not (len(_fl) <= 3 and any(len(x) > 250 for x in _fl)):
                txt = _ft
        _hdr_flat = re.sub(r"\s+", "", fix_glyphs(txt[:800]))
        if re.search(r"(?:项目|资产|负债).{0,14}(?:附注|注释|行次)|(?:附注|注释|行次)号?.{0,14}(?:项目|20\d{2}|本期|期末|年末)", _hdr_flat):
            note_column = True
        mult = page_unit(txt) or mult
        if (re.search(r"(?:合并(?:数)?|本集团)\s+(?:公司(?:数)?|本公司|母公司)\s+(?:合并(?:数)?|本集团)\s+(?:公司(?:数)?|本公司|母公司)", fix_glyphs(txt[:800]))
                or len(re.findall(r"(?:合并(?:数)?|本集团).{0,10}(?:母公司|本公司)", _hdr_flat[:300])) >= 2):
            interleaved_cons = True
        if report_period == "Q3" and sheet_name == "合并利润表":
            head_txt = re.sub(r"\s+", "", fix_glyphs(txt[:1000]))
            if re.search(r"7[-—~至到]9月|止(?:3|三)个月|本报告期利润表", head_txt) and not re.search(r"1[-—~至到]9|年初[至到]报告期|止(?:9|九)个月", head_txt):
                continue
        if report_period == "Q3" and not interleaved_cons:
            head_txt = re.sub(r"\s+", "", fix_glyphs(txt[:1000]))
            m_q = re.search(r"7\s*[-—~至到]\s*9\s*月|本报告期", head_txt)
            if ((m_q and re.search(r"1\s*[-—~至到]\s*9\s*月|年初[至到]报告期?期末|止\s*(?:9|九)\s*个月", head_txt[m_q.end():]))
                    or (re.search(r"7\s*[-—~至到]\s*9\s*月", head_txt) and re.search(r"1\s*[-—~至到]\s*9\s*月|年初[至到]报告期?期末|止\s*(?:9|九)\s*个月", head_txt))):
                q3_cum_4col = True
        raw_lines = [l.strip() for l in txt.splitlines() if l.strip()]
        # 剥离行中混入的居底页码（如「六、期末现金及现金等价物余额 - 38 - 1,587,782.41 181,097.02」），防止 -38 被当成本期金额
        raw_lines = [re.sub(r"(?<=[\u4e00-\u9fa5）)])\s*[-—–－]\s*\d{1,4}\s*[-—–－](?=\s|$)", " ", ln) for ln in raw_lines]
        # 千元/万元/百万元纯整数报表（整页无 .xx 两位小数）：将 OCR 误把千分位逗号识成的句点（如 168.592）还原为逗号
        if mult >= 1000:
            _int_th = len(re.findall(r"(?<![.\d])\d{1,3}(?:,\d{3})+(?![.\d])", txt))
            _dec_th = len(re.findall(r"\d,\d{3}\.\d{2}(?!\d)", txt))
            if _int_th >= 6 and _dec_th == 0:
                raw_lines = [
                    ln if "每股收益" in ln else re.sub(
                        r"(?<![.\d])(\d{1,3}(?:[,.]\d{3})+)(?![.\d])",
                        lambda m: m.group(1).replace(".", ","),
                        ln,
                    )
                    for ln in raw_lines
                ]

        # 检测本页是否属于“数字在上、科目在下”的特殊颠倒排版（例如顺丰控股部分年报）
        _ANCHOR_TERMS = (
            '流动资产', '货币资金', '应收账款', '营业收入', '营业成本', '税金及附加',
            '固定资产', '资产总计', '负债合计', '股东权益合计', '所有者权益', '归属于母公司所有者权益',
            '少数股东权益', '负债和所有者权益', '股本', '未分配利润',
            '资本公积', '净利润', '持续经营净利润', '综合收益总额', '基本每股收益',
            '经营活动产生的现金流量净额',
        )
        above_count = 0
        below_count = 0
        for i in range(len(raw_lines)):
            if any(term in raw_lines[i] for term in _ANCHOR_TERMS):
                if i > 0:
                    l1 = raw_lines[i - 1]
                    if len(re.findall(r"\d[\d,]*\.\d{2}|\d{1,3}(?:,\d{3})+", l1)) >= 2 and len([c for c in l1 if '\u4e00' <= c <= '\u9fff']) <= 2:
                        above_count += 1
                if i + 1 < len(raw_lines):
                    l2 = raw_lines[i + 1]
                    if len(re.findall(r"\d[\d,]*\.\d{2}|\d{1,3}(?:,\d{3})+", l2)) >= 2 and len([c for c in l2 if '\u4e00' <= c <= '\u9fff']) <= 2:
                        below_count += 1
        numbers_above = (above_count >= 2 and above_count > below_count)

        # 若 pdfplumber 出现「数字在上、科目在下」或同行命中极少（科目与数字分离），
        # 优先检查 pypdfium2 是否已正常同行对齐（如顺丰控股 P156/P160）
        if not cropped and src:
            plumber_same = sum(
                1 for rl in raw_lines
                if any(term in rl for term in _ANCHOR_TERMS)
                and re.search(r"[\d,]{4,}", rl)
            )
            if numbers_above or plumber_same <= 1:
                fast_lines = [l.strip() for l in (pdftext.lines(src, p) or []) if l.strip()]
                # 若 pypdfium2 把整页粘连成 1~3 条超长行（如巨力索具 p36），不可采纳
                if not (len(fast_lines) <= 3 and any(len(fl) > 250 for fl in fast_lines)):
                    same_line_hits = sum(
                        1 for fl in fast_lines
                        if any(term in fl for term in _ANCHOR_TERMS)
                        and re.search(r"[\d,]{4,}", fl)
                    )
                    if same_line_hits >= 3 and same_line_hits > plumber_same:
                        raw_lines = fast_lines
                        numbers_above = False

        # PDFium retains the sign on the financial row when plumber extracts
        # it above the label. Switch only when an explicit sign/amount wrap exists.
        if src and not cropped:
            fast_lines = [l.strip() for l in (pdftext.lines(src, p) or []) if l.strip()]
            joined_fast = _join_wrapped_negative_amounts(fast_lines)
            # Repair only whitespace differences in an otherwise identical full
            # PDF text row; a true empty-column dash must keep its position.
            fast_by_text = {re.sub(r"\s+", "", ln): ln for ln in fast_lines}
            repaired = []
            _close_neg = None
            for ln in raw_lines:
                fl = fast_by_text.get(re.sub(r"\s+", "", ln))
                if fl and re.search(r"(?:^|\s)-\s+\d", ln) and re.search(r"-\d", fl):
                    ln = fl
                elif re.search(r"(?:^|\s)-\s+\d", ln):
                    if _close_neg is None:
                        _close_neg = set()
                        try:
                            _ws = pg.extract_words() or []
                            for _wi in range(len(_ws) - 1):
                                if _ws[_wi]["text"] == "-" and abs(_ws[_wi + 1]["top"] - _ws[_wi]["top"]) <= 3:
                                    _gap = _ws[_wi + 1]["x0"] - _ws[_wi]["x1"]
                                    if -2.0 <= _gap <= 8.0 and re.match(r"^\d[\d,]*(?:\.\d+)?$", _ws[_wi + 1]["text"]):
                                        _close_neg.add(_ws[_wi + 1]["text"])
                        except Exception:
                            pass
                    if _close_neg:
                        ln = re.sub(r"(?<!\S)-\s+(\d[\d,]*(?:\.\d+)?)", lambda m: ("-" + m.group(1)) if m.group(1) in _close_neg else m.group(0), ln)
                repaired.append(ln)
            raw_lines = repaired
            if joined_fast != fast_lines:
                raw_lines = joined_fast
            else:
                # 3 列调整前后表在 pdfplumber 里常把中间列挤成独立孤行，若 pypdfium2 保持完整 3 列同行则优先采纳
                _amt_pat = r"\d,\d{3}(?:,\d{3})*\.\d{2}"
                plumber_3 = sum(1 for ln in raw_lines if len(re.findall(_amt_pat, ln)) >= 3)
                fast_3 = sum(1 for ln in fast_lines if len(re.findall(_amt_pat, ln)) >= 3)
                orphan_1 = sum(1 for ln in raw_lines if re.fullmatch(r"\(?-?" + _amt_pat + r"\)?", ln))
                if fast_3 >= 5 and fast_3 > plumber_3 + 1 and orphan_1 >= 2:
                    raw_lines = fast_lines
        raw_lines = _join_wrapped_negative_amounts(raw_lines)
        # 窄列折行/列基线微偏：科目行已有 1 个金额，另一列金额单独掉到下一行；按页面 x0 从左到右排好再拼接，绝不反列
        if not numbers_above and len(raw_lines) >= 2:
            _amt_pat = r"\(?-?\d{1,3}(?:,\d{3})+\.\d{2}\)?"
            word_x = None
            glued, gi = [], 0
            while gi < len(raw_lines):
                ln = raw_lines[gi]
                m1 = re.findall(_amt_pat, ln)
                if (gi + 1 < len(raw_lines)
                        and re.search(r"[\u4e00-\u9fa5]", ln)
                        and len(m1) == 1
                        and re.fullmatch(_amt_pat, raw_lines[gi + 1])):
                    a1, a2 = m1[0], raw_lines[gi + 1]
                    if word_x is None:
                        word_x = {}
                        try:
                            for w in (pg.extract_words() or []):
                                word_x.setdefault(w["text"].strip(), []).append(w["x0"])
                        except Exception:
                            pass
                    x1s, x2s = word_x.get(a1, []), word_x.get(a2, [])
                    if x1s and x2s and x2s[0] < x1s[0] - 15:
                        # 下一行金额在左侧（本期），插到同行金额（上期）前面
                        pos = ln.rfind(a1)
                        glued.append(ln[:pos] + a2 + " " + ln[pos:])
                    else:
                        glued.append(ln + " " + a2)
                    gi += 2
                    continue
                glued.append(ln)
                gi += 1
            raw_lines = glued

        footer_texts = {t for t, _chars in _footer_tokens(pdf.pages[p])}
        raw_lines = [ln for ln in raw_lines if ln.strip() not in footer_texts]
        # 还原单元格内超长金额折行成「3行三明治」的版式（如百亿数字折断最后 1 位小数）：
        #   行 i  : 22,501,056,669.4 2,467,557,717.6 21,357,354,258.6   (全数字，含 .\d 截断)
        #   行 i+1: 一、营业收入 五、46 105,404,848.43                    (居中科目名 + 未折行的其余列)
        #   行 i+2: 3 6 6                                                (被折到下一行的末尾小数位)
        if len(raw_lines) >= 3:
            merged_raw = []
            idx = 0
            sw_word_x = None
            while idx < len(raw_lines):
                if idx + 2 < len(raw_lines):
                    t_top = raw_lines[idx].split()
                    t_mid = raw_lines[idx + 1]
                    t_bot = raw_lines[idx + 2].split()
                    if (
                        t_top and t_bot and len(t_top) == len(t_bot)
                        and all(re.fullmatch(r"-?[\d,]+\.\d", x) for x in t_top)
                        and all(re.fullmatch(r"\d", x) for x in t_bot)
                        and re.search(r"[\u4e00-\u9fa5]", t_mid)
                    ):
                        rejoined = [a + b for a, b in zip(t_top, t_bot)]
                        # 按实际 x0 坐标决定折行列位于未折行列的左侧还是右侧，防止 3 列年报把末列塞到首列前面
                        m_num = re.search(r"\s+(?=\(?-?\d[\d,]*\.\d{2}\)?(?:\s|$))", t_mid)
                        if m_num:
                            head_s, tail_s = t_mid[:m_num.start()], t_mid[m_num.start():].strip()
                            tail_first = tail_s.split()[0]
                            if sw_word_x is None:
                                sw_word_x = {}
                                try:
                                    for w in (pg.extract_words() or []):
                                        sw_word_x.setdefault(w["text"].strip(), []).append(w["x0"])
                                except Exception:
                                    pass
                            x_top = sw_word_x.get(t_top[0], [])
                            x_tail = sw_word_x.get(tail_first, [])
                            if x_top and x_tail and x_top[0] > x_tail[0] + 15:
                                merged_raw.append(f"{head_s} {tail_s} {' '.join(rejoined)}")
                            else:
                                merged_raw.append(f"{head_s} {' '.join(rejoined)} {tail_s}")
                        else:
                            merged_raw.append(f"{t_mid} {' '.join(rejoined)}")
                        idx += 3
                        continue
                merged_raw.append(raw_lines[idx])
                idx += 1
            raw_lines = merged_raw

        # 还原窄列科目名被拆成「上行前半名 + 中行纯金额 + 下行后半名」的 3 行三明治（如「经营活动产生的」/ 金额 /「现金流量净额」，
        # 或下行续行括号尾部带另一列金额：「四、利润总额（.../ 77,507,878.07 / 列） -52,170,191.36」）
        if len(raw_lines) >= 3:
            _lbl_sw, sw_i = [], 0
            _sw_wx = None
            while sw_i < len(raw_lines):
                if sw_i + 2 < len(raw_lines):
                    l0, l1, l2 = raw_lines[sw_i], raw_lines[sw_i + 1], raw_lines[sw_i + 2]
                    if (
                        re.search(r"[\u4e00-\u9fa5]", l0) and not re.search(r"\d,\d{3}", l0)
                        and not re.search(r"[\u4e00-\u9fa5]", l1) and re.search(r"\d,\d{3}", l1)
                        and re.search(r"[\u4e00-\u9fa5]", l2)
                    ):
                        if not re.search(r"\d,\d{3}", l2) and res.has_leaf(sheet_name, clean(l0 + l2)):
                            _lbl_sw.append(f"{l0}{l2} {l1}")
                            sw_i += 3
                            continue
                        m_l2 = re.search(r"\s+(?=\(?-?\d{1,3}(?:,\d{3})+(?:\.\d{2})?\)?(?:\s|$))", l2)
                        if m_l2 and not re.search(r"\d,\d{3}", l1.strip() + " ") is False:
                            l2_lbl, l2_amt = l2[:m_l2.start()].strip(), l2[m_l2.start():].strip()
                            if res.has_leaf(sheet_name, clean(l0 + l2_lbl)):
                                if _sw_wx is None:
                                    _sw_wx = {}
                                    try:
                                        for w in (pg.extract_words() or []):
                                            _sw_wx.setdefault(w["text"].strip(), []).append(w["x0"])
                                    except Exception:
                                        pass
                                a1_tok = l1.strip().split()[0]
                                a2_tok = l2_amt.split()[0]
                                x1s, x2s = _sw_wx.get(a1_tok, []), _sw_wx.get(a2_tok, [])
                                if x1s and x2s and x2s[0] < x1s[0] - 15:
                                    _lbl_sw.append(f"{l0}{l2_lbl} {l2_amt} {l1.strip()}")
                                else:
                                    _lbl_sw.append(f"{l0}{l2_lbl} {l1.strip()} {l2_amt}")
                                sw_i += 3
                                continue
                _lbl_sw.append(raw_lines[sw_i])
                sw_i += 1
            raw_lines = _lbl_sw

        # 左右分栏报表（左资产、右负债权益同处一行）拆成独立行
        lines = []
        for rl in raw_lines:
            parts = re.sub(r"((?:\d[\d,.]*|\s-))\s+(?=[（(]*[\u4e00-\u9fa5])", r"\1\n", rl).splitlines()
            if len(parts) >= 2:
                lines.append(parts[0])
                for pt in parts[1:]:
                    pt_toks = pt.split()
                    if any(res.has_leaf(sheet_name, clean("".join(pt_toks[:k]))) for k in range(1, min(6, len(pt_toks)) + 1)):
                        lines.append(pt)
                    else:
                        lines[-1] = lines[-1] + " " + pt
            else:
                lines.append(rl)

        col_cal = [None]  # 惰性缓存本页两列/四列右边界 (x_cur, x_prv, rows_words, x4_cols)

        def _ensure_col_cal():
            nonlocal seg_x4_cols
            if col_cal[0] is not None:
                return col_cal[0]
            try:
                ws = pg.extract_words() or []
            except Exception:
                ws = []
            ws.sort(key=lambda w: (round(w["top"] / 4), w["x0"]))
            wrows = []
            for w in ws:
                if wrows and abs(w["top"] - wrows[-1][0]["top"]) <= 4:
                    wrows[-1].append(w)
                else:
                    wrows.append([w])
            xs0, xs1 = [], []
            xs4 = [[], [], [], []]
            for wr in wrows:
                nws = [w for w in wr if re.fullmatch(r"\(?-?[\d,]+\.\d{2}\)?|\(?-?\d{1,3}(?:,\d{3})+\)?", w["text"].strip())]
                if len(nws) == 2 and nws[1]["x1"] - nws[0]["x1"] > 40:
                    xs0.append(nws[0]["x1"])
                    xs1.append(nws[1]["x1"])
                elif len(nws) == 4 and all(nws[k + 1]["x1"] - nws[k]["x1"] > 35 for k in range(3)):
                    for k in range(4):
                        xs4[k].append(nws[k]["x1"])
            x4_cols = None
            if len(xs4[0]) >= (2 if (interleaved_cons or q3_cum_4col) else 3) and (interleaved_cons or q3_cum_4col or len(xs4[0]) > len(xs0)):
                for k in range(4):
                    xs4[k].sort()
                x4_cols = [xs4[k][len(xs4[k]) // 2] for k in range(4)]
                seg_x4_cols = x4_cols
            elif seg_x4_cols is not None and (interleaved_cons or q3_cum_4col):
                x4_cols = seg_x4_cols
            if len(xs0) >= 3 and not x4_cols:
                xs0.sort(); xs1.sort()
                col_cal[0] = (xs0[len(xs0) // 2], xs1[len(xs1) // 2], wrows, None)
            elif x4_cols:
                if interleaved_cons:
                    col_cal[0] = (x4_cols[0], x4_cols[2], wrows, x4_cols)
                elif q3_cum_4col:
                    col_cal[0] = (x4_cols[2], x4_cols[3], wrows, x4_cols)
                else:
                    col_cal[0] = (x4_cols[0], x4_cols[1], wrows, x4_cols)
            else:
                col_cal[0] = False
            return col_cal[0]

        def _norm_num_tok(tok):
            s = re.sub(r"\s+", "", str(tok))
            if s.startswith("(") and s.endswith(")"):
                s = "-" + s[1:-1]
            return s.replace(",", "")

        def _infer_single_yr_idx(r_lbl, num_tok):
            cal = _ensure_col_cal()
            if not cal:
                return 0
            x_cur, x_prv, wrows, x4_cols = cal
            key_num = _norm_num_tok(num_tok)
            lbl_clean = re.sub(r"\s+", "", clean(r_lbl))
            tail = lbl_clean[-3:] if len(lbl_clean) >= 3 else lbl_clean
            first_x = x4_cols[0] if x4_cols else x_cur
            matching = [w for wr in wrows for w in wr if _norm_num_tok(w["text"]) == key_num]
            if matching and all(w["x1"] < first_x - 35 for w in matching):
                return None  # A lone note number is outside all amount columns.
            for wr in wrows:
                nws = [w for w in wr if _norm_num_tok(w["text"]) == key_num]
                if len(nws) != 1:
                    continue
                row_txt = "".join(w["text"] for w in wr if w["x1"] < nws[0]["x0"] + 2)
                if tail and tail in clean(row_txt):
                    x1 = nws[0]["x1"]
                    if x4_cols and not interleaved_cons and not q3_cum_4col:
                        c = min(range(4), key=lambda k: abs(x1 - x4_cols[k]))
                        return c if c in (0, 1) else None
                    if abs(x1 - x_prv) < abs(x1 - x_cur) * 0.65:
                        return 1
                    return 0
            return 0

        def _infer_4col_partial(r_lbl, vs, r_nums):
            cal = _ensure_col_cal()
            if not cal or not cal[3] or not (1 <= len(vs) < 4):
                return None
            _x_cur, _x_prv, wrows, x4_cols = cal
            lbl_clean = re.sub(r"\s+", "", clean(r_lbl))
            tail = lbl_clean[-3:] if len(lbl_clean) >= 3 else lbl_clean
            target_map = {0: 0, 2: 1} if interleaved_cons else ({2: 0, 3: 1} if q3_cum_4col else {0: 0, 1: 1})
            for wr in wrows:
                full_row_txt = clean("".join(w["text"] for w in wr))
                if tail and tail not in full_row_txt:
                    continue
                cols = []
                used_w = set()
                for v, rn in zip(vs, r_nums):
                    kn = _norm_num_tok(rn)
                    hit_w = next((w for idx_w, w in enumerate(wr) if idx_w not in used_w and _norm_num_tok(w["text"]) == kn and w["x1"] >= x4_cols[0] - 35), None)
                    if hit_w is None:
                        cols = None
                        break
                    used_w.add(wr.index(hit_w))
                    c = min(range(4), key=lambda k: abs(hit_w["x1"] - x4_cols[k]))
                    cols.append((c, v, rn))
                if cols and all(cols[i][0] < cols[i + 1][0] for i in range(len(cols) - 1)):
                    return [(target_map[c], v, rn) for c, v, rn in cols if c in target_map]
            # 若本行有 4 列坐标且标签命中失败（如「投资活动现金流入」折行「小计」），用金额序列唯一匹配 wrow
            if len(vs) >= 2:
                kns = [_norm_num_tok(rn) for rn in r_nums]
                matched_rows = []
                for wr in wrows:
                    cols = []
                    used_w = set()
                    for v, rn, kn in zip(vs, r_nums, kns):
                        hit_w = next((w for idx_w, w in enumerate(wr) if idx_w not in used_w and _norm_num_tok(w["text"]) == kn and w["x1"] >= x4_cols[0] - 35), None)
                        if hit_w is None:
                            cols = None
                            break
                        used_w.add(wr.index(hit_w))
                        c = min(range(4), key=lambda k: abs(hit_w["x1"] - x4_cols[k]))
                        cols.append((c, v, rn))
                    if cols and all(cols[i][0] < cols[i + 1][0] for i in range(len(cols) - 1)):
                        matched_rows.append(cols)
                if len(matched_rows) == 1:
                    return [(target_map[c], v, rn) for c, v, rn in matched_rows[0] if c in target_map]
            return None

        # 拼回被窄列折断到下一行的小数碎片（如 `29,338,283.` + `45`、`7,541,552.0` + `8`、`128,712,875` + `.09`）
        _stitched = []
        for _ln in lines:
            _s = _ln.strip()
            if _stitched and _s:
                _prev = _stitched[-1].rstrip()
                if ((re.search(r"\d,\d{3}\.$", _prev) and re.fullmatch(r"\d{1,2}", _s))
                        or (re.search(r"\d,\d{3}\.\d$", _prev) and re.fullmatch(r"\d", _s))
                        or (re.search(r"\d,\d{3}$", _prev) and re.fullmatch(r"\.\d{1,2}", _s))):
                    _stitched[-1] = _prev + _s
                    continue
                # 拼回被窄列折成两行的中文科目名（如 `所有者权益（或股东权` + `益）合计 1,144,...` 或 `1.归属于母公司所有者的` + `净利润 1,054,...`）
                if (len(_prev) <= 36 and re.search(r"[\u4e00-\u9fa5]", _prev)
                        and not re.search(r"\d", re.sub(r"^\s*\d{1,2}[.．、]", "", _prev))
                        and re.match(r"^[\u4e00-\u9fa5）)]", _s) and tracker.peek(_prev, clean) is None):
                    _s_head = re.split(r"\s+\(?-?[\d,]+(?:\.\d+)?\)?", _s, maxsplit=1)[0].strip()
                    if _s_head and len(_s_head) <= 24 and tracker.peek(_prev + _s_head, clean) is not None:
                        _stitched[-1] = _prev + _s
                        continue
                # 反向折行：金额落在首行、科目名末尾词折到次行（如 `所有者权益（或股东权益） 325,169,...` + `合计`）
                if (len(_s) <= 20 and re.search(r"[\u4e00-\u9fa5]", _s) and not re.search(r"\d", _s)
                        and re.search(r"\d", _prev) and tracker.peek(_s, clean) is None):
                    _m_amt = re.search(r"\s+(?:[-—–－]\s+)?(?=\(?-?\d[\d,]*\.\d{2}\)?|\d{1,3}(?:,\d{3})+)", _prev)
                    if _m_amt:
                        _p_head, _p_rest = _prev[:_m_amt.start()].strip(), _prev[_m_amt.start():]
                        if _p_head and len(_p_head) <= 36 and tracker.peek(_p_head, clean) is None and tracker.peek(_p_head + _s, clean) is not None:
                            _stitched[-1] = _p_head + _s + _p_rest
                            continue
            _stitched.append(_ln)
        lines = _stitched

        page_has_decimals = sum(1 for ln in lines if re.search(r"\d\.\d{2}(?:\D|$)", ln)) >= 5
        pending = None          # 上一行只匹配到名字、没有数字: (std, raw_lbl)
        pend_vals = None        # 上一行只有数字、名字在下一行: (vals, raw_nums)
        for line in lines:
            if not line or len(line) > 160:
                continue
            toks = line.split()
            if len(toks) < 1:
                continue

            std = None
            used = 0
            matched_raw = ""
            for k in range(1, min(8, len(toks)) + 1):
                raw_cand = "".join(toks[:k])
                hit = tracker.peek(raw_cand, clean)
                if hit is not None:
                    std, used, matched_raw = hit, k, raw_cand
                    break
            if std is not None:
                tracker.step(matched_raw, clean)
                if (matched_raw.count("（") + matched_raw.count("(")) > (matched_raw.count("）") + matched_raw.count(")")):
                    for _ei in range(used, min(len(toks), used + 6)):
                        if re.search(r"[)）]$", toks[_ei]) and not re.search(r"\d", toks[_ei]):
                            used = _ei + 1
                            break
            else:
                # 即使未命中目标科目，也要用行首文字推进区块/父科目上下文（如「非流动负债：」「应付债券」「财务费用」）
                lbl_head = re.split(r"\s+\(?-?[\d,]+(?:\.\d+)?\)?", line, maxsplit=1)[0].strip()
                if lbl_head and re.search(r"[\u4e00-\u9fa5]", lbl_head):
                    tracker.step(lbl_head, clean)

            raw_lbl = "".join(toks[:used])[:40] if std else ""
            rest = " ".join(toks[used:]) if std else line
            pairs = _extract_line_pairs(rest, note_column=note_column, mult=mult)
            if (pairs and len(pairs) in (3, 5)
                    and ((len(pairs) == 5 and interleaved_cons) or (len(pairs) == 3 and not interleaved_cons and not q3_cum_4col))
                    and re.fullmatch(r"\d", pairs[0][1])
                    and re.match(r"^\d{1,2},\d{3},\d{3}(?:,\d{3})*\.\d{2}$", pairs[1][1])
                    and _infer_single_yr_idx(raw_lbl, pairs[0][1]) == 0):
                _joined = pairs[0][1] + pairs[1][1]
                _jv = tonum(_joined)
                if _jv is not None:
                    pairs = [(_jv, _joined)] + pairs[2:]
            if (pairs and 0 < pairs[0][0] < 1000 and pairs[0][0] == int(pairs[0][0])
                    and _infer_single_yr_idx(raw_lbl, pairs[0][1]) is None):
                pairs = pairs[1:]
            vals = [v for v, _s in pairs]
            raw_nums = [s for _v, s in pairs]

            def emit(name, vs, r_lbl, r_nums):
                eff_mult = 1 if name in item_paths.PER_SHARE_ITEMS else mult
                partial_4col = _infer_4col_partial(r_lbl, vs, r_nums) if 1 <= len(vs) < 4 else None
                if partial_4col is not None:
                    sel = partial_4col
                elif interleaved_cons and len(vs) >= 4:
                    sel = [(0, vs[0], r_nums[0] if len(r_nums) > 0 else vs[0]),
                           (1, vs[2], r_nums[2] if len(r_nums) > 2 else vs[2])]
                elif q3_cum_4col and len(vs) >= 4:
                    sel = [(0, vs[2], r_nums[2] if len(r_nums) > 2 else vs[2]),
                           (1, vs[3], r_nums[3] if len(r_nums) > 3 else vs[3])]
                elif len(vs) == 1 and not interleaved_cons and not q3_cum_4col and (not r_nums or r_nums[0] not in ("-", "—", "–", "－")):
                    yi = _infer_single_yr_idx(r_lbl, r_nums[0] if r_nums else vs[0])
                    if yi is None:
                        return
                    sel = [(yi, vs[0], r_nums[0] if r_nums else vs[0])]
                else:
                    sel = [(i, vs[i], r_nums[i] if i < len(r_nums) else vs[i]) for i in range(min(2, len(vs)))]
                for yi, v, rn in sel:
                    if abs(v * eff_mult) > 1e14:
                        continue
                    # M2: 在以元为单位且带两位小数的报表中，1~200 裸整数（无小数点/千分位）必为附注编号，绝非金额；裸4位年份亦非金额
                    if (eff_mult == 1 and page_has_decimals and name not in item_paths.PER_SHARE_ITEMS
                            and isinstance(rn, str) and re.fullmatch(r"\d{1,3}", rn.strip()) and 1 <= v <= 200):
                        continue
                    if (eff_mult == 1 and page_has_decimals and isinstance(rn, str)
                            and re.fullmatch(r"(?:199\d|20[0-3]\d)", rn.strip())):
                        continue
                    if name == "营业总收入" and isinstance(rn, str) and rn.strip() in ("-", "－", "−"):
                        continue
                    rv = fmt_raw_val(rn, eff_mult)
                    facts.append((report_year - yi, name, v * eff_mult, p + 1, sheet_name, r_lbl, rv, ""))

            if std is not None:
                if vals:                      # 名字和数字同一行
                    emit(std, vals, raw_lbl, raw_nums)
                    pending = pend_vals = None
                elif numbers_above and pend_vals:  # 数字在上一行、名字在这一行
                    emit(std, pend_vals[0], raw_lbl, pend_vals[1])
                    pending = pend_vals = None
                else:
                    pending = (std, raw_lbl)  # 名字到此为止，数字在下一行
            elif pending is not None:
                if vals and _is_continuation_val_line(line):  # 仅当本行是纯数字/括号续行时才承接，严禁窃取下一条新科目
                    emit(pending[0], vals, pending[1], raw_nums)
                    pending = pend_vals = None
                elif not _is_continuation_val_line(line):
                    pending = None
            elif numbers_above and vals:
                pend_vals = (vals, raw_nums)  # 只有数字，名字在下一行
    return facts



def _norm_title(line):
	"""标题行归一：去空白、纠正错字、剥掉「2025年12月31日」「2025年半年度」「未经审计」「单位：元」「（续）前编号」等前后缀"""
	_raw_s = fix_glyphs(line.strip())
	_m_seal = re.match(r"^(?!非)[\u4e00-\u9fa5]\s+(合并(?:资产负债表|利润表|现金流量表)(?:[（(]续[）)])?)$", _raw_s)
	if _m_seal:
		_raw_s = _m_seal.group(1)
	L = re.sub(r"\s+", "", _raw_s)
	# PDF 假粗体（每个字符重叠打印 2~4 次，如「合合并并资资产产负负债债表表」「2、、、、母母母母公公公公司司司司...」）还原
	if len(L) >= 6 and any(k * 2 in L for k in ("资", "利", "现", "表")):
		L = _dedup_faux_bold(L, ks=(4, 3, 2))
	L = L.replace("母公司公司", "母公司").replace("资产负责表", "资产负债表").replace("资负债表", "资产负债表")
	L = re.sub(r"^环([一二三四五六七八九十]+)世", r"（\1）", L)
	L = re.sub(r"[（(]?(?:金额)?(?:单位[:：]|编制单位[:：]).*$", "", L)
	L = re.sub(r"(?<=表)会(?:商银|[企合股证银保])\d{2}(?:-\d)?表$", "", L)
	L = L.rstrip(":：")
	L = re.sub(r"[–—－-]按中国会计准则编制(?=[（(]续[）)]$|$)", "", L)
	L = re.sub(r"[（(]20\d{2}年(?:\d{1,2}[-—至]\d{1,2}月|\d{1,2}月\d{1,2}日)[）)]$", "", L)
	L = re.sub(r"(?<=[期末])[（(]20\d{2}年\s*\d{1,2}[-—~至到]\d{1,2}月[）)](?=(?:合并|母公司)?(?:利润表|现金流量表))", "", L)
	L = re.sub(r"^中期(?=(?:合并|公司|母公司)?(?:资产负债表|利润表|现金流量表))", "", L)
	L = re.sub(r"(?:[-—]续)?20\d{2}年\d{1,2}月\d{1,2}日$", "", L)
	L = re.sub(r"(?:[-—]续)?20\d{2}年\d{1,2}[-—至]\d{1,2}月$", "", L)
	L = re.sub(r"20\d{2}年度?$", "", L)
	L = re.sub(r"[-—]续$", "（续）", L)
	if "负责人" in L:
		L = re.sub(r"^.*?负责人[:：].*?((?:合并|母公司)(?:资产负债表|利润表|现金流量表)(?:[（(]续[）)])?)$", r"\1", L)
	L = re.sub(r"[（(](?:年初至本季度|年初至报告期末|年初到报告期末)[）)]$", "", L)
	L = re.sub(r"^(合并|母公司|公司)(?:年初[到至](?:本季度|报告)?期末)(利润表|现金流量表)", r"\1\2", L)
	L = re.sub(r"^[\u4e00-\u9fa5]{1,8}\d+[、.．](?=合并)", "", L)  # 上表签名与下表标题粘连
	for title in ALL_TITLES:
		if L in (title * 2, title * 3, title * 4) or (L.endswith("、" + title) and title in L[:-len(title) - 1]):
			L = title
			break
	# 先剥带明确分隔符的条目编号（如「（一）」「1、」「3-1．」「附表1-1」或拆箱残留的裸「、」），注意不能误剥「2025年度」里的 2025！
	L = re.sub(r"^[、.．/／]+", "", L)
	L = re.sub(r"^附表[0-9０-９]+(?:[-—–][0-9０-９]+)?[、.．:：]?", "", L)
	L = re.sub(r"^\d+(?:[.．]\d+)+[、.．]*", "", L)
	L = re.sub(r"^\d+-\d+[、.．]", "", L)
	L = re.sub(r"^[（(][0-9０-９一二三四五六七八九十]+[）)][、.．/／]?", "", L)
	L = re.sub(r"^[0-9０-９一二三四五六七八九十]+[、.．/／]", "", L)
	for title in ALL_TITLES:
		if L in (title * 2, title * 3, title * 4):
			L = title
			break
	L = re.sub(r"^(?:自)?20\d{2}年\d{1,2}月\d{1,2}日至(?:20\d{2}年)?\d{1,2}月\d{1,2}日止期间", "", L)
	L = re.sub(r"^截至?20\d{2}年\d{1,2}月\d{1,2}日(?:和|及|至)20\d{2}年\d{1,2}月\d{1,2}日的", "", L)
	L = re.sub(r"^截至?20\d{2}年\d{1,2}月\d{1,2}日止(?:(?:三|六|九|十二|\d+)个月|半年|年度)?(?:期间)?的?", "", L)
	L = re.sub(r"^20\d{2}年\d{1,2}[-—至]\d{1,2}月(?:和|及)20\d{2}年\d{1,2}[-—至]\d{1,2}月的", "", L)
	L = re.sub(r"^20\d{2}年(?:\d{1,2}月\d{1,2}日|半年度|上半年度|上半年|第一季度|第三季度|一季度|三季度|度)?的?", "", L)
	# 拆行后拼起来会变成「20251231年月日合并资产负债表」，把开头这串日期字符去掉
	L = re.sub(r"^[0-9０-９]{4,8}[年月日]{0,3}[0-9０-９]{0,4}[年月日]{0,2}[0-9０-９]{0,2}[年月日]?", "", L)
	L = re.sub(r"^[（(]?[0-9０-９一二三四五六七八九十]+[）)]?[、.．/／]?", "", L)
	L = re.sub(r"^(?:未经审计|未审)", "", L)
	L = re.sub(r"[（(](?:未经审计|未审|已审计)[）)]", "", L)
	L = re.sub(r"(?:未经审计|未审|已审计)$", "", L)
	if re.search(r"(?:元|负责人)[:：,，。].*(?:合并现金流量表)$", L):
		L = "合并现金流量表"
	# A few original reports omit the final 表 in an otherwise exact title.
	if L in ("合并利润", "合并现金流量", "母公司利润", "母公司现金流量"):
		L += "表"
	# End-of-table EPS rows may share a PDF text line with the next numbered title.
	m = re.search(r"[1-6][、.．]((?:合并|母公司)(?:资产负债表|利润表|现金流量表))$", L)
	if m:
		L = m.group(1)
	return L


def _title_hit(line):
	L = _norm_title(line)
	if not L or len(L) > 28:
		return None
	for a in ALL_TITLES:
		if L == a or L.startswith(a + "（续") or L.startswith(a + "(续"):
			return a
	return None

