# -*- coding: utf-8 -*-
"""
parse_line_utils.py —— 金额字符串解析、文本行清洗与页内排版过滤工具
"""
import re


def tonum(v):
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace("，", ",").replace(" ", "").replace("\n", "")
    for _k in (4, 3, 2):
        if ("," * _k in s or "." * _k in s) and len(s) % _k == 0 and all(
            s[i] == s[i + d] for i in range(0, len(s), _k) for d in range(1, _k)
        ):
            s = s[::_k]
            break
    s = re.sub(r"^[−–—－](?=\d)", "-", s)
    if s in ("", "-", "—", "－", "--", "/"):
        return 0.0
    neg = False
    if (s.startswith("(") and s.endswith(")")) or (s.startswith("（") and s.endswith("）")):
        neg, s = True, s[1:-1]
        s = re.sub(r"^[−–—－](?=\d)", "-", s)
    if re.fullmatch(r"-?\d{1,3}(?:,\d{3})+,\d{2}", s):
        s = s[:-3] + "." + s[-2:]
    elif re.fullmatch(r"-?\d{1,3}(?:[,.]\d{3})+\.\d{2}", s) and len(re.sub(r"\D", "", s)) <= 16:
        s = s[:-3].replace(".", ",") + s[-3:]
    if "," in s:
        if not re.fullmatch(r"[+-]?\d{1,4}(?:,\d{3})+(?:\.\d+)?%?", s) or re.match(r"^[+-]?0,", s):
            return None
    s = s.replace(",", "")
    s = s.replace("%", "")
    try:
        n = float(s)
    except ValueError:
        return None
    return -n if neg else n


_TEXT_LINE = re.compile(
    r"^(?P<name>[^\d\s][^\d]{0,40}?)\s+"
    r"(?P<vals>(?:\(?-?[\d,]+(?:\.\d+)?\)?\s+){0,4}\(?-?[\d,]+(?:\.\d+)?\)?)\s*$")


_NOTE_REF_RE = re.compile(
    r"(?:附注\s*)?(?:[一二三四五六七八九十]+|[（(][一二三四五六七八九十]+[）)])\s*[、.．-]\s*\d+(?:\.\d+)?(?:\s*[（(]\s*\d{1,2}\s*[）)])?(?!(?:,\d|\d))"
    r"|(?:附注\s*)?[一二三四五六七八九十]+\s*[（(]\s*\d+(?:\.\d+)?\s*[）)](?:\s*[（(]\s*\d{1,2}\s*[）)])?"
    r"|[（(][一二三四五六七八九十]+[）)]\s*\d+(?:\.\d+)?(?:\s*[（(]\s*\d{1,2}\s*[）)])?(?!(?:,\d|\d))"
)
_NUM_OR_DASH_RE = re.compile(
    r"\(\s*-?\d[\d,]*(?:\.\d+)?\s*\)|-?\d{1,3}(?:[,.]\d{3})+\.\d{2}|-?\d[\d,]*(?:\.\d+)?|(?<!\S)[-—–－](?!\S)"
)
_NEW_ITEM_LEAD_RE = re.compile(r"^(?:\d{1,2}[、.．]\s*(?=[\u4e00-\u9fa5]|$)|[一二三四五六七八九十]+[、.．]|[（(][一二三四五六七八九十]+[）)]|(?:加|减|其中)[：:])")


def _clean_text_rest(rest, note_column=False):
    """剥离行内附注编号（七、76 / 五、46 / 四(36) / (六)20）并粘合千分位内部的异常空格（1 ,361,726,183）。"""
    _orig_lead_dash = bool(note_column and re.match(r"^\s*[-—–－]\s+", rest or ""))
    s = re.sub(r"[（(]\d{1,3}[）)]\s*[,，]\s*[一二三四五六七八九十]+[（(]\d{1,3}[）)]", " ", rest)
    if "_" in s:
        s = re.sub(r"(?<=[\d,.\-()（）])_+(?=[\d,.\-()（）])", "", s)
        s = re.sub(r"(?<!\S)_+(?=[\d(（\-])", "", s)
        s = re.sub(r"(?<=[\d)）])_+(?!\S)", "", s)
    if ",," in s or ".." in s:
        def _undup_tok(m):
            tk = m.group(0)
            for _k in (4, 3, 2):
                if ("," * _k in tk or "." * _k in tk) and len(tk) % _k == 0 and all(
                    tk[i] == tk[i + d] for i in range(0, len(tk), _k) for d in range(1, _k)
                ):
                    return tk[::_k]
            return tk
        s = re.sub(r"[\d,.\-()（）]+", _undup_tok, s)
    s = re.sub(r"(?<=\d)\.\.(?=\d{2}(?:[)）]|\s|$))", ".", s)
    s = re.sub(r"([)）])(?=[(（]-?\d)", r"\1 ", s)
    s = re.sub(r"^\s*[一二三四五六七八九十]+\s*\d{1,3}(?:[（(]\d{1,2}[）)])?(?:[（(][a-zA-Z][）)])?(?:\s*[,，])?(?=\s|$)", " ", s)
    s = re.sub(r"^\s*\d(?:\s*\d){0,2}\s*[（(][a-zA-Z][）)](?=\s|$)", " ", s)
    s = re.sub(r"^\s*[一二三四五六七八九十]+\s*\d{1,3}(?:[（(]\d{1,2}[）)])?(?:\s*[,，]\s*[一二三四五六七八九十]+\s*\d{1,3})*(?=\s|$)", " ", s)
    s = re.sub(r"^\s*\d{1,3}[.．、]?[（(]\d{1,2}[）)](?:[（(][a-zA-Z0-9]{1,2}[）)])*(?=\s|$)", " ", s)
    s = re.sub(r"^\s*\d{1,2}[-－—]\d{1,3}(?=\s|$)", " ", s)
    if re.match(r"^\s*\d{1,2}\.\d{1,3}(?:\.\d{1,2})?(?:[（(]\d{1,2}[）)])?(?=\s|$)", s):
        _cand_dot = re.sub(r"^\s*(?:\d{1,2}\.\d{1,3}(?:\.\d{1,2})?(?:[（(]\d{1,2}[）)])?(?:\s+|$)){1,2}", " ", s, count=1)
        if not _cand_dot.strip() or len(re.findall(r"\(?-?\d{1,3}(?:,\d{3})+(?:\.\d{2})?\)?", _cand_dot)) >= 1:
            s = _cand_dot
    s = re.sub(r"(?:附注|注释)\s*\d{1,3}(?:[（(][0-9a-zA-Z]+[）)])*", " ", s)
    s = re.sub(r"第[一二三四五六七八九十]+节\s*[一二三四五六七八九十]+[、.．]?\s*\d{1,3}(?=\s|$)", " ", s)
    s = _NOTE_REF_RE.sub(" ", s)
    s = re.sub(r"[一二三四五六七八九十]*[-、.．]?[（(][一二三四五六七八九十百]+[）)]", " ", s)
    if _orig_lead_dash:
        _orig_tok_cnt = len(_NUM_OR_DASH_RE.findall(s))
        _stripped_dash = re.sub(r"^\s*[-—–－]\s+", " ", s, count=1)
        if _orig_tok_cnt % 2 == 1 and len(_NUM_OR_DASH_RE.findall(_stripped_dash)) >= 2:
            s = _stripped_dash
    s = re.sub(r"(?<!\d)[\u00ad\u2010\u2011\u2012−–—－](?=\d)", "-", s)
    if re.search(r"(?<!\S)[-−－]\s+\d", s):
        _lead_note = re.match(r"^\s*(\d{1,3})\s+(?=[-−－]\s+\d)", s)
        _skip_neg_merge = False
        if _lead_note and 1 <= int(_lead_note.group(1)) <= 200:
            _tail_cnt = len(_NUM_OR_DASH_RE.findall(s[_lead_note.end():]))
            if _tail_cnt >= 2 and _tail_cnt % 2 == 0:
                _skip_neg_merge = True
        if not _skip_neg_merge:
            _cand = re.sub(r"(?<!\S)[-−－]\s+(?=\d{1,3}(?:,\d{3})*(?:\.\d+)?(?:\s|$))", "-", s)
            _n_before = len(_NUM_OR_DASH_RE.findall(s))
            _n_after = len(_NUM_OR_DASH_RE.findall(_cand))
            if _n_after >= 2 and _n_after % 2 == 0 and _n_after < _n_before:
                s = _cand
    s = re.sub(r"(?<=\d)\.\s+(?=\d{1,2}(?:\s|$))", ".", s)
    s = re.sub(r"(?<=\d)\s+\.(?=\d{1,2}(?:\s|[)）]|$))", ".", s)
    s = re.sub(r"(?<=\d)\.\s+(?=\d{3}\.\d{2}(?:\s|$))", ".", s)
    s = re.sub(r"(?<=\d[,.]\d{3})\s+(?=\d{3}(?:[,.]\d{3})*\.\d{2}(?:\s|$))", ",", s)
    _dec_toks = re.findall(r"\(?-?\d[\d,.]+\.\d{2}\)?", s)
    if len(_dec_toks) == 1:
        s = re.sub(r"(?<=\.\d{2})(?=\(?-?\d{1,3}(?:,\d{3})+\.\d{2})", " ", s)
    else:
        s = re.sub(
            r"\(?-?\d{1,3}(?:,\d{3})+\.\d{2}\)?\(?-?\d{1,3}(?:,\d{3})+\.\d{2}\)?",
            lambda m: re.sub(r"(?<=\.\d{2})(?=\(?-?\d{1,3}(?:,\d{3})+\.\d{2})", " ", m.group(0))
            if m.group(0).count(",") >= 4 else m.group(0),
            s,
        )
    def _split_glued_dot_raw(m):
        tk = m.group(0)
        if len(re.sub(r"\D", "", tk)) < 17:
            return tk
        # Try splitting a glued >=17-digit token at any ".dd" boundary where both halves
        # form valid thousand-grouped amounts (< 1e14); prefer the split with closest scale.
        cands = []
        for dm in re.finditer(r"\.\d{2}(?=-?\d{1,3}[,.]\d{3})", tk):
            p1, p2 = tk[:dm.end()], tk[dm.end():]
            n1 = p1[:-3].replace(".", ",") + p1[-3:]
            n2 = p2[:-3].replace(".", ",") + p2[-3:]
            v1, v2 = tonum(n1), tonum(n2)
            if v1 is not None and v2 is not None and abs(v1) < 1e14 and abs(v2) < 1e14:
                ratio = max(abs(v1), abs(v2), 1.0) / max(min(abs(v1), abs(v2)), 1.0)
                cands.append((ratio, f"{p1} {p2}"))
        if cands:
            cands.sort(key=lambda x: x[0])
            return cands[0][1]
        return tk
    s = re.sub(r"\(?-?\d{1,3}(?:[,.]\d{3})+(?:\.\d{2}[)\]]?-?\d{1,3}(?:[,.]\d{3})+)+\.\d{2}\)?", _split_glued_dot_raw, s)
    s = re.sub(r"-?\d{1,3}(?:[,.]\d{3})+\.\d{2}", lambda m: m.group(0)[:-3].replace(".", ",") + m.group(0)[-3:], s)
    def _split_glued_dot(m):
        tk = m.group(0)
        if len(re.sub(r"\D", "", tk)) < 17:
            return tk
        parts, cur = [], tk
        while len(re.sub(r"\D", "", cur)) >= 17:
            sp = re.fullmatch(r"(\(?-?\d{1,3}(?:,\d{3})+\.\d{2}\)?)(-?(?:[1-9]\d{0,2}(?:,\d{3})+|0)\.\d{2}\)?)", cur)
            if not sp:
                break
            parts.append(sp.group(1))
            cur = sp.group(2)
        parts.append(cur)
        return " ".join(parts)
    if len(re.sub(r"\D", "", s)) >= 17:
        s = re.sub(r"\(?-?\d{1,3}(?:,\d{3})+\.\d{2}\)?-?(?:[1-9]\d{0,2}(?:,\d{3})+|0)\.\d{2}\)?", _split_glued_dot, s)
    s = re.sub(r"(?<=\.\d{2})(?=\(?-?\d{1,3}(?:,\d{3})+\.\d{2})", " ", s)
    s = re.sub(r"[（(]\d{1,3}[）)]\s*[,，]\s*[一二三四五六七八九十]+[（(]\d{1,3}[）)]", " ", s)
    s = re.sub(r"(?<=\d),\s+(?=\d{3}(?:[,.]|\s|$))", ",", s)
    s = re.sub(r"(?<=\d,\d)\s+(?=\d{2}(?:,\d{3})*\.\d{2}(?:\s|$))", "", s)
    s = re.sub(r"(?<=\d,\d{2})\s+(?=\d(?:,\d{3})*\.\d{2}(?:\s|$))", "", s)
    s = re.sub(r"(?<=\d)\s+(?=,\d{3}(?:[,.]|\s|$))", "", s)
    s = re.sub(r"(?<![\d,.])(\d{1,2})\s+(?=0\d?,\d{3})", r"\1", s)
    s = re.sub(r"(?<=\.\d{2})\s+(\d{1,2})\s+(?=\d{1,2},\d{3}(?:,\d{3})*\.\d{2}(?:\s|$))", r" \1", s)
    if not note_column:
        s = re.sub(r"(?<![\d,.])(\d)\s+(?=\d{1,2},\d{3},\d{3}(?:,\d{3})*\.\d{2}(?:\s|$))", r"\1", s)
    return s


def _extract_line_pairs(rest, note_column=False, mult=1):
    """从文本行右侧提取 [(val, raw_str), ...]。"""
    s = _clean_text_rest(rest, note_column=note_column)
    s = re.sub(r"(?<=\.\d{2})(?=-?\d{1,3}(?:,\d{3})+\.\d{2})", " ", s)
    raw_toks = _NUM_OR_DASH_RE.findall(s)
    has_real_digit = any(re.search(r"\d", tk) for tk in raw_toks)
    if not has_real_digit:
        return []
    pairs = []
    for tk in raw_toks:
        t = tk.strip()
        if t in ("-", "—", "–", "－"):
            pairs.append((0.0, t))
        else:
            v = tonum(t)
            if v is not None:
                pairs.append((v, t))
    while len(pairs) >= 3 and len(pairs) % 2 == 1 and (pairs[0][1] not in ("-", "—", "–", "－") or note_column) and abs(pairs[0][0]) < 1000:
        pairs = pairs[1:]
    if mult == 1 and len(pairs) >= 2:
        v0, s0 = pairs[0]
        if (re.fullmatch(r"\d{1,3}", s0) and 1 <= v0 <= 200
                and any(re.search(r"[,.]", ps) or abs(pv) >= 1000 for pv, ps in pairs[1:])):
            pairs = pairs[1:]
    return pairs


def _is_continuation_val_line(line):
    """判断本行是否是上一行折行科目的纯数字/右半括号续行（而非全新会计科目行或页码行）。"""
    s = line.strip()
    if _NEW_ITEM_LEAD_RE.match(s):
        return False
    if re.fullmatch(r"\d{1,4}\s*/\s*\d{1,4}|[-—–]\s*\d{1,4}\s*[-—–]|第\s*\d{1,4}\s*页.*|(?:199\d|20[0-3]\d)(?:\s+(?:199\d|20[0-3]\d))*", s):
        return False
    s_clean = re.sub(r"[（(][^（）()]{0,18}(?:填列|列示|计入|表示|(?:净?亏|净)?损(?:失|总额)?以)[^（）()]*[）)]?", "", _clean_text_rest(s))
    s_clean = re.sub(r"^(?:(?:净?亏|净)?损(?:总额)?|净?收益)以[“\"'‘\-－—]+(?:号?填?列?)?", "", s_clean)
    stripped = _NUM_OR_DASH_RE.sub("", s_clean)
    stripped = re.sub(r"[（）()“”\"'‘’\-—–－：:、.,，\s]", "", stripped)
    stripped = re.sub(r"(?:以号填列|号填列|填列|列示|列|净额|合计)$", "", stripped)
    zh = re.findall(r"[\u4e00-\u9fa5]", stripped)
    return len(zh) <= 2


def _footer_tokens(pg):
    groups = {}
    for c in pg.chars:
        if c["top"] > pg.height * 0.92:
            groups.setdefault(round(c["top"] / 3), []).append(c)
    result = []
    for chars in groups.values():
        text = "".join(c.get("text", "") for c in sorted(chars, key=lambda c: c["x0"]))
        if max(c["x1"] for c in chars) - min(c["x0"] for c in chars) < 100 and re.fullmatch(r"\s*\d{1,4}(?:\s*/\s*\d{1,4})?\s*", text):
            result.append((text.strip(), chars))
    return result


def _financial_page(pg):
    """Discard invisible padding spaces that overlap printed digits and faux-bold duplicate glyphs."""
    digits = {}
    seen_glyphs = {}
    remove = {id(c) for _text, chars in _footer_tokens(pg) for c in chars}
    for c in pg.chars:
        if id(c) in remove:
            continue
        ch = c.get("text", "")
        if ch.isdigit() or ch in "-−－,":
            digits.setdefault(int(c["top"] // 2), []).append(c)
        if ch and not ch.isspace():
            by, bx = int(round(c["top"])), int(round(c["x0"]))
            dup = False
            for dy in (-1, 0, 1):
                for dx in (-1, 0, 1):
                    prev_list = seen_glyphs.get((ch, by + dy, bx + dx))
                    if prev_list and any(abs(p["x0"] - c["x0"]) <= 0.6 and abs(p["top"] - c["top"]) <= 0.6 for p in prev_list):
                        dup = True
                        break
                if dup:
                    break
            if dup:
                remove.add(id(c))
            else:
                seen_glyphs.setdefault((ch, by, bx), []).append(c)
    for c in pg.chars:
        if not c.get("text", "").isspace():
            continue
        bucket = int(c["top"] // 2)
        for b in (bucket - 1, bucket, bucket + 1):
            if any(abs(d["top"] - c["top"]) < 1.0 and
                   min(d["x1"], c["x1"]) - max(d["x0"], c["x0"]) > 0.1
                   for d in digits.get(b, ())):
                remove.add(id(c))
                break
    return pg.filter(lambda obj: id(obj) not in remove) if remove else pg


def _join_wrapped_negative_amounts(raw_lines):
    """Join a printed negative sign to its wrapped amount, never infer a value."""
    lines = [str(x).strip() for x in raw_lines]
    out = []
    i = 0
    number = r"(?:\d{1,3}(?:,\d{3})+|\d+)\.\d{2}"
    while i < len(lines):
        line = lines[i]
        if (i + 1 < len(lines) and re.search(r"[\u4e00-\u9fff]", line)
                and re.search(r"\s[-−－]$", line)
                and len(re.findall(r"-?" + number, line)) == 1
                and re.fullmatch(number, lines[i + 1])):
            out.append(line[:-1] + "-" + lines[i + 1])
            i += 2
        else:
            out.append(line)
            i += 1
    return out
