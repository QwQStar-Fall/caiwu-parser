# -*- coding: utf-8 -*-
"""
item_paths.py —— 基于层级路径的财报全量科目映射配置与解析器

所有科目路径字典、区块规则与父科目表均已外置至 config/item_paths.json，
本模块仅负责加载配置与运行时路径解析。
"""
import re

from .config_loader import load_config

_CFG = load_config("item_paths")

# 每股类科目：单位恒为「元/股」，解析与单位校正时绝不乘以 万元/百万元 倍数
PER_SHARE_ITEMS = frozenset(_CFG["PER_SHARE_ITEMS"])

GENERAL_PATHS = dict(_CFG["GENERAL_PATHS"])
FIN_COMMON_PATHS = dict(_CFG["FIN_COMMON_PATHS"])

BANK_PATHS = {**FIN_COMMON_PATHS, **_CFG["BANK_EXTRA_PATHS"]}
INSURANCE_PATHS = {**FIN_COMMON_PATHS, **_CFG["INSURANCE_EXTRA_PATHS"]}
SECURITIES_PATHS = {**FIN_COMMON_PATHS, **_CFG["SECURITIES_EXTRA_PATHS"]}

_CAS2001_PATHS = load_config("item_paths_cas2001").get("PATHS", {})

# 所有资产负债表存量标准科目集合（自动由路径字典派生，供 findb.BALANCE_ITEMS 同步引用）
ALL_BALANCE_ITEMS = frozenset(
    std
    for cfg in (GENERAL_PATHS, BANK_PATHS, INSURANCE_PATHS, SECURITIES_PATHS, _CAS2001_PATHS)
    for path, std in cfg.items()
    if path.startswith("资产负债表/")
)

SECTION_RULES = {
    sheet: [(sec, tuple(aliases)) for sec, aliases in rules]
    for sheet, rules in _CFG["SECTION_RULES"].items()
}
PARENT_CANON = dict(_CFG["PARENT_CANON"])

_CHILD_PREFIX_RE = re.compile(r"^\s*其\s*中\s*[：:]?")
_ADD_SUB_PREFIX_RE = re.compile(r"^\s*(?:加|减)\s*[：:]")


def _norm_sheet(sheet_name):
    s = str(sheet_name or "").strip()
    for base in ("资产负债表", "利润表", "现金流量表"):
        if base in s:
            return base
    return s


def _detect_section(sheet, clean_name):
    """识别区块标题行，排除「流动资产合计」等合计行。"""
    if not clean_name:
        return None
    if sheet == "资产负债表":
        if any(clean_name.endswith(x) for x in ("合计", "总计", "总额")):
            return None
        for sec, aliases in SECTION_RULES["资产负债表"]:
            if clean_name in aliases:
                return sec
        return None
    if sheet == "利润表":
        for sec, aliases in SECTION_RULES["利润表"]:
            if clean_name in aliases:
                return sec
        return None
    if sheet == "现金流量表":
        for sec, aliases in SECTION_RULES["现金流量表"]:
            if any(clean_name.startswith(a) for a in aliases):
                return sec
        return None
    return None


class PathResolver:
    """将 PATH_CONFIG 编译为多级路径查找表，并自动识别同表同名歧义科目。"""

    def __init__(self, path_config):
        self.path_config = dict(path_config)
        self.exact_4 = {}
        self.exact_3p = {}
        self.exact_3s = {}
        self.fallback_2 = {}
        self.children_of_parent = {}
        self.ambiguous_leaves = {}

        leaf_targets = {}
        parent_leaf_targets = {}
        sec_leaf_targets = {}
        self.known_leaves = set()
        self.sheet_leaves = {}

        for path, std in self.path_config.items():
            parts = [p.strip() for p in path.split("/") if p.strip()]
            if len(parts) < 2 or len(parts) > 4:
                raise ValueError(f"非法科目路径(需 2~4 级): {path}")
            sheet = parts[0]
            leaf = parts[-1]
            self.known_leaves.add(leaf)
            self.sheet_leaves.setdefault(sheet, set()).add(leaf)
            leaf_targets.setdefault((sheet, leaf), set()).add(std)

            if len(parts) == 4:
                _sh, sec, parent, lf = parts
                self.exact_4[(sheet, sec, parent, lf)] = std
                parent_leaf_targets.setdefault((sheet, parent, lf), set()).add(std)
                self.children_of_parent.setdefault((sheet, parent), set()).add(lf)
            elif len(parts) == 3:
                _sh, sec, lf = parts
                sec_leaf_targets.setdefault((sheet, sec, lf), set()).add(std)
                if sec in PARENT_CANON:
                    parent_leaf_targets.setdefault((sheet, sec, lf), set()).add(std)
                    self.children_of_parent.setdefault((sheet, sec), set()).add(lf)

        for k, stds in parent_leaf_targets.items():
            if len(stds) == 1:
                self.exact_3p[k] = next(iter(stds))

        for k, stds in sec_leaf_targets.items():
            if len(stds) == 1:
                self.exact_3s[k] = next(iter(stds))

        four_only_leaves = {}
        for path in self.path_config:
            parts = [p.strip() for p in path.split("/") if p.strip()]
            k = (parts[0], parts[-1])
            four_only_leaves.setdefault(k, set()).add(len(parts))

        for (sheet, leaf), stds in leaf_targets.items():
            only_4 = four_only_leaves.get((sheet, leaf)) == {4}
            if len(stds) > 1 or only_4:
                self.ambiguous_leaves.setdefault(sheet, set()).add(leaf)
            else:
                self.fallback_2[(sheet, leaf)] = next(iter(stds))

        all_targets = {}
        for (_sh, lf), std in self.fallback_2.items():
            all_targets.setdefault(lf, set()).add(std)
        self.unambiguous_flat = {
            lf: next(iter(stds)) for lf, stds in all_targets.items() if len(stds) == 1
        }
        self.all_standards = set(self.path_config.values())

    def new_tracker(self, sheet_name):
        return PathTracker(self, sheet_name)

    def has_leaf(self, sheet_name, leaf):
        sh = _norm_sheet(sheet_name)
        if sh in self.sheet_leaves:
            return leaf in self.sheet_leaves[sh]
        return leaf in self.known_leaves

    def flat_for_sheet(self, sheet_name):
        sh = _norm_sheet(sheet_name)
        return {lf: std for (s, lf), std in self.fallback_2.items() if s == sh}


class PathTracker:
    """按行顺序跟踪 (sheet, section, parent)，把每一行原始科目名解析为唯一标准名。"""

    def __init__(self, resolver, sheet_name):
        self.resolver = resolver
        self.sheet = _norm_sheet(sheet_name)
        self.section = ""
        self.parent = ""

    def _eval(self, raw_text, clean_fn):
        """内部纯计算：返回 (std, cleaned, sec_hit, as_child)，不修改状态。"""
        txt = str(raw_text or "")
        is_child_prefix = bool(_CHILD_PREFIX_RE.match(txt))
        is_add_sub = bool(_ADD_SUB_PREFIX_RE.match(txt))
        cleaned = clean_fn(txt)
        if not cleaned or len(cleaned) > 40:
            return None, cleaned, None, False

        r = self.resolver
        sh = self.sheet
        sec_hit = _detect_section(sh, cleaned)
        eff_sec = sec_hit if (sec_hit and not is_child_prefix) else self.section
        if sec_hit and not is_child_prefix:
            eff_parent = PARENT_CANON.get(cleaned, "")
        else:
            eff_parent = self.parent

        known_kids = r.children_of_parent.get((sh, eff_parent), ())
        as_child = (not is_add_sub) and (
            is_child_prefix or bool(eff_parent and cleaned in known_kids)
        )

        # 其他综合收益区块内的「5.所得税」是 OCI 税项，严禁映射到利润表主表「所得税费用」
        if sh == "利润表" and eff_sec == "其他综合收益" and cleaned == "所得税":
            return None, cleaned, sec_hit, as_child

        std = None
        if as_child and eff_parent:
            std = r.exact_4.get((sh, eff_sec, eff_parent, cleaned))
            if std is None:
                std = r.exact_3p.get((sh, eff_parent, cleaned))
        if std is None and eff_sec:
            std = r.exact_3s.get((sh, eff_sec, cleaned))
        if std is None and not (sh and cleaned in r.ambiguous_leaves.get(sh, ())):
            if sh in r.sheet_leaves:
                std = r.fallback_2.get((sh, cleaned))
            else:
                std = r.unambiguous_flat.get(cleaned)

        return std, cleaned, sec_hit, as_child

    def peek(self, raw_text, clean_fn):
        """只读试探（不修改上下文状态）。"""
        std, _c, _sec, _ch = self._eval(raw_text, clean_fn)
        return std

    def step(self, raw_text, clean_fn):
        """处理一行科目文本 -> 标准名（或 None），同步推进 section / parent 状态。"""
        txt = str(raw_text or "")
        is_child_prefix = bool(_CHILD_PREFIX_RE.match(txt))
        std, cleaned, sec_hit, as_child = self._eval(txt, clean_fn)
        if not cleaned or len(cleaned) > 40:
            return None

        sh = self.sheet
        if sec_hit and not is_child_prefix:
            self.section = sec_hit
            self.parent = PARENT_CANON.get(cleaned, "")

        if cleaned in PARENT_CANON and not is_child_prefix:
            self.parent = PARENT_CANON[cleaned]
        elif not as_child and sec_hit is None:
            self.parent = ""

        if sh == "资产负债表" and any(
            cleaned.endswith(x) for x in ("合计", "总计", "总额")
        ):
            self.parent = ""
        if sh == "利润表" and cleaned in (
            "其他收益", "投资收益", "公允价值变动收益",
            "信用减值损失", "资产减值损失", "资产处置收益",
        ):
            self.section = "营业利润"
        elif sh == "利润表" and cleaned in ("营业外收入", "营业外支出"):
            self.section = "利润总额"
        elif (
            sh == "利润表"
            and cleaned in ("所得税费用", "所得税")
            and self.section != "其他综合收益"
        ):
            self.section = "净利润"

        return std


GENERAL_RESOLVER = PathResolver(GENERAL_PATHS)
FIN_RESOLVERS = {
    "bank": PathResolver(BANK_PATHS),
    "insurance": PathResolver(INSURANCE_PATHS),
    "securities": PathResolver(SECURITIES_PATHS),
}
