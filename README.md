# caiwu-parser · A 股财报三大报表解析器

[![Version 0.2.0](https://img.shields.io/badge/version-0.2.0-brightgreen.svg)](https://github.com/QwQStar-Fall/caiwu-parser)
[![Python 3.8+](https://img.shields.io/badge/python-3.8%2B-blue.svg)](https://www.python.org/)
[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](./LICENSE)
[![Online Lab](https://img.shields.io/badge/%E5%9C%A8%E7%BA%BF%E5%AE%8C%E6%95%B4%E7%89%88-%E8%B4%A2%E6%8A%A5%E5%AE%9E%E9%AA%8C%E5%AE%A4-orange)](https://qwq-starfall.cn/lab/)

**`caiwu-parser`** 是从 [财报实验室（Financial Report Lab）](https://qwq-starfall.cn/lab/) 抽离开源的底层核心解析引擎。它不依赖第三方金融数据接口，直接从上市公司披露的**原生年报与季报 PDF、Excel（`.xlsx`）与 Word（`.docx`）** 文件中精准提取合并三大财务报表（合并资产负债表、合并利润表、合并现金流量表），统一金额量纲为「元」，提供**页码与原值溯源**，并内置**会计恒等式校验**。

> Lightweight, battle-tested Python parser for Chinese A-share financial statements (Annual & Quarterly reports, CAS 2007+ & legacy CAS 2001, across native PDF, Excel, and Word) — with hierarchical item path resolution, page/raw-value provenance, and built-in accounting identity checks.

---

## v0.2.0 新版本升级要点

相比初始的 `v0.1.0`，`v0.2.0` 完整同步了财报实验室在 **5,900+ 家全 A 股（2000–2026 年报 + 2016–2026 季报）** 批量回填中打磨出的新一代解析内核：

- **年报 + 季报全期间支持（`FY` / `Q1` / `H1` / `Q3`）**：自动识别一季报、半年报、三季报与年报，兼容单季/年初至报告期 4 列混排与同比列对齐，返回 `period` 与 `report_year`。
- **2001–2006 旧会计准则（CAS 2001）独立解析器**：自动识别 `2001 企业会计制度` 历史年报（`主营业务收入` / `主营业务利润` / `补贴收入` 等旧科目体系），内置旧准则专属恒等式校验与无框线词坐标回退。
- **层级路径科目字典（`config/*.json` 外置配置）**：由平铺别名升级为「报表 / 区块 / 父科目 / 科目」2–4 级路径解析，彻底消除同名科目跨区块歧义（如经营/投资/筹资现金流同名项、金融/工商业同名项）。
- **页码与原值溯源元数据**：新增 `with_provenance=True`（CLI 参数 `--provenance`），每条提取金额均可追溯至 PDF 原页码、原表名、原科目名与原始量纲字符串。
- **模块化拆分与千份疑难版式加固**：拆分为 `parse_statements` / `parse_bank` / `parse_cas2001` / `parse_text_helper` / `parse_line_utils` / `parse_postprocess` / `item_paths`；新增会计政策变更调整表隔离、旋转/碎片化 PDF 兜底、粘连行拆分、折行负号拼接、附注编号列剥离、每股收益免乘量纲保护与繁体科目自动归一。

---

## 为什么需要专门的财报解析器？

直接用 `pdfplumber` 或通用表格工具抽取 A 股两三百页的年报/季报 PDF，几乎必然踩中以下真实版式陷阱。`caiwu-parser` 在全市场数万份真实财报上逐一打磨了工程兜底：

| 真实财报常见痛点 | `caiwu-parser` 的处理策略 |
| :--- | :--- |
| **整本年报 200~400 页，全量抽表极慢** | 先用 `pypdfium2`（约 30 倍速）毫秒级定位三大合并报表页，再仅对目标页调用 `pdfplumber` 提取表格 |
| **合并报表与母公司报表 / 调整表混排** | 精确检测页内下一张表标题纵向坐标并自动裁切；自动跳过「首次执行新准则/会计政策变更调整表」，杜绝串表 |
| **跨页续表丢失表头或列宽错位** | 自动继承首页年份列映射与金额单位；续页合并单元格拆法变化或 4 列空白子列时自适应重对齐 |
| **左右分栏 T 字资产负债表 & 无框线表** | 表格层与文本/词坐标双轨解析，自动拆分左右并排的「资产 / 负债权益」半页，支持无框线坐标聚类 |
| **粘连行、颠倒排版 & 折行科目/负号** | 自动拆分粘连行、识别「数字在上一行、科目在下一行」、拼接跨行折断的科目名与孤立负号 |
| **PDF 字体映射损坏 & 繁简异体字** | 内置字形修复映射（如 `合幵→合并`、`股仹→股份`、`归属二母公司→归属于母公司`）、繁体转简体与括号负数 `(1,234)` 归一 |
| **金额单位遗漏、混用或每股指标误缩放** | 综合识别 `元 / 千元 / 万元 / 百万元 / 亿元`，并与前文「主要会计数据」交叉比对修正量纲；每股类科目强制豁免量纲缩放 |
| **银行 / 保险 / 证券 & 旧准则体系迥异** | 自动识别银行 / 保险 / 证券三类金融机构及 2001–2006 CAS 2001 旧准则，切换专属路径字典与对应恒等式校验 |
| **怎么确信抽出来的数字没串行？** | 内置**会计恒等式硬校验**（含按披露精度的舍入容差），差额超阈值立即标记 `FAIL`，拒绝静默产出错数 |

---

## 安装

```bash
git clone https://github.com/QwQStar-Fall/caiwu-parser.git
cd caiwu-parser
pip install .
```

或仅安装依赖直接运行源码：

```bash
pip install -r requirements.txt
```

---

## 快速上手

### 1. Python API（提取 + 校验 + 可选页码溯源）

```python
from caiwu_parser import parse_report, pivot_report

# 自动识别年报 / 季报（FY / Q1 / H1 / Q3）、一般工商业 / 金融企业、新旧准则（CAS2007 / CAS2001）
res = parse_report("同仁堂_2025年报.pdf", with_provenance=True)

print("报告信息:", res["company"], res["report_year"], res["period"], res["standard"])
print("校验是否全部通过:", res["is_valid"])
for rule, ok, diff in res["checks"]:
    print(f"  [{'PASS' if ok else 'FAIL'}] {rule} (差额: {diff:.2f} 元)")

# 转为「标准项目 × 年度」透视表（单位缩放为亿元，保留 2 位小数）
df_yi = pivot_report(res, unit=1e8, decimals=2)
print(df_yi)
```

### 2. 命令行一键查看或导出 CSV

```bash
# 终端打印核心科目透视表（默认单位：亿元）与恒等式校验结果
python -m caiwu_parser 同仁堂_2025年报.pdf

# 以万元为单位查看，并将标准长表（含页码/原科目/原值溯源）导出为 CSV
python -m caiwu_parser 同仁堂_2025年报.pdf --unit wan --provenance --csv tongrentang.csv

# 解析季报或 2001–2006 旧准则年报（均支持自动识别，也可用 --standard cas2001 强制指定）
python -m caiwu_parser 某某公司_2024三季报.pdf
```

终端输出示例：

```text
=== 同仁堂 (一般工商业 | 2025 年报 | CAS2007) ===
  · 资产负债表: 定位 2 页, 提取 114 条
  · 利润表: 定位 2 页, 提取 74 条
  · 现金流量表: 定位 2 页, 提取 68 条

--- 核心报表科目（单位：亿元）---
年度            2024    2025
标准项目
总资产         311.98  306.21
流动资产        236.96  234.03
货币资金        107.56  108.78
...
营业收入        185.97  172.56
净利润          22.80   16.33
归母净利润        15.26   11.89
经营现金流净额       7.61   26.93

--- 会计恒等式校验 ---
  [PASS] 2024 资产 = 负债 + 权益  (差额: 0.00 元)
  [PASS] 2024 净利润 = 利润总额 - 所得税  (差额: 0.00 元)
  [PASS] 2024 利润总额 = 营业利润 + 营业外收支净额  (差额: 0.00 元)
  [PASS] 2025 资产 = 负债 + 权益  (差额: -0.00 元)
  [PASS] 2025 净利润 = 利润总额 - 所得税  (差额: 0.00 元)
  [PASS] 2025 利润总额 = 营业利润 + 营业外收支净额  (差额: -0.00 元)

整体校验结果: 通过 (VALID)
```

---

## 返回数据结构说明

`parse_report(file_path, company=None, is_fin=None, fin_kind=None, standard=None, with_provenance=False)` 返回字典：

| 字段 | 类型 | 说明 |
| :--- | :--- | :--- |
| `company` | `str` | 公司名称（未指定时自动从文件名提取） |
| `is_financial` | `bool` | 是否识别为金融企业（银行 / 保险 / 证券） |
| `fin_kind` | `str \| None` | 金融子类：`bank` / `insurance` / `securities` / `None` |
| `period` | `str` | 报告期间：`FY`（年报）/ `Q1`（一季报）/ `H1`（半年报）/ `Q3`（三季报） |
| `report_year` | `int \| None` | 识别到的报告年度 |
| `standard` | `str` | 会计准则：`CAS2007`（2007+ 新准则）或 `CAS2001`（2001–2006 旧准则） |
| `data` | `pandas.DataFrame` | 标准长表，默认四列 `["公司", "年度", "标准项目", "金额"]`（单位统一为**人民币元**）；`with_provenance=True` 时附加 `["页码", "原表", "原名", "原值", "行框"]` |
| `checks` | `list[tuple]` | 会计恒等式校验明细：`[(规则说明, bool是否通过, float差额元), ...]` |
| `is_valid` | `bool` | 所有会计恒等式是否全部通过（建议下游入库前先检查 `res["is_valid"]`） |
| `logs` | `list[str]` | 各报表定位页数、提取条数、文本兜底及单位校正日志 |

### 内置会计恒等式校验规则

1. **资产负债表配平**：`总资产 = 总负债 + 所有者权益`（CAS 2001 兼容独立列示的少数股东权益）
2. **利润表底线勾稽**：`净利润 = 利润总额 - 所得税费用`（CAS 2001 兼容少数股东损益与未确认投资损失）
3. **营业利润桥接**：`利润总额 = 营业利润 + 营业外收入 - 营业外支出`（CAS 2001 兼容投资收益、补贴收入等）
4. **金融企业附加校验**（银行 / 证券）：`营业收入 ≈ 各项净收入构成之和`

---

## 开源范围与在线完整版（Open Core）

本仓库采用 **MIT 开源协议**，专注于把「**单份原生财报 → 干净可信、可溯源的标准三表 DataFrame**」这一件基础工作做到轻量、零外部服务依赖。

如果您在投研或学习中需要全市场直查与深度分析能力，欢迎免费体验在线完整版 **[财报实验室（Financial Report Lab）](https://qwq-starfall.cn/lab/)**（工作台直达：[lab.qwq-starfall.cn](https://lab.qwq-starfall.cn)）：

| 功能模块 | `caiwu-parser`（本开源库） | [财报实验室（在线完整版）](https://lab.qwq-starfall.cn) |
| :--- | :---: | :---: |
| 原生 PDF / Excel / Word 三大报表提取（年报 + 季报） | ✅ | ✅ |
| 银行 / 证券 / 保险专属解析 + CAS 2001 旧准则支持 | ✅ | ✅ |
| 层级路径科目消歧 + 会计恒等式校验 + 页码原值溯源 | ✅ | ✅ |
| **全库 PDF 原页红框可视化溯源（主表 / 附注深挖 / 明细桶 / 业务分部全打通）** | — | ✅ |
| **纯图片扫描件 PDF 本地 GPU 开源 OCR 识别（过三大恒等式校验）** | — | ✅ |
| **申万 2021 全行业分类（31 一级 / 131 二级）+ 主营业务分部拆解** | — | ✅ |
| **5,900+ 全 A 股直查库（2000–2026 年报 + 2016–2026 季报/单季拆分 + 25 年附注深挖）** | — | ✅ |
| **84 字段多因子选股器 + 实时行情估值 + 杜邦拆解 / 财务评分与排雷** | — | ✅ |

---

## 版本更新日志（Changelog）

- **v0.2.0**：同步财报实验室新一代模块化解析内核；新增一季报 / 半年报 / 三季报（`Q1` / `H1` / `Q3`）自动识别、2001–2006 旧会计准则（`CAS 2001`）独立解析器、外置层级路径字典（`config/*.json`）、页码与原值溯源（`with_provenance` / `--provenance`），以及全市场 25 年疑难版式修复。
- **v0.1.0**：首次开源，支持原生 PDF / Excel / Word 合并三大报表解析、银行 / 证券 / 保险专属映射与三大恒等式校验。

---

## 开发成员（Contributors）

本项目由人类开发者与多模型 AI 结对协作完成：

- **[Star-Fall (@QwQStar-Fall)](https://github.com/QwQStar-Fall)** — 项目发起、架构设计、样本回归与产品验证
- **Claude Opus 5.5** — 核心解析引擎、疑难版式兜底与架构演进协作
- **Gemini 4 Argon** — 数字体系演进、工程化拆包、独立回归与开源整理
- **DeepSeek V4.1 Flash 1017** — 财报语料验证与自动化处理协作

---

## 致谢与交流

- 项目主页与技术演进笔记：[https://qwq-starfall.cn/lab/](https://qwq-starfall.cn/lab/)
- 如果遇到特殊排版的 A 股年报或季报未能通过恒等式校验，欢迎提交 Issue 并附上股票代码、报告期与年度，帮助解析规则持续进化。

## License

[MIT License](./LICENSE) © 2026 Star-Fall & AI Contributors (Claude Opus 5.5, Gemini 4 Argon, DeepSeek V4.1 Flash 1017)
