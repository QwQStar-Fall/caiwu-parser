# -*- coding: utf-8 -*-
"""
caiwu-parser 快速上手示例（v0.2.0）

运行方式：
    python examples/quickstart.py path/to/公司年报_2025.pdf
    python examples/quickstart.py path/to/公司三季报_2024.pdf --provenance
"""
import sys
from caiwu_parser import parse_report, pivot_report


def main():
    args = [a for a in sys.argv[1:] if a != "--provenance"]
    with_prov = "--provenance" in sys.argv[1:]
    if not args:
        print("用法: python examples/quickstart.py <财报PDF/Excel/Word路径> [--provenance]")
        return

    file_path = args[0]
    res = parse_report(file_path, with_provenance=with_prov)

    print(f"公司名称: {res['company']}")
    print(f"报告期间: {res['report_year']} {res['period']} | 准则: {res['standard']}")
    print(f"金融企业: {'是 (' + str(res['fin_kind']) + ')' if res['is_financial'] else '否'}")
    print(f"校验通过: {res['is_valid']}")
    print("\n解析日志:")
    for log in res["logs"]:
        print("  -", log)

    print("\n会计恒等式校验:")
    for rule, ok, diff in res["checks"]:
        status = "PASS" if ok else "FAIL"
        print(f"  [{status}] {rule} (差额: {diff:,.2f} 元)")

    print("\n三大报表核心科目透视表（单位：亿元）:")
    table = pivot_report(res, unit=1e8, decimals=2)
    print(table.to_string())

    if with_prov and not res["data"].empty:
        print("\n页码与原值溯源示例（前 10 条）:")
        cols = [c for c in ("年度", "标准项目", "金额", "页码", "原表", "原名", "原值") if c in res["data"].columns]
        print(res["data"][cols].head(10).to_string(index=False))


if __name__ == "__main__":
    main()
