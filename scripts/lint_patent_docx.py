#!/usr/bin/env python3
"""
lint_patent_docx.py
零外部依赖的中国专利（发明 + 实用新型）17 项国知局（CNIPA）合规与外部证据链溯源质检 CLI 入口。
底层逻辑已按职责模块化拆分至同级目录 cnipa_lint/ 包下。
"""

import argparse
import os
import sys

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
if SCRIPT_DIR not in sys.path:
    sys.path.insert(0, SCRIPT_DIR)

from cnipa_lint import lint_docx


def main():
    parser = argparse.ArgumentParser(description="中国专利 .docx 17项国知局合规与外部证据链数据溯源质检工具")
    parser.add_argument("docx_path", help="待检查的 .docx 文件路径")
    parser.add_argument("--type", choices=["invention", "utility"], default="invention", help="专利类型: invention(发明) 或 utility(实用新型)")
    parser.add_argument("--spec", default=None, help="生成该文档对应的 draft.json 路径")
    parser.add_argument(
        "--evidence",
        nargs="+",
        default=None,
        help="发明人外部原始证据文件路径列表（原始交底书 .docx/.txt/.md 及各轮批注回复 .docx），用于原文核对 origin_quote 与 🔴 闭环",
    )
    parser.add_argument("--state", default=None, help="跨轮次阻塞批注状态锁 round_state.json 路径（默认自动检测同目录 round_state.json）")
    parser.add_argument("--strict", action="store_true", help="开启定稿严格模式（要求零批注残留、零修订痕迹、零占位符、100%%外部证据原文溯源通过）")
    parser.add_argument("--external-corpus-only", action="store_true", help="仅对外部第三方已公开专利执行五书语法/结构质检（跳过本工具专属的草稿溯源表核查）")
    args = parser.parse_args()

    errors, warnings = lint_docx(
        docx_path=args.docx_path,
        patent_type=args.type,
        strict=args.strict,
        spec_json_path=args.spec,
        evidence_paths=args.evidence,
        state_path=args.state,
        skip_provenance=args.external_corpus_only,
    )

    print(f"=== CNIPA 专利 17 项合规质检报告 ({args.type.upper()}{' | STRICT定稿模式' if args.strict else ''}) ===")
    print(f"目标文件: {os.path.abspath(args.docx_path)}")
    if args.spec:
        print(f"草稿配置: {os.path.abspath(args.spec)}")
    if args.evidence:
        print(f"外部证据: {', '.join(os.path.abspath(x) for x in args.evidence)}")
    print(f"阻塞错误 (ERROR): {len(errors)} 项 | 核查警告 (WARN): {len(warnings)} 项")

    if errors:
        print("\n[🔴 必须修复的错误 (ERRORS)]")
        for idx, e in enumerate(errors, 1):
            print(f"  {idx}. {e}")

    if warnings:
        print("\n[🟡 核查提示 (WARNINGS)]")
        for idx, w in enumerate(warnings, 1):
            print(f"  {idx}. {w}")

    if not errors and not warnings:
        print("\n[✅ PASS] 全部 17 项自动化合规检查均已通过！")

    if errors:
        raise SystemExit(1)


if __name__ == "__main__":
    main()
