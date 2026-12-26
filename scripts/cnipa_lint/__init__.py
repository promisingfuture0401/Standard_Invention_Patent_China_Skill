"""
cnipa_lint
模块化中国专利（发明 + 实用新型）17 项合规、硬件拓扑一致性与外部证据链核查引擎（v3.0）。
"""

import json
import os
import re
import xml.etree.ElementTree as ET
import zipfile

from .ooxml_utils import NS, extract_clean_paragraphs, partition_five_sections, check_layout_and_drawings
from .claims_rules import (
    group_claim_paragraphs,
    parse_claim_structure,
    check_acronyms_in_claims,
    check_claim_punctuation_and_vague_words,
    check_claims_tree_and_antecedents,
)
from .terminology_rules import (
    check_terminology_and_numerals,
    check_claim_features_in_embodiments,
    check_background_self_disclosure,
    check_tests_and_custom_symbols,
)
from .topology_rules import check_hardware_topology_consistency
from .object_and_unity import check_utility_model_redlines, check_unity_of_invention
from .numeric_and_provenance import check_ranges_and_embodiments, verify_provenance_and_state

PLACEHOLDER_RE = re.compile(
    r"【[^】]*(?:待补充|待确认|待发明人|待插入|此处放置|此处待|占位)[^】]*】|"
    r"\[[^\]]*(?:待补充|待确认|待插入|占位)[^\]]*\]"
)


def lint_docx(
    docx_path: str,
    patent_type: str = "invention",
    strict: bool = False,
    spec_json_path: str = None,
    evidence_paths: list = None,
    state_path: str = None,
    skip_provenance: bool = False,
):
    errors = []
    warnings = []

    with zipfile.ZipFile(docx_path, "r") as zf:
        names = zf.namelist()
        doc_root = ET.fromstring(zf.read("word/document.xml"))
        paras = extract_clean_paragraphs(doc_root)

        ins_cnt = len(doc_root.findall(".//w:ins", NS))
        del_cnt = len(doc_root.findall(".//w:del", NS))
        comment_cnt = 0
        active_comment_texts = []
        if "word/comments.xml" in names:
            c_root = ET.fromstring(zf.read("word/comments.xml"))
            c_nodes = c_root.findall(".//w:comment", NS)
            comment_cnt = len(c_nodes)
            for cn in c_nodes:
                ctxt = "".join(t.text for t in cn.findall(".//w:t", NS) if t.text).strip()
                if ctxt:
                    active_comment_texts.append(ctxt)

        if strict:
            if comment_cnt > 0:
                errors.append(f"[Strict-清洁稿红线] 文档仍残留 {comment_cnt} 条未清除的 Word 批注！")
            if ins_cnt > 0 or del_cnt > 0:
                errors.append(f"[Strict-清洁稿红线] 文档仍残留未接受的修订痕迹（ins={ins_cnt}, del={del_cnt}）！")

        sections, found_major_order, spec_subs, seen_sub_headings, spec_title = partition_five_sections(paras)

        # [QC-01] [QC-02] [QC-05] [QC-06] [QC-07]
        media_files, draw_figs = check_layout_and_drawings(
            zf, names, sections, found_major_order, spec_subs, seen_sub_headings, strict, errors, warnings
        )

        # 全覆盖占位符扫描（含生成器默认附图占位文字！）
        full_text = "\n".join(p["text"] for p in paras if p["text"])
        placeholders = PLACEHOLDER_RE.findall(full_text)
        if placeholders:
            msg = f"正文中存在 {len(placeholders)} 处未填补占位符（如 {placeholders[0]}）"
            if strict:
                errors.append(f"[Strict-清洁稿红线] {msg}")
            else:
                warnings.append(f"[待补充跟踪] {msg}")

        # [QC-03] [QC-04] [QC-08] [QC-09]
        claim_paras = [p["text"] for p in sections["claims"] if p["text"]]
        claims_grouped = group_claim_paragraphs(claim_paras)
        check_acronyms_in_claims(claims_grouped, errors, warnings)
        check_claim_punctuation_and_vague_words(claims_grouped, errors)

        parsed_claims, claim_order = parse_claim_structure(claims_grouped)
        check_claims_tree_and_antecedents(parsed_claims, claim_order, spec_title, errors, warnings)

        # [QC-10] [QC-11] [QC-12 + 硬件拓扑一致性] [QC-13] [QC-14]
        check_terminology_and_numerals(sections, spec_subs, claims_grouped, errors, warnings)
        check_ranges_and_embodiments(claims_grouped, spec_subs, patent_type, errors, warnings)
        check_claim_features_in_embodiments(parsed_claims, claim_order, spec_subs, errors)
        check_hardware_topology_consistency(claims_grouped, spec_subs, errors, warnings)
        check_background_self_disclosure(spec_subs, errors, warnings)
        check_tests_and_custom_symbols(claims_grouped, spec_subs, warnings)

        # [QC-15] [QC-16]
        check_utility_model_redlines(patent_type, full_text, claims_grouped, media_files, draw_figs, strict, errors, warnings)
        check_unity_of_invention(parsed_claims, claim_order, patent_type, errors, warnings)

        # [QC-17] 全文结构化定量数值、指标语义绑定与多状态批注账本核验
        if not skip_provenance:
            audit_sections_text = "\n".join(
                p["text"]
                for sec_key in ("abstract", "claims", "specification")
                for p in sections[sec_key]
                if p["text"]
            )
            spec_obj = None
            if spec_json_path:
                if not os.path.isfile(spec_json_path):
                    errors.append(f"[QC-17] 指定的 --spec 文件不存在: {spec_json_path}")
                else:
                    with open(spec_json_path, "r", encoding="utf-8") as f:
                        spec_obj = json.load(f)

            doc_dir = os.path.dirname(os.path.abspath(docx_path))
            auto_st = os.path.join(doc_dir, "round_state.json")
            state_explicit = False
            effective_state = state_path
            if state_path:
                # 若调用方显式指定了一个不存在的非默认状态文件，或同目录已存在活跃 round_state.json 却企图换路径绕过 -> 标记显式缺失！
                if not os.path.isfile(state_path) and (
                    os.path.basename(state_path) != "round_state.json" or os.path.isfile(auto_st)
                ):
                    state_explicit = True
            elif os.path.isfile(auto_st):
                effective_state = auto_st

            p_errs, p_warns = verify_provenance_and_state(
                spec=spec_obj,
                full_doc_text=audit_sections_text,
                evidence_paths=evidence_paths,
                state_path=effective_state,
                state_explicit=state_explicit,
                strict=strict,
                active_doc_comment_texts=active_comment_texts,
            )
            errors.extend(p_errs)
            warnings.extend(p_warns)

            # 若同目录已有活跃 round_state.json，而调用方传入了另一个不存在的 state_path 企图绕过，同时加载 auto_st 审计！
            if state_explicit and os.path.isfile(auto_st) and os.path.abspath(state_path) != os.path.abspath(auto_st):
                ev_errs, _ = verify_provenance_and_state(
                    spec=spec_obj,
                    full_doc_text=audit_sections_text,
                    evidence_paths=evidence_paths,
                    state_path=auto_st,
                    state_explicit=True,
                    strict=strict,
                    active_doc_comment_texts=active_comment_texts,
                )
                for ee in ev_errs:
                    if ee not in errors:
                        errors.append(ee)

    return errors, warnings
