#!/usr/bin/env python3
"""
build_patent_docx.py
零外部依赖的中国专利（国知局 CNIPA 标准五书分节格式 + 原生 Word 批注气泡 + 外部证据链定稿安全门禁）生成器。

安全门禁设计（彻底杜绝“AI 自出题、自判卷”）：
1. review 模式（审校稿）：
   - 生成带原生 Word 批注气泡的审校版 .docx；
   - 自动将本轮发出的全部 🔴 法定缺陷批注及 AI 生成段落哈希落盘写入 round_state.json（--state 指定或默认同目录 round_state.json），形成 AI 无法通过改 draft.json 绕过的外部状态锁。
2. clean 模式（国知局清洁定稿，或当 comments 为空时的默认模式）：
   - 强制要求 JSON 必须包含 data_provenance 字段（缺省即阻断，Exit Code 2）；
   - 当全文任何章节（含摘要、发明内容/有益效果、权利要求、实施方式）存在定量数值/百分比/比值时，必须通过 --evidence 传入发明人原始交底书或批注回复文件，逐条核对 origin_quote 原文存在性及结构化数值覆盖（拒绝 1000kHz 子串覆盖 100kHz、拒绝伪造“发明人说的”）；
   - 若同目录或 --state 存在 round_state.json，强制核查上一轮每一条 🔴 阻塞批注在 --evidence 发明人反馈中均有真实回复或正文中对应锚点段落已被发明人实质修改，严禁 AI 单方面删批注或自标 resolved:true 放行！
3. risk_hold 模式（达第 3 轮上限或用户强制叫停、但 🔴 未清零时的带风险交付稿）：
   - 强制保留未决 🔴 风险批注气泡，严禁输出零批注伪清洁稿。
"""

import argparse
import datetime
import difflib
import json
import os
import re
import struct
import sys
import uuid
import zipfile
from xml.sax.saxutils import escape

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
if SCRIPT_DIR not in sys.path:
    sys.path.insert(0, SCRIPT_DIR)

from cnipa_lint.numeric_and_provenance import normalize_for_quote_match, para_sha256, verify_provenance_and_state
from cnipa_lint.topology_rules import check_hardware_topology_consistency
from cnipa_lint import PLACEHOLDER_RE

EMU_PER_CM = 360000
MAX_IMG_WIDTH_CM = 14.2
MAX_IMG_HEIGHT_CM = 18.5

SPEC_SUBSECTIONS = [
    ("technical_field", "技术领域"),
    ("background_art", "背景技术"),
    ("summary_of_invention", "发明内容"),
    ("brief_description_of_drawings", "附图说明"),
    ("detailed_description", "具体实施方式"),
]


def new_para_id() -> str:
    return uuid.uuid4().hex[:8].upper()


def xml_text(text: str) -> str:
    if not text:
        return ""
    escaped = escape(text)
    if text[0].isspace() or text[-1].isspace() or "  " in text:
        return f'<w:t xml:space="preserve">{escaped}</w:t>'
    return f"<w:t>{escaped}</w:t>"


def get_image_dimensions(path: str):
    """纯标准库读取 PNG / JPEG / GIF / BMP 像素尺寸 (width, height)"""
    with open(path, "rb") as f:
        header = f.read(32)
        if len(header) < 10:
            return (800, 600)
        if header.startswith(b"\x89PNG\r\n\x1a\n") and header[12:16] == b"IHDR":
            w, h = struct.unpack(">II", header[16:24])
            return (max(1, w), max(1, h))
        if header[:6] in (b"GIF87a", b"GIF89a"):
            w, h = struct.unpack("<HH", header[6:10])
            return (max(1, w), max(1, h))
        if header[:2] == b"BM" and len(header) >= 26:
            w, h = struct.unpack("<ii", header[18:26])
            return (max(1, abs(w)), max(1, abs(h)))
        if header[:2] == b"\xff\xd8":
            f.seek(2)
            while True:
                b = f.read(1)
                if not b:
                    break
                if b != b"\xff":
                    continue
                while b == b"\xff":
                    b = f.read(1)
                if not b:
                    break
                marker = b[0]
                if marker in (0xD8, 0xD9) or (0xD0 <= marker <= 0xD7):
                    continue
                len_bytes = f.read(2)
                if len(len_bytes) < 2:
                    break
                seg_len = struct.unpack(">H", len_bytes)[0]
                if marker in (0xC0, 0xC1, 0xC2, 0xC3, 0xC5, 0xC6, 0xC7, 0xC9, 0xCA, 0xCB, 0xCD, 0xCE, 0xCF):
                    sof = f.read(5)
                    if len(sof) == 5:
                        _, h, w = struct.unpack(">BHH", sof)
                        return (max(1, w), max(1, h))
                    break
                f.seek(seg_len - 2, 1)
    return (800, 600)


def run_rpr(east_asia="宋体", ascii_font="Times New Roman", sz=28, bold=False, color="000000", dashed_box=False) -> str:
    b_xml = "<w:b/><w:bCs/>" if bold else ""
    bdr_xml = '<w:bdr w:val="dashed" w:sz="6" w:space="4" w:color="666666"/>' if dashed_box else ""
    return (
        f"<w:rPr>"
        f'<w:rFonts w:ascii="{ascii_font}" w:hAnsi="{ascii_font}" w:eastAsia="{east_asia}" w:cs="{ascii_font}"/>'
        f"{b_xml}{bdr_xml}"
        f'<w:color w:val="{color}"/>'
        f'<w:sz w:val="{sz}"/><w:szCs w:val="{sz}"/>'
        f"</w:rPr>"
    )


def build_paragraph_xml(
    text: str,
    comment_spans: list = None,
    align: str = "both",
    first_line_indent: int = 560,
    before: int = 120,
    after: int = 0,
    line: int = 360,
    east_asia: str = "宋体",
    sz: int = 28,
    bold: bool = False,
    bottom_border: bool = False,
    keep_next: bool = False,
    sect_pr_xml: str = "",
) -> str:
    pid = new_para_id()
    p_bdr = (
        '<w:pBdr><w:bottom w:val="single" w:sz="12" w:space="4" w:color="000000"/></w:pBdr>'
        if bottom_border
        else ""
    )
    ind_xml = f'<w:ind w:firstLine="{first_line_indent}"/>' if first_line_indent > 0 else ""
    kn_xml = "<w:keepNext/>" if keep_next else ""
    ppr = (
        f"<w:pPr>"
        f"<w:widowControl/>{kn_xml}{p_bdr}"
        f'<w:spacing w:before="{before}" w:after="{after}" w:line="{line}" w:lineRule="auto"/>'
        f"{ind_xml}"
        f'<w:jc w:val="{align}"/>'
        f"{run_rpr(east_asia=east_asia, sz=sz, bold=bold)}"
        f"{sect_pr_xml}"
        f"</w:pPr>"
    )

    if not text and not comment_spans:
        return f'<w:p w14:paraId="{pid}" w14:textId="77777777">{ppr}</w:p>'

    rpr = run_rpr(east_asia=east_asia, sz=sz, bold=bold)
    if not comment_spans:
        return f'<w:p w14:paraId="{pid}" w14:textId="77777777">{ppr}<w:r>{rpr}{xml_text(text)}</w:r></w:p>'

    boundaries = {0, len(text)}
    starts_at = {}
    ends_at = {}
    for s_idx, e_idx, cid in comment_spans:
        s_clamped = max(0, min(len(text), s_idx))
        e_clamped = max(s_clamped, min(len(text), e_idx))
        boundaries.add(s_clamped)
        boundaries.add(e_clamped)
        starts_at.setdefault(s_clamped, []).append(cid)
        ends_at.setdefault(e_clamped, []).append(cid)

    pts = sorted(boundaries)
    inner_parts = []
    for i, pt in enumerate(pts):
        if pt in ends_at:
            for cid in ends_at[pt]:
                inner_parts.append(f'<w:commentRangeEnd w:id="{cid}"/>')
                inner_parts.append(
                    f'<w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="{cid}"/></w:r>'
                )
        if pt in starts_at:
            for cid in starts_at[pt]:
                inner_parts.append(f'<w:commentRangeStart w:id="{cid}"/>')
        if i + 1 < len(pts):
            seg = text[pt : pts[i + 1]]
            if seg:
                inner_parts.append(f"<w:r>{rpr}{xml_text(seg)}</w:r>")

    return f'<w:p w14:paraId="{pid}" w14:textId="77777777">{ppr}{"".join(inner_parts)}</w:p>'


def build_image_paragraph_xml(rid: str, doc_pr_id: int, cx: int, cy: int, name: str, comment_ids: list = None, keep_next: bool = True) -> str:
    pid = new_para_id()
    kn_xml = "<w:keepNext/>" if keep_next else ""
    ppr = f'<w:pPr><w:widowControl/>{kn_xml}<w:spacing w:before="180" w:after="60" w:line="240" w:lineRule="auto"/><w:jc w:val="center"/></w:pPr>'
    c_start = "".join(f'<w:commentRangeStart w:id="{cid}"/>' for cid in (comment_ids or []))
    c_end = "".join(
        f'<w:commentRangeEnd w:id="{cid}"/><w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="{cid}"/></w:r>'
        for cid in (comment_ids or [])
    )
    drawing = (
        f"<w:r><w:drawing>"
        f'<wp:inline distT="0" distB="0" distL="0" distR="0">'
        f'<wp:extent cx="{cx}" cy="{cy}"/>'
        f'<wp:effectExtent l="0" t="0" r="0" b="0"/>'
        f'<wp:docPr id="{doc_pr_id}" name="{escape(name)}"/>'
        f"<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect=\"1\"/></wp:cNvGraphicFramePr>"
        f'<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
        f"<pic:pic>"
        f'<pic:nvPicPr><pic:cNvPr id="{doc_pr_id}" name="{escape(name)}"/><pic:cNvPicPr/></pic:nvPicPr>'
        f'<pic:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
        f'<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>'
        f"</pic:pic></a:graphicData></a:graphic>"
        f"</wp:inline></w:drawing></w:r>"
    )
    return f'<w:p w14:paraId="{pid}" w14:textId="77777777">{ppr}{c_start}{drawing}{c_end}</w:p>'


def build_sect_pr(footer_rid: str) -> str:
    return (
        f"<w:sectPr>"
        f'<w:footerReference w:type="default" r:id="{footer_rid}"/>'
        f'<w:pgSz w:w="11907" w:h="16840"/>'
        f'<w:pgMar w:top="1321" w:right="947" w:bottom="851" w:left="1412" w:header="567" w:footer="737" w:gutter="0"/>'
        f'<w:pgNumType w:start="1"/>'
        f'<w:cols w:space="425"/>'
        f'<w:docGrid w:type="lines" w:linePitch="312"/>'
        f"</w:sectPr>"
    )


def find_best_similar_block_and_span(candidates: list, anchor: str):
    content_blocks = [
        b for b in candidates
        if b["kind"] in ("text", "image") and not b.get("is_heading", False)
    ]
    if not content_blocks:
        content_blocks = [b for b in candidates if b["kind"] in ("text", "image")]
    if not content_blocks:
        return None, (0, 0)

    if not anchor:
        tb = content_blocks[0]
        return tb, (0, len(tb.get("text", "")))

    best_b = content_blocks[0]
    best_score = -1.0
    best_span = (0, len(best_b.get("text", "")))

    for b in content_blocks:
        if b["kind"] == "image":
            score = difflib.SequenceMatcher(None, anchor, b.get("text", "")).ratio() * 0.5
            if score > best_score:
                best_score = score
                best_b = b
                best_span = (0, 0)
            continue

        txt = b.get("text", "")
        if not txt:
            continue
        win_len = min(len(txt), max(len(anchor), 8))
        if len(txt) <= win_len + 4:
            score = difflib.SequenceMatcher(None, anchor, txt).ratio()
            if score > best_score:
                best_score = score
                best_b = b
                best_span = (0, len(txt))
        else:
            step = max(1, win_len // 3)
            for s in range(0, len(txt) - win_len + 1, step):
                sub = txt[s : s + win_len]
                score = difflib.SequenceMatcher(None, anchor, sub).ratio()
                if score > best_score:
                    best_score = score
                    best_b = b
                    best_span = (s, s + win_len)
            tail_sub = txt[-win_len:]
            tail_score = difflib.SequenceMatcher(None, anchor, tail_sub).ratio()
            if tail_score > best_score:
                best_score = tail_score
                best_b = b
                best_span = (len(txt) - win_len, len(txt))

    return best_b, best_span


def match_comments_to_blocks(blocks: list, comments: list):
    warnings = []
    resolved_comments = []

    content_blocks_all = [
        b for b in blocks
        if b["kind"] in ("text", "image") and not b.get("is_heading", False)
    ]

    for idx, c in enumerate(comments):
        cid = idx
        sec = (c.get("section") or "").strip()
        anchor = (c.get("anchor_text") or "").strip()
        c_text = (c.get("text") or "").strip()
        sev = (c.get("severity") or "").strip().lower()
        if not c_text:
            continue

        sec_candidates = [b for b in content_blocks_all if b["section"] == sec] if sec else content_blocks_all
        if not sec_candidates:
            sec_candidates = content_blocks_all

        matched = False
        matched_block_text = ""
        if anchor:
            for b in sec_candidates:
                if b["kind"] == "text" and anchor in b["text"]:
                    pos = b["text"].index(anchor)
                    b["comment_spans"].append((pos, pos + len(anchor), cid))
                    matched_block_text = b["text"]
                    matched = True
                    break
            if not matched:
                for b in content_blocks_all:
                    if b["kind"] == "text" and anchor in b["text"]:
                        pos = b["text"].index(anchor)
                        b["comment_spans"].append((pos, pos + len(anchor), cid))
                        matched_block_text = b["text"]
                        warnings.append(
                            f"批注 #{cid} 在指定章节 '{sec}' 未找到锚点 «{anchor}»，已自动跨章节精准匹配至 '{b['section']}' 正文段落。"
                        )
                        matched = True
                        break

        if not matched:
            target_b, span = find_best_similar_block_and_span(sec_candidates, anchor)
            if target_b is not None:
                if target_b["kind"] == "image":
                    target_b["image_cids"].append(cid)
                else:
                    target_b["comment_spans"].append((span[0], span[1], cid))
                    matched_block_text = target_b.get("text", "")
                if anchor:
                    preview = target_b.get("text", "")[:40]
                    warnings.append(
                        f"批注 #{cid} 未精确匹配到子串 «{anchor}»，已按文本相似度降级挂载至章节 '{target_b['section']}' 最相似正文段落 «{preview}...»。"
                    )

        resolved_comments.append({
            "id": cid,
            "section": sec,
            "anchor_text": anchor,
            "severity": sev,
            "text": c_text,
            "para_id": new_para_id(),
            "context_para_hash": para_sha256(matched_block_text) if matched_block_text else "",
        })

    return resolved_comments, warnings


def collect_all_audit_text_from_spec(spec: dict) -> str:
    """收集摘要、权利要求及说明书全部五子节文本，用于全文结构化数值与占位符审计"""
    chunks = [spec.get("title") or "", spec.get("abstract") or ""]
    chunks.extend(str(x) for x in (spec.get("claims") or []))
    spec_sec = spec.get("specification") or {}
    for _, v in spec_sec.items():
        if isinstance(v, list):
            chunks.extend(str(x) for x in v)
        elif isinstance(v, str):
            chunks.append(v)
    return "\n".join(chunks)


def validate_clean_delivery_gate(
    spec: dict,
    output_dir: str,
    evidence_paths: list = None,
    state_path: str = None,
) -> list:
    """
    在 --mode clean（待人工终审清洁稿）下执行完整性、真实附图、硬件拓扑及外部证据链阻断校验。
    """
    blockers = []

    # 1. 批注清零检查
    for idx, c in enumerate(spec.get("comments") or []):
        sev = (c.get("severity") or "").strip().lower()
        txt = (c.get("text") or "").strip()
        resolved = bool(c.get("resolved", False))
        if not resolved and (sev == "blocker" or "🔴" in txt or "法定缺陷" in txt):
            blockers.append(
                f"存在未解决的 🔴 法定缺陷批注 #{idx}: {txt[:90]}（严禁在 🔴 未清零时输出清洁稿，请改用 --mode risk_hold）"
            )
        elif txt:
            blockers.append(f"clean 模式下 comments 数组必须清空（当前残留批注 #{idx}: {txt[:60]}）。")

    # 2. 五书章节与说明书五子节非空完整性检查
    claims_list = [str(x).strip() for x in (spec.get("claims") or []) if str(x).strip()]
    if not claims_list:
        blockers.append("[QC-04] 《权利要求书》为空，禁止生成清洁稿！")

    spec_sec = spec.get("specification") or {}
    empty_subs = []
    for sub_key, sub_cn in SPEC_SUBSECTIONS:
        val = spec_sec.get(sub_key)
        if isinstance(val, list):
            has_txt = any(str(x).strip() for x in val)
        elif isinstance(val, str):
            has_txt = bool(val.strip())
        else:
            has_txt = False
        if not has_txt:
            empty_subs.append(sub_cn)
    if empty_subs:
        blockers.append(f"[QC-01] 《说明书》必需子章节正文为空: {', '.join(empty_subs)}，禁止生成清洁稿！")

    # 3. 附图真实文件存在性检查（严禁在 clean 模式下把不存在的图片路径静默降级为占位文字！）
    abs_fig = spec.get("abstract_figure") or {}
    abs_img_p = (abs_fig.get("image_path") or "").strip()
    drawings_list = spec.get("drawings") or []
    if abs_img_p and not os.path.isfile(abs_img_p):
        blockers.append(f"[QC-07] 《摘要附图》指定的文件不存在: {abs_img_p}")
    for d_idx, d_item in enumerate(drawings_list, 1):
        lbl = (d_item.get("label") or f"图 {d_idx}").strip()
        dp = (d_item.get("image_path") or "").strip()
        if not dp or not os.path.isfile(dp):
            blockers.append(f"[QC-07] 《说明书附图》{lbl} 缺少真实有效的图片文件（路径='{dp or '空'}'），clean 模式禁止输出默认占位文字！")
    if drawings_list and not abs_img_p:
        blockers.append("[QC-07] 已声明《说明书附图》，但《摘要附图》未指定有效图片文件！")

    # 4. 占位符残留检查
    full_audit_txt = collect_all_audit_text_from_spec(spec)
    phs = PLACEHOLDER_RE.findall(full_audit_txt)
    if phs:
        blockers.append(f"正文中仍残留 {len(phs)} 处未决占位符（如 {phs[0]}），禁止输出清洁稿。")

    # 5. 硬件连接极性与串并联拓扑前后矛盾检查
    detail_raw = spec_sec.get("detailed_description") or []
    detail_paras = [{"text": str(x)} for x in (detail_raw if isinstance(detail_raw, list) else [detail_raw])]
    check_hardware_topology_consistency(claims_list, {"具体实施方式": detail_paras}, blockers, [])

    # 6. 状态锁文件防逃逸检查 + 外部证据双跳核验
    auto_st = os.path.join(output_dir, "round_state.json")
    state_explicit_missing = False
    effective_state = state_path
    if state_path:
        if not os.path.isfile(state_path) and (
            os.path.basename(state_path) != "round_state.json" or os.path.isfile(auto_st)
        ):
            state_explicit_missing = True
    elif os.path.isfile(auto_st):
        effective_state = auto_st

    prov_errs, _ = verify_provenance_and_state(
        spec=spec,
        full_doc_text=full_audit_txt,
        evidence_paths=evidence_paths,
        state_path=effective_state,
        state_explicit=state_explicit_missing,
        strict=True,
    )
    blockers.extend(prov_errs)

    if state_explicit_missing and os.path.isfile(auto_st) and os.path.abspath(state_path) != os.path.abspath(auto_st):
        ev_errs, _ = verify_provenance_and_state(
            spec=spec,
            full_doc_text=full_audit_txt,
            evidence_paths=evidence_paths,
            state_path=auto_st,
            state_explicit=True,
            strict=True,
        )
        for ee in ev_errs:
            if ee not in blockers:
                blockers.append(ee)

    return blockers


def save_round_state(state_path: str, title: str, comment_author: str, blocks: list, resolved_comments: list):
    """
    只追加继承（Append-Only Inheritance）状态账本：
    旧轮次未进入 VERIFIED 状态的 🔴 阻塞问题强制持续继承，绝不因新一轮重发无批注审校稿而消失！
    """
    prev_round = 0
    inherited_blockers = []
    inherited_hashes = set()
    if os.path.isfile(state_path):
        try:
            with open(state_path, "r", encoding="utf-8") as f:
                old = json.load(f)
                prev_round = int(old.get("round", 0))
                inherited_hashes.update(old.get("ai_paragraph_hashes") or [])
                for ob in old.get("unresolved_blockers") or []:
                    if ob.get("status") != "VERIFIED":
                        inherited_blockers.append(ob)
        except Exception:
            pass

    new_round = prev_round + 1
    cur_hashes = {
        para_sha256(b["text"])
        for b in blocks
        if b["kind"] == "text" and b.get("text")
    }
    all_ai_hashes = sorted(inherited_hashes | cur_hashes)

    seen_keys = {normalize_for_quote_match(b.get("text", "")[:36]) for b in inherited_blockers}
    merged_blockers = list(inherited_blockers)

    for rc in resolved_comments:
        txt = rc["text"]
        sev = rc["severity"]
        if sev == "blocker" or "🔴" in txt or "法定缺陷" in txt:
            k = normalize_for_quote_match(txt[:36])
            if k not in seen_keys:
                seen_keys.add(k)
                merged_blockers.append({
                    "issue_id": f"R{new_round}-B{rc['id']}",
                    "created_round": new_round,
                    "status": "OPEN",
                    "id": rc["id"],
                    "section": rc["section"],
                    "anchor_text": rc["anchor_text"],
                    "text": txt,
                    "context_para_hash": rc["context_para_hash"],
                })

    state_payload = {
        "round": new_round,
        "updated_at": datetime.datetime.now(datetime.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
        "patent_title": title,
        "comment_author": comment_author,
        "unresolved_blockers": merged_blockers,
        "ai_paragraph_hashes": all_ai_hashes,
    }
    os.makedirs(os.path.dirname(os.path.abspath(state_path)), exist_ok=True)
    with open(state_path, "w", encoding="utf-8") as f:
        json.dump(state_payload, f, ensure_ascii=False, indent=2)


def generate_patent_docx(
    spec: dict,
    output_path: str,
    mode: str = None,
    evidence_paths: list = None,
    state_path: str = None,
    unverified_render: bool = False,
):
    effective_mode = (mode or spec.get("delivery_mode") or "").strip().lower()
    if not effective_mode:
        effective_mode = "clean" if not (spec.get("comments") or []) else "review"

    out_dir = os.path.dirname(os.path.abspath(output_path))
    effective_state = state_path or os.path.join(out_dir, "round_state.json")

    if effective_mode == "clean" and not unverified_render:
        gate_errors = validate_clean_delivery_gate(
            spec,
            output_dir=out_dir,
            evidence_paths=evidence_paths,
            state_path=state_path,
        )
        if gate_errors:
            raise ValueError(
                "【待人工终审清洁稿门禁阻断 (Clean Gate Blocked)】\n"
                + "\n".join(f"  - {e}" for e in gate_errors)
            )

    title = (spec.get("title") or "一种电子硬件装置").strip()
    comment_author = (spec.get("comment_author") or "专利代理评审AI").strip()
    now_iso = datetime.datetime.now(datetime.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")

    blocks = []
    media_entries = []
    next_rid_num = 10
    next_img_idx = 1

    def register_image(img_path: str, width_cm: float) -> dict:
        nonlocal next_rid_num, next_img_idx
        ext = os.path.splitext(img_path)[1].lower()
        if ext == ".jpg":
            ext = ".jpeg"
        ctype_map = {
            ".png": "image/png",
            ".jpeg": "image/jpeg",
            ".gif": "image/gif",
            ".bmp": "image/bmp",
        }
        ctype = ctype_map.get(ext, "image/png")
        px_w, px_h = get_image_dimensions(img_path)
        w_cm = min(MAX_IMG_WIDTH_CM, max(3.0, float(width_cm or 13.5)))
        h_cm = w_cm * (px_h / float(px_w))
        if h_cm > MAX_IMG_HEIGHT_CM:
            scale = MAX_IMG_HEIGHT_CM / h_cm
            h_cm = MAX_IMG_HEIGHT_CM
            w_cm = w_cm * scale
        cx = int(w_cm * EMU_PER_CM)
        cy = int(h_cm * EMU_PER_CM)
        rid = f"rId{next_rid_num}"
        next_rid_num += 1
        zname = f"media/image{next_img_idx}{ext}"
        next_img_idx += 1
        entry = {
            "rid": rid,
            "zip_name": zname,
            "src_path": img_path,
            "content_type": ctype,
            "ext": ext.lstrip("."),
            "cx": cx,
            "cy": cy,
            "doc_pr_id": next_img_idx + 100,
        }
        media_entries.append(entry)
        return entry

    def add_heading_bar(sec_key: str, bar_title: str):
        spaced = "  ".join(list(bar_title.replace(" ", "")))
        blocks.append({
            "section": sec_key,
            "kind": "text",
            "is_heading": True,
            "text": spaced,
            "align": "center",
            "first_line_indent": 0,
            "before": 60,
            "after": 240,
            "east_asia": "黑体",
            "sz": 32,
            "bold": True,
            "bottom_border": True,
            "keep_next": True,
            "comment_spans": [],
        })

    def add_section_break(sec_key: str):
        blocks.append({"section": sec_key, "kind": "sect_break", "is_heading": True})

    # 1. 说明书摘要
    add_heading_bar("abstract", "说明书摘要")
    abs_text = (spec.get("abstract") or "").strip()
    blocks.append({
        "section": "abstract",
        "kind": "text",
        "is_heading": False,
        "text": abs_text,
        "align": "both",
        "first_line_indent": 560,
        "before": 180,
        "after": 0,
        "east_asia": "宋体",
        "sz": 28,
        "bold": False,
        "bottom_border": False,
        "keep_next": False,
        "comment_spans": [],
    })
    add_section_break("abstract")

    # 2. 摘要附图
    add_heading_bar("abstract_figure", "摘要附图")
    abs_fig = spec.get("abstract_figure") or {}
    abs_img_path = (abs_fig.get("image_path") or "").strip()
    if abs_img_path and os.path.isfile(abs_img_path):
        img_meta = register_image(abs_img_path, abs_fig.get("width_cm", 13.0))
        blocks.append({
            "section": "abstract_figure",
            "kind": "image",
            "is_heading": False,
            "text": "",
            "img_meta": img_meta,
            "keep_next": False,
            "image_cids": [],
        })
    else:
        ph = (abs_fig.get("placeholder_text") or "【此处放置摘要附图：请选用最能反映核心结构的一幅说明书附图（纯白底、纯数字标号）】").strip()
        blocks.append({
            "section": "abstract_figure",
            "kind": "text",
            "is_heading": False,
            "text": ph,
            "align": "center",
            "first_line_indent": 0,
            "before": 360,
            "after": 360,
            "east_asia": "楷体",
            "sz": 26,
            "bold": False,
            "bottom_border": False,
            "keep_next": False,
            "comment_spans": [],
        })
    add_section_break("abstract_figure")

    # 3. 权利要求书
    add_heading_bar("claims", "权利要求书")
    for claim in spec.get("claims") or []:
        lines = [ln.strip() for ln in str(claim).split("\n") if ln.strip()]
        for ln in lines:
            blocks.append({
                "section": "claims",
                "kind": "text",
                "is_heading": False,
                "text": ln,
                "align": "both",
                "first_line_indent": 560,
                "before": 140,
                "after": 0,
                "east_asia": "宋体",
                "sz": 28,
                "bold": False,
                "bottom_border": False,
                "keep_next": False,
                "comment_spans": [],
            })
    add_section_break("claims")

    # 4. 说明书
    add_heading_bar("specification_header", "说明书")
    blocks.append({
        "section": "specification_title",
        "kind": "text",
        "is_heading": True,
        "text": title,
        "align": "center",
        "first_line_indent": 0,
        "before": 180,
        "after": 240,
        "east_asia": "黑体",
        "sz": 30,
        "bold": True,
        "bottom_border": False,
        "keep_next": True,
        "comment_spans": [],
    })

    spec_body = spec.get("specification") or {}
    is_utility = (spec.get("patent_type") or "").strip().lower() == "utility"
    for sub_key, sub_title in SPEC_SUBSECTIONS:
        disp_sub_title = "实用新型内容" if (is_utility and sub_key == "summary_of_invention") else sub_title
        blocks.append({
            "section": sub_key,
            "kind": "text",
            "is_heading": True,
            "text": disp_sub_title,
            "align": "left",
            "first_line_indent": 0,
            "before": 240,
            "after": 80,
            "east_asia": "黑体",
            "sz": 28,
            "bold": True,
            "bottom_border": False,
            "keep_next": True,
            "comment_spans": [],
        })
        sub_paras = spec_body.get(sub_key) or []
        if isinstance(sub_paras, str):
            sub_paras = [sub_paras]
        for p_str in sub_paras:
            for ln in str(p_str).split("\n"):
                ln_s = ln.strip()
                if not ln_s:
                    continue
                blocks.append({
                    "section": sub_key,
                    "kind": "text",
                    "is_heading": False,
                    "text": ln_s,
                    "align": "both",
                    "first_line_indent": 560,
                    "before": 120,
                    "after": 0,
                    "east_asia": "宋体",
                    "sz": 28,
                    "bold": False,
                    "bottom_border": False,
                    "keep_next": False,
                    "comment_spans": [],
                })
    add_section_break("detailed_description")

    # 5. 说明书附图
    add_heading_bar("drawings", "说明书附图")
    drawings = spec.get("drawings") or []
    for idx, d in enumerate(drawings, 1):
        label = (d.get("label") or f"图 {idx}").strip()
        d_path = (d.get("image_path") or "").strip()
        if d_path and os.path.isfile(d_path):
            img_meta = register_image(d_path, d.get("width_cm", 13.5))
            blocks.append({
                "section": "drawings",
                "kind": "image",
                "is_heading": False,
                "text": label,
                "img_meta": img_meta,
                "keep_next": True,
                "image_cids": [],
            })
        else:
            ph = (d.get("placeholder_text") or f"【此处待插入 {label}：要求纯白底色、纯阿拉伯数字附图标记】").strip()
            blocks.append({
                "section": "drawings",
                "kind": "text",
                "is_heading": False,
                "text": ph,
                "align": "center",
                "first_line_indent": 0,
                "before": 280,
                "after": 80,
                "east_asia": "楷体",
                "sz": 26,
                "bold": False,
                "bottom_border": False,
                "keep_next": True,
                "comment_spans": [],
            })
        blocks.append({
            "section": "drawings",
            "kind": "text",
            "is_heading": False,
            "text": label,
            "align": "center",
            "first_line_indent": 0,
            "before": 60,
            "after": 280,
            "east_asia": "宋体",
            "sz": 28,
            "bold": True,
            "bottom_border": False,
            "keep_next": False,
            "comment_spans": [],
        })

    raw_comments = [] if effective_mode == "clean" else (spec.get("comments") or [])
    if effective_mode == "risk_hold" and not raw_comments:
        raise ValueError("risk_hold 模式下必须保留未解决的 🔴 法定风险批注，禁止输出空批注伪清洁稿！")

    resolved_comments, match_warnings = match_comments_to_blocks(blocks, raw_comments)
    has_comments = len(resolved_comments) > 0

    # 在 review / risk_hold 模式下自动落盘保存跨轮次 🔴 阻塞项状态锁
    if effective_mode in ("review", "risk_hold") and not unverified_render:
        save_round_state(effective_state, title, comment_author, blocks, resolved_comments)

    footer_rid = "rId2"
    sect_pr_inline = build_sect_pr(footer_rid)

    body_xml_parts = []
    for b in blocks:
        if b["kind"] == "sect_break":
            body_xml_parts.append(
                build_paragraph_xml("", align="left", first_line_indent=0, before=0, after=0, sect_pr_xml=sect_pr_inline)
            )
        elif b["kind"] == "image":
            im = b["img_meta"]
            body_xml_parts.append(
                build_image_paragraph_xml(
                    rid=im["rid"],
                    doc_pr_id=im["doc_pr_id"],
                    cx=im["cx"],
                    cy=im["cy"],
                    name=im["zip_name"],
                    comment_ids=b["image_cids"],
                    keep_next=b["keep_next"],
                )
            )
        else:
            body_xml_parts.append(
                build_paragraph_xml(
                    text=b["text"],
                    comment_spans=b["comment_spans"],
                    align=b["align"],
                    first_line_indent=b["first_line_indent"],
                    before=b["before"],
                    after=b["after"],
                    east_asia=b["east_asia"],
                    sz=b["sz"],
                    bold=b["bold"],
                    bottom_border=b["bottom_border"],
                    keep_next=b["keep_next"],
                )
            )

    body_xml_parts.append(sect_pr_inline)

    document_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
        'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" '
        'xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" '
        'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
        'mc:Ignorable="w14 w15">'
        f"<w:body>{''.join(body_xml_parts)}</w:body></w:document>"
    )

    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        "<w:docDefaults>"
        "<w:rPrDefault><w:rPr>"
        '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="宋体" w:cs="Times New Roman"/>'
        '<w:sz w:val="28"/><w:szCs w:val="28"/>'
        '<w:lang w:val="en-US" w:eastAsia="zh-CN"/>'
        "</w:rPr></w:rPrDefault>"
        "<w:pPrDefault><w:pPr><w:widowControl/></w:pPr></w:pPrDefault>"
        "</w:docDefaults>"
        '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
        '<w:style w:type="character" w:styleId="CommentReference">'
        '<w:name w:val="annotation reference"/><w:rPr><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr>'
        "</w:style>"
        '<w:style w:type="paragraph" w:styleId="CommentText">'
        '<w:name w:val="annotation text"/><w:basedOn w:val="Normal"/>'
        '<w:rPr><w:sz w:val="21"/><w:szCs w:val="21"/></w:rPr>'
        "</w:style>"
        "</w:styles>"
    )

    footer_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        '<w:p><w:pPr><w:jc w:val="center"/></w:pPr>'
        '<w:r><w:rPr><w:sz w:val="21"/><w:szCs w:val="21"/></w:rPr><w:fldChar w:fldCharType="begin"/></w:r>'
        '<w:r><w:rPr><w:sz w:val="21"/><w:szCs w:val="21"/></w:rPr><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>'
        '<w:r><w:rPr><w:sz w:val="21"/><w:szCs w:val="21"/></w:rPr><w:fldChar w:fldCharType="separate"/></w:r>'
        '<w:r><w:rPr><w:sz w:val="21"/><w:szCs w:val="21"/></w:rPr><w:t>1</w:t></w:r>'
        '<w:r><w:rPr><w:sz w:val="21"/><w:szCs w:val="21"/></w:rPr><w:fldChar w:fldCharType="end"/></w:r>'
        "</w:p></w:ftr>"
    )

    settings_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        '<w:characterSpacingControl w:val="compressPunctuation"/>'
        '<w:compat><w:useFELayout/></w:compat>'
        "</w:settings>"
    )

    doc_rels = [
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>',
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>',
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>',
    ]
    if has_comments:
        doc_rels.append(
            '<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/>'
        )
        doc_rels.append(
            '<Relationship Id="rId5" Type="http://schemas.microsoft.com/office/2011/relationships/commentsExtended" Target="commentsExtended.xml"/>'
        )
    for im in media_entries:
        doc_rels.append(
            f'<Relationship Id="{im["rid"]}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="{im["zip_name"]}"/>'
        )

    doc_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        f"{''.join(doc_rels)}</Relationships>"
    )

    root_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
        "</Relationships>"
    )

    ext_defaults = {
        "rels": "application/vnd.openxmlformats-package.relationships+xml",
        "xml": "application/xml",
    }
    for im in media_entries:
        ext_defaults[im["ext"]] = im["content_type"]

    ct_defaults = "".join(f'<Default Extension="{k}" ContentType="{v}"/>' for k, v in ext_defaults.items())
    ct_overrides = [
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>',
        '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>',
        '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>',
        '<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>',
        '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>',
    ]
    if has_comments:
        ct_overrides.append(
            '<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>'
        )
        ct_overrides.append(
            '<Override PartName="/word/commentsExtended.xml" ContentType="application/vnd.ms-word.commentsExtended+xml"/>'
        )

    content_types_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        f"{ct_defaults}{''.join(ct_overrides)}</Types>"
    )

    core_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
        'xmlns:dc="http://purl.org/dc/elements/1.1/" '
        'xmlns:dcterms="http://purl.org/dc/terms/" '
        'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
        f"<dc:title>{escape(title)}</dc:title>"
        f"<dc:creator>{escape(comment_author)}</dc:creator>"
        f"<cp:lastModifiedBy>{escape(comment_author)}</cp:lastModifiedBy>"
        "<cp:revision>1</cp:revision>"
        f'<dcterms:created xsi:type="dcterms:W3CDTF">{now_iso}</dcterms:created>'
        f'<dcterms:modified xsi:type="dcterms:W3CDTF">{now_iso}</dcterms:modified>'
        "</cp:coreProperties>"
    )

    comments_xml = ""
    comments_ext_xml = ""
    if has_comments:
        c_items = []
        ce_items = []
        for rc in resolved_comments:
            lines = [ln.strip() for ln in rc["text"].split("\n") if ln.strip()]
            p_nodes = []
            for l_idx, ln in enumerate(lines):
                pid = rc["para_id"] if l_idx == 0 else new_para_id()
                aref = '<w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:annotationRef/></w:r>' if l_idx == 0 else ""
                rpr = run_rpr(east_asia="宋体", sz=21)
                p_nodes.append(
                    f'<w:p w14:paraId="{pid}" w14:textId="77777777">'
                    f'<w:pPr><w:pStyle w:val="CommentText"/></w:pPr>'
                    f"{aref}<w:r>{rpr}{xml_text(ln)}</w:r></w:p>"
                )
            c_items.append(
                f'<w:comment w:id="{rc["id"]}" w:author="{escape(comment_author)}" w:date="{now_iso}" w:initials="AI">'
                f"{''.join(p_nodes)}</w:comment>"
            )
            ce_items.append(f'<w15:commentEx w15:paraId="{rc["para_id"]}" w15:done="0"/>')

        comments_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
            'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" '
            'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w14">'
            f"{''.join(c_items)}</w:comments>"
        )
        comments_ext_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<w15:commentsEx xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" '
            'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w15">'
            f"{''.join(ce_items)}</w15:commentsEx>"
        )

    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
    with zipfile.ZipFile(output_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types_xml)
        zf.writestr("_rels/.rels", root_rels_xml)
        zf.writestr("docProps/core.xml", core_xml)
        zf.writestr("word/document.xml", document_xml)
        zf.writestr("word/styles.xml", styles_xml)
        zf.writestr("word/settings.xml", settings_xml)
        zf.writestr("word/footer1.xml", footer_xml)
        zf.writestr("word/_rels/document.xml.rels", doc_rels_xml)
        if has_comments:
            zf.writestr("word/comments.xml", comments_xml)
            zf.writestr("word/commentsExtended.xml", comments_ext_xml)
        for im in media_entries:
            with open(im["src_path"], "rb") as img_f:
                zf.writestr(f"word/{im['zip_name']}", img_f.read())

    return {
        "output_path": os.path.abspath(output_path),
        "mode": effective_mode,
        "state_path": effective_state if effective_mode in ("review", "risk_hold") and not unverified_render else None,
        "comments_injected": len(resolved_comments),
        "images_embedded": len(media_entries),
        "warnings": match_warnings,
    }


def main():
    parser = argparse.ArgumentParser(description="生成国知局五书标准格式及原生 Word 批注 .docx（含外部证据链定稿安全门禁）")
    parser.add_argument("--spec", required=True, help="符合 five_sections_template 规范的 JSON 路径")
    parser.add_argument("--output", required=True, help="输出的 .docx 文件路径")
    parser.add_argument(
        "--mode",
        choices=["review", "clean", "risk_hold"],
        default=None,
        help="交付模式：review(审校稿并记录round_state) | clean(清洁定稿，强制外部证据与round_state核验) | risk_hold(带遗留法定风险稿)",
    )
    parser.add_argument(
        "--evidence",
        nargs="+",
        default=None,
        help="clean 定稿模式必需：发明人原始交底书 (.docx/.txt/.md) 及各轮批注回复文档 (.docx) 路径列表",
    )
    parser.add_argument(
        "--state",
        default=None,
        help="跨轮次状态锁 round_state.json 路径（默认使用输出目录同级的 round_state.json）",
    )
    parser.add_argument(
        "--unverified-render-only",
        action="store_true",
        help="仅用于第三方已授权公开专利格式转换测试（跳过草稿证据门禁，严禁用于实际专利定稿交付）",
    )
    args = parser.parse_args()

    with open(args.spec, "r", encoding="utf-8") as f:
        spec = json.load(f)

    try:
        res = generate_patent_docx(
            spec,
            args.output,
            mode=args.mode,
            evidence_paths=args.evidence,
            state_path=args.state,
            unverified_render=args.unverified_render_only,
        )
    except ValueError as exc:
        print(str(exc), file=sys.stderr)
        raise SystemExit(2)

    mode_labels = {
        "review": "带批注审校版",
        "clean": "待人工终审清洁稿（已通过自动化形式与外部证据一致性初筛）",
        "risk_hold": "带遗留法定风险交付版（不可直接递交国知局）",
    }
    if args.unverified_render_only:
        print("[UNVERIFIED RENDER] 外部语料排版转换模式（未执行定稿溯源核验）")
    print(f"=== 已生成专利 Word 文档 ({mode_labels.get(res['mode'], res['mode'])}) ===")
    print(f"- 输出路径: {res['output_path']}")
    if res["state_path"]:
        print(f"- 状态锁已更新: {res['state_path']}")
    print(f"- 注入原生批注数: {res['comments_injected']} | 嵌入附图数: {res['images_embedded']}")
    for w in res["warnings"]:
        print(f"  [提示] {w}")


if __name__ == "__main__":
    main()
