#!/usr/bin/env python3
"""
parse_docx_feedback.py
零外部依赖的 Word (.docx) 专利初稿与批注/修订反馈解析器。

功能：
1. 提取正文有效段落（自动合并 w:ins 插入内容、剔除 w:del 删除线废弃内容，防止新旧词粘连）。
2. 提取全部 Word 修订痕迹（w:ins / w:del）及高亮标记（w:highlight）。
3. 完整解析原生 Word 批注树（word/comments.xml + word/commentsExtended.xml），
   自动将发明人的批注回复（子批注）挂载到代理师/AI 的根批注下，并还原正文中被批注包裹的锚点原文。
4. 可选提取文档内嵌附图（--extract-media），按正文出现顺序导出。
5. 可选对比上一轮基准文档（--prev），即使发明人未开启“修订模式”直接改了正文，也能精准输出段落级 Diff。
6. 支持 --pretty 输出格式化 JSON 到标准输出，或通过 --output-json 落盘。
"""

import argparse
import difflib
import hashlib
import json
import os
import xml.etree.ElementTree as ET
import zipfile

NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "w14": "http://schemas.microsoft.com/office/word/2010/wordml",
    "w15": "http://schemas.microsoft.com/office/word/2012/wordml",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "cp": "http://schemas.openxmlformats.org/package/2006/metadata/core-properties",
    "dc": "http://purl.org/dc/elements/1.1/",
    "dcterms": "http://purl.org/dc/terms/",
}

W_ID = f"{{{NS['w']}}}id"
W_AUTHOR = f"{{{NS['w']}}}author"
W_DATE = f"{{{NS['w']}}}date"
W_VAL = f"{{{NS['w']}}}val"
W14_PARA_ID = f"{{{NS['w14']}}}paraId"
W15_PARA_ID = f"{{{NS['w15']}}}paraId"
W15_PARENT_ID = f"{{{NS['w15']}}}paraIdParent"
W15_DONE = f"{{{NS['w15']}}}done"
R_EMBED = f"{{{NS['r']}}}embed"


def local_tag(elem) -> str:
    return elem.tag.split("}")[-1] if "}" in elem.tag else elem.tag


def parse_core_props(zf: zipfile.ZipFile) -> dict:
    meta = {"creator": "", "last_modified_by": "", "created": "", "modified": "", "revision": ""}
    if "docProps/core.xml" not in zf.namelist():
        return meta
    try:
        root = ET.fromstring(zf.read("docProps/core.xml"))
        meta["creator"] = (root.findtext("dc:creator", "", NS) or "").strip()
        meta["last_modified_by"] = (root.findtext("cp:lastModifiedBy", "", NS) or "").strip()
        meta["created"] = (root.findtext("dcterms:created", "", NS) or "").strip()
        meta["modified"] = (root.findtext("dcterms:modified", "", NS) or "").strip()
        meta["revision"] = (root.findtext("cp:revision", "", NS) or "").strip()
    except ET.ParseError:
        pass
    return meta


def parse_rels(zf: zipfile.ZipFile) -> dict:
    rels = {}
    rel_path = "word/_rels/document.xml.rels"
    if rel_path not in zf.namelist():
        return rels
    root = ET.fromstring(zf.read(rel_path))
    for r in root.findall("rel:Relationship", NS):
        rid = r.attrib.get("Id", "")
        target = r.attrib.get("Target", "")
        rtype = r.attrib.get("Type", "")
        if rid:
            rels[rid] = {"target": target, "type": rtype}
    return rels


def extract_paragraphs_and_anchors(doc_root: ET.Element, rels: dict):
    paragraphs = []
    tracked_changes = []
    highlights = []
    comment_anchors = {}
    comment_para_idx = {}
    image_order = []

    active_comments = set()
    body = doc_root.find("w:body", NS)
    if body is None:
        return paragraphs, tracked_changes, highlights, comment_anchors, comment_para_idx, image_order

    def walk_node(node, p_idx: int, in_del: bool, in_ins_meta, cur_text_parts: list, p_images: list):
        tag = local_tag(node)
        if tag == "del":
            author = node.attrib.get(W_AUTHOR, "")
            date = node.attrib.get(W_DATE, "")
            del_txt = "".join(t.text for t in node.iter() if local_tag(t) in ("delText", "t") and t.text)
            if del_txt.strip():
                tracked_changes.append({
                    "type": "delete",
                    "paragraph_index": p_idx,
                    "author": author,
                    "date": date,
                    "text": del_txt,
                })
            return

        if tag == "ins":
            author = node.attrib.get(W_AUTHOR, "")
            date = node.attrib.get(W_DATE, "")
            ins_buf = []
            for child in node:
                walk_node(child, p_idx, False, (author, date), ins_buf, p_images)
            ins_txt = "".join(ins_buf)
            cur_text_parts.append(ins_txt)
            if ins_txt.strip():
                tracked_changes.append({
                    "type": "insert",
                    "paragraph_index": p_idx,
                    "author": author,
                    "date": date,
                    "text": ins_txt,
                })
            return

        if tag == "commentRangeStart":
            cid = node.attrib.get(W_ID)
            if cid is not None:
                active_comments.add(cid)
                comment_anchors.setdefault(cid, [])
                comment_para_idx.setdefault(cid, p_idx)
            return

        if tag == "commentRangeEnd":
            cid = node.attrib.get(W_ID)
            active_comments.discard(cid)
            return

        if tag == "commentReference":
            cid = node.attrib.get(W_ID)
            if cid is not None:
                comment_para_idx.setdefault(cid, p_idx)
            return

        if tag == "blip":
            rid = node.attrib.get(R_EMBED)
            if rid and rid in rels:
                target = rels[rid]["target"].lstrip("/")
                if not target.startswith("word/"):
                    target = f"word/{target}"
                p_images.append(target)
                if target not in image_order:
                    image_order.append(target)

        if tag == "r":
            rpr = node.find("w:rPr", NS)
            hl_color = None
            if rpr is not None:
                hl = rpr.find("w:highlight", NS)
                if hl is not None:
                    hl_color = hl.attrib.get(W_VAL, "yellow")
            run_buf = []
            for child in node:
                ctag = local_tag(child)
                if ctag == "t" and child.text and not in_del:
                    run_buf.append(child.text)
                    for cid in active_comments:
                        comment_anchors.setdefault(cid, []).append(child.text)
                elif ctag == "tab" and not in_del:
                    run_buf.append("\t")
                elif ctag in ("br", "cr") and not in_del:
                    run_buf.append("\n")
                else:
                    walk_node(child, p_idx, in_del, in_ins_meta, run_buf, p_images)
            r_txt = "".join(run_buf)
            cur_text_parts.append(r_txt)
            if hl_color and r_txt.strip():
                highlights.append({
                    "paragraph_index": p_idx,
                    "color": hl_color,
                    "text": r_txt,
                })
            return

        for child in node:
            walk_node(child, p_idx, in_del, in_ins_meta, cur_text_parts, p_images)

    p_counter = 0
    for child in body:
        ctag = local_tag(child)
        if ctag == "p":
            parts = []
            p_imgs = []
            walk_node(child, p_counter, False, None, parts, p_imgs)
            full_txt = "".join(parts).strip()
            paragraphs.append({
                "index": p_counter,
                "text": full_txt,
                "images": p_imgs,
            })
            p_counter += 1
        elif ctag == "tbl":
            for p_el in child.findall(".//w:p", NS):
                parts = []
                p_imgs = []
                walk_node(p_el, p_counter, False, None, parts, p_imgs)
                full_txt = "".join(parts).strip()
                paragraphs.append({
                    "index": p_counter,
                    "text": f"[表格] {full_txt}" if full_txt else "",
                    "images": p_imgs,
                })
                p_counter += 1

    anchor_str_map = {k: "".join(v).strip() for k, v in comment_anchors.items()}
    return paragraphs, tracked_changes, highlights, anchor_str_map, comment_para_idx, image_order


def parse_comment_threads(zf: zipfile.ZipFile, anchor_map: dict, para_idx_map: dict, paragraphs: list) -> list:
    if "word/comments.xml" not in zf.namelist():
        return []

    parent_para_map = {}
    done_para_map = {}
    if "word/commentsExtended.xml" in zf.namelist():
        try:
            ext_root = ET.fromstring(zf.read("word/commentsExtended.xml"))
            for ce in ext_root.findall(".//w15:commentEx", NS):
                pid = ce.attrib.get(W15_PARA_ID)
                ppid = ce.attrib.get(W15_PARENT_ID)
                done = ce.attrib.get(W15_DONE, "0") == "1"
                if pid:
                    parent_para_map[pid] = ppid
                    done_para_map[pid] = done
        except ET.ParseError:
            pass

    c_root = ET.fromstring(zf.read("word/comments.xml"))
    raw_comments = []
    para_id_to_cid = {}

    for c_el in c_root.findall(".//w:comment", NS):
        cid = c_el.attrib.get(W_ID, "")
        author = c_el.attrib.get(W_AUTHOR, "")
        date = c_el.attrib.get(W_DATE, "")
        p_els = c_el.findall("w:p", NS)
        pids = []
        p_texts = []
        for p_el in p_els:
            pid = p_el.attrib.get(W14_PARA_ID)
            if pid:
                pids.append(pid)
                para_id_to_cid[pid] = cid
            t_str = "".join(t.text for t in p_el.findall(".//w:t", NS) if t.text).strip()
            if t_str:
                p_texts.append(t_str)
        raw_comments.append({
            "id": cid,
            "author": author,
            "date": date,
            "text": "\n".join(p_texts),
            "para_ids": pids,
        })

    threads_by_root = {}
    root_order = []

    def find_parent_cid(c_item):
        for pid in c_item["para_ids"]:
            ppid = parent_para_map.get(pid)
            if ppid and ppid in para_id_to_cid:
                return para_id_to_cid[ppid]
        return None

    parent_cid_map = {c["id"]: find_parent_cid(c) for c in raw_comments}

    def resolve_root_cid(cid: str) -> str:
        seen = set()
        cur = cid
        while parent_cid_map.get(cur) and parent_cid_map[cur] not in seen:
            seen.add(cur)
            cur = parent_cid_map[cur]
        return cur

    for c in raw_comments:
        cid = c["id"]
        root_cid = resolve_root_cid(cid)
        is_done = any(done_para_map.get(pid, False) for pid in c["para_ids"])
        if root_cid not in threads_by_root:
            p_idx = para_idx_map.get(root_cid)
            context_para = ""
            if p_idx is not None and 0 <= p_idx < len(paragraphs):
                context_para = paragraphs[p_idx]["text"]
            threads_by_root[root_cid] = {
                "root_comment_id": root_cid,
                "paragraph_index": p_idx,
                "anchor_text": anchor_map.get(root_cid, ""),
                "context_paragraph": context_para,
                "resolved": is_done,
                "messages": [],
            }
            root_order.append(root_cid)
        else:
            if is_done:
                threads_by_root[root_cid]["resolved"] = True

        threads_by_root[root_cid]["messages"].append({
            "comment_id": cid,
            "is_reply": cid != root_cid,
            "author": c["author"],
            "date": c["date"],
            "text": c["text"],
        })

    threads = [threads_by_root[rcid] for rcid in root_order]
    threads.sort(key=lambda t: (t["paragraph_index"] is None, t["paragraph_index"] or 0, int(t["root_comment_id"]) if str(t["root_comment_id"]).isdigit() else 0))
    return threads


def extract_media_files(zf: zipfile.ZipFile, image_order: list, out_dir: str) -> list:
    os.makedirs(out_dir, exist_ok=True)
    all_media = [n for n in zf.namelist() if n.startswith("word/media/") and not n.endswith("/")]
    ordered = [m for m in image_order if m in all_media] + [m for m in all_media if m not in image_order]
    extracted = []
    for idx, m in enumerate(ordered, 1):
        ext = os.path.splitext(m)[1].lower() or ".png"
        data = zf.read(m)
        md5_short = hashlib.md5(data).hexdigest()[:8]
        fname = f"fig_{idx:02d}_{os.path.basename(m)}"
        dest = os.path.join(out_dir, fname)
        with open(dest, "wb") as f:
            f.write(data)
        extracted.append({
            "order": idx,
            "zip_member": m,
            "saved_path": os.path.abspath(dest),
            "size_bytes": len(data),
            "md5": md5_short,
            "ext": ext,
        })
    return extracted


def compute_paragraph_diff(prev_paras: list, curr_paras: list) -> list:
    prev_lines = [p["text"] for p in prev_paras if p["text"]]
    curr_lines = [p["text"] for p in curr_paras if p["text"]]
    sm = difflib.SequenceMatcher(None, prev_lines, curr_lines)
    diffs = []
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            continue
        diffs.append({
            "op": tag,
            "prev_segment": prev_lines[i1:i2],
            "curr_segment": curr_lines[j1:j2],
        })
    return diffs


def parse_single_docx(path: str, extract_media_dir: str = None) -> dict:
    if not os.path.isfile(path):
        raise FileNotFoundError(f"未找到文件: {path}")
    if not zipfile.is_zipfile(path):
        raise ValueError(f"不是有效的 .docx (ZIP) 文件: {path}")

    with zipfile.ZipFile(path, "r") as zf:
        meta = parse_core_props(zf)
        rels = parse_rels(zf)
        doc_root = ET.fromstring(zf.read("word/document.xml"))
        paras, tracked, highlights, anchors, p_idx_map, img_order = extract_paragraphs_and_anchors(doc_root, rels)
        threads = parse_comment_threads(zf, anchors, p_idx_map, paras)
        media_list = []
        if extract_media_dir:
            media_list = extract_media_files(zf, img_order, extract_media_dir)
        else:
            all_media = [n for n in zf.namelist() if n.startswith("word/media/") and not n.endswith("/")]
            media_list = [{"zip_member": m, "size_bytes": zf.getinfo(m).file_size} for m in all_media]

    return {
        "file_path": os.path.abspath(path),
        "metadata": meta,
        "non_empty_paragraph_count": sum(1 for p in paras if p["text"]),
        "comment_thread_count": len(threads),
        "tracked_change_count": len(tracked),
        "highlight_count": len(highlights),
        "media": media_list,
        "comment_threads": threads,
        "tracked_changes": tracked,
        "highlights": highlights,
        "paragraphs": paras,
    }


def main():
    parser = argparse.ArgumentParser(description="解析专利 Word (.docx) 正文、批注回复树、修订痕迹与内嵌附图")
    parser.add_argument("docx_path", help="待解析的 .docx 文件路径")
    parser.add_argument("--prev", help="可选：上一轮基准 .docx 路径，用于检测未开修订模式的直接正文修改", default=None)
    parser.add_argument("--extract-media", help="可选：导出文档内嵌图片的目录路径", default=None)
    parser.add_argument("--output-json", help="可选：将完整结构化结果写入指定 JSON 文件", default=None)
    parser.add_argument("--pretty", action="store_true", help="将完整结构化 JSON 以缩进易读格式输出到标准输出")
    args = parser.parse_args()

    result = parse_single_docx(args.docx_path, args.extract_media)
    if args.prev:
        prev_res = parse_single_docx(args.prev, None)
        result["diff_against_prev"] = compute_paragraph_diff(prev_res["paragraphs"], result["paragraphs"])

    if args.output_json:
        os.makedirs(os.path.dirname(os.path.abspath(args.output_json)), exist_ok=True)
        with open(args.output_json, "w", encoding="utf-8") as f:
            json.dump(result, f, ensure_ascii=False, indent=2)

    if args.pretty:
        print(json.dumps(result, ensure_ascii=False, indent=2))
        return

    print(f"=== DOCX 解析报告: {os.path.basename(args.docx_path)} ===")
    m = result["metadata"]
    print(f"- 作者/最后修改人: {m['creator'] or '未知'} -> {m['last_modified_by'] or '未知'} (修改时间: {m['modified'] or '未知'})")
    print(f"- 有效段落数: {result['non_empty_paragraph_count']} | 内嵌图片数: {len(result['media'])}")
    print(f"- 批注会话数: {result['comment_thread_count']} | 修订痕迹数: {result['tracked_change_count']} | 高亮处: {result['highlight_count']}")

    if args.extract_media and result["media"]:
        print("\n[已提取图片清单]")
        for item in result["media"]:
            print(f"  * #{item['order']:02d} {item['zip_member']} -> {item['saved_path']} ({item['size_bytes']} bytes)")

    if result["comment_threads"]:
        print("\n[Word 批注问答树]")
        for idx, th in enumerate(result["comment_threads"], 1):
            status = "已标记解决" if th["resolved"] else "待处理/活跃"
            print(f"\n  --- 批注线程 #{idx} (段落 P{th['paragraph_index']}, 状态: {status}) ---")
            if th["anchor_text"]:
                print(f"  锚点原文: «{th['anchor_text'][:160]}»")
            elif th["context_paragraph"]:
                print(f"  所在段落: «{th['context_paragraph'][:160]}»")
            for msg in th["messages"]:
                role = "↳ [回复]" if msg["is_reply"] else "● [主批注]"
                print(f"  {role} {msg['author']} ({msg['date']}): {msg['text']}")

    if "diff_against_prev" in result:
        diffs = result["diff_against_prev"]
        print(f"\n[相较上一版直接正文差异: 共 {len(diffs)} 处变更块]")
        for d_idx, d in enumerate(diffs[:25], 1):
            print(f"  Diff #{d_idx} [{d['op']}]:")
            if d["prev_segment"]:
                print(f"    - 旧文: {' / '.join(s[:100] for s in d['prev_segment'][:3])}")
            if d["curr_segment"]:
                print(f"    + 新文: {' / '.join(s[:100] for s in d['curr_segment'][:3])}")

    if not args.output_json and not result["comment_threads"]:
        print("\n[正文前 15 段预览]")
        shown = 0
        for p in result["paragraphs"]:
            if p["text"]:
                print(f"  P{p['index']:03d}: {p['text'][:140]}")
                shown += 1
                if shown >= 15:
                    break


if __name__ == "__main__":
    main()
