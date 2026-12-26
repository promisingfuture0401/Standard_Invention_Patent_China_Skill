"""
ooxml_utils.py
OOXML (.docx) 段落提取、五书章节切分与附图白底像素检查模块（覆盖 QC-01, QC-02, QC-05, QC-06, QC-07）。
"""

import math
import os
import re
import struct
import subprocess
import tempfile
import xml.etree.ElementTree as ET
import zlib

NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
}


def norm_heading(s: str) -> str:
    return re.sub(r"\s+", "", s)


def parse_png_border_rgb(png_bytes: bytes):
    """纯 Python 解析 8-bit RGB/RGBA/Grayscale PNG 边缘像素均值，判断是否为纯白底"""
    if not png_bytes.startswith(b"\x89PNG\r\n\x1a\n"):
        return None
    pos = 8
    width = height = bit_depth = color_type = interlace = 0
    idat_chunks = []
    while pos + 8 <= len(png_bytes):
        length = struct.unpack(">I", png_bytes[pos : pos + 4])[0]
        ctype = png_bytes[pos + 4 : pos + 8]
        cdata = png_bytes[pos + 8 : pos + 8 + length]
        pos += 12 + length
        if ctype == b"IHDR":
            width, height, bit_depth, color_type, _, _, interlace = struct.unpack(">IIBBBBB", cdata[:13])
        elif ctype == b"IDAT":
            idat_chunks.append(cdata)
        elif ctype == b"IEND":
            break

    if bit_depth != 8 or interlace != 0 or color_type not in (0, 2, 6) or not idat_chunks or width < 8 or height < 8:
        return None

    bpp = {0: 1, 2: 3, 6: 4}[color_type]
    stride = width * bpp
    try:
        raw = zlib.decompress(b"".join(idat_chunks))
    except zlib.error:
        return None

    if len(raw) < height * (1 + stride):
        return None

    def paeth(a, b, c):
        p = a + b - c
        pa, pb, pc = abs(p - a), abs(p - b), abs(p - c)
        if pa <= pb and pa <= pc:
            return a
        return b if pb <= pc else c

    prev_row = bytearray(stride)
    border_samples = []
    sample_rows = {0, 1, 2, height - 3, height - 2, height - 1}

    offset = 0
    for y in range(height):
        ftype = raw[offset]
        row = bytearray(raw[offset + 1 : offset + 1 + stride])
        offset += 1 + stride
        if ftype == 1:
            for i in range(bpp, stride):
                row[i] = (row[i] + row[i - bpp]) & 0xFF
        elif ftype == 2:
            for i in range(stride):
                row[i] = (row[i] + prev_row[i]) & 0xFF
        elif ftype == 3:
            for i in range(stride):
                left = row[i - bpp] if i >= bpp else 0
                row[i] = (row[i] + ((left + prev_row[i]) >> 1)) & 0xFF
        elif ftype == 4:
            for i in range(stride):
                left = row[i - bpp] if i >= bpp else 0
                up = prev_row[i]
                up_left = prev_row[i - bpp] if i >= bpp else 0
                row[i] = (row[i] + paeth(left, up, up_left)) & 0xFF
        prev_row = row

        if y in sample_rows:
            step = max(1, width // 25)
            xs = range(0, width, step)
        elif y % max(1, height // 20) == 0:
            xs = [0, 1, width - 2, width - 1]
        else:
            continue

        for x in xs:
            px_off = x * bpp
            if color_type == 0:
                g = row[px_off]
                border_samples.append((g, g, g))
            elif color_type == 2:
                border_samples.append((row[px_off], row[px_off + 1], row[px_off + 2]))
            elif color_type == 6:
                r, g, b, a = row[px_off], row[px_off + 1], row[px_off + 2], row[px_off + 3]
                alpha = a / 255.0
                border_samples.append((
                    int(r * alpha + 255 * (1 - alpha)),
                    int(g * alpha + 255 * (1 - alpha)),
                    int(b * alpha + 255 * (1 - alpha)),
                ))

    if not border_samples:
        return None
    n = len(border_samples)
    return (
        round(sum(p[0] for p in border_samples) / n, 1),
        round(sum(p[1] for p in border_samples) / n, 1),
        round(sum(p[2] for p in border_samples) / n, 1),
    )


def inspect_media_background(img_bytes: bytes, ext: str):
    rgb = parse_png_border_rgb(img_bytes)
    if rgb is not None:
        return rgb
    if os.path.exists("/usr/bin/sips"):
        with tempfile.TemporaryDirectory() as tmpd:
            in_p = os.path.join(tmpd, f"in{ext or '.img'}")
            out_p = os.path.join(tmpd, "out.png")
            with open(in_p, "wb") as f:
                f.write(img_bytes)
            proc = subprocess.run(
                ["/usr/bin/sips", "-s", "format", "png", in_p, "--out", out_p],
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
            )
            if proc.returncode == 0 and os.path.isfile(out_p):
                with open(out_p, "rb") as f:
                    return parse_png_border_rgb(f.read())
    return None


def extract_clean_paragraphs(doc_root: ET.Element):
    paras = []
    body = doc_root.find("w:body", NS)
    if body is None:
        return paras

    def collect_text(node, buf):
        tag = node.tag.split("}")[-1]
        if tag == "del":
            return
        if tag == "t" and node.text:
            buf.append(node.text)
            return
        for ch in node:
            collect_text(ch, buf)

    for p in body.findall("w:p", NS):
        buf = []
        collect_text(p, buf)
        has_img = p.find(".//w:drawing", NS) is not None or p.find(".//w:pict", NS) is not None
        paras.append({"text": "".join(buf).strip(), "has_img": has_img})
    return paras


def partition_five_sections(paras: list):
    major_map = {
        "说明书摘要": "abstract",
        "摘要附图": "abstract_figure",
        "权利要求书": "claims",
        "说明书": "specification",
        "说明书附图": "drawings",
    }
    sections = {v: [] for v in major_map.values()}
    cur_sec = None
    found_major_order = []

    for p in paras:
        nh = norm_heading(p["text"])
        if nh in major_map:
            cur_sec = major_map[nh]
            found_major_order.append(nh)
            continue
        if cur_sec:
            sections[cur_sec].append(p)

    spec_subs = {"技术领域": [], "背景技术": [], "发明内容": [], "附图说明": [], "具体实施方式": []}
    sub_alias = {
        "技术领域": "技术领域",
        "背景技术": "背景技术",
        "发明内容": "发明内容",
        "实用新型内容": "发明内容",
        "附图说明": "附图说明",
        "具体实施方式": "具体实施方式",
    }
    spec_title = ""
    cur_sub = None
    seen_sub_headings = set()
    for p in sections["specification"]:
        nh = norm_heading(p["text"])
        if nh in sub_alias:
            cur_sub = sub_alias[nh]
            seen_sub_headings.add(cur_sub)
            continue
        if cur_sub is None:
            if p["text"] and not spec_title:
                spec_title = p["text"].strip()
        else:
            spec_subs[cur_sub].append(p)

    return sections, found_major_order, spec_subs, seen_sub_headings, spec_title


def cnipa_char_count(s: str) -> int:
    """
    按国知局电子申请客户端（CPC）规则折算字数：
    中文字符与全角标点各计 1 字；半角英文/数字/半角符号每 2 个字符折算 1 字。
    """
    clean = re.sub(r"\s+", "", s)
    full_cnt = sum(1 for ch in clean if ord(ch) > 127)
    ascii_cnt = len(clean) - full_cnt
    return full_cnt + math.ceil(ascii_cnt / 2.0)


def check_layout_and_drawings(zf, names, sections, found_major_order, spec_subs, seen_sub_headings, strict: bool, errors: list, warnings: list):
    # [QC-01] 五书与说明书五子节完整性（标题存在且正文内容非空！）
    expected_order = ["说明书摘要", "摘要附图", "权利要求书", "说明书", "说明书附图"]
    missing_majors = [m for m in expected_order if m not in found_major_order]
    if missing_majors:
        errors.append(f"[QC-01] 缺少国知局标准五书章节: {', '.join(missing_majors)}")

    missing_subs = [k for k in spec_subs if k not in seen_sub_headings]
    if missing_subs:
        errors.append(f"[QC-01] 《说明书》缺少必需子章节标题: {', '.join(missing_subs)}")

    empty_subs = [
        k for k in spec_subs
        if k in seen_sub_headings and not any(p["text"].strip() for p in spec_subs[k])
    ]
    if empty_subs:
        errors.append(f"[QC-01] 《说明书》以下必需子章节正文内容为空: {', '.join(empty_subs)}！")

    # [QC-02] 说明书摘要字数与单段规范
    abs_paras = [p["text"] for p in sections["abstract"] if p["text"]]
    abs_joined = "".join(re.sub(r"\s+", "", s) for s in abs_paras)
    if not abs_joined:
        errors.append("[QC-02] 《说明书摘要》内容为空！")
    else:
        cpc_words = cnipa_char_count(abs_joined)
        cn_only = len(re.findall(r"[\u4e00-\u9fa5]", abs_joined))
        if cn_only > 300 or (strict and cpc_words > 300) or cpc_words > 310:
            errors.append(f"[QC-02] 《说明书摘要》字数超标：CPC折算 {cpc_words} 字（纯汉字 {cn_only} 字，国知局上限为 300 字）！")
        elif cpc_words > 300:
            warnings.append(f"[QC-02] 《说明书摘要》含标点折算为 {cpc_words} 字（略超 300 字边界），新撰稿件建议压缩至 280 字以内。")
    if len(abs_paras) > 1:
        warnings.append(f"[QC-02] 《说明书摘要》分成了 {len(abs_paras)} 段，国知局规范建议合并为单一自然段。")

    # [QC-05] 说明书正文混排插图检查
    inline_imgs = sum(1 for p in sections["specification"] if p["has_img"])
    if inline_imgs > 0:
        errors.append(f"[QC-05] 《说明书》正文中违规直接嵌入了 {inline_imgs} 处图片（所有图必须移至末尾《说明书附图》）！")

    # [QC-06] 附图纯白底像素检查
    media_files = sorted(n for n in names if n.startswith("word/media/") and not n.endswith("/"))
    for mf in media_files:
        ext = os.path.splitext(mf)[1].lower()
        rgb = inspect_media_background(zf.read(mf), ext)
        if rgb is not None and min(rgb) < 244:
            errors.append(
                f"[QC-06] 附图文件 '{os.path.basename(mf)}' 边缘背景非纯白色（实测边缘平均 RGB={rgb}，国知局要求纯白底 RGB≈(255,255,255)）！"
            )

    # [QC-07] 附图编号三处双向闭合
    brief_txt = "\n".join(p["text"] for p in spec_subs["附图说明"])
    detail_txt = "\n".join(p["text"] for p in spec_subs["具体实施方式"])
    draw_txt = "\n".join(p["text"] for p in sections["drawings"])

    def extract_fig_set(txt: str) -> set:
        figs = {int(x) for x in re.findall(r"图\s*(\d+)", txt)}
        # 支持 "如图2-7所示" / "图1～图5" 范围引用展开
        for m in re.finditer(r"图\s*(\d+)\s*(?:\-|~|～|至|到)\s*图?\s*(\d+)", txt):
            a, b = int(m.group(1)), int(m.group(2))
            if a <= b and (b - a) <= 40:
                figs.update(range(a, b + 1))
        return figs

    brief_figs = extract_fig_set(brief_txt)
    draw_figs = extract_fig_set(draw_txt)
    detail_figs = extract_fig_set(detail_txt)

    if brief_figs != draw_figs:
        errors.append(
            f"[QC-07] 《附图说明》登记图号 {sorted(brief_figs)} 与《说明书附图》实际图号 {sorted(draw_figs)} 不一致！"
        )
    unreferenced_figs = brief_figs - detail_figs
    if unreferenced_figs:
        warnings.append(f"[QC-07] 图 {sorted(unreferenced_figs)} 在《附图说明》中列出，但在《具体实施方式》正文中未被引用分析！")

    # 检查《说明书附图》与《摘要附图》是否真正嵌入了图像（拦截路径不存在降级成默认占位文字的空壳图！）
    embedded_draw_imgs = sum(1 for p in sections["drawings"] if p["has_img"])
    embedded_abs_imgs = sum(1 for p in sections["abstract_figure"] if p["has_img"])
    if draw_figs and embedded_draw_imgs < len(draw_figs):
        msg = f"[QC-07] 《说明书附图》声明了 {len(draw_figs)} 幅图，但实际仅嵌入了 {embedded_draw_imgs} 幅图片文件（存在缺失图片或占位文字）！"
        if strict:
            errors.append(msg)
        else:
            warnings.append(msg)
    if draw_figs and embedded_abs_imgs == 0:
        msg = "[QC-07] 《摘要附图》尚未嵌入真实图片文件！"
        if strict:
            errors.append(msg)
        else:
            warnings.append(msg)

    return media_files, draw_figs
