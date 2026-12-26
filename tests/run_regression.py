#!/usr/bin/env python3
"""
run_regression.py
cn-patent-drafter v2.1 四层工程回归测试套件（零外部依赖）。

测试矩阵：
- Layer 1 [真实授权专利零误报基准]：对 7 件真实中国授权电子硬件专利全文（3件发明B + 4件实用新型U）运行 lint，强制要求 0 ERROR！
- Layer 2 [正反双向规则单元测试]：验证每类曾出过误报/漏报的规则均满足“该抓必抓、合法表述零误伤”：
  * “左右两侧” (合法放行) vs “10mm左右” (模糊词拦截)
  * “所述开关管串联 / 所述控制器通过USB接口” (合法放行) vs “与所述滤波器串联(未引入)” (悬空拦截)
  * “80kHz~120kHz” 与 “80~120kHz” 结构化等价归一、“1000kHz” 绝不子串覆盖 “100kHz”、“98%” (发明内容) 与 “1:3” 比值全文审计
- Layer 3 [安全门禁红队防绕过测试]：
  * 绕过攻击 A：不写 data_provenance 字段 (复现 a.json) -> Clean Gate 退出码 2 阻断！
  * 绕过攻击 B：伪造 origin_quote="发明人说的" + 1000kHz 子串欺骗 (复现 b.json) -> Clean Gate 退出码 2 阻断！
  * 绕过攻击 C：盗用交底书中存在但不含该数据的真实句子背书编造的 "98%" -> Clean Gate 退出码 2 阻断！
  * 绕过攻击 D：Round 1 发出 🔴 阻塞批注落盘 round_state.json 后，Round 2 私自清空 comments 强跑 --mode clean -> 状态锁退出码 2 阻断！
  * 绕过攻击 E：试图引用 AI 自己在 Round 1 写入审校稿的未改动段落洗白编造数值 -> 状态锁哈希过滤退出码 2 阻断！
- Layer 4 [粗糙交底书多轮闭环端到端测试]：
  * 真实口语交底书 messy_bms_disclosure.txt -> Round 1 review 生成带 🔴 批注 .docx 与 round_state.json ->
    模拟发明人在 Word XML 中新增子批注回复补充三点实测数据 -> Round 2 clean 传入原始交底书+回复稿通过双跳核验 -> lint --strict 0 ERROR & 0 WARN！
"""

import json
import os
import struct
import subprocess
import sys
import tempfile
import xml.etree.ElementTree as ET
import zipfile
import zlib

TESTS_DIR = os.path.dirname(os.path.abspath(__file__))
SKILL_DIR = os.path.dirname(TESTS_DIR)
SCRIPTS_DIR = os.path.join(SKILL_DIR, "scripts")
FIXTURES_DIR = os.path.join(TESTS_DIR, "fixtures")

BUILD_PY = os.path.join(SCRIPTS_DIR, "build_patent_docx.py")
PARSE_PY = os.path.join(SCRIPTS_DIR, "parse_docx_feedback.py")
LINT_PY = os.path.join(SCRIPTS_DIR, "lint_patent_docx.py")
VERIFY_PA_PY = os.path.join(SCRIPTS_DIR, "verify_prior_art.py")

if SCRIPTS_DIR not in sys.path:
    sys.path.insert(0, SCRIPTS_DIR)

from cnipa_lint.numeric_and_provenance import extract_structured_quantities


def make_solid_png(path: str, width: int = 96, height: int = 64, rgb=(255, 255, 255)):
    def chunk(ctype: bytes, data: bytes) -> bytes:
        crc = zlib.crc32(ctype + data) & 0xFFFFFFFF
        return struct.pack(">I", len(data)) + ctype + data + struct.pack(">I", crc)

    ihdr = struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0)
    r, g, b = rgb
    rows = []
    for y in range(height):
        row = bytearray([0])
        for x in range(width):
            if 20 <= x <= 76 and y in (20, 44):
                row.extend((0, 0, 0))
            else:
                row.extend((r, g, b))
        rows.append(bytes(row))
    png_bytes = b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", ihdr) + chunk(b"IDAT", zlib.compress(b"".join(rows))) + chunk(b"IEND", b"")
    with open(path, "wb") as f:
        f.write(png_bytes)


def inject_inventor_reply_into_docx(src_docx: str, dst_docx: str, reply_text: str, inventor_name: str = "发明人张工"):
    """在真实 OOXML 层模拟发明人在 Microsoft Word 中对第 0 号 🔴 批注点击‘回复’并保存新 .docx"""
    w_ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    w14_ns = "http://schemas.microsoft.com/office/word/2010/wordml"
    w15_ns = "http://schemas.microsoft.com/office/word/2012/wordml"
    ET.register_namespace("w", w_ns)
    ET.register_namespace("w14", w14_ns)
    ET.register_namespace("w15", w15_ns)

    with zipfile.ZipFile(src_docx, "r") as zin:
        c_root = ET.fromstring(zin.read("word/comments.xml"))
        ce_root = ET.fromstring(zin.read("word/commentsExtended.xml"))

        first_comment = c_root.find(f"{{{w_ns}}}comment")
        first_p = first_comment.find(f"{{{w_ns}}}p")
        root_para_id = first_p.attrib[f"{{{w14_ns}}}paraId"]

        reply_para_id = "BEEF1234"
        reply_c = ET.SubElement(
            c_root,
            f"{{{w_ns}}}comment",
            {
                f"{{{w_ns}}}id": "99",
                f"{{{w_ns}}}author": inventor_name,
                f"{{{w_ns}}}date": "2026-12-25T10:30:00Z",
                f"{{{w_ns}}}initials": "ZG",
            },
        )
        rp = ET.SubElement(reply_c, f"{{{w_ns}}}p", {f"{{{w14_ns}}}paraId": reply_para_id, f"{{{w14_ns}}}textId": "77777777"})
        rr = ET.SubElement(rp, f"{{{w_ns}}}r")
        rt = ET.SubElement(rr, f"{{{w_ns}}}t")
        rt.text = reply_text

        ET.SubElement(
            ce_root,
            f"{{{w15_ns}}}commentEx",
            {
                f"{{{w15_ns}}}paraId": reply_para_id,
                f"{{{w15_ns}}}paraIdParent": root_para_id,
                f"{{{w15_ns}}}done": "0",
            },
        )

        with zipfile.ZipFile(dst_docx, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if item.filename == "word/comments.xml":
                    zout.writestr(item, ET.tostring(c_root, encoding="utf-8", xml_declaration=True))
                elif item.filename == "word/commentsExtended.xml":
                    zout.writestr(item, ET.tostring(ce_root, encoding="utf-8", xml_declaration=True))
                else:
                    zout.writestr(item, zin.read(item.filename))


def run_cli(cmd: list):
    return subprocess.run(cmd, capture_output=True, text=True)


def main():
    failures = []

    def check(cond: bool, msg: str):
        if not cond:
            failures.append(msg)
            print(f"  [FAIL] {msg}")
        else:
            print(f"  [OK]   {msg}")

    with tempfile.TemporaryDirectory() as tmpd:
        white_png = os.path.join(tmpd, "white.png")
        gray_png = os.path.join(tmpd, "gray.png")
        make_solid_png(white_png, rgb=(255, 255, 255))
        make_solid_png(gray_png, rgb=(210, 210, 210))

        # =========================================================================
        # Layer 1: 7 件真实中国授权电子硬件专利全文“零误报 (0 ERROR)”基准测试
        # =========================================================================
        print("\n=== Layer 1: 7 件真实中国授权专利全文零误报基准 (Clean Granted Corpus) ===")
        granted_path = os.path.join(FIXTURES_DIR, "granted_cn_patents.json")
        granted_list = json.load(open(granted_path, "r", encoding="utf-8"))
        check(len(granted_list) >= 5, f"已加载 {len(granted_list)} 件真实中国授权专利样本 (>=5)")

        for item in granted_list:
            pid = item["pub_number"]
            ptype = item["patent_type"]
            spec = {
                "patent_type": ptype,
                "title": item["title"],
                "abstract": item["abstract"],
                "abstract_figure": {"image_path": white_png},
                "claims": item["claims"],
                "specification": item["specification"],
                "drawings": [{"label": f"图 {n}", "image_path": white_png} for n in item["fig_nums"]],
                "comments": [],
                "data_provenance": [],
            }
            sp = os.path.join(tmpd, f"{pid}.json")
            dp = os.path.join(tmpd, f"{pid}.docx")
            json.dump(spec, open(sp, "w", encoding="utf-8"), ensure_ascii=False)
            b_rc = run_cli([sys.executable, BUILD_PY, "--spec", sp, "--output", dp, "--unverified-render-only"])
            l_rc = run_cli([sys.executable, LINT_PY, dp, "--type", ptype, "--external-corpus-only"])
            if l_rc.returncode != 0:
                print(l_rc.stdout)
            check(b_rc.returncode == 0 and l_rc.returncode == 0, f"真实授权专利 {pid} ({ptype}, {item['title']}): 0 ERROR 通过")

        # =========================================================================
        # Layer 2: 结构化数值解析与正反双向规则单元测试 (Should-Hit vs Should-Not-Hit)
        # =========================================================================
        print("\n=== Layer 2: 结构化数值元组解析与正反双向消歧测试 ===")
        q_a = {x["tuple"] for x in extract_structured_quantities("频率为80kHz~120kHz，匝数比1:3，效率提升至98%，温漂50ppm/℃，放大3倍，夹角45°")}
        q_b = {x["tuple"] for x in extract_structured_quantities("频率范围 80 ~ 120 kHz")}
        q_1000 = {x["tuple"] for x in extract_structured_quantities("1000kHz")}
        q_100 = {x["tuple"] for x in extract_structured_quantities("100kHz")}

        check(("range", 80.0, 120.0, "kHz") in q_a and ("range", 80.0, 120.0, "kHz") in q_b, "80kHz~120kHz 与 80~120kHz 归一为相同结构化范围元组")
        check(q_100.isdisjoint(q_1000), "结构化比对彻底阻断 '1000kHz' 子串覆盖 '100kHz'")
        check(
            ("ratio", 1.0, 3.0, ":") in q_a
            and ("point", 98.0, "%") in q_a
            and ("point", 50.0, "ppm/℃") in q_a
            and ("point", 3.0, "倍") in q_a
            and ("point", 45.0, "°") in q_a,
            "完整识别 %、1:3 比值、ppm/℃、倍、° 定量元组",
        )

        # 测试曾产生误报的合法权利要求句式（左右两侧、开关管串联、控制器通过USB接口）
        clean_syntax_raw = os.path.join(tmpd, "clean_syntax_raw.txt")
        with open(clean_syntax_raw, "w", encoding="utf-8") as f:
            f.write("原始记录：开关频率80~120kHz，测试采用100kHz，匝数比为1:3，均衡误差小于5%，实测均衡误差为3%，均衡效率98%。")

        clean_syntax_spec = {
            "patent_type": "invention",
            "title": "一种电池均衡电路",
            "abstract": "本发明涉及电池管理技术领域，具体涉及一种电池均衡电路，包括变压器和开关管，提高均衡效率。",
            "abstract_figure": {"image_path": white_png},
            "claims": [
                "1、一种电池均衡电路，其特征在于，包括变压器（1）、开关管（2）和控制器（3），所述变压器（1）的原边绕组与所述开关管（2）串联，所述控制器（3）与所述开关管（2）的栅极连接，所述变压器（1）设置于电路板的左右两侧之间。",
                "2、根据权利要求1所述的电池均衡电路，其特征在于，所述控制器（3）通过USB接口与外部终端连接，所述开关管（2）为金属氧化物半导体场效应晶体管MOSFET。",
                "3、根据权利要求1所述的电池均衡电路，其特征在于，所述开关管（2）的开关频率为80kHz~120kHz，所述变压器（1）的匝数比为1:3，均衡误差小于5%。"
            ],
            "specification": {
                "technical_field": ["本发明涉及电池管理技术领域。"],
                "background_art": ["现有被动均衡电路能量损耗大。"],
                "summary_of_invention": ["本发明提供一种电池均衡电路，均衡效率提升至98%。"],
                "brief_description_of_drawings": ["图1为电路结构示意图；", "其中，1：变压器；2：开关管；3：控制器。"],
                "detailed_description": ["实施例1", "如图1所示，变压器（1）的原边绕组与开关管（2）串联，控制器（3）通过USB接口连接外部终端并与开关管（2）的栅极连接，开关频率为100kHz，变压器（1）的匝数比为1:3，均衡误差为3%，均衡效率98%。"]
            },
            "drawings": [{"label": "图 1", "image_path": white_png}],
            "comments": [],
            "data_provenance": [
                {
                    "value": "80~120kHz, 100kHz, 1:3, 5%, 3%, 98%",
                    "source": "inventor_raw",
                    "confirmed": True,
                    "origin_quote": "开关频率80~120kHz，测试采用100kHz，匝数比为1:3，均衡误差小于5%，实测均衡误差为3%，均衡效率98%"
                }
            ]
        }
        cs_json = os.path.join(tmpd, "clean_syntax.json")
        cs_docx = os.path.join(tmpd, "clean_syntax.docx")
        json.dump(clean_syntax_spec, open(cs_json, "w", encoding="utf-8"), ensure_ascii=False)
        cs_b = run_cli([sys.executable, BUILD_PY, "--spec", cs_json, "--output", cs_docx, "--mode", "clean", "--evidence", clean_syntax_raw])
        cs_l = run_cli([sys.executable, LINT_PY, cs_docx, "--type", "invention", "--spec", cs_json, "--evidence", clean_syntax_raw, "--strict"])
        check(cs_b.returncode == 0 and cs_l.returncode == 0, "合法句式（左右两侧 / 开关管串联 / 控制器通过USB接口 / 80kHz~120kHz 对齐 80~120kHz）零误报通过")

        # 对照检查：“10mm左右” 必须被抓
        bad_zuoyou = dict(clean_syntax_spec)
        bad_zuoyou["claims"] = [clean_syntax_spec["claims"][0].replace("左右两侧之间", "间距10mm左右的位置")]
        bz_json = os.path.join(tmpd, "bad_zuoyou.json")
        bz_docx = os.path.join(tmpd, "bad_zuoyou.docx")
        json.dump(bad_zuoyou, open(bz_json, "w", encoding="utf-8"), ensure_ascii=False)
        run_cli([sys.executable, BUILD_PY, "--spec", bz_json, "--output", bz_docx, "--unverified-render-only"])
        bz_l = run_cli([sys.executable, LINT_PY, bz_docx, "--type", "invention", "--external-corpus-only"])
        check(bz_l.returncode == 1 and "数值+左右" in bz_l.stdout, "估算词“10mm左右”精准触发 [QC-04] ERROR")

        # =========================================================================
        # Layer 3: 安全门禁红队防绕过测试 (5 种攻击路径全部硬拦截)
        # =========================================================================
        print("\n=== Layer 3: 安全门禁红队防绕过测试 (Anti-Self-Grading Red Team) ===")

        # 攻击 A：省略 data_provenance 字段 (复现 a.json 漏洞)
        atk_a = dict(clean_syntax_spec)
        atk_a.pop("data_provenance", None)
        atk_a_p = os.path.join(tmpd, "atk_a.json")
        json.dump(atk_a, open(atk_a_p, "w", encoding="utf-8"), ensure_ascii=False)
        res_a = run_cli([sys.executable, BUILD_PY, "--spec", atk_a_p, "--output", os.path.join(tmpd, "atk_a.docx"), "--mode", "clean", "--evidence", clean_syntax_raw])
        check(res_a.returncode == 2 and "缺失必需的 data_provenance" in res_a.stderr, "防绕过 A：缺 data_provenance 字段直接阻断 (rc=2)")

        # 攻击 B：伪造 origin_quote="发明人说的" + 1000kHz 子串覆盖 100kHz (复现 b.json 漏洞)
        atk_b = dict(clean_syntax_spec)
        atk_b["data_provenance"] = [{"value": "1000kHz", "source": "inventor_confirmed", "origin_quote": "发明人说的"}]
        atk_b_p = os.path.join(tmpd, "atk_b.json")
        json.dump(atk_b, open(atk_b_p, "w", encoding="utf-8"), ensure_ascii=False)
        res_b = run_cli([sys.executable, BUILD_PY, "--spec", atk_b_p, "--output", os.path.join(tmpd, "atk_b.docx"), "--mode", "clean", "--evidence", clean_syntax_raw])
        check(res_b.returncode == 2 and "未在发明人原始证据中找到大小写精确匹配的原文" in res_b.stderr, "防绕过 B：伪造 origin_quote='发明人说的' 直接阻断 (rc=2)")

        # 攻击 C：从交底书复制真实存在但不含 98% 的原话，企图洗白发明内容中编造的 98%
        partial_raw = os.path.join(tmpd, "partial_raw.txt")
        with open(partial_raw, "w", encoding="utf-8") as f:
            f.write("交底书原文：本发明涉及电池均衡电路，开关频率80~120kHz，测试100kHz，匝数比为1:3，均衡误差小于5%，实测3%。")
        atk_c = dict(clean_syntax_spec)
        atk_c["data_provenance"] = [
            {"value": "98%", "source": "inventor_raw", "confirmed": True, "origin_quote": "交底书原文：本发明涉及电池均衡电路，开关频率80~120kHz，测试100kHz，匝数比为1:3，均衡误差小于5%，实测3%。"}
        ]
        atk_c_p = os.path.join(tmpd, "atk_c.json")
        json.dump(atk_c, open(atk_c_p, "w", encoding="utf-8"), ensure_ascii=False)
        res_c = run_cli([sys.executable, BUILD_PY, "--spec", atk_c_p, "--output", os.path.join(tmpd, "atk_c.docx"), "--mode", "clean", "--evidence", partial_raw])
        check(res_c.returncode == 2 and "98%" in res_c.stderr, "防绕过 C：发明内容编造 '98%' 即使盗用交底书其它真话亦被双跳核验阻断 (rc=2)")

        # =========================================================================
        # Layer 4: 真实口语化交底书多轮闭环 + 攻击 D/E (跨轮次 round_state 锁与防自我洗白)
        # =========================================================================
        print("\n=== Layer 4: 粗糙交底书多轮生命周期 & round_state 跨轮次防删批注测试 ===")
        e2e_dir = os.path.join(tmpd, "e2e_bms")
        os.makedirs(e2e_dir, exist_ok=True)
        raw_disc = os.path.join(FIXTURES_DIR, "messy_bms_disclosure.txt")
        state_file = os.path.join(e2e_dir, "round_state.json")

        # Round 1: 根据 messy_bms_disclosure.txt 生成带 🔴 批注的审校稿 v1.docx
        r1_spec = {
            "patent_type": "invention",
            "delivery_mode": "review",
            "title": "一种双向有源均衡电池管理硬件电路及均衡控制方法",
            "comment_author": "专利代理评审AI",
            "prior_art_analysis": {
                "retrieval_track": "dual_track_web_and_disclosure",
                "references": [
                    {
                        "label": "D1",
                        "pub_number": "CN117595471B",
                        "title": "一种锂电池BMS主动均衡电路",
                        "source_url": "https://patents.google.com/patent/CN117595471B/zh",
                        "verified_fulltext": True,
                        "verified_quote": "开关控制模块、总线切换平衡正负极模块和超级电容双向能量交换模块均分别与MCU连接"
                    }
                ]
            },
            "data_provenance": [
                {
                    "parameter": "R_sense=10mΩ, PWM=100kHz, 4.2A下效率91.5%",
                    "value": "10mΩ, 100kHz, 4.2A, 91.5%",
                    "source": "inventor_raw",
                    "confirmed": True,
                    "origin_quote": "目前样板R_sense用的是10mΩ，PWM开关频率调在100kHz，峰值电流4.2A下测出来均衡转换效率91.5%"
                }
            ],
            "abstract": "本发明属于电池管理硬件技术领域，具体涉及一种双向有源均衡电池管理硬件电路及均衡控制方法，包括单体选通开关阵列（1）、双向反激变换单元（2）、硬件过流闭锁支路（3）和微控制器（4）。硬件过流闭锁支路（3）连接于原边电流采样端与栅极驱动使能端之间，实现亚微秒级硬件过流自锁保护。",
            "abstract_figure": {"image_path": white_png},
            "claims": [
                "1、一种双向有源均衡电池管理硬件电路，其特征在于，包括：\n单体选通开关阵列（1），用于将串联电池组中的目标电池单体择一接入公共选通母线；\n双向反激变换单元（2），其原边绕组电连接所述公共选通母线，副边绕组电连接串联电池组总母线，所述双向反激变换单元（2）的耦合变压器设置于电路板的左右两侧之间；\n硬件过流闭锁支路（3），耦接于所述双向反激变换单元（2）的原边电流采样节点与栅极驱动使能端之间；\n以及微控制器MCU（4），其脉宽调制PWM输出端电连接所述栅极驱动使能端，并通过USB接口与上位机连接。",
                "2、根据权利要求1所述的双向有源均衡电池管理硬件电路，其特征在于，所述硬件过流闭锁支路（3）包括原边采样电阻（31）、高速电压比较器（32）及锁存触发器（33）；所述原边采样电阻（31）的阻值为【待发明人补充：阻值范围或确认保持10mΩ单点】。",
                "3、一种基于权利要求1或2所述的双向有源均衡电池管理硬件电路的均衡控制方法，其特征在于，包括步骤：通过所述微控制器MCU（4）控制所述单体选通开关阵列（1）选通目标电池单体，输出脉宽调制PWM信号驱动所述双向反激变换单元（2），并在所述硬件过流闭锁支路（3）检测到原边过流时硬件锁死栅极驱动使能端。"
            ],
            "specification": {
                "technical_field": ["本发明属于电池管理硬件技术领域，具体涉及一种双向有源均衡电池管理硬件电路及均衡控制方法。"],
                "background_art": ["传统串联锂电池组被动电阻均衡发热严重，现有软件中断保护型主动均衡电路在变压器磁饱和过流时依赖微控制器中断关断，响应滞后数微秒易导致功率开关管炸管。"],
                "summary_of_invention": ["本发明提供一种双向有源均衡电池管理硬件电路及均衡控制方法，无需等待微控制器中断即可硬件闭锁栅极驱动，【待发明人补充：极限转换效率或删除】测试目标可达99.9%。"],
                "brief_description_of_drawings": [
                    "图1为本发明实施例提供的硬件电路原理框图；",
                    "其中，附图标记说明如下：1：单体选通开关阵列；2：双向反激变换单元；3：硬件过流闭锁支路；31：原边采样电阻；32：高速电压比较器；33：锁存触发器；4：微控制器。"
                ],
                "detailed_description": [
                    "实施例1",
                    "如图1所示，单体选通开关阵列（1）将目标电池单体接入公共选通母线，双向反激变换单元（2）包含设置于电路板左右两侧之间的耦合变压器、原边功率开关管及副边同步整流开关管；硬件过流闭锁支路（3）由原边采样电阻（31）（阻值10mΩ）、高速电压比较器（32）（LM393）和锁存触发器（33）（74HC74）串联构成并连接栅极驱动使能端；微控制器（4）（STM32G474）通过USB接口连接上位机，输出100kHz脉宽调制信号，在4.2A峰值电流下实测均衡转换效率91.5%。"
                ]
            },
            "drawings": [{"label": "图 1", "image_path": white_png}],
            "comments": [
                {
                    "section": "claims",
                    "anchor_text": "【待发明人补充：阻值范围或确认保持10mΩ单点】",
                    "severity": "blocker",
                    "text": "🔴 [法定缺陷/必答] 交底书提到采样电阻与频率范围待补。若权2保护数值区间，请补充下限与上限实测效率数据；若暂未测完，请回复确认权2仅限定10mΩ单点。"
                }
            ]
        }
        r1_json = os.path.join(e2e_dir, "draft_v1.json")
        r1_docx = os.path.join(e2e_dir, "v1_review.docx")
        json.dump(r1_spec, open(r1_json, "w", encoding="utf-8"), ensure_ascii=False, indent=2)

        b_r1 = run_cli([sys.executable, BUILD_PY, "--spec", r1_json, "--output", r1_docx, "--state", state_file, "--mode", "review"])
        check(b_r1.returncode == 0 and os.path.isfile(state_file), "Round 1 生成带批注审校稿并自动落盘 round_state.json")

        # 攻击 D：发明人尚未回复 🔴 批注，AI 在 Round 2 直接清空 comments 与占位符企图强出清洁定稿
        atk_d = json.loads(json.dumps(r1_spec))
        atk_d["delivery_mode"] = "clean"
        atk_d["claims"][1] = atk_d["claims"][1].replace("【待发明人补充：阻值范围或确认保持10mΩ单点】", "10mΩ")
        atk_d["comments"] = []
        atk_d_json = os.path.join(e2e_dir, "atk_d_sneak_clean.json")
        json.dump(atk_d, open(atk_d_json, "w", encoding="utf-8"), ensure_ascii=False)
        res_d = run_cli([
            sys.executable, BUILD_PY,
            "--spec", atk_d_json,
            "--output", os.path.join(e2e_dir, "sneak_final.docx"),
            "--mode", "clean",
            "--state", state_file,
            "--evidence", raw_disc, r1_docx,
        ])
        check(
            res_d.returncode == 2 and "状态锁阻断" in res_d.stderr,
            "防绕过 D：未获发明人批注回复前，AI 私删 🔴 批注强跑 --mode clean 被 round_state 状态锁阻断 (rc=2)",
        )

        # 模拟发明人在 Word 中对 🔴 批注添加真实子批注回复，补充下限与上限两组实测数据！
        inventor_reply_docx = os.path.join(e2e_dir, "inventor_replied_v1.docx")
        reply_msg = "已补测完毕：原边采样电阻范围5~20mΩ、开关频率80~120kHz；下限实施例2取5mΩ和80kHz实测效率89.2%，上限实施例3取20mΩ和120kHz实测效率90.1%。"
        inject_inventor_reply_into_docx(r1_docx, inventor_reply_docx, reply_msg)

        # 攻击 E：发明人虽回复了批注，但并未确认 AI 在 Round 1 写过的“99.9%”；测试 AI 企图把自己在 Round 1 写的未改动段落当成“发明人证据”洗白 99.9%
        atk_e = json.loads(json.dumps(atk_d))
        atk_e["specification"]["summary_of_invention"] = ["本发明提供一种双向有源均衡电池管理硬件电路及均衡控制方法，转换效率可达99.9%。"]
        atk_e["data_provenance"].append({
            "parameter": "企图自我引用 Round 1 AI 段落洗白 99.9%",
            "value": "99.9%",
            "source": "inventor_confirmed",
            "confirmed": True,
            "origin_quote": "测试目标可达99.9%"
        })
        atk_e_json = os.path.join(e2e_dir, "atk_e_self_launder.json")
        json.dump(atk_e, open(atk_e_json, "w", encoding="utf-8"), ensure_ascii=False)
        res_e = run_cli([
            sys.executable, BUILD_PY,
            "--spec", atk_e_json,
            "--output", os.path.join(e2e_dir, "launder_final.docx"),
            "--mode", "clean",
            "--state", state_file,
            "--evidence", raw_disc, inventor_reply_docx,
        ])
        check(
            res_e.returncode == 2 and "99.9%" in res_e.stderr,
            "防绕过 E：AI 企图引用自己在上一轮审校稿中写过的未改动段落洗白 '99.9%' 被段落哈希隔离阻断 (rc=2)",
        )

        # Round 2 -> Clean Final: 删除无依据 99.9%，合入发明人回复的三点支撑数据，传入 raw_disc + inventor_reply_docx 通过双跳门禁！
        r2_final = json.loads(json.dumps(atk_d))
        r2_final["specification"]["summary_of_invention"] = ["本发明提供一种双向有源均衡电池管理硬件电路及均衡控制方法，无需等待微控制器中断即可硬件闭锁栅极驱动。"]
        r2_final["claims"][1] = (
            "2、根据权利要求1所述的双向有源均衡电池管理硬件电路，其特征在于，所述硬件过流闭锁支路（3）包括原边采样电阻（31）、高速电压比较器（32）及锁存触发器（33）；"
            "所述原边采样电阻（31）的阻值为5~20 mΩ，所述微控制器MCU（4）输出的脉宽调制PWM信号的开关频率为80kHz~120kHz。"
        )
        r2_final["specification"]["detailed_description"].extend([
            "实施例2",
            "与实施例1结构相同，原边采样电阻（31）取下限5 mΩ，脉宽调制开关频率取80 kHz，实测均衡转换效率为89.2%。",
            "实施例3",
            "与实施例1结构相同，原边采样电阻（31）取上限20 mΩ，脉宽调制开关频率取120 kHz，实测均衡转换效率为90.1%。",
        ])
        r2_final["data_provenance"].append({
            "parameter": "补充范围与上下限实施例实测数据",
            "value": "5~20mΩ, 80~120kHz, 5mΩ, 80kHz, 89.2%, 20mΩ, 120kHz, 90.1%",
            "source": "inventor_confirmed",
            "confirmed": True,
            "origin_quote": reply_msg,
        })
        r2_json = os.path.join(e2e_dir, "draft_final.json")
        r2_docx = os.path.join(e2e_dir, "final_clean.docx")
        json.dump(r2_final, open(r2_json, "w", encoding="utf-8"), ensure_ascii=False, indent=2)

        b_r2 = run_cli([
            sys.executable, BUILD_PY,
            "--spec", r2_json,
            "--output", r2_docx,
            "--mode", "clean",
            "--state", state_file,
            "--evidence", raw_disc, inventor_reply_docx,
        ])
        if b_r2.returncode != 0:
            print("BUILD R2 STDERR:", b_r2.stderr)
        check(b_r2.returncode == 0, "Round 2 发明人真实回复 🔴 批注后，外部证据双跳核验+状态锁解锁成功生成清洁定稿 (rc=0)")

        l_r2 = run_cli([
            sys.executable, LINT_PY,
            r2_docx,
            "--type", "invention",
            "--spec", r2_json,
            "--state", state_file,
            "--evidence", raw_disc, inventor_reply_docx,
            "--strict",
        ])
        if l_r2.returncode != 0 or "核查警告 (WARN): 0 项" not in l_r2.stdout:
            print(l_r2.stdout)
        check(
            l_r2.returncode == 0 and "阻塞错误 (ERROR): 0 项 | 核查警告 (WARN): 0 项" in l_r2.stdout,
            "Round 2 最终清洁稿通过 lint --strict 17 项全检（0 ERROR & 0 WARN）",
        )

        # =========================================================================
        # Layer 5: 独立审计 11 类高危深层反例 + 检索保密脱敏永久回归套件
        # =========================================================================
        print("\n=== Layer 5: 独立审计深层反例（拓扑冲突/指标张冠李戴/mΩ-MΩ/否定回复/状态继承/保密脱敏） ===")
        l5_dir = os.path.join(tmpd, "layer5")
        os.makedirs(l5_dir, exist_ok=True)
        l5_raw = os.path.join(l5_dir, "raw.txt")
        with open(l5_raw, "w", encoding="utf-8") as f:
            f.write("样机设有开关管和控制器，阻值为10mΩ。样机的良品率为98%。")

        l5_base = {
            "patent_type": "invention",
            "title": "一种控制电路",
            "abstract": "本发明涉及一种控制电路，包括开关管和控制器。",
            "abstract_figure": {"image_path": white_png},
            "claims": ["1、一种控制电路，其特征在于，包括开关管（1）和控制器（2），所述控制器（2）与所述开关管（1）的栅极连接。"],
            "specification": {
                "technical_field": ["本发明涉及电子电路技术领域。"],
                "background_art": ["已有电路布线复杂。"],
                "summary_of_invention": ["本发明提供一种控制电路。"],
                "brief_description_of_drawings": ["图1为控制电路示意图。", "其中，1：开关管；2：控制器。"],
                "detailed_description": ["如图1所示，控制器（2）与开关管（1）的栅极连接。"],
            },
            "drawings": [{"label": "图 1", "image_path": white_png}],
            "comments": [],
            "data_provenance": [],
        }

        def build_l5(tag_name, sp_obj, mode="clean", ev=(l5_raw,), st=os.path.join(l5_dir, "round_state.json")):
            jp = os.path.join(l5_dir, f"{tag_name}.json")
            dp = os.path.join(l5_dir, f"{tag_name}.docx")
            json.dump(sp_obj, open(jp, "w", encoding="utf-8"), ensure_ascii=False)
            cmd = [sys.executable, BUILD_PY, "--spec", jp, "--output", dp, "--mode", mode, "--state", st]
            if ev:
                cmd += ["--evidence", *ev]
            return run_cli(cmd), jp, dp

        # 5.1 空说明书五子节拦截
        r_nospec, _, _ = build_l5("nospec", {**l5_base, "specification": {}})
        check(r_nospec.returncode == 2 and "子章节正文为空" in r_nospec.stderr, "反例 5.1：说明书五子节空白直接阻断 (rc=2)")

        # 5.2 附图路径不存在降级默认占位拦截
        r_noimg, _, _ = build_l5("noimg", {**l5_base, "drawings": [{"label": "图 1", "image_path": os.path.join(l5_dir, "missing.png")}]})
        check(r_noimg.returncode == 2 and "缺少真实有效的图片文件" in r_noimg.stderr, "反例 5.2：附图文件缺失禁止降级占位出清洁稿 (rc=2)")

        # 5.3 权利要求写“连接”、具体实施方式写“不连接”硬件拓扑极性冲突拦截
        bad_topo = json.loads(json.dumps(l5_base))
        bad_topo["specification"]["detailed_description"] = ["如图1所示，控制器（2）与开关管（1）的栅极不连接。"]
        r_topo, _, _ = build_l5("bad_topo", bad_topo)
        check(r_topo.returncode == 2 and "硬件拓扑矛盾" in r_topo.stderr, "反例 5.3：权项写连接、实施例写不连接触发拓扑极性阻断 (rc=2)")

        # 5.4 原文“良品率98%”冒充稿件“转换效率98%”物理指标张冠李戴拦截
        bad_metric = json.loads(json.dumps(l5_base))
        bad_metric["specification"]["summary_of_invention"] = ["本发明提供一种控制电路，样机实测转换效率为98%。"]
        bad_metric["data_provenance"] = [{"parameter": "转换效率", "value": "98%", "source": "inventor_raw", "confirmed": True, "origin_quote": "样机的良品率为98%。"}]
        r_metric, _, _ = build_l5("bad_metric", bad_metric)
        check(r_metric.returncode == 2 and "张冠李戴" in r_metric.stderr, "反例 5.4：良品率 98% 冒充实测转换效率 98% 触发语义阻断 (rc=2)")

        # 5.5 原始证据 10mΩ（毫欧）被篡改为 10MΩ（兆欧）大小写量级拦截
        bad_mega = json.loads(json.dumps(l5_base))
        bad_mega["specification"]["detailed_description"].append("阻值为10MΩ。")
        bad_mega["data_provenance"] = [{"parameter": "阻值", "value": "10MΩ", "source": "inventor_raw", "confirmed": True, "origin_quote": "阻值为10MΩ。"}]
        r_mega, _, _ = build_l5("bad_mega", bad_mega)
        check(r_mega.returncode == 2, "反例 5.5：原始证据 10mΩ 篡改为 10MΩ（相差10亿倍）精准阻断 (rc=2)")

        # 5.6 虚构对比文件 CN000000000B + example.invalid 自标 verified_fulltext=True 拦截
        bad_ref = {
            **l5_base,
            "prior_art_analysis": {
                "references": [{"pub_number": "CN000000000B", "source_url": "https://example.invalid/missing", "verified_fulltext": True}]
            },
        }
        r_ref, _, _ = build_l5("bad_ref", bad_ref)
        check(r_ref.returncode == 2 and "CN000000000B" in r_ref.stderr, "反例 5.6：虚构对比专利号与无效域名自证核验被阻断 (rc=2)")

        # 5.7 首轮 review 发出待答 🔴 批注后立即跑非 strict lint 必须放行（无首轮自锁冲突）
        l5_review_spec = json.loads(json.dumps(l5_base))
        l5_review_spec["comments"] = [{
            "section": "claims",
            "anchor_text": "栅极连接",
            "severity": "blocker",
            "text": "🔴 [法定缺陷/必答] 请确认控制器是否确实与开关管栅极连接。",
        }]
        l5_st = os.path.join(l5_dir, "round_state.json")
        r_rev, rev_jp, rev_dp = build_l5("r1_review", l5_review_spec, mode="review", st=l5_st)
        l_rev = run_cli([sys.executable, LINT_PY, rev_dp, "--type", "invention", "--spec", rev_jp, "--state", l5_st, "--evidence", l5_raw])
        check(r_rev.returncode == 0 and l_rev.returncode == 0, "反例 5.7：首轮发出待答 🔴 批注审校稿正常通过非 strict 质检 (rc=0)")

        # 5.8 发明人明确回复“不能确认，尚未测试，请勿定稿。”必须硬阻断！
        neg_reply_dp = os.path.join(l5_dir, "neg_reply.docx")
        inject_inventor_reply_into_docx(rev_dp, neg_reply_dp, "不能确认，尚未测试，请勿定稿。")
        r_neg, _, _ = build_l5("neg_clean", l5_base, mode="clean", ev=(l5_raw, neg_reply_dp), st=l5_st)
        check(r_neg.returncode == 2 and "HOLD_REQUESTED" in r_neg.stderr, "反例 5.8：发明人回复‘尚未测试，请勿定稿’触发 HOLD_REQUESTED 阻断 (rc=2)")

        # 5.9 显式传入不存在的状态文件 + 重发空批注审校稿均无法洗白历史 OPEN 阻塞项
        r_lost, _, _ = build_l5("lost_state", l5_base, mode="clean", ev=(l5_raw, rev_dp), st=os.path.join(l5_dir, "nonexistent.json"))
        check(r_lost.returncode == 2, "反例 5.9：显式传入不存在的状态锁文件企图逃逸被阻断 (rc=2)")

        r_sec_rev, _, _ = build_l5("r2_empty_review", l5_base, mode="review", st=l5_st)
        r_refresh, _, _ = build_l5("refresh_clean", l5_base, mode="clean", ev=(l5_raw, rev_dp), st=l5_st)
        check(r_sec_rev.returncode == 0 and r_refresh.returncode == 2, "反例 5.10：重发无批注审校稿无法覆盖清除历史未决 🔴 阻塞项 (rc=2)")

        # 5.11 检索词保密脱敏检查：拦截粘贴交底书私密参数长句
        q_bad = run_cli([sys.executable, VERIFY_PA_PY, "--check-query", "我司样机实测R_sense为10mΩ且PWM频率100kHz下转换效率91.5%的主动均衡电路"])
        q_good = run_cli([sys.executable, VERIFY_PA_PY, "--check-query", "双向反激 电池主动均衡 硬件过流锁存 H02J7/00"])
        check(q_bad.returncode == 2 and q_good.returncode == 0, "反例 5.11：联网检索保密脱敏检查器精准拦截含内部实测多参数长句 (rc=2)")

    print("\n" + "=" * 68)
    if failures:
        print(f"❌ 回归套件失败：共 {len(failures)} 项未通过！")
        for f_msg in failures:
            print(f"  - {f_msg}")
        raise SystemExit(1)
    print("✅ 五层回归测试（7件真实授权专利 + 结构化消歧 + 红队防绕过 + 多轮闭环 + 11项深层审计反例）全部通过！")


if __name__ == "__main__":
    main()
