"""
numeric_and_provenance.py
权利要求数值区间比对（QC-11）+ 大小写敏感工程单位解析 + 参数指标语义绑定防张冠李戴 + 多状态批注账本核验（QC-17）。

v3.0 核心修复：
1. 严格区分工程单位 SI 词头大小写：mΩ（毫欧, 10^-3）!= MΩ（兆欧, 10^6），mV != MV，mA != MA，mW != MW，原文比对保留大小写；
2. 参数指标语义与数据性质绑定：提取数值修饰的物理指标词根与数据性质（实测 vs 目标/预期），拦截“良品率 98% -> 实测转换效率 98%”及“目标 98% -> 实测 98%”；
3. 批注多状态机（OPEN / HOLD_REQUESTED / NEEDS_CLARIFICATION / REJECTED / VERIFIED）：
   - 发明人回复“不能确认 / 尚未测试 / 不知道 / 请勿定稿 / 不对”时，严禁解除 🔴 阻塞；
   - 首轮审校稿（review 模式）允许当前已写入 Word 批注的 OPEN 问题发出待答，不误报阻断；
   - 废弃“某份文档不含原段落哈希即视为已修改”漏洞，防止同时传入原始交底 DOCX 与未回复审校稿绕过状态锁；
   - 显式传入不存在的 --state 文件直接阻断；
4. 独立现有技术核验校验：拦截 CN000000000B、example.invalid 等虚构专利号与无效域名及无引文的伪造 verified_fulltext。
"""

import hashlib
import json
import os
import re
from urllib.parse import urlparse
from .terminology_rules import strip_leading_func_words

APPROVED_PROVENANCE_SOURCES = {
    "inventor_raw",
    "inventor_confirmed",
    "prior_art_citation",
    "circuit_theoretical_derivation_confirmed",
}

# 1. 大小写绝对敏感的 SI 单位映射（严禁将 M 降为 m！）
CASE_SENSITIVE_UNITS = {
    "mΩ": "mΩ", "MΩ": "MΩ",
    "mohm": "mΩ", "Mohm": "MΩ", "MOHM": "MΩ",
    "mV": "mV", "MV": "MV",
    "mA": "mA", "MA": "MA",
    "mW": "mW", "MW": "MW",
    "mF": "mF", "MF": "MF",
    "mH": "mH", "MH": "MH",
    "mHz": "mHz", "MHz": "MHz",
}

# 2. 大小写无关的单位归一映射
CASE_INSENSITIVE_UNITS = {
    "um": "μm", "μm": "μm",
    "uv": "μV", "μv": "μV",
    "ua": "μA", "μa": "μA",
    "uf": "μF", "μf": "μF",
    "uh": "μH", "μh": "μH",
    "us": "μs", "μs": "μs",
    "ul": "μL", "μl": "μL",
    "ohm": "Ω", "ω": "Ω", "Ω": "Ω", "欧姆": "Ω", "欧": "Ω",
    "kohm": "kΩ", "kω": "kΩ", "kΩ": "kΩ", "千欧": "kΩ",
    "毫欧": "mΩ", "兆欧": "MΩ",
    "khz": "kHz", "ghz": "GHz", "hz": "Hz",
    "kv": "kV", "v": "V", "伏": "V",
    "ka": "kA", "a": "A", "安": "A",
    "kw": "kW", "w": "W", "瓦": "W",
    "pf": "pF", "nf": "nF",
    "nh": "nH",
    "mm": "mm", "cm": "cm", "nm": "nm", "km": "km",
    "mg": "mg", "kg": "kg", "g": "g", "克": "g",
    "ml": "mL", "毫升": "mL",
    "mpa": "MPa", "kpa": "kPa", "gpa": "GPa", "pa": "Pa",
    "dbm": "dBm", "dbc": "dBc", "db": "dB",
    "mah": "mAh", "ah": "Ah", "kwh": "kWh", "wh": "Wh",
    "wt%": "wt%", "mol%": "mol%", "vol%": "vol%", "%": "%",
    "ppm/℃": "ppm/℃", "%/℃": "%/℃", "ppm": "ppm", "ppb": "ppb",
    "r/min": "rpm", "rpm": "rpm",
    "g/ml": "g/mL",
    "v/μs": "V/μs", "v/us": "V/μs",
    "gbps": "Gbps", "mbps": "Mbps", "kbps": "kbps", "bps": "bps",
    "min": "min", "分钟": "min",
    "ms": "ms", "ns": "ns",
    "h": "h", "小时": "h",
    "s": "s", "秒": "s",
    "℃": "℃", "°c": "℃",
    "°": "°", "度": "°",
    "倍": "倍",
    "重量份": "重量份", "体积份": "体积份",
}

# 注意：不使用 re.IGNORECASE，显式列出常见拼写变体，彻底保护 mΩ vs MΩ 等大小写词头
UNIT_PATTERN_STR = (
    r"(?:ppm/℃|%/℃|wt%|WT%|mol%|vol%|r/min|g/mL|g/ml|V/μs|V/us|Gbps|Mbps|kbps|kWh|KWH|mAh|MAH|dBm|DBM|dBc|"
    r"kohm|KOHM|Mohm|MOHM|mohm|GPa|MPa|kPa|KPA|GHz|GHZ|MHz|MHZ|mHz|kHz|KHZ|Hz|HZ|ppm|PPM|ppb|PPB|rpm|RPM|bps|"
    r"欧姆|千欧|毫欧|兆欧|分钟|小时|毫升|重量份|体积份|"
    r"MΩ|kΩ|KΩ|mΩ|Ω|ohm|OHM|kV|KV|MV|mV|uV|μV|kA|KA|MA|mA|uA|μA|kW|KW|MW|mW|MF|mF|uF|μF|nF|pF|MH|mH|uH|μH|nH|"
    r"km|KM|cm|CM|mm|MM|μm|um|nm|NM|kg|KG|mg|MG|mL|ml|ML|uL|μL|ms|us|μs|ns|min|MIN|Pa|PA|dB|DB|Wh|Ah|°C|°c|℃|%|°|倍|"
    r"V|A|W|g|h|s|欧|伏|安|瓦|克|秒)"
)

STRUCTURED_RANGE_RE = re.compile(
    rf"(?<![A-Za-z0-9_\.])(\-?\d+(?:\.\d+)?)\s*({UNIT_PATTERN_STR})?\s*(?:~|～|\-|—|至|到)\s*(\-?\d+(?:\.\d+)?)\s*({UNIT_PATTERN_STR})(?![A-Za-z0-9_])"
)

STRUCTURED_RATIO_RE = re.compile(
    r"(?<![A-Za-z0-9_:\.：])(\d+(?:\.\d+)?)\s*[:：]\s*(\d+(?:\.\d+)?)(?![0-9A-Za-z_:\.：]|[\u4e00-\u9fa5])"
)

STRUCTURED_POINT_RE = re.compile(
    rf"(?<![A-Za-z0-9_\.])(\-?\d+(?:\.\d+)?)\s*({UNIT_PATTERN_STR})(?![A-Za-z0-9_])"
)

METRIC_SYNONYM_GROUPS = [
    {"电阻", "阻值", "内阻", "阻抗"},
    {"频率", "开关频率", "工作频率", "载波频率"},
    {"电压", "电位", "压差", "幅值", "供电电压"},
    {"电流", "峰值电流", "工作电流", "过流", "流值"},
    {"效率", "转换效率", "均衡效率", "能量转换效率", "均衡转换效率", "传输效率"},
    {"良品率", "良率", "合格率", "成品率"},
    {"误差", "偏差", "精度", "容差"},
    {"温度", "炉温", "油温", "室温", "温升", "工作温度"},
    {"时间", "时长", "死区时间", "静置时间", "搅拌时间"},
    {"厚度", "层厚", "膜厚", "间隙"},
    {"间距", "中心间距", "距离", "节距", "孔距"},
    {"浓度", "含量", "质量分数", "重量份", "配比"},
    {"匝数比", "变比", "匝比"},
]

VALID_PATENT_PUB_RE = re.compile(
    r"^(?:CN[123]\d{6,11}[ABUY]|US\d{6,11}[A-Z]\d?|EP\d{6,10}[A-Z]\d?|WO\d{6,12}[A-Z]\d?|JP[A-Z0-9]{7,13})$"
)
TRUSTED_PATENT_DOMAINS = (
    "patents.google.com",
    "cnipa.gov.cn",
    "espacenet.com",
    "lens.org",
    "wipo.int",
    "uspto.gov",
    "epo.org",
    "ieee.org",
    "cnki.net",
    "wanfangdata.com.cn",
)
FORBIDDEN_BOGUS_HOSTS = (".invalid", ".test", ".localhost", "example.com", "example.org", "example.net")


def canon_unit(u: str) -> str:
    if not u:
        return ""
    s = u.strip()
    if s in CASE_SENSITIVE_UNITS:
        return CASE_SENSITIVE_UNITS[s]
    if s in CASE_INSENSITIVE_UNITS:
        return CASE_INSENSITIVE_UNITS[s]
    return CASE_INSENSITIVE_UNITS.get(s.lower(), s)


def extract_metric_context(full_text: str, pos: int):
    """提取数值前紧邻的物理参数指标名称（如‘良品率’‘转换效率’‘阻值’）与数据性质（measured | target | general）"""
    window = full_text[max(0, pos - 32) : pos]
    clauses = re.split(r"[。；！？\n，、]", window)
    local = clauses[-1].strip() if clauses else ""

    nature = "general"
    if re.search(r"目标|预期|期望|计划|拟达|理论极限|设计指标", local):
        nature = "target"
    elif re.search(r"实测|测得|测出|测试表明|实验表明|实测值", local):
        nature = "measured"

    # 剥离末尾连接动词/比较词
    m_str = re.sub(
        r"(?:为|是|达|达到|可达|提升至|提高至|降低至|下降至|控制在|设定为|设为|定为|调在|取值为|取值|用的是|采用|取|用|"
        r"介于|小于|大于|等于|不大于|不小于|不超过|不低于|高于|低于|约|：|:|=)+\s*$",
        "",
        local,
    ).strip()
    # 剥离主语及实验套话前缀
    m_str = re.sub(
        r"^(?:本发明|本实用新型|本申请|本实施例|实施例\d*|对比例\d*|样机|样板|目前|其中|此时|该|所述|其|且|"
        r"实测|测得|测出来|设计|目标|预期|理论|仿真|下限|上限|中值|标称)+",
        "",
        m_str,
    ).strip()
    if "的" in m_str:
        tail = m_str.split("的")[-1].strip()
        if len(re.sub(r"[^\u4e00-\u9fa5]", "", tail)) >= 2:
            m_str = tail
    # 再次剥离残留的动词、连词与测试动作套话，仅保留真正的物理量指标名词（避免把“输出100kHz”“测试采用100kHz”“取5mΩ和80kHz”中的动词“输出/测试/取和”误当成物理指标名）
    m_str = re.sub(r"[\d\.]+(?:mΩ|MΩ|kΩ|Ω|kHz|MHz|Hz|mA|A|mV|V|%)", " ", m_str)
    m_str = re.sub(
        r"(?:样机|样板|实测|测得|目标|预期|设计|理论|仿真|标称|测试|试验|实验|输出|输入|产生|提供|驱动|发送|接收|采用|选用|使用|取|和|与|及|或|并)+",
        "",
        m_str,
    ).strip()
    cn_metric = re.sub(r"[^\u4e00-\u9fa5]", "", m_str)
    if len(cn_metric) > 8:
        cn_metric = cn_metric[-8:]
    return cn_metric, nature


def metrics_are_compatible(draft_metric: str, draft_nature: str, quote_metric: str, quote_nature: str):
    """
    判断稿件中的数值修饰对象与原始证据中的数值修饰对象在物理语义与数据性质上是否相容。
    返回: (ok: bool, err_reason: str)
    """
    if quote_nature == "target" and draft_nature == "measured":
        return False, f"数据性质篡改（原始证据为「目标/预期值」，稿件篡改为「实测数据」）"

    if len(draft_metric) < 2 or len(quote_metric) < 2:
        return True, ""

    if draft_metric in quote_metric or quote_metric in draft_metric:
        return True, ""

    for grp in METRIC_SYNONYM_GROUPS:
        d_in = any(g in draft_metric for g in grp)
        q_in = any(g in quote_metric for g in grp)
        if d_in and q_in:
            # 注意防止“效率”误匹配“良品率”——检查是否分属互斥组
            return True, ""

    # 提取 2 字词根交集（排除纯单字尾缀）
    d_bigrams = {draft_metric[i : i + 2] for i in range(len(draft_metric) - 1)}
    q_bigrams = {quote_metric[i : i + 2] for i in range(len(quote_metric) - 1)}
    if d_bigrams & q_bigrams:
        return True, ""

    return False, f"物理指标张冠李戴（原始证据中为「{quote_metric}」，稿件中却写为「{draft_metric}」）"


def extract_structured_quantities(text: str) -> list:
    """
    提取全部结构化定量数值元组及上下文物理指标名称、数据性质。
    """
    if not text:
        return []
    cleaned = re.sub(r"【[^】]*(?:待|此处)[^】]*】|\[[^\]]*(?:待|占位)[^\]]*\]", " ", text)
    cleaned = re.sub(r"\b(?:CN|US|EP|WO|JP)\d+[A-Z0-9]*\b", " ", cleaned)

    consumed_spans = []
    results = []

    def overlaps(s: int, e: int) -> bool:
        return any(not (e <= cs or s >= ce) for cs, ce in consumed_spans)

    for m in STRUCTURED_RANGE_RE.finditer(cleaned):
        u1 = canon_unit(m.group(2) or "")
        u2 = canon_unit(m.group(4))
        if u1 and u1 != u2:
            continue
        low_v, high_v = float(m.group(1)), float(m.group(3))
        consumed_spans.append((m.start(), m.end()))
        metric, nature = extract_metric_context(cleaned, m.start())
        tup = ("range", round(low_v, 6), round(high_v, 6), u2)
        results.append({"tuple": tup, "display": f"{m.group(1)}~{m.group(3)}{u2}", "metric": metric, "nature": nature})

    for m in STRUCTURED_RATIO_RE.finditer(cleaned):
        if overlaps(m.start(), m.end()):
            continue
        a_v, b_v = float(m.group(1)), float(m.group(2))
        consumed_spans.append((m.start(), m.end()))
        metric, nature = extract_metric_context(cleaned, m.start())
        tup = ("ratio", round(a_v, 6), round(b_v, 6), ":")
        results.append({"tuple": tup, "display": f"{m.group(1)}:{m.group(2)}", "metric": metric, "nature": nature})

    for m in STRUCTURED_POINT_RE.finditer(cleaned):
        if overlaps(m.start(), m.end()):
            continue
        val = float(m.group(1))
        u_can = canon_unit(m.group(2))
        before4 = cleaned[max(0, m.start() - 4) : m.start()]
        if u_can in ("A", "V", "W", "s", "h", "g") and re.search(r"(?:图|标号|标记|引脚|管脚|步骤|实施例|对比例)\s*$", before4):
            continue
        consumed_spans.append((m.start(), m.end()))
        metric, nature = extract_metric_context(cleaned, m.start())
        tup = ("point", round(val, 6), u_can)
        results.append({"tuple": tup, "display": f"{m.group(1)}{u_can}", "metric": metric, "nature": nature})

    return results


def normalize_for_quote_match(s: str) -> str:
    """
    归一化空白与全半角标点，但【严格保留英文字母大小写】，确保 10mΩ 与 10MΩ 绝不混淆！
    """
    if not s:
        return ""
    trans = str.maketrans({
        "：": ":", "；": ";", "，": ",", "（": "(", "）": ")",
        "～": "~", "—": "-", "－": "-", "“": '"', "”": '"', "‘": "'", "’": "'",
    })
    s = s.translate(trans)
    s = re.sub(r"\s+", "", s)
    return s.strip("。.!！?？,，;；")


def para_sha256(s: str) -> str:
    return hashlib.sha256(normalize_for_quote_match(s).encode("utf-8")).hexdigest()[:16]


def classify_inventor_reply_intent(reply_text: str) -> tuple:
    """
    对发明人批注回复做语义意图状态判定：
    返回: (status, reason)
    status in {'OPEN', 'HOLD_REQUESTED', 'NEEDS_CLARIFICATION', 'REJECTED', 'VERIFIED'}
    """
    t = (reply_text or "").strip()
    if not t:
        return ("OPEN", "未收到任何批注回复")

    if re.search(r"请勿定稿|不要定稿|暂不定稿|先不定稿|切勿定稿|不能定稿|不可定稿|暂停定稿|不要提交|暂不提交|先别定稿|暂缓定稿", t):
        return ("HOLD_REQUESTED", f"发明人明确要求暂勿定稿 («{t[:50]}»)")

    has_uncertainty = bool(
        re.search(r"不能确认|无法确认|不确定|尚不确定|不清楚|不知道|尚未测试|还没测|未测试|待测试|待测|待确认|待核实|没测完|尚未核实|暂不清楚", t)
    )
    has_explicit_prune_action = bool(re.search(r"直接删|请删除|删掉|去掉|取消该|仅保留|只保留|改为", t))
    if has_uncertainty and not has_explicit_prune_action:
        return ("NEEDS_CLARIFICATION", f"发明人回复表示尚未确认或尚未测试 («{t[:50]}»)")

    if re.search(r"写错了|完全不对|方案不对|不能实现|无法实现|根本没有|并非如此", t) and not has_explicit_prune_action:
        return ("REJECTED", f"发明人否定了原技术表述且未给出替代定稿确认 («{t[:50]}»)")

    return ("VERIFIED", "发明人已给出有效确认回复")


def load_trusted_inventor_evidence(evidence_paths: list, ai_authors: set = None, ai_para_hashes: set = None):
    """
    从外部证据文件提取可信发明人语料、批注回复线程及未回复的 🔴 阻塞线程。
    """
    ai_authors = {a.strip().lower() for a in (ai_authors or {"专利代理评审ai", "ai"}) if a}
    ai_para_hashes = set(ai_para_hashes or set())

    trusted_chunks = []
    replied_threads = []
    unanswered_ai_blockers_in_docs = []

    def is_ai_comment_msg(author: str, text: str, is_reply: bool) -> bool:
        t = (text or "").strip()
        a = (author or "").strip().lower()
        if t.startswith(("🔴", "🟡", "🟢")):
            return True
        if not is_reply and a in ai_authors:
            return True
        return False

    def ingest_parsed_doc(parsed_obj: dict, source_file: str):
        has_ai_root_comments = False
        for th in parsed_obj.get("comment_threads") or []:
            msgs = th.get("messages") or []
            root_txt = msgs[0].get("text", "") if msgs else ""
            if any(is_ai_comment_msg(m.get("author", ""), m.get("text", ""), m.get("is_reply", False)) for m in msgs):
                has_ai_root_comments = True
            inv_replies = [
                m for m in msgs
                if not is_ai_comment_msg(m.get("author", ""), m.get("text", ""), m.get("is_reply", False))
            ]
            is_red_blocker = ("🔴" in root_txt) or ("法定缺陷" in root_txt) or ("必答" in root_txt)
            if inv_replies:
                replied_threads.append({
                    "file": source_file,
                    "anchor_text": th.get("anchor_text", ""),
                    "context_paragraph": th.get("context_paragraph", ""),
                    "root_text": root_txt,
                    "replies": [r.get("text", "") for r in inv_replies],
                })
                for r in inv_replies:
                    trusted_chunks.append(r.get("text", ""))
            elif is_red_blocker:
                unanswered_ai_blockers_in_docs.append({
                    "file": os.path.basename(source_file),
                    "root_text": root_txt,
                    "anchor_text": th.get("anchor_text", ""),
                })

        for tc in parsed_obj.get("tracked_changes") or []:
            if tc.get("type") == "insert" and (tc.get("author") or "").strip().lower() not in ai_authors:
                trusted_chunks.append(tc.get("text", ""))

        for para in parsed_obj.get("paragraphs") or []:
            ptxt = (para.get("text") or "").strip()
            if not ptxt:
                continue
            ph = para_sha256(ptxt)
            if ai_para_hashes:
                if ph not in ai_para_hashes and not has_ai_root_comments:
                    trusted_chunks.append(ptxt)
                elif ph not in ai_para_hashes and has_ai_root_comments:
                    # 发明人在审校稿上直接改写的新段落
                    trusted_chunks.append(ptxt)
            elif not has_ai_root_comments:
                trusted_chunks.append(ptxt)

    for p in evidence_paths or []:
        if not os.path.isfile(p):
            raise FileNotFoundError(f"未找到指定的外部证据文件: {p}")
        ext = os.path.splitext(p)[1].lower()
        if ext in (".txt", ".md"):
            with open(p, "r", encoding="utf-8") as f:
                trusted_chunks.append(f.read())
        elif ext == ".json":
            with open(p, "r", encoding="utf-8") as f:
                ingest_parsed_doc(json.load(f), p)
        elif ext == ".docx":
            scripts_dir = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
            import importlib.util
            spec_mod = importlib.util.spec_from_file_location(
                "parse_docx_feedback", os.path.join(scripts_dir, "parse_docx_feedback.py")
            )
            mod = importlib.util.module_from_spec(spec_mod)
            spec_mod.loader.exec_module(mod)
            ingest_parsed_doc(mod.parse_single_docx(p, None), p)
        else:
            with open(p, "r", encoding="utf-8", errors="ignore") as f:
                trusted_chunks.append(f.read())

    norm_corpus = normalize_for_quote_match("\n".join(trusted_chunks))
    return norm_corpus, replied_threads, unanswered_ai_blockers_in_docs


def validate_prior_art_references(spec: dict, strict: bool, errors: list, warnings: list):
    """校验现有技术检索记录的真实性，拦截 CN000000000B / example.invalid 等虚构自证"""
    if not spec:
        return
    pa = spec.get("prior_art_analysis")
    if not pa:
        return
    if not isinstance(pa, dict):
        errors.append("[QC-17/检索格式错误] prior_art_analysis 必须为 JSON 对象！")
        return

    for r_idx, ref in enumerate(pa.get("references") or [], 1):
        pub_no = str(ref.get("pub_number") or "").strip().upper()
        s_url = str(ref.get("source_url") or "").strip()
        title = str(ref.get("title") or "").strip()
        v_quote = str(ref.get("verified_quote") or "").strip()
        verified_ft = bool(ref.get("verified_fulltext", False))

        # 1. 公开号格式与全零假号核查
        if pub_no:
            if re.match(r"^(?:CN|US|EP|WO|JP)", pub_no):
                if not VALID_PATENT_PUB_RE.match(pub_no) or re.search(r"0{6,}", pub_no):
                    errors.append(f"[QC-17/虚构对比文献阻断] 对比文献 D{r_idx} 的专利号 '{pub_no}' 格式非法或疑似虚构假号！")

        # 2. URL 域名合法性核查
        if s_url:
            parsed_u = urlparse(s_url)
            host = (parsed_u.hostname or "").lower()
            if parsed_u.scheme == "file":
                local_p = parsed_u.path
                if not os.path.isfile(local_p):
                    errors.append(f"[QC-17/对比文献路径无效] 对比文献 D{r_idx} 指向的本地文件不存在: {local_p}")
            elif parsed_u.scheme in ("http", "https"):
                if not host or any(host == bh.lstrip(".") or host.endswith(bh) for bh in FORBIDDEN_BOGUS_HOSTS):
                    errors.append(f"[QC-17/虚构对比文献阻断] 对比文献 D{r_idx} 使用了无效或测试保留域名 '{s_url}'！")
                elif not any(host == td or host.endswith("." + td) for td in TRUSTED_PATENT_DOMAINS):
                    warnings.append(f"[QC-17/检索来源复核] 对比文献 D{r_idx} 链接域名 '{host}' 非主流官方专利数据库，请人工核对原文。")
            else:
                errors.append(f"[QC-17/对比文献链接无效] 对比文献 D{r_idx} 的 source_url '{s_url}' 协议非法！")

        # 3. 声称 verified_fulltext=True 时必须具备原文标题与权利要求核验引文
        if verified_ft:
            if not s_url or not title or len(v_quote) < 10:
                errors.append(
                    f"[QC-17/伪造核验状态阻断] 对比文献 D{r_idx} ({pub_no or '未命名'}) 被标记为 verified_fulltext=true，"
                    f"但缺少可追溯的标题 title、source_url 或长度>=10字的权利要求原文摘录 verified_quote（严禁模型空口自证已核验）！"
                )
        elif pub_no:
            msg = f"[QC-17/检索未核验] 对比文献 D{r_idx} ({pub_no}) 尚未完成原文核验 (verified_fulltext!=true)，请调用 verify_prior_art.py 核实原文。"
            if strict:
                errors.append(msg)
            else:
                warnings.append(msg)


def verify_provenance_and_state(
    spec: dict,
    full_doc_text: str,
    evidence_paths: list = None,
    state_path: str = None,
    state_explicit: bool = False,
    strict: bool = False,
    active_doc_comment_texts: list = None,
):
    """
    外部证据链、参数语义一致性与多状态批注账本总核查器。
    """
    errors = []
    warnings = []
    active_doc_comment_texts = active_doc_comment_texts or []
    norm_active_comments = [normalize_for_quote_match(c) for c in active_doc_comment_texts]

    # 0. 若调用方在定稿严格模式下显式传入了 --state 路径，但该状态文件并不存在 -> 直接阻断！
    state_obj = None
    if state_path:
        if os.path.isfile(state_path):
            with open(state_path, "r", encoding="utf-8") as f:
                state_obj = json.load(f)
        elif state_explicit and strict:
            errors.append(f"[QC-17/状态锁缺失阻断] 显式指定的状态文件不存在: {state_path}（禁止在丢失跨轮次状态账本的情况下签发清洁稿）！")

    ai_authors = {"专利代理评审ai", "ai"}
    if spec and spec.get("comment_author"):
        ai_authors.add(str(spec["comment_author"]).strip().lower())
    ai_para_hashes = set((state_obj or {}).get("ai_paragraph_hashes") or [])

    norm_evidence_corpus = ""
    replied_threads = []
    unanswered_doc_blockers = []
    if evidence_paths:
        try:
            norm_evidence_corpus, replied_threads, unanswered_doc_blockers = load_trusted_inventor_evidence(
                evidence_paths, ai_authors=ai_authors, ai_para_hashes=ai_para_hashes
            )
        except Exception as exc:
            errors.append(f"[QC-17] 读取外部证据文件失败: {exc}")
            return errors, warnings

    # 1. 多状态跨轮次 🔴 阻塞账本校验
    prior_blockers = (state_obj or {}).get("unresolved_blockers") or []
    for blk in prior_blockers:
        if blk.get("status") == "VERIFIED":
            continue
        b_txt = blk.get("text", "")
        b_anchor = blk.get("anchor_text", "")
        norm_b_head = normalize_for_quote_match(b_txt[:28])
        norm_b_anchor = normalize_for_quote_match(b_anchor)

        # 非严格模式（审校阶段）：如果该 OPEN 阻塞批注正完整挂载在当前审校 .docx 的批注气泡中等待发明人回复，属于正常审校出稿！
        if not strict:
            still_mounted_in_review_docx = any(norm_b_head and norm_b_head in ac for ac in norm_active_comments)
            if still_mounted_in_review_docx:
                continue
            else:
                warnings.append(
                    f"[QC-17/状态继承提示] 历史未决 🔴 阻塞项 «{b_txt[:45]}...» 未出现在本轮审校稿批注气泡中，状态账本已强制保留其 OPEN 状态直至发明人明确回复。"
                )
                continue

        # 严格定稿模式（clean / --strict）：必须找到发明人针对该批注的明确回复，且回复意图必须为 VERIFIED！
        if not evidence_paths:
            errors.append(
                f"[QC-17/状态锁阻断] 状态账本存在未决 🔴 阻塞项 «{b_txt[:45]}...»，必须提供发明人批注回复证据 (--evidence)！"
            )
            continue

        matched_replies = []
        for rt in replied_threads:
            rt_root_norm = normalize_for_quote_match(rt.get("root_text", ""))
            rt_anc_norm = normalize_for_quote_match(rt.get("anchor_text", ""))
            if (norm_b_head and norm_b_head in rt_root_norm) or (norm_b_anchor and len(norm_b_anchor) >= 4 and norm_b_anchor in rt_anc_norm):
                matched_replies.extend(rt.get("replies") or [])

        if not matched_replies:
            errors.append(
                f"[QC-17/状态锁阻断] 上一轮 🔴 法定缺陷批注 «{b_txt[:55]}...» 未在发明人反馈文档中收到批注回复（状态: OPEN），严禁定稿放行！"
            )
        else:
            combined_reply = " / ".join(matched_replies)
            r_status, r_reason = classify_inventor_reply_intent(combined_reply)
            if r_status != "VERIFIED":
                errors.append(
                    f"[QC-17/批注状态未闭环 ({r_status})] 针对 🔴 批注 «{b_txt[:36]}...»，{r_reason}，严禁解除阻塞签发清洁稿！"
                )

    # 额外防护：即便状态文件被外部篡改或换路径，若 --evidence 传入的任一审校 .docx 本身含有未获任何后续回复的 🔴 批注，同样在定稿模式拦截！
    if strict and unanswered_doc_blockers:
        for ub in unanswered_doc_blockers:
            ub_head = normalize_for_quote_match(ub["root_text"][:28])
            answered_later = any(
                ub_head and ub_head in normalize_for_quote_match(rt.get("root_text", ""))
                for rt in replied_threads
            )
            if not answered_later:
                errors.append(
                    f"[QC-17/未回复证据阻断] 传入的证据文档 '{ub['file']}' 中存在未获发明人回复的 🔴 批注 «{ub['root_text'][:48]}...»！"
                )

    # 2. 现有技术对比文献核验检查
    validate_prior_art_references(spec, strict, errors, warnings)

    # 3. 全文结构化数值 + 物理指标语义一致性 + 大小写敏感原文核验
    doc_quantities = extract_structured_quantities(full_doc_text)
    prov_list = spec.get("data_provenance") if spec else None

    if spec is None:
        if doc_quantities:
            sample_disp = ", ".join(x["display"] for x in doc_quantities[:6])
            msg = (
                f"[QC-17] 全文检出 {len(doc_quantities)} 处定量数值（如 {sample_disp}），"
                f"未传入 --spec 与 --evidence，无法完成外部原始证据溯源核验！"
            )
            if strict:
                errors.append(msg)
            else:
                warnings.append(msg)
        return errors, warnings

    if prov_list is None:
        msg = (
            f"[QC-17] JSON 缺失必需的 data_provenance 数据溯源字段"
            + (f"（全文含定量参数如 {', '.join(x['display'] for x in doc_quantities[:5])}）！" if doc_quantities else "（即使无定量数值也必须显式声明为 []）！")
        )
        if strict or doc_quantities:
            errors.append(msg)
        else:
            warnings.append(msg)
        return errors, warnings

    if not isinstance(prov_list, list):
        errors.append("[QC-17] data_provenance 必须为列表数组！")
        return errors, warnings

    if doc_quantities and strict and not evidence_paths:
        errors.append(
            f"[QC-17/外部证据缺失] 全文包含定量数值（如 {', '.join(x['display'] for x in doc_quantities[:5])}），"
            f"在定稿严格模式下必须传入 --evidence <原始交底书/发明人回复稿> 进行原文比对！"
        )

    # verified_facts_by_tuple[tup] = list of {'metric': str, 'nature': str, 'quote': str}
    verified_facts_by_tuple = {}

    for idx, item in enumerate(prov_list, 1):
        val_desc = str(item.get("value") or item.get("parameter") or f"项#{idx}")
        param_decl = str(item.get("parameter") or "").strip()
        src = str(item.get("source") or "").strip()
        confirmed = item.get("confirmed", src in APPROVED_PROVENANCE_SOURCES)
        quote = str(item.get("origin_quote") or "").strip()

        if src not in APPROVED_PROVENANCE_SOURCES or not confirmed:
            msg = f"[QC-17] 数据溯源未确认：参数 '{val_desc}' 来源为 '{src or '空'}' (confirmed={confirmed})！"
            if strict:
                errors.append(msg)
            else:
                warnings.append(msg)
            continue

        if not quote or len(normalize_for_quote_match(quote)) < 3:
            msg = f"[QC-17] 数据溯源项 '{val_desc}' 缺少有效的发明人原文引用 origin_quote！"
            if strict:
                errors.append(msg)
            else:
                warnings.append(msg)
            continue

        if evidence_paths:
            norm_q = normalize_for_quote_match(quote)
            if norm_q not in norm_evidence_corpus:
                errors.append(
                    f"[QC-17/伪造或篡改原文阻断] 溯源项 '{val_desc}' 的 origin_quote «{quote[:60]}» 未在发明人原始证据中找到大小写精确匹配的原文（严禁篡改如 10mΩ->10MΩ 或杜撰原话）！"
                )
                continue

        extract_src = quote if (strict or evidence_paths) else (quote + " " + val_desc)
        for q_item in extract_structured_quantities(extract_src):
            verified_facts_by_tuple.setdefault(q_item["tuple"], []).append({
                "metric": q_item["metric"],
                "nature": q_item["nature"],
                "param_decl": param_decl,
                "quote": quote,
            })

    # 逐一校验专利全文出现的每一处定量数值：不仅数值+大小写单位必须匹配，所修饰的物理参数指标语义也必须匹配！
    untracked_displays = []
    semantic_mismatches = []

    for dq in doc_quantities:
        tup = dq["tuple"]
        disp = dq["display"]
        d_metric = dq["metric"]
        d_nature = dq["nature"]

        cand_facts = verified_facts_by_tuple.get(tup)
        if not cand_facts:
            if disp not in untracked_displays:
                untracked_displays.append(disp)
            continue

        # 检查是否存在至少一条物理语义与数据性质均相容的证据记录
        any_compat = False
        last_reason = ""
        for cf in cand_facts:
            ok, reason = metrics_are_compatible(d_metric, d_nature, cf["metric"], cf["nature"])
            if ok:
                any_compat = True
                break
            last_reason = reason

        if not any_compat and last_reason:
            err_detail = f"数值 '{disp}' {last_reason}"
            if err_detail not in semantic_mismatches:
                semantic_mismatches.append(err_detail)

    if untracked_displays:
        msg = (
            f"[QC-17] 全文（含摘要/发明内容/权利要求/实施方式）存在 {len(untracked_displays)} 处未被发明人原文证据覆盖的定量数值: "
            f"{', '.join(untracked_displays[:10])}！"
        )
        if strict or evidence_paths:
            errors.append(msg)
        else:
            warnings.append(msg)

    for sm_err in semantic_mismatches:
        msg = f"[QC-17/技术事实语义失真] {sm_err}！"
        if strict or evidence_paths:
            errors.append(msg)
        else:
            warnings.append(msg)

    return errors, warnings


def check_ranges_and_embodiments(claims_grouped: list, spec_subs: dict, patent_type: str, errors: list, warnings: list):
    """[QC-11] 权利要求数值范围与实施例点值越界比对（大小写敏感单位！）"""
    for c_str in claims_grouped:
        c_num_m = re.match(r"^(\d+)", c_str.strip())
        c_label = f"权利要求{c_num_m.group(1)}" if c_num_m else "权利要求"
        if "重量份" in c_str and "体积份" in c_str:
            errors.append(
                f"[QC-11] {c_label}同时混用了“重量份”与“体积份”且缺乏密度/量纲转换锚点（应统一为同相态无量纲比或显式写明 g:mL 质量体积比）！"
            )

    detail_paras = [p["text"] for p in spec_subs["具体实施方式"] if p["text"]]
    embodiment_texts = []
    in_comparative = False
    for pt in detail_paras:
        if re.match(r"^对比例\s*\d*", pt):
            in_comparative = True
            continue
        if re.match(r"^实施例\s*\d*", pt):
            in_comparative = False
        elif re.match(r"^(?:性能测试|实验测试|测试结果)", pt):
            in_comparative = True
        if not in_comparative:
            embodiment_texts.append(pt)

    emb_joined = "\n".join(embodiment_texts)
    if not emb_joined:
        return

    range_with_ctx_re = re.compile(
        rf"([\u4e00-\u9fa5]{{2,12}}?)(?:为|是|控制在|介于|范围[为是]|取值[为是]|采用|：|:)?\s*"
        rf"(\d+(?:\.\d+)?)\s*({UNIT_PATTERN_STR})?\s*(?:~|～|\-|—|至|到)\s*(\d+(?:\.\d+)?)\s*({UNIT_PATTERN_STR})(?![A-Za-z])(?!\s*[：:]\s*\d)"
    )

    checked_ranges = set()
    for c_str in claims_grouped:
        c_num_m = re.match(r"^(\d+)", c_str.strip())
        c_label = f"权利要求{c_num_m.group(1)}" if c_num_m else "权利要求"
        for m in range_with_ctx_re.finditer(c_str):
            raw_ctx, low_s, u1_raw, high_s, u2_raw = m.group(1), m.group(2), m.group(3), m.group(4), m.group(5)
            u1_can = canon_unit(u1_raw or "")
            u2_can = canon_unit(u2_raw)
            if u1_can and u1_can != u2_can:
                continue
            low_v, high_v = float(low_s), float(high_s)
            param_key = strip_leading_func_words(raw_ctx)[-4:]
            if len(param_key) < 2:
                continue
            rk = (param_key, low_v, high_v, u2_can)
            if rk in checked_ranges:
                continue
            checked_ranges.add(rk)

            if low_v >= high_v:
                errors.append(f"[QC-11] {c_label}中参数“{param_key}”的数值范围下限 ({low_v}) 大于或等于上限 ({high_v})！")
                continue

            point_vals = []
            pt_re = re.compile(
                rf"{re.escape(param_key)}[^。；\n]{{0,18}}?(?<![0-9.~～\-—至到])(\d+(?:\.\d+)?)\s*(?!(?:\s*({UNIT_PATTERN_STR})?\s*(?:~|～|\-|—|至|到)\s*\d))({UNIT_PATTERN_STR})(?![A-Za-z])"
            )
            for pm in pt_re.finditer(emb_joined):
                pv = float(pm.group(1))
                pu = canon_unit(pm.group(3))
                if pu == u2_can:
                    point_vals.append(pv)

            out_of_bounds = [v for v in point_vals if v < low_v - 1e-9 or v > high_v + 1e-9]
            if out_of_bounds:
                errors.append(
                    f"[QC-11] 实施例中参数“{param_key}”的具体数值 {out_of_bounds} {u2_can} 超出了{c_label}限定的范围 [{low_v}, {high_v}] {u2_can}（改前漏后越界矛盾）！"
                )
            elif patent_type == "invention" and len(set(point_vals)) == 1:
                warnings.append(
                    f"[QC-11] {c_label}限定了“{param_key}”范围 [{low_v}, {high_v}] {u2_can}，但实施例中仅检出单点值 {sorted(set(point_vals))} {u2_can}；实审存在《专利法》第26条第4款范围不支持风险，请人工复核。"
                )
