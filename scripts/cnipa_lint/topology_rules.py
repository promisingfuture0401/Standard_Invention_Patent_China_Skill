"""
topology_rules.py
电子硬件电路与机械连接拓扑一致性检查模块（增强 QC-12 与技术事实库 technical_facts 校验）。

解决痛点：
传统基于“部件名词是否在实施方式出现”的浅层检查，无法发现：
1. 权利要求写“控制器与开关管的栅极连接”，具体实施方式却写“控制器与开关管的栅极不连接”（连接极性矛盾）；
2. 权利要求写“原边绕组与开关管串联”，具体实施方式却写“原边绕组与开关管并联”（串并联拓扑矛盾）；
3. 实用新型转写时，在未经发明人确认的情况下凭空捏造原始交底书中不存在的“硬件比较器/锁存触发器”电路。
"""

import re
from .terminology_rules import strip_leading_func_words

PORT_NAMES = (
    "同相输入端", "反相输入端", "正输入端", "负输入端", "原边绕组", "副边绕组", "初级绕组", "次级绕组",
    "模拟输入引脚", "模拟输入端", "数字输出端", "使能端", "置位端", "复位端", "受控端", "采样端", "基准端", "通信端",
    "输入端", "输出端", "控制端", "反馈端", "供电端", "接地端", "公共端",
    "栅极", "漏极", "源极", "基极", "集电极", "发射极", "阳极", "阴极", "正极", "负极",
    "第一端", "第二端", "一端", "另一端",
)


def clean_entity_and_port(raw_chunk: str):
    """
    将形如 '所述开关管（1）的栅极' 或 '控制器3的输出端' 拆解归一为 (entity, port)。
    """
    s = raw_chunk.strip()
    # 剔除圆括号附图标记（1）或紧贴尾随纯数字位号如 开关管2 / 控制器3
    s = re.sub(r"[（(]\d+[a-zA-Z]?[）)]", "", s)
    s = re.sub(r"([\u4e00-\u9fa5])\d{1,3}(?=的|$)", r"\1", s)
    s = re.sub(r"([\u4e00-\u9fa5])[A-Za-z]{2,10}(?=的|$)", r"\1", s)

    port = ""
    for pn in PORT_NAMES:
        if s.endswith("的" + pn):
            port = pn
            s = s[: -(len(pn) + 1)]
            break
        elif s.endswith(pn) and len(s) - len(pn) >= 2:
            port = pn
            s = s[: -len(pn)]
            break

    # 取最后一个标点或介词之后的核心部件名词
    parts = re.split(r"[，。；：、\s]|(?:包括|设有|其中|如图\d+所示|并且|以及|同时|通过|在|于|将|把|使)", s)
    ent = strip_leading_func_words(parts[-1] if parts else s)
    ent = re.sub(r"[（(]\d+[a-zA-Z]?[）)]", "", ent).strip()
    ent = re.sub(r"([\u4e00-\u9fa5])\d{1,3}$", r"\1", ent).strip()
    return ent, port


def extract_hardware_relations(text: str) -> list:
    """
    从中文电路/结构描述文本中提取二元拓扑连接断言：
    返回 list of dict:
    {'a': str, 'port_a': str, 'b': str, 'port_b': str, 'polarity': 'pos'|'neg', 'kind': 'connect'|'series'|'parallel', 'raw': str}
    """
    if not text:
        return []
    relations = []
    clauses = re.split(r"[。；\n]|，(?=所述|该|其中|同时|并且|还包括)", text)

    # 模式 1: A 与/和 B (不/未/无/并非)? (电连接|连接|相连|相接|耦接|耦合|串联|串接|并联|反并联|断开)
    pat_ab = re.compile(
        r"([\u4e00-\u9fa5A-Za-z0-9（）()]{2,26}?)\s*(?:与|和|同)\s*([\u4e00-\u9fa5A-Za-z0-9（）()]{2,26}?)\s*"
        r"(不|未|无|并非|没有|互不)?\s*(电连接|连接|相连|相接|耦接|耦合|串联|串接|并联|反并联|断开连接|断开)"
    )
    # 模式 2: A (不/未/无)? (电连接至|电连接于|连接至|连接于|电连接|连接|接至|接入|接于|耦接至|耦接于) B
    pat_dir = re.compile(
        r"([\u4e00-\u9fa5A-Za-z0-9（）()]{2,26}?)\s*(不|未|无|并非|没有)?\s*"
        r"(电连接至|电连接于|连接至|连接于|耦接至|耦接于|接至|接入|接于)\s*([\u4e00-\u9fa5A-Za-z0-9（）()]{2,26}?)(?=[，。；、\s]|$)"
    )

    def classify_verb(neg_tok: str, verb: str):
        is_neg = bool(neg_tok) or ("断开" in verb)
        if "串联" in verb or "串接" in verb:
            kind = "series"
        elif "并联" in verb:
            kind = "parallel"
        else:
            kind = "connect"
        return ("neg" if is_neg else "pos"), kind

    for cl in clauses:
        cl_s = cl.strip()
        if not cl_s:
            continue
        for m in pat_ab.finditer(cl_s):
            ent_a, port_a = clean_entity_and_port(m.group(1))
            ent_b, port_b = clean_entity_and_port(m.group(2))
            if len(ent_a) < 2 or len(ent_b) < 2 or ent_a == ent_b:
                continue
            pol, kind = classify_verb(m.group(3) or "", m.group(4))
            relations.append({
                "a": ent_a, "port_a": port_a,
                "b": ent_b, "port_b": port_b,
                "polarity": pol, "kind": kind,
                "raw": m.group(0),
            })

        for m in pat_dir.finditer(cl_s):
            ent_a, port_a = clean_entity_and_port(m.group(1))
            ent_b, port_b = clean_entity_and_port(m.group(4))
            if len(ent_a) < 2 or len(ent_b) < 2 or ent_a == ent_b:
                continue
            pol, kind = classify_verb(m.group(2) or "", m.group(3))
            relations.append({
                "a": ent_a, "port_a": port_a,
                "b": ent_b, "port_b": port_b,
                "polarity": pol, "kind": kind,
                "raw": m.group(0),
            })

    return relations


def entities_match(e1: str, e2: str) -> bool:
    if not e1 or not e2:
        return False
    if e1 == e2:
        return True
    # 允许核心后缀一致且无第一/第二冲突（如“压阻式惠斯通电桥”与“惠斯通电桥”），但禁止“第一开关”匹配“第二开关”
    for ord_tok in ("第一", "第二", "第三", "第四", "原边", "副边", "输入", "输出"):
        if (ord_tok in e1) != (ord_tok in e2):
            return False
    if len(e1) >= 3 and len(e2) >= 3 and (e1.endswith(e2) or e2.endswith(e1)):
        return True
    return False


def ports_compatible(p1: str, p2: str) -> bool:
    if not p1 or not p2:
        return True
    return p1 == p2


def check_hardware_topology_consistency(claims_grouped: list, spec_subs: dict, errors: list, warnings: list):
    """
    [QC-12 拓扑增强] 交叉比对《权利要求书》与《具体实施方式》（排除对比例）中的硬件连接极性与串并联关系。
    """
    claims_txt = "\n".join(claims_grouped)
    detail_paras = [p["text"] for p in spec_subs.get("具体实施方式", []) if p["text"]]
    emb_paras = []
    in_comp = False
    for pt in detail_paras:
        if re.match(r"^对比例\s*\d*", pt):
            in_comp = True
            continue
        if re.match(r"^实施例\s*\d*", pt):
            in_comp = False
        if not in_comp:
            emb_paras.append(pt)
    emb_txt = "\n".join(emb_paras)

    claim_rels = extract_hardware_relations(claims_txt)
    emb_rels = extract_hardware_relations(emb_txt)
    if not claim_rels or not emb_rels:
        return

    reported_pairs = set()
    for cr in claim_rels:
        for er in emb_rels:
            same_dir = (
                entities_match(cr["a"], er["a"]) and entities_match(cr["b"], er["b"])
                and ports_compatible(cr["port_a"], er["port_a"]) and ports_compatible(cr["port_b"], er["port_b"])
            )
            rev_dir = (
                entities_match(cr["a"], er["b"]) and entities_match(cr["b"], er["a"])
                and ports_compatible(cr["port_a"], er["port_b"]) and ports_compatible(cr["port_b"], er["port_a"])
            )
            if not (same_dir or rev_dir):
                continue

            pair_key = tuple(sorted([cr["a"], cr["b"]]))
            if pair_key in reported_pairs:
                continue

            # 1. 连接 vs 不连接/断开 极性直接冲突
            if cr["polarity"] != er["polarity"]:
                reported_pairs.add(pair_key)
                errors.append(
                    f"[QC-12/硬件拓扑矛盾] 权利要求限定 «{cr['raw']}»，但《具体实施方式》却描述为 «{er['raw']}»（连接/断开极性直接冲突）！"
                )
            # 2. 串联 vs 并联 拓扑冲突
            elif cr["polarity"] == "pos" and er["polarity"] == "pos":
                if {cr["kind"], er["kind"]} == {"series", "parallel"}:
                    reported_pairs.add(pair_key)
                    errors.append(
                        f"[QC-12/硬件拓扑矛盾] 权利要求限定 «{cr['raw']}»（{cr['kind']}），但《具体实施方式》却描述为 «{er['raw']}»（{er['kind']}），串并联拓扑前后矛盾！"
                    )
