"""
terminology_rules.py
全局术语/附图标记一致性、实施方式部件闭合、背景技术防自泄与测试结论检查模块（覆盖 QC-10, QC-12, QC-13, QC-14）。
"""

import re
from .claims_rules import INTRINSIC_PART_SUFFIXES, STOP_BOUNDARY_LOOKAHEAD

CONFLICTING_MODIFIER_PREFIXES = (
    ("第一", "第二", "第三", "第四"),
    ("输入", "输出"),
    ("原边", "副边", "初级", "次级"),
    ("正极", "负极", "阳极", "阴极"),
    ("上", "下"),
    ("左", "右"),
    ("内", "外"),
    ("前", "后"),
    ("PNP", "NPN"),
    ("NMOS", "PMOS"),
)


def strip_leading_func_words(name: str) -> str:
    s = name.strip()
    pattern = (
        r"^(?:其特征在于|进一步地|具体地|其中|以及|并且|同时|依次|分别|"
        r"(?:上|内|外|中|下|间|表面|顶部|底部|侧壁|一端|两端)?(?:设置|安装|固定|连接|电连接|耦接|嵌设|布置|集成|覆盖|包覆)的|"
        r"还包括|包括|设有|设置有|设置于|设置在|安装于|安装在|固定于|固定在|连接于|连接至|连接|电连接于|电连接至|电连接|"
        r"接至|接入|接于|接|耦接于|耦接至|耦接|嵌设于|夹持设置于|夹持于|包覆于|覆盖于|贴合于|集成于|位于|串联于|并联于|"
        r"通过|采用|利用|基于|由|将|与|和|或|及|为|是|在|于|从|向|朝|沿|经|"
        r"所述|该|一种|一个|一套|一组|一路|一片|一块|一条|一根|多个|至少一个|若干|相对设置的|相邻的)+"
    )
    prev = None
    while s and s != prev:
        prev = s
        s = re.sub(pattern, "", s).strip()
        if "的" in s and len(s.split("的")[-1]) >= 2:
            s = re.sub(r"^(?:内|外|上|下|中|间|表面|顶部|底部|侧壁|一端|两端)的", "", s).strip()
    return s


def has_conflicting_prefix(short_name: str, long_name: str) -> bool:
    """检查长短后缀名称是否存在互斥修饰前缀（如‘第一电阻’vs‘第二电阻’、‘PNP场效应管’vs‘NPN场效应管’）"""
    s_up, l_up = short_name.upper(), long_name.upper()
    for group in CONFLICTING_MODIFIER_PREFIXES:
        g_up = [x.upper() for x in group]
        s_hits = [x for x in g_up if s_up.startswith(x)]
        l_hits = [x for x in g_up if l_up.startswith(x)]
        if s_hits and l_hits and s_hits[0] != l_hits[0]:
            return True
    return False


def collapse_compatible_component_names(name_dict: dict) -> dict:
    """
    将同一标号下的修饰性同指代短语（如 {'高精度模数转换器', '接至高精度模数转换器', '铝合金材质的屏蔽外壳', '屏蔽外壳'}）
    合并到核心最短后缀部件名，仅保留真正发生术语冲突的异名项（如 '壳体' vs '底座'）。
    """
    if len(name_dict) <= 1:
        return name_dict
    sorted_names = sorted(name_dict.keys(), key=len)
    merged = {}
    for nm in sorted_names:
        matched_canon = None
        for canon in merged:
            if nm.endswith(canon) and not has_conflicting_prefix(canon, nm):
                matched_canon = canon
                break
        if matched_canon:
            merged[matched_canon] |= name_dict[nm]
        else:
            merged[nm] = set(name_dict[nm])
    return merged


def check_terminology_and_numerals(sections: dict, spec_subs: dict, claims_grouped: list, errors: list, warnings: list):
    """
    [QC-10] 全局术语与附图标记一致性检查（保留英文前置修饰如 PNP场效应管 vs NPN场效应管，消除粘连动词误报）
    """
    num_to_names = {}
    name_to_nums = {}
    claim_used_nums = set()

    # 支持部件名前带 PNP/NPN/MOS/5G 等英文数字修饰前缀，以及部件名后带 PCB/MCU 等紧邻缩写
    inline_re = re.compile(
        r"((?:[A-Za-z0-9\-]{1,10})?[\u4e00-\u9fa5]{2,18}(?:[A-Za-z0-9\-]{2,10})?)[（(](\d+[a-zA-Z]?)[）)]"
    )
    split_delim_re = re.compile(
        r"(?:其特征在于|包括|还包括|设有|设置有|设置于|设置在|安装于|安装在|固定于|固定在|"
        r"连接于|连接至|连接|电连接于|电连接至|电连接|接至|接入|接于|耦接于|耦接至|耦接|"
        r"嵌设于|扣合于|夹持于|压接于|贴合于|集成于|位于|穿入|贯穿|串联于|并联于|"
        r"通过|采用|利用|基于|控制|输出|输入|采集|检测|识别|导通|封锁|由|将|与|和|或|及|沿|对|向|从|在|于|为|是|有|无|的|所述|该)"
    )

    brief_txt = "\n".join(p["text"] for p in spec_subs["附图说明"])
    legend_nums = set()
    legend_canonical = {}
    legend_re = re.compile(
        r"(?<![0-9A-Za-z图])(\d+[a-zA-Z]?)\s*[：:—\-、.]\s*((?:[A-Za-z0-9\-]{1,10})?[\u4e00-\u9fa5]{2,16})(?=[；;，,。.\s]|$)"
    )

    def extract_core_component_name(raw_phrase: str, num: str) -> str:
        s = raw_phrase.strip()
        # 去掉末尾附带的纯缩写后缀（如“多层印制电路板PCB” -> “多层印制电路板”），但保留前导类型修饰（如“PNP场效应管”）
        s = re.sub(r"([\u4e00-\u9fa5])[A-Za-z]{2,10}$", r"\1", s)
        canon = legend_canonical.get(num)
        if canon and s.endswith(canon) and not has_conflicting_prefix(canon, s):
            return canon
        parts = [p.strip() for p in split_delim_re.split(s) if p.strip()]
        cand = parts[-1] if parts else strip_leading_func_words(s)
        cand = strip_leading_func_words(cand)
        if canon and cand.endswith(canon) and not has_conflicting_prefix(canon, cand):
            return canon
        return cand

    def record_pair(raw_name: str, num: str, where: str, is_claim: bool = False, is_legend: bool = False):
        clean_n = strip_leading_func_words(raw_name) if is_legend else extract_core_component_name(raw_name, num)
        if len(clean_n) < 2 or clean_n in ("如图", "见图", "附图", "实施例", "对比例", "权利要求", "步骤"):
            return
        num_to_names.setdefault(num, {}).setdefault(clean_n, set()).add(where)
        if is_claim:
            claim_used_nums.add(num)

    for m in legend_re.finditer(brief_txt):
        num, raw_n = m.group(1), m.group(2)
        legend_nums.add(num)
        clean_leg = strip_leading_func_words(raw_n)
        if len(clean_leg) >= 2:
            legend_canonical[num] = clean_leg
            record_pair(clean_leg, num, "附图说明", is_legend=True)

    for cp in claims_grouped:
        for m in inline_re.finditer(cp):
            record_pair(m.group(1), m.group(2), "权利要求书", is_claim=True)

    for p in sections["abstract"]:
        for m in inline_re.finditer(p["text"]):
            record_pair(m.group(1), m.group(2), "说明书摘要")

    for sub_name, plist in spec_subs.items():
        if sub_name == "附图说明":
            continue
        for p in plist:
            for m in inline_re.finditer(p["text"]):
                record_pair(m.group(1), m.group(2), sub_name)

    # 先按后缀兼容归一同一标号的名称，再反建 name_to_nums
    for num in list(num_to_names.keys()):
        collapsed = collapse_compatible_component_names(num_to_names[num])
        num_to_names[num] = collapsed
        for cname, locs in collapsed.items():
            name_to_nums.setdefault(cname, {}).setdefault(num, set()).update(locs)

    for num, nmap in sorted(num_to_names.items(), key=lambda x: x[0]):
        if len(nmap) > 1:
            desc = " vs ".join(f"«{n}»({'/'.join(sorted(locs))})" for n, locs in nmap.items())
            errors.append(f"[QC-10] 附图标记（{num}）在全文对应了多个不同部件名称：{desc}（违反全局术语唯一性）！")

    for name, num_map in sorted(name_to_nums.items(), key=lambda x: x[0]):
        if len(num_map) > 1:
            desc = " vs ".join(f"（{num}）({'/'.join(sorted(locs))})" for num, locs in num_map.items())
            errors.append(f"[QC-10] 同一部件名称 «{name}» 在全文绑定了不同附图标记：{desc}！")

    if claim_used_nums:
        missing_in_legend = sorted(claim_used_nums - legend_nums)
        if missing_in_legend:
            warnings.append(
                f"[QC-10] 权利要求书使用了附图标记 {missing_in_legend}，但在《附图说明》中未检出对应的“编号：部件名称”附图标记说明列表！"
            )

    # 孤立序数词检查（“第一XX”无“第二XX”或“另一XX”，采用精确谓语边界防止截出“第一开关还”“第一电容且其”）
    claims_text = "\n".join(claims_grouped)
    all_doc_text = claims_text + "\n" + "\n".join(
        p["text"] for plist in spec_subs.values() for p in plist
    )
    ordinal_re = re.compile(rf"第一((?:[A-Za-z0-9]{{1,6}})?[\u4e00-\u9fa5]{{1,8}}?){STOP_BOUNDARY_LOOKAHEAD}")
    first_nouns = set()
    for m in ordinal_re.finditer(claims_text):
        fn = m.group(1).strip()
        if len(fn) >= 1 and not re.search(r"^(?:时间|时刻|预设|阈值|状态)", fn):
            first_nouns.add(fn)

    for fn in sorted(first_nouns):
        if f"第二{fn}" not in all_doc_text and f"另一{fn}" not in all_doc_text and f"其他{fn}" not in all_doc_text:
            # 排除芯片位号如 "第一LM324" ... "第四LM324"
            if re.search(rf"第[二三四五六七八九十]{re.escape(fn)}", all_doc_text):
                continue
            errors.append(f"[QC-10] 权利要求书中定义了“第一{fn}”，但全文未出现对应的“第二{fn}”（孤立序数词缺陷）！")


def check_claim_features_in_embodiments(parsed_claims: dict, claim_order: list, spec_subs: dict, errors: list):
    """
    [QC-12] 权利要求硬件部件在《具体实施方式》中的闭合覆盖检查（基于精确谓语边界切词，杜绝“开关管串联”“加强部件还”误切）
    """
    detail_txt = "\n".join(p["text"] for p in spec_subs["具体实施方式"] if p["text"])
    if not detail_txt or not claim_order:
        return

    c1_subj = re.sub(r"\s+", "", parsed_claims[claim_order[0]]["subject"])
    claimed_entities = set()

    inline_num_re = re.compile(r"((?:[A-Za-z0-9\-]{1,8})?[\u4e00-\u9fa5]{2,16})(?:[A-Za-z0-9\-]{2,10})?[（(]\d+[a-zA-Z]?[）)]")
    entity_re = re.compile(rf"(?:所述|该|还包括)(?!的|述)([\u4e00-\u9fa5]{{2,10}}?){STOP_BOUNDARY_LOOKAHEAD}")

    for k in claim_order:
        flat = parsed_claims[k]["flat"]
        for m in inline_num_re.finditer(flat):
            parts = [
                p.strip()
                for p in re.split(
                    r"(?:所述|该|包括|还包括|设置于|安装于|固定于|连接于|连接至|连接|电连接|接至|接入|耦接|通过|控制|以及|的|与|和|或)",
                    m.group(1),
                )
                if p.strip()
            ]
            ent = strip_leading_func_words(parts[-1] if parts else m.group(1))
            if len(ent) >= 2 and ent not in c1_subj:
                claimed_entities.add(ent)

        for m in entity_re.finditer(flat[parsed_claims[k]["preamble_end"] :]):
            ent = strip_leading_func_words(m.group(1))
            for suf in INTRINSIC_PART_SUFFIXES:
                if ent.endswith(suf) and len(ent) - len(suf) >= 2:
                    ent = ent[: -len(suf)]
                    break
            if (
                len(ent) >= 2
                and ent not in ("步骤", "方法", "特征", "公式", "条件", "范围", "关系", "结果", "数据", "区域", "部分", "状态")
                and ent not in c1_subj
            ):
                claimed_entities.add(ent)

    missing_entities = []
    for ent in sorted(claimed_entities):
        if ent not in detail_txt:
            if len(ent) >= 4 and ent[-2:] in detail_txt:
                continue
            missing_entities.append(ent)

    if missing_entities:
        errors.append(
            f"[QC-12] 权利要求书中的部件/核心特征 {missing_entities} 未在《具体实施方式》中出现并交代具体连接或实施方式（违反《专利法》第26条第3、4款）！"
        )


def check_background_self_disclosure(spec_subs: dict, errors: list, warnings: list):
    """[QC-13] 《背景技术》防发明点自泄检测"""
    bg_paras = [p["text"] for p in spec_subs["背景技术"] if p["text"]]
    if not bg_paras:
        return
    bg_all = "\n".join(bg_paras)

    if re.search(r"(?:本发明|本实用新型|本申请)(?:提供|提出|采用|通过|设计了|旨在解决上述问题而采用)", bg_all):
        errors.append("[QC-13] 《背景技术》中违规出现了“本发明/本实用新型/本申请提供(提出/采用)...”发明方案自泄表述！")

    last_bg = bg_paras[-1]
    if re.search(
        r"(?:因此|可见|为此|所以|综上)[^。]*(?:将|把|采用|利用)[^。]*(?:内嵌|夹持|集成|结合|复合|连接|设置于)[^。]*(?:可行|有效|理想|有望|新思路|解决方案)",
        last_bg,
    ):
        warnings.append(
            f"[QC-13] 《背景技术》末尾段落疑似提前泄露本案技术构思（«{last_bg[:70]}...»），《背景技术》结尾仅应点明现有技术客观缺陷与待解决的技术问题！"
        )


def check_tests_and_custom_symbols(claims_grouped: list, spec_subs: dict, warnings: list):
    """[QC-14] 测试方法与结论闭合 & 自定义物理特征量公式定义检查"""
    detail_txt = "\n".join(p["text"] for p in spec_subs["具体实施方式"] if p["text"])
    brief_txt = "\n".join(p["text"] for p in spec_subs["附图说明"] if p["text"])
    spec_all = detail_txt + "\n" + brief_txt

    if re.search(r"测试方法|性能测试|实验测试", detail_txt):
        if not re.search(r"(?:结果|表明|测得|显示|如图\s*\d+|表\s*\d+|相比于对比例|降低|提升|提高|优于)", detail_txt):
            warnings.append("[QC-14] 《具体实施方式》列出了测试方法标题，但未检出定量测试结果或对比结论分析，请确认是否为空壳测试项！")

    claims_txt = "\n".join(claims_grouped)
    for m in re.finditer(r"特征量\s*([A-Za-zΔ][A-Za-z0-9_/\-]{0,6})", claims_txt):
        sym = m.group(1)
        if sym not in spec_all or ("=" not in spec_all and "定义为" not in spec_all and "计算公式" not in spec_all):
            warnings.append(
                f"[QC-14] 权利要求书引入了自定义特征量 '{sym}'，但说明书中未检出明确的数学定义公式（'=' 或 '定义为'）！"
            )
