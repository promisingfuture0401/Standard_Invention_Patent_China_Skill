"""
object_and_unity.py
实用新型客体红线专检与多项独立权利要求单一性检查模块（覆盖 QC-15, QC-16）。
"""

import re
from .terminology_rules import strip_leading_func_words

UTILITY_FORBIDDEN_CLAIM_PATTERNS = [
    # 1. 计算机软件 / 程序 / 算法禁区（注意区分已知芯片类型名“可编程逻辑器件FPGA”，仅拦截运行/执行/算法程序本身）
    (r"(?<!可编程)程序", "含计算机软件违禁词“程序”（实用新型仅保护硬件构造/电路连接，不保护程序）"),
    (r"软件", "含违禁词“软件”"),
    (r"算法", "含违禁词“算法”"),
    (r"固件", "含违禁词“固件”"),
    (r"指令集|代码|计算机可读|存储介质", "含计算机指令/介质违禁客体"),
    (r"神经网络|机器学习|深度学习|训练模型|拟合公式|数学模型|卡尔曼|傅里叶|查找表|查表修正|后处理修正", "含算法/模型违禁特征"),
    (r"执行.{0,10}(?:补偿|校准|滤波|修正|识别|预测|运算|控制策略|逻辑判断)", "含功能性软件过程限定（应改为纯硬件拓扑或已知芯片引脚连接）"),
    (r"根据公式|通过公式|按照公式|计算得到|计算特征量", "含数学公式计算过程限定"),
    # 2. 方法 / 制备工艺禁区
    (r"制备|包括如下步骤|包括以下步骤|方法制备", "含制备方法步骤限定"),
    (r"搅拌|烘干|烧结|退火|煅烧|刮涂|旋涂|浸入|静置|过筛|回流焊工艺|固化时间|升温速率", "含加工制造工艺过程限定"),
    # 3. 材料化学配方禁区
    (r"重量份|体积份|质量体积比|质量百分比|摩尔比|摩尔百分比|wt%|mol%|vol%|原料由.{1,20}组成", "含材料化学组分配方比例限定"),
]


def check_utility_model_redlines(patent_type: str, full_text: str, claims_grouped: list, media_files: list, draw_figs: set, strict: bool, errors: list, warnings: list):
    """[QC-15] 实用新型客体红线专检"""
    if patent_type != "utility":
        return

    if "本发明" in full_text:
        cnt = full_text.count("本发明")
        errors.append(f"[QC-15-实用新型红线] 全文存在 {cnt} 处“本发明”残留（实用新型必须全文统一为“本实用新型”）！")

    for c_str in claims_grouped:
        c_num_m = re.match(r"^(\d+)", c_str.strip())
        c_label = f"权利要求{c_num_m.group(1)}" if c_num_m else "权利要求"
        for pat, reason in UTILITY_FORBIDDEN_CLAIM_PATTERNS:
            m_forb = re.search(pat, c_str, flags=re.IGNORECASE)
            if m_forb:
                errors.append(
                    f"[QC-15-实用新型客体红线] {c_label}检出违禁特征 «{m_forb.group(0)}»：{reason}（违反《专利法》第2条第3款）！"
                )

    if not media_files and not draw_figs:
        errors.append("[QC-15-实用新型红线] 实用新型专利必须包含《说明书附图》！")
    elif strict and not media_files:
        errors.append("[QC-15-实用新型红线] 实用新型定稿版仅存在附图文字占位，尚未嵌入真实附图图片文件！")

    if claims_grouped and not re.search(r"[（(]\d+[a-zA-Z]?[）)]", claims_grouped[0]):
        warnings.append("[QC-15-实用新型规范] 独立权利要求1中未给硬件部件名称附带括号附图标记（如“壳体（1）”），建议补充以提升初审清楚性。")


def check_unity_of_invention(parsed_claims: dict, claim_order: list, patent_type: str, errors: list, warnings: list):
    """[QC-16] 多项独立权利要求单一性（《专利法》第31条）与客体匹配核查"""
    indep_nums = [k for k in claim_order if parsed_claims[k]["is_independent"]]
    if not indep_nums:
        return

    c1 = parsed_claims[indep_nums[0]]
    c1_char_part = c1["flat"].split("其特征在于")[-1] if "其特征在于" in c1["flat"] else c1["flat"]
    c1_nouns = {
        strip_leading_func_words(w)
        for w in re.findall(r"[\u4e00-\u9fa5]{2,8}", c1_char_part)
        if len(strip_leading_func_words(w)) >= 2
    }
    c1_nouns -= {"包括", "设置", "连接", "电连接", "结构", "装置", "系统", "模块", "单元", "组件", "特征", "在于"}

    for k in indep_nums:
        subj = parsed_claims[k]["subject"]
        if patent_type == "utility" and re.search(r"方法|工艺|步骤|存储介质|程序产品", subj):
            errors.append(
                f"[QC-16/QC-15] 实用新型独立权利要求{k}的主题 «{subj}» 属于方法或计算机介质违禁客体（实用新型只能保护产品形状构造）！"
            )

        if k == indep_nums[0]:
            continue

        ck_flat = parsed_claims[k]["flat"]
        if re.search(r"权利要求\s*\d+", ck_flat):
            continue

        overlap = [n for n in c1_nouns if len(n) >= 2 and n in ck_flat]
        if len(overlap) < 2:
            warnings.append(
                f"[QC-16] 独立权利要求{k}（«{subj}»）与独立权利要求1之间未检出足够的共享特定技术特征，请核查是否满足《专利法》第31条单一性要求！"
            )
