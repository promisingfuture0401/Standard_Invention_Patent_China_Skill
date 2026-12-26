"""
claims_rules.py
权利要求语法、缩略语分级、主题一致性及全权利要求引用树/引用基础检查模块（覆盖 QC-03, QC-04, QC-08, QC-09）。

关键设计原则（基于真实中国授权专利基准校准）：
1. [QC-03] 区分“本领域通用标准简称/引脚器件标号（如 USB、LED、MOS、PNP、NPN、DC/DC、5G、Q30、AD620）”与“需核查中文全称的专业缩写（如 I2C、SPI、PA、MIMO、PVDF、GO）”；后者在未附紧邻中文全称时输出 WARN 提示润色，绝不以 ERROR 强迫 AI 篡改合法行业表述。
2. [QC-04] 精准区分估算词“10mm左右”与合法空间方位词“左右两侧 / 左右对称 / 左右两端”。
3. [QC-09] 引用基础采用“先在祖先文本池做最长已引入名词前缀匹配 + 完整谓语/副词后继边界校验”，彻底根除“所述开关管串联”“所述加强部件还”“所述印刷电路板本体接触”等切词误报。
"""

import re

# 仅在紧跟数字/范围/斜杠后才视为计量单位
CONTEXTUAL_UNIT_SYMBOLS = {
    "PA", "KPA", "MPA", "GPA", "HZ", "KHZ", "MHZ", "GHZ", "THZ",
    "ML", "UL", "CM", "MM", "UM", "NM", "KM", "KG", "MG", "UG", "NG",
    "MIN", "MS", "US", "NS", "PS", "WT", "VOL", "MOL", "DB", "DBM", "DBC",
    "KV", "MV", "UV", "KA", "MA", "UA", "KW", "MW", "UW",
    "WH", "KWH", "MAH", "AH", "OHM", "KOHM", "MOHM", "PF", "NF", "UF", "MF",
    "MH", "UH", "NH", "PSI", "RPM", "PPM", "PPB", "BPS", "KBPS", "MBPS", "GBPS",
}

# 国知局真实授权电子硬件权利要求中广泛直接使用的通用接口/器件简称与基础化学式（零误报豁免）
UNIVERSAL_ACCEPTED_SYMBOLS = {
    "USB", "LED", "OLED", "LCD", "SIM", "ESIM", "WIFI", "WI-FI", "GPS", "BDS", "HDMI",
    "VGA", "RJ45", "SD", "TF", "PC", "3D", "2D", "4G", "5G", "6G", "TYPE-C",
    "PNP", "NPN", "MOS", "NMOS", "PMOS", "CMOS", "DC", "AC", "DC-DC", "AC-DC", "DC/DC", "AC/DC",
    "VCC", "VDD", "VSS", "GND", "VREF", "PH",
    "SIO2", "TIO2", "AL2O3", "FE2O3", "FE3O4", "H2O", "CO2", "N2", "O2", "H2",
    "LIPF6", "LIFSI", "LITFSI", "LIFEPO4", "ZNO", "CUO", "SNO2",
    "LI", "NA", "MG", "AL", "SI", "CA", "TI", "FE", "CO", "NI", "CU", "ZN", "AG", "SN", "PT", "AU",
    "II", "III", "IV", "VI",
}

# 建议在撰写阶段补充中文全称的专业缩略语词典（缺失时报 WARN 提示代理师润色）
KNOWN_ACRONYM_KEYWORDS = {
    "I2C": ("集成电路总线", "两线式串行", "双向二线"),
    "IIC": ("集成电路总线", "两线式串行", "双向二线"),
    "SPI": ("串行外设接口", "串行外围接口"),
    "UART": ("通用异步收发", "异步串行"),
    "USART": ("通用同步异步收发",),
    "CAN": ("控制器局域网",),
    "LIN": ("局域互联网络",),
    "RS485": ("差分串行", "485总线", "串行通信"),
    "RS232": ("串行通信", "232接口"),
    "PWM": ("脉宽调制", "脉冲宽度调制"),
    "PFM": ("脉冲频率调制",),
    "ADC": ("模数转换",),
    "DAC": ("数模转换",),
    "MCU": ("微控制器", "微控制单元", "单片机"),
    "CPU": ("中央处理器", "中央处理单元"),
    "DSP": ("数字信号处理",),
    "FPGA": ("现场可编程门阵列",),
    "CPLD": ("复杂可编程逻辑器件",),
    "ASIC": ("专用集成电路",),
    "SOC": ("片上系统", "系统级芯片", "荷电状态"),
    "BMS": ("电池管理",),
    "PCB": ("印制电路板", "印刷电路板"),
    "FPC": ("柔性电路板", "柔性印制电路"),
    "PCBA": ("印制电路板组件", "电路板组件"),
    "MOSFET": ("金属氧化物半导体场效应", "场效应晶体管", "场效应管"),
    "IGBT": ("绝缘栅双极",),
    "BJT": ("双极结型晶体管", "双极型晶体管"),
    "LDO": ("低压差线性稳压",),
    "PGA": ("可编程增益放大",),
    "TIA": ("跨阻放大",),
    "LNA": ("低噪声放大",),
    "PA": ("功率放大", "聚酰胺"),
    "PLL": ("锁相环",),
    "VCO": ("压控振荡",),
    "RF": ("射频",),
    "MIMO": ("多输入多输出",),
    "EMI": ("电磁干扰",),
    "EMC": ("电磁兼容",),
    "ESD": ("静电放电", "静电防护"),
    "TVS": ("瞬态电压抑制",),
    "NTC": ("负温度系数",),
    "PTC": ("正温度系数",),
    "TCR": ("电阻温度系数",),
    "EEPROM": ("电可擦除可编程只读存储", "电可擦可编程只读存储"),
    "SRAM": ("静态随机存取存储",),
    "DRAM": ("动态随机存取存储",),
    "DMA": ("直接存储器访问",),
    "GPIO": ("通用输入输出",),
    "BLE": ("低功耗蓝牙",),
    "NFC": ("近场通信",),
    "RFID": ("射频识别",),
    "GNSS": ("全球导航卫星系统",),
    "IMU": ("惯性测量单元",),
    "MEMS": ("微机电系统",),
    "PID": ("比例积分微分", "比例-积分-微分"),
    "FFT": ("快速傅里叶变换",),
    "PVDF": ("聚偏氟乙烯",),
    "PVDF-HFP": ("聚偏氟乙烯-六氟丙烯",),
    "HFP": ("六氟丙烯",),
    "NMP": ("甲基吡咯烷酮",),
    "MWCNTS": ("多壁碳纳米管",),
    "MWCNT": ("多壁碳纳米管",),
    "CNT": ("碳纳米管",),
    "HRGO": ("高还原度氧化石墨烯", "还原氧化石墨烯"),
    "RGO": ("还原氧化石墨烯",),
    "GO": ("氧化石墨烯",),
    "PTFE": ("聚四氟乙烯",),
    "PDMS": ("聚二甲基硅氧烷",),
    "DIW": ("墨水直写",),
}

VAGUE_CLAIM_PATTERNS = [
    (r"大约|大概|大致", "含界定不清估算词（大约/大概/大致）"),
    # 仅拦截“数量/单位+左右”（如“10mm左右”“5分钟左右”“十个左右”），绝不误伤“左右两侧/左右对称/左右方向”
    (
        r"(?:\d|[一二三四五六七八九十百千万半])\s*[A-Za-z%℃ΩμmVcMsSgL度秒分时天年个件层片倍毫微纳千兆欧伏安瓦赫兹米克升帕]*\s*左右",
        "含“数值+左右”界定不清估算词",
    ),
    (r"约\s*\d", "含“约+数字”模糊界定"),
    (r"优选地|优选为|优选的|较佳地|更佳地", "含“优选/较佳”非限定性赘词（应拆分为下级从属权利要求）"),
    (r"以制备一份", "含“一份”界定不清绝对计量表述（应改为相对比例或显式量纲比值）"),
    (r"等(?=[，。；、）)])", "句末含开放式模糊词“等”"),
]

# 部件固有几何部位/端口/电学物理属性后缀
INTRINSIC_PART_SUFFIXES = (
    "原边绕组", "副边绕组", "初级绕组", "次级绕组", "同相输入端", "反相输入端",
    "底部", "顶部", "上部", "下部", "内部", "外部", "中部", "周缘", "边缘", "外周", "内壁", "外壁", "侧壁", "端面",
    "表面", "上表面", "下表面", "内表面", "外表面", "主表面", "正面", "背面", "侧面", "底面", "顶面", "两端面",
    "一端", "另一端", "两端", "第一端", "第二端", "前端", "后端", "左端", "右端", "顶端", "底端", "中心", "轴线",
    "输入端", "输出端", "控制端", "反馈端", "供电端", "接地端", "使能端", "通信端", "受控端", "采样端", "置位端", "复位端",
    "栅极", "漏极", "源极", "基极", "集电极", "发射极", "阳极", "阴极", "正极", "负极", "引脚", "管脚", "端口", "接口", "焊盘",
    "厚度", "层厚", "宽度", "长度", "高度", "直径", "半径", "内径", "外径", "间距", "面积", "体积", "孔隙率", "阻值", "电阻", "容值",
    "电压", "电位", "电流", "频率", "功率", "温度", "压力", "浓度", "比例", "匝数比", "质量", "重量", "数量", "个数",
)

# 硬件权利要求中紧跟在名词之后的完整谓语/副词/介词/方位边界词表
PREDICATE_OR_PARTICLE_HEAD_RE = re.compile(
    r"^(?:[，。；、：！？（()）\[\]\s]|"
    r"的|之|中|内|外|上|下|间|之间|之上|之下|之内|之外|处|侧|"
    r"与|和|或|及|以及|且|并且|并|而|但|"
    r"还|进一步|均|分别|皆|都|也|又|仅|只|不|未|无|非|可|能|被|所|将|把|由|对|向|朝|沿|经|从|自|在|于|至|到|按|以|"
    r"包括|包含|含有|具有|设有|设置有|设置|配置|安装|固定|嵌设|扣合|夹持|压接|贴合|贴靠|抵接|接触|接合|涂布|覆盖|包覆|填充|贯穿|穿设|延伸|突出|环绕|包围|位于|处于|"
    r"连接|电连接|相连|相接|接入|接在|接至|引出|所在|动作|耦接|耦合|串联|串接|并联|反并联|桥接|短接|接地|供电|馈电|"
    r"相对|间隔|平行|垂直|正对|对称|共面|共用|复用|独立|分离|绝缘|导通|关断|断开|闭合|截止|饱和|切换|翻转|触发|锁存|复位|"
    r"通过|采用|利用|基于|响应于|用于|作为|构成|形成|组成|制成|设为|为|是|呈|"
    r"驱动|控制|采集|采样|检测|监测|感应|放大|滤波|整流|逆变|分压|限流|稳压|隔离|屏蔽|均衡|补偿|校准|计算|处理|判断|比较|输出|输入|传输|发送|接收|通信|"
    r"小于|大于|等于|不大于|不小于|不超过|不低于|高于|低于|超过|介于|保持|等电位)"
)

STOP_BOUNDARY_LOOKAHEAD = (
    r"(?=[，。；、：！？（()）\[\]\s]|"
    r"的|之|中|内|外|上|下|间|之间|处|"
    r"与|和|或|及|且|并|还|进一步|均|分别|皆|都|也|不|未|无|可|被|所|将|由|对|向|朝|沿|经|从|在|于|至|到|以|"
    r"包括|包含|含有|具有|设有|设置|配置|安装|固定|嵌设|扣合|夹持|压接|贴合|接触|接合|涂布|覆盖|包覆|贯穿|延伸|突出|位于|"
    r"连接|电连接|相连|相接|接入|接在|接至|引出|所在|动作|耦接|耦合|串联|串接|并联|接地|供电|馈电|"
    r"相对|间隔|平行|垂直|对称|共面|共用|复用|绝缘|导通|关断|断开|闭合|切换|触发|锁存|"
    r"通过|采用|利用|基于|用于|作为|构成|形成|组成|为|是|呈|"
    r"驱动|控制|采集|采样|检测|放大|滤波|分压|隔离|屏蔽|均衡|补偿|输出|输入|传输|发送|接收|通信|"
    r"小于|大于|等于|保持|等电位)"
)


def group_claim_paragraphs(claim_paras: list) -> list:
    claims_grouped = []
    for cp in claim_paras:
        if re.match(r"^\d+\s*[、.．]", cp):
            claims_grouped.append(cp)
        elif claims_grouped:
            claims_grouped[-1] += "\n" + cp
        else:
            claims_grouped.append(cp)
    return claims_grouped


def parse_claim_structure(claims_grouped: list):
    """
    解析全部权利要求编号、独立/从属类型、引用目标列表、多项从属标志及主题名称。
    支持“根据权利要求1至4中的任意一项所述的...”“如权利要求1或2所述的...”以及引用独权的方法/系统独权。
    """
    parsed = {}
    order = []
    dep_re = re.compile(
        r"^(\d+)\s*[、.．]\s*(?:根据|如|按照)权利要求\s*([0-9、，,和与或至到\-~～\s]+?)\s*"
        r"((?:中的?|之)?(?:任一项|任意一项))?\s*(?:所述的?\s*)+(.+?)(?=，|,|：|:|其特征在于)"
    )

    def parse_ref_numbers(ref_expr: str) -> list:
        refs = []
        for rm in re.finditer(r"(\d+)\s*(?:至|到|\-|~|～)\s*(\d+)", ref_expr):
            a, b = int(rm.group(1)), int(rm.group(2))
            if a <= b and (b - a) <= 50:
                refs.extend(range(a, b + 1))
        cleaned_expr = re.sub(r"\d+\s*(?:至|到|\-|~|～)\s*\d+", " ", ref_expr)
        for sm in re.finditer(r"\d+", cleaned_expr):
            v = int(sm.group(0))
            if v not in refs:
                refs.append(v)
        return refs

    for idx, raw in enumerate(claims_grouped, 1):
        flat = raw.replace("\n", "").strip()
        num_m = re.match(r"^(\d+)\s*[、.．]", flat)
        c_num = int(num_m.group(1)) if num_m else idx
        dm = dep_re.match(flat)
        if dm:
            ref_expr = dm.group(2).strip()
            any_one_flag = bool(dm.group(3))
            subject = dm.group(4).strip()
            refs = parse_ref_numbers(ref_expr)
            is_multi = len(refs) > 1
            is_alternative = any_one_flag or ("或" in ref_expr)
            has_cumulative_conj = ("和" in ref_expr or "与" in ref_expr) and not is_alternative
            parsed[c_num] = {
                "num": c_num,
                "raw": raw,
                "flat": flat,
                "is_independent": False,
                "refs": refs,
                "ref_expr": ref_expr,
                "is_multi_dep": is_multi,
                "has_cumulative_conj": has_cumulative_conj,
                "subject": subject,
                "preamble_end": dm.end(),
            }
        else:
            m_full = re.match(r"^\d+\s*[、.．]\s*(.+?)(?=，|,|：|:|其特征在于)", flat)
            subj_full = m_full.group(1).strip() if m_full else ""
            cited_refs = []
            preamble_end_pos = 0
            m_char = re.search(r"其特征在于[，,：:]?", flat)
            preamble_slice = flat[: m_char.start()] if m_char else flat
            m_cite = re.search(
                r"权利要求\s*([0-9、，,和与或至到\-~～\s]+?)\s*(?:(?:中的?|之)?(?:任一项|任意一项))?\s*所述的?",
                preamble_slice,
            )
            if m_cite:
                cited_refs = parse_ref_numbers(m_cite.group(1))
                preamble_end_pos = m_char.end() if m_char else m_cite.end()
            parsed[c_num] = {
                "num": c_num,
                "raw": raw,
                "flat": flat,
                "is_independent": True,
                "refs": cited_refs,
                "ref_expr": "",
                "is_multi_dep": False,
                "has_cumulative_conj": False,
                "subject": subj_full,
                "preamble_end": preamble_end_pos,
            }
        order.append(c_num)
    return parsed, order


def check_acronyms_in_claims(claims_grouped: list, errors: list, warnings: list):
    """
    [QC-03] 权利要求缩略语分级检查：
    - 通用接口/基础器件简称（USB、LED、MOS、PNP、NPN、DC/DC、5G 等）及芯片/引脚编号（AD620、LM324、Q30、CELL_BAL端）直接豁免；
    - 专业英文缩写（I2C、SPI、PA、MIMO、GO、PVDF 等）若首次出现处无紧邻中文全称，输出 WARN 提示代理师润色（不阻塞真实授权文本为 ERROR）。
    """
    defined_acronyms = set()
    reported_acronyms = set()
    stop_split_re = re.compile(
        r"(?:[，。；：、！？（()）\[\]【】\n]|"
        r"其特征在于|包括|还包括|设有|设置有|设置于|设置在|连接于|连接至|电连接于|电连接至|耦接于|耦接至|"
        r"传输至|输入至|输出至|发送至|接收自|配置为|用于|具有|含有|采用|通过|利用|使用|基于|执行|运行|支持|兼容|遵循|"
        r"上的|内的|中的|间的|外的|下的|由|将|与|和|或|及|为|是|在|于|从|向|至|到)"
    )

    for c_str in claims_grouped:
        c_num_m = re.match(r"^(\d+)", c_str.strip())
        c_label = f"权利要求{c_num_m.group(1)}" if c_num_m else "权利要求"
        norm_c = c_str.translate(str.maketrans("₀₁₂₃₄₅₆₇₈₉", "0123456789"))

        for m in re.finditer(r"(?<![A-Za-z0-9_])([A-Za-z][A-Za-z0-9_\-/]{1,16})(?![A-Za-z0-9_])", norm_c):
            token = m.group(1)
            if re.match(r"^[A-Za-z]-$", token) and m.end() < len(norm_c) and re.match(r"[\u4e00-\u9fa5]", norm_c[m.end()]):
                continue
            acr = token.strip("-/")
            if len(acr) < 2:
                continue
            acr_up = acr.upper()

            if acr_up in UNIVERSAL_ACCEPTED_SYMBOLS:
                continue
            if re.match(r"^CN\d+[A-Z]?$", acr_up) or re.match(r"^US\d+[A-Z0-9]*$", acr_up):
                continue
            # 豁免芯片型号（如 AD620, LM324, STM32F103, 74HC74）、元器件位号（Q30, U4, R12, S1）及带下划线的引脚信号名（JI_1, CELL_BAL端）
            if "_" in acr or re.match(r"^[A-Z]{1,4}\d{1,5}[A-Z0-9]*$", acr_up):
                continue
            after_slice = norm_c[m.end() : m.end() + 4]
            if re.match(r"^(?:端|引脚|管脚|节点|信号|极)", after_slice) and acr_up not in KNOWN_ACRONYM_KEYWORDS:
                continue

            before_slice = norm_c[max(0, m.start() - 8) : m.start()]
            if acr_up in CONTEXTUAL_UNIT_SYMBOLS:
                if re.search(r"(?:\d|\.|/|~|～|\-|±)\s*$", before_slice):
                    continue

            if acr_up in defined_acronyms or acr_up in reported_acronyms:
                continue

            clause_window = norm_c[max(0, m.start() - 28) : m.start()]
            parts = stop_split_re.split(clause_window)
            immediate_cn_phrase = parts[-1].strip() if parts else ""
            immediate_cn_phrase = re.sub(r"^(?:一种|一个|一套|一组|一路|多个|至少一个|所述|该)+", "", immediate_cn_phrase).strip()

            ctx_preview = c_str.replace("\n", "")[max(0, m.start() - 12) : min(len(c_str), m.end() + 12)]
            cn_chars = re.findall(r"[\u4e00-\u9fa5]", immediate_cn_phrase)

            if len(cn_chars) < 2:
                reported_acronyms.add(acr_up)
                hint = ""
                if acr_up in KNOWN_ACRONYM_KEYWORDS:
                    hint = f"（代理规范建议补充中文全称，如“{KNOWN_ACRONYM_KEYWORDS[acr_up][0]}{acr}”）"
                warnings.append(
                    f"[QC-03] {c_label}中英文缩写 '{acr}' 首次出现未附紧邻中文全称{hint}（上下文: «{ctx_preview}»）。"
                )
            else:
                if acr_up in KNOWN_ACRONYM_KEYWORDS:
                    expected_roots = KNOWN_ACRONYM_KEYWORDS[acr_up]
                    if not any(rt in immediate_cn_phrase for rt in expected_roots):
                        reported_acronyms.add(acr_up)
                        warnings.append(
                            f"[QC-03] {c_label}中缩写 '{acr}' 前的中文词组 «{immediate_cn_phrase}» 未包含其标准中文全称（{'/'.join(expected_roots)}），建议核对。"
                        )
                    else:
                        defined_acronyms.add(acr_up)
                else:
                    defined_acronyms.add(acr_up)


def check_claim_punctuation_and_vague_words(claims_grouped: list, errors: list):
    """[QC-04] 一权一句号、模糊词（排除空间方位词“左右两侧”）与解释性汉字括号检查"""
    if not claims_grouped:
        errors.append("[QC-04] 《权利要求书》未检测到编号权利要求！")
        return

    for c_str in claims_grouped:
        c_num_m = re.match(r"^(\d+)", c_str)
        c_label = f"权利要求{c_num_m.group(1)}" if c_num_m else "权利要求"
        c_flat = c_str.replace("\n", "").strip()
        periods = [i for i, ch in enumerate(c_flat) if ch == "。"]
        if len(periods) == 0:
            errors.append(f"[QC-04] {c_label} 末尾缺少句号“。”！")
        elif len(periods) > 1 or periods[0] != len(c_flat) - 1:
            errors.append(
                f"[QC-04] {c_label} 违反“一权一句号”铁律（内部出现了 {len(periods)} 个句号，中间分句只能用分号或逗号）！"
            )

        for pat, desc in VAGUE_CLAIM_PATTERNS:
            if re.search(pat, c_flat):
                errors.append(f"[QC-04] {c_label} {desc}！")

        for pm in re.finditer(r"[（(]([^）)]+)[）)]", c_flat):
            inner = pm.group(1).strip()
            if re.search(r"[\u4e00-\u9fa5]", inner):
                errors.append(
                    f"[QC-04] {c_label} 含有违规汉字解释性括号 «{pm.group(0)}»（权利要求括号内仅允许写附图标记或化学分子式）！"
                )


def has_valid_post_noun_boundary(tail: str) -> bool:
    if not tail:
        return True
    if PREDICATE_OR_PARTICLE_HEAD_RE.match(tail):
        return True
    for suf in INTRINSIC_PART_SUFFIXES:
        if tail.startswith(suf):
            after_suf = tail[len(suf) :]
            if not after_suf or PREDICATE_OR_PARTICLE_HEAD_RE.match(after_suf):
                return True
    return False


def match_antecedent_in_pool(rest_after_suoshu: str, pool_text: str) -> bool:
    """
    判断 rest_after_suoshu 开头是否存在已出现在 pool_text 中的名词前缀 P（长度 2..20），
    且 P 之后的剩余尾巴满足合法的谓语/助词/固有属性边界。
    """
    max_len = min(22, len(rest_after_suoshu))
    for length in range(max_len, 1, -1):
        cand = rest_after_suoshu[:length]
        if re.search(r"[，。；、：！？（()）\n]", cand):
            continue
        if cand in pool_text:
            tail = rest_after_suoshu[length:]
            if has_valid_post_noun_boundary(tail):
                return True
    return False


def extract_candidate_term_for_report(rest_after_suoshu: str) -> str:
    m = re.match(rf"([\u4e00-\u9fa5A-Za-z0-9\-]{{2,16}}?){STOP_BOUNDARY_LOOKAHEAD}", rest_after_suoshu)
    term = m.group(1) if m else rest_after_suoshu[:8]
    for suf in INTRINSIC_PART_SUFFIXES:
        if term.endswith(suf) and len(term) - len(suf) >= 2:
            term = term[: -len(suf)]
            break
    return term.strip()


def check_claims_tree_and_antecedents(parsed_claims: dict, claim_order: list, spec_title: str, errors: list, warnings: list):
    """[QC-08] + [QC-09] 全权利要求树校验与前缀优先引用基础校验"""
    if not claim_order:
        return

    expected_nums = list(range(1, len(claim_order) + 1))
    if claim_order != expected_nums:
        errors.append(f"[QC-09] 权利要求编号不连续或顺序异常：实际编号序列为 {claim_order}，应为 {expected_nums}！")

    c1 = parsed_claims.get(claim_order[0])
    st_clean = re.sub(r"\s+", "", spec_title or "")
    c1_subj_clean = re.sub(r"\s+", "", c1["subject"]) if c1 else ""

    # [QC-08] 大小写不敏感主题核查（支持单独权一致 & 多独权“电路及方法 / 电路及电子设备”组合标题）
    if c1 and st_clean:
        indep_claims = [parsed_claims[k] for k in claim_order if parsed_claims[k]["is_independent"]]
        st_core = re.sub(r"^(?:一种|一套|一组)", "", st_clean).upper()
        c1_core = re.sub(r"^(?:一种|一套|一组)", "", c1_subj_clean).upper()
        title_ok = False
        if not c1_core or st_core == c1_core:
            title_ok = True
        elif len(indep_claims) > 1 and st_core.startswith(c1_core):
            rem = st_core[len(c1_core) :]
            if re.match(r"^(?:及|和|与|、|以及)", rem):
                title_ok = True
        if not title_ok:
            errors.append(f"[QC-08] 《说明书》名称 «{st_clean}» 与独立权利要求1主题名称 «{c1_subj_clean}» 不一致！")
        if len(st_clean) > 40:
            errors.append(f"[QC-08] 专利名称长达 {len(st_clean)} 字，超出国知局 40 字硬上限（一般建议 ≤25 字）！")

    memo_chains = {}

    def get_chains(k: int, visiting: set):
        if k in memo_chains:
            return memo_chains[k]
        if k not in parsed_claims or k in visiting:
            return [(f"权{k}", "")]
        node = parsed_claims[k]
        if not node["refs"]:
            res = [(f"权{k}", node["flat"])]
            memo_chains[k] = res
            return res
        vis = visiting | {k}
        branches = []
        for r in node["refs"]:
            if r in parsed_claims and r < k:
                for br_lbl, br_txt in get_chains(r, vis):
                    branches.append((f"{br_lbl}->权{k}", br_txt + "\n" + node["flat"]))
            else:
                branches.append((f"权{r}(非法)->权{k}", node["flat"]))
        memo_chains[k] = branches
        return branches

    suoshu_iter_re = re.compile(r"(?:所述|该)(?!的|述)([\u4e00-\u9fa5A-Za-z0-9])")

    for k in claim_order:
        node = parsed_claims[k]
        c_label = f"权利要求{k}"

        if not node["is_independent"]:
            if not node["refs"]:
                errors.append(f"[QC-09] {c_label} 疑似从属权利要求，但未能解析出有效的被引用权利要求编号！")
            for r in node["refs"]:
                if r >= k:
                    errors.append(f"[QC-09] {c_label} 违规引用了自身或后置权利要求（权利要求{r}）！")
                elif r not in parsed_claims:
                    errors.append(f"[QC-09] {c_label} 引用了不存在的权利要求{r}！")

            if node["has_cumulative_conj"]:
                errors.append(
                    f"[QC-09/细则第25条] 多项从属{c_label}（引用「{node['ref_expr']}」）未采用择一引用方式（违反《专利法实施细则》（2023修订）第25条第2款：严禁写“权利要求1和2”，必须写“权利要求1或2”或“任一项”）！"
                )

            if node["is_multi_dep"]:
                for r in node["refs"]:
                    if r in parsed_claims and parsed_claims[r]["is_multi_dep"]:
                        errors.append(
                            f"[QC-09/细则第25条] 多项从属{c_label}违规引用了另一项多项从属权利要求{r}（违反《专利法实施细则》（2023修订）第25条第2款：多项从属权利要求不得作为另一项多项从属权利要求的基础）！"
                        )

            if node["refs"] and node["refs"][0] in parsed_claims:
                parent_subj = re.sub(r"^(?:一种|一套|一组|所述的?)", "", parsed_claims[node["refs"][0]]["subject"]).strip().upper()
                curr_subj = re.sub(r"^(?:一种|一套|一组|所述的?)", "", node["subject"]).strip().upper()
                if parent_subj and curr_subj and parent_subj != curr_subj and not parent_subj.endswith(curr_subj):
                    warnings.append(
                        f"[QC-08] {c_label}引用的主题名称 «{node['subject']}» 与权利要求{node['refs'][0]}的主题名称不完全一致！"
                    )

        parent_branches = []
        if node["refs"]:
            for r in node["refs"]:
                if r in parsed_claims and r < k:
                    parent_branches.extend(get_chains(r, {k}))

        scan_text = node["flat"]
        start_offset = node["preamble_end"]
        reported_terms = set()

        for m in suoshu_iter_re.finditer(scan_text, start_offset):
            noun_start = m.start(1)
            rest = scan_text[noun_start : noun_start + 30]
            local_before = scan_text[: m.start()]

            # 1. 在本权利要求前文（含本权项前序主题）已命中合法名词前缀 -> 通过
            if match_antecedent_in_pool(rest, local_before):
                continue

            # 2. 在所有被引用上级分支中逐分支检查最长名词前缀命中
            if parent_branches:
                missing_brs = []
                for br_lbl, br_txt in parent_branches:
                    if not match_antecedent_in_pool(rest, br_txt + "\n" + local_before):
                        missing_brs.append(br_lbl)
                if not missing_brs:
                    continue

                term = extract_candidate_term_for_report(rest)
                if len(term) < 2 or term in reported_terms:
                    continue
                reported_terms.add(term)

                if len(missing_brs) < len(parent_branches):
                    errors.append(
                        f"[QC-09] 多项从属{c_label}中的“所述{term}”在引用分支 [{','.join(missing_brs)}] 中缺乏前序引用基础！"
                    )
                else:
                    all_anc = "\n".join(t for _, t in parent_branches) + "\n" + local_before
                    if len(term) >= 3 and term[-2:] in all_anc and term[-2:] not in INTRINSIC_PART_SUFFIXES:
                        warnings.append(
                            f"[QC-09/QC-10] {c_label}中的“所述{term}”未找到完全同名先行词（前文疑似存在包含“{term[-2:]}”的近似术语，建议统一全称）！"
                        )
                    else:
                        errors.append(
                            f"[QC-09] {c_label}中的“所述{term}”缺乏前序引用基础（在本权利要求前文及所引用的上级权利要求中均未引入“{term}”）！"
                        )
            else:
                term = extract_candidate_term_for_report(rest)
                if len(term) < 2 or term in reported_terms:
                    continue
                reported_terms.add(term)
                if len(term) >= 3 and term[-2:] in local_before and term[-2:] not in INTRINSIC_PART_SUFFIXES:
                    warnings.append(
                        f"[QC-09/QC-10] {c_label}中的“所述{term}”未找到完全同名先行词（前文疑似存在包含“{term[-2:]}”的近似术语，建议统一全称）！"
                    )
                else:
                    errors.append(
                        f"[QC-09] {c_label}中的“所述{term}”缺乏前序引用基础（在本权利要求前文及所引用的上级权利要求中均未引入“{term}”）！"
                    )
