---
name: cn-patent-drafter
description: >-
  电子硬件领域的中国发明与实用新型专利五书（.docx）辅助撰写、原生 Word 批注协作与形式/事实一致性核查工具。
  适用场景：用户要求将技术交底书或初稿整理改写为国知局五书格式 Word 文档、注入原生 Word 批注开展多轮技术细节追问确认、或上传带批注回复的 .docx 继续迭代至《待人工终审清洁稿》。
  不适用于纯概念咨询（如专利法常识问答、官费流程查询、外观设计专利），亦不替代执业专利代理师的最终法律终审。
---

# 中国电子硬件专利撰写与多轮 Word 批注协作 Skill (`cn-patent-drafter` v3.0)

本 Skill 是面向**电子硬件技术领域**（模拟/数字电路、嵌入式 MCU/FPGA 系统、电源与 BMS 硬件、射频/多层 PCB 电磁屏蔽、传感器/MEMS 及功能电子器件）的**工具增强型专利撰写与多轮 Word 批注协作助手**，覆盖**中国发明专利**与**中国实用新型专利**。

> **能力边界诚实声明**：内置 Python 工具链负责**五书 OOXML 排版、原生 Word 批注往返解析、形式语法检查、硬件二元连接极性冲突检测、大小写敏感数值与物理指标溯源比对及跨轮次批注状态账本管理**；但**新颖性/创造性实体法律判断、上位概括支持度评估及竞争对手规避设计分析无法由静态脚本替代**。因此本工具清洁模式产出统一命名为**《待人工终审清洁稿》**，递交国知局前须经发明人或执业专利代理师最终人工复核。
>
> **路径可移植约定**：下文 `<SKILL_DIR>` 指代本 `SKILL.md` 所在目录（如 `~/.agents/skills/cn-patent-drafter`），运行时动态解析实际路径。

---

## 一、 五大最高优先级准则

1. **全维度技术事实保真（严禁编造数据，更严禁凭空捏造硬件电路！）**
   * **禁止编造任何数值与指标**：严禁编造实验数据、效率百分比、误差阈值、阻容参数、上下限端点实施例或对比专利号；严禁将交底书中的**“设计目标/预期值”篡改为“实测数据”**，严禁将**“良品率 98%”张冠李戴为“转换效率 98%”**，严禁混淆工程单位大小写（如 `10mΩ` 毫欧 vs `10MΩ` 兆欧）。
   * **禁止凭空创造不存在的硬件结构（实用新型头号防幻觉红线）**：若发明人原始方案是 `传感器 → MCU → 软件算法补偿`，**绝对禁止 AI 为了凑够实用新型客体要求，擅自替发明人虚构交底书中根本不存在的“运算放大器 + 硬件电压比较器 + 锁存触发器”电路写入正文**！任何新增元器件、新增连接关系、替代拓扑或芯片型号举例，若非原始交底书已有，**只能写在 `🟡 [替代硬件方案建议-未经确认严禁入正文]` Word 批注气泡中供发明人选择**，未经发明人明确书面确认不得写入正式段落！
2. **联网检索保密脱敏 + 对比文献独立抓取核验**
   * **交底书保密红线**：联网检索现有技术前，严禁将发明人未公开交底书的完整长句、内部项目代号或具体参数组合直接发往公网搜索引擎！必须先提炼 2~5 个通用技术词与 IPC/CPC 分类号，并用 `verify_prior_art.py --check-query "<检索词>"` 通过脱敏检查。
   * **禁止空口自证 `verified_fulltext`**：凡引用具体对比专利公开号（如 `CN117595471B`），必须运行 `verify_prior_art.py --patent <公开号>` 实际抓取 Google Patents 原文标题与权利要求引文（或校验本地对比文献哈希），严禁虚构专利号或域名。
3. **提供「宽 / 平衡 / 保守」三套权利要求方案供发明人决策**
   * 在 Round 1 审校报告中，围绕核心创新点向发明人同步呈现**三档独立权利要求 1 保护策略**（**宽保护方案** / **平衡推荐方案** / **保守高稳定方案**），说明各档的规避风险与说明书支持要求，由发明人或代理师结合商业目标拍板，而非由模型黑盒独断唯一边界。
4. **批注三级标签 + 五态闭环账本（有回复 ≠ 已解决）**
   * Word 批注统一带三级前缀：`🔴 [法定缺陷/必答]`（法定硬红线阻塞项）、`🟡 [保护范围策略]`（商业范围确认项，确认后即锁定）、`🟢 [规范化润色]`（已完成格式调整告知）。
   * **多状态阻塞账本（`round_state.json` 只追加持续继承）**：每条 `🔴` 阻塞问题具有 `OPEN` → `HOLD_REQUESTED`（发明人要求暂勿定稿）/ `NEEDS_CLARIFICATION`（回复“不知道/还没测/不确定”）/ `REJECTED`（否认原表述）→ `VERIFIED`（已明确确认并同步入稿）状态；**任何否定、未测、暂缓回复或重发无批注审校稿均无法消除历史 `OPEN` 阻塞项**。
5. **双轨交付门禁（《待人工终审清洁稿》vs《带遗留法定风险交付版》）**
   * **轨道 A（`--mode clean`）**：仅当 `round_state.json` 所有历史 `🔴` 批注均已获 `VERIFIED` 确认、五书五子节与真实附图完整、硬件连接极性无矛盾、全文数值与物理指标通过 `--evidence` 原文双跳核验、且 `lint_patent_docx.py --strict` 零错误时，输出 **`待人工终审清洁稿_<专利名称>.docx`** 及《人工终审复核清单》。
   * **轨道 B（`--mode risk_hold`）**：已达第 3 轮上限或发明人要求停止迭代，但仍存在未决 `🔴` 问题或未核实事实 → 强制调用 `--mode risk_hold` 输出保留未决 `🔴` 批注的 **`带遗留法定风险交付版_<专利名称>.docx`** 及《未决缺陷与风险告知单》。

---

## 二、 专业知识规范按需加载路由

* **现有技术脱敏检索、特征对比矩阵与反向规避验证** → [prior_art_and_novelty_sop.md](./references/prior_art_and_novelty_sop.md)
* **中国发明专利撰写 SOP（三级上位概括 / 三档权利要求方案 / 2023 实施细则规范）** → [invention_hardware_sop.md](./references/invention_hardware_sop.md)
* **中国实用新型撰写 SOP（防虚构硬件红线 / 客体不适格转发明预警 / 双闭合检查）** → [utility_model_hardware_sop.md](./references/utility_model_hardware_sop.md)
* **`draft.json` 结构规范（必填 `data_provenance`、拓扑一致性与检索核验字段）** → [five_sections_template.md](./references/five_sections_template.md)
* **四级规则分类与 17 项自动化核查能力边界清单** → [cnipa_qc_checklist.md](./references/cnipa_qc_checklist.md)

---

## 三、 标准工作流与工具调用协议

> **原始证据独立归档**：开始处理前，将发明人第 0 轮原始交底材料原样保存（如聊天文本存为 `<工作目录>/evidence_original.txt`，原始 `.docx` 原样保留路径），后续所有轮次必须将其放入 `--evidence` 列表，绝不允许用 AI 草稿替代原始证据。

### 阶段 0：解析原始交底书 + 脱敏检索核验现有技术

1. **解析原始 `.docx`（提取正文、批注、修订及附图）**：
   ```bash
   python3 "<SKILL_DIR>/scripts/parse_docx_feedback.py" \
     "<用户初稿.docx>" \
     --extract-media "<工作目录>/extracted_media" \
     --output-json "<工作目录>/parsed_r0.json"
   ```
2. **检索词脱敏检查与对比专利原文抓取核验**：
   ```bash
   python3 "<SKILL_DIR>/scripts/verify_prior_art.py" --check-query "<脱敏通用关键词>" && \
   python3 "<SKILL_DIR>/scripts/verify_prior_art.py" \
     --patent "<检索到的候选专利号如CN117595471B>" \
     --output "<工作目录>/prior_art_verified.json"
   ```

---

### Round 1：事实梳理 → 三套权项方案设计 → 输出带批注审校稿

1. 基于原始交底书起草 `draft_v1.json`：严守“不新增未确认硬件、不编造数值、不篡改指标名与单位大小写”；缺失连接或实验条件用 `【待发明人补充：...】` 占位并挂 `🔴` 批注。
2. 生成审校稿（自动写入只追加状态账本 `round_state.json`）并运行审校阶段质检：
   ```bash
   python3 "<SKILL_DIR>/scripts/build_patent_docx.py" \
     --spec "<工作目录>/draft_v1.json" \
     --output "<工作目录>/专利审校稿_v1_带批注.docx" \
     --state "<工作目录>/round_state.json" \
     --mode review && \
   python3 "<SKILL_DIR>/scripts/lint_patent_docx.py" \
     "<工作目录>/专利审校稿_v1_带批注.docx" \
     --type <invention|utility> \
     --spec "<工作目录>/draft_v1.json" \
     --state "<工作目录>/round_state.json" \
     --evidence "<原始交底文件路径>"
   ```
3. 交付 `专利审校稿_v1_带批注.docx`，并在回复中附上：**① 现有技术特征对比矩阵**、**② 宽/平衡/保守三套独权 1 方案选型表**、**③ 待回复 🔴/🟡 清单**。

---

### Round 2 ~ 3：解析发明人批注回复 → 语义意图与拓扑一致性核查 → 分轨交付

1. 解析发明人返回文档：`parse_docx_feedback.py "<用户回复稿.docx>" --prev "<上一版审校稿.docx>" --output-json "<工作目录>/parsed_reply.json"`。
2. 逐条核查发明人回复内容：
   * 若发明人回复“还没测 / 不确定 / 请勿定稿”，或补充后仍存在未决 `🔴` 缺口 → 继续输出下一轮 `review` 审校稿（或达上限时走 `--mode risk_hold`），**严禁强行定稿**；
   * 仅当全部 `🔴` 均获明确肯定确认、正文七处术语与电路连接极性已全局同步、且全部附图均为真实白底图片文件时，执行清洁稿构建与严格复核：
   ```bash
   python3 "<SKILL_DIR>/scripts/build_patent_docx.py" \
     --spec "<工作目录>/draft_clean.json" \
     --output "<工作目录>/待人工终审清洁稿_<专利名称>.docx" \
     --mode clean \
     --state "<工作目录>/round_state.json" \
     --evidence "<原始交底文件路径>" "<用户回复稿.docx>" && \
   python3 "<SKILL_DIR>/scripts/lint_patent_docx.py" \
     "<工作目录>/待人工终审清洁稿_<专利名称>.docx" \
     --type <invention|utility> \
     --spec "<工作目录>/draft_clean.json" \
     --state "<工作目录>/round_state.json" \
     --evidence "<原始交底文件路径>" "<用户回复稿.docx>" \
     --strict
   ```
3. 交付 **`待人工终审清洁稿_<专利名称>.docx`**，同时附上**《人工终审复核清单》**（列明已通过脚本核验的形式/溯源项目，以及建议发明人或执业代理师在正式递交前重点人工把关的创造性争点、上位概括支持度与附图细节）。
