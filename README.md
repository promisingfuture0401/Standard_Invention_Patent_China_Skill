# Standard Invention & Utility Model Patent China Skill (`cn-patent-drafter` v3.0)

面向**电子硬件技术领域**（模拟/数字调理电路、嵌入式 MCU/FPGA 系统、电源与 BMS 电池管理硬件、射频/多层 PCB 电磁屏蔽、传感器/MEMS 及功能电子器件）的**中国专利（发明专利 + 实用新型专利）辅助撰写、多轮原生 Word 批注协作与形式/事实一致性核查 Agent Skill**。

- **零第三方依赖**：全部 OOXML（`.docx`）五书排版、原生 Word 批注注入与多轮回复解析、白底附图像素抽检、现有技术原文核验与 17 项合规检查均由 **100% Python 3 标准库**实现，无需 `pip install`。
- **现行法规对齐**：法条依据核对对齐《中华人民共和国专利法》（2020 年修正）及**《中华人民共和国专利法实施细则》（2023 年修订，2024-01-20 施行）**。
- **诚实能力边界**：本工具清洁模式产出统一命名为**《待人工终审清洁稿》**（辅助完成五书规范化重构、多轮批注确认、低级形式/拓扑/数据失真拦截；实质新颖性/创造性判断与最终递交把关仍须由发明人或执业专利代理师人工终审）。

---

## 一、 核心能力亮点

1. **原生 Word（`.docx`）五书分节排版与批注气泡往返工作流**
   - 自动生成符合国知局（CNIPA）排版习惯的五书分节文档：`说明书摘要` → `摘要附图` → `权利要求书` → `说明书`（技术领域 / 背景技术 / 发明或实用新型内容 / 附图说明 / 具体实施方式）→ `说明书附图`，每节页码独立从 `1` 起始。
   - 在正文精确子串锚点注入 `🔴 [法定缺陷/必答]`、`🟡 [保护范围策略]`、`🟢 [规范化润色]` 三级原生 Word 批注（兼容 Microsoft Word / WPS 回复），并可解析发明人的批注回复树、修订痕迹（`w:ins`/`w:del`）与跨版本段落 Diff。
2. **电子硬件专业撰写 SOP**
   - **发明专利**：提供**「宽保护 / 平衡推荐 / 保守高稳定」三套独立权利要求 1 候选方案**、电路原理图三级上位化概括法、“控制器被配置为…”功能性限定边界、软硬结合“硬件装置 + 控制方法 + 系统”布局。
   - **实用新型专利**：严格执行《专利法》第 2 条第 3 款三大违禁客体（计算机程序/算法、制造工艺、材料化学配方）拦截，并设**防虚构硬件电路最高红线**（严禁为规避软件客体擅自替发明人捏造原始交底书中不存在的模拟比较器/触发器电路）。
3. **外部证据双跳溯源 + 五态只追加阻塞账本（防幻觉护栏）**
   - **SI 工程单位大小写严格区分**：`10mΩ`（毫欧）与 `10MΩ`（兆欧）、`mV` 与 `MV`、`mA` 与 `MA` 严格保真。
   - **物理指标语义与数据性质绑定**：覆盖全文（含摘要与有益效果）的百分比、`1:3` 比值、`ppm/℃`、`倍`、`°` 等物理量，阻断“良品率 98% 冒充实测转换效率 98%”及“设计目标冒充实测数据”。
   - **五态批注回复意图识别（有回复 ≠ 已解决）**：识别 `OPEN` / `HOLD_REQUESTED` / `NEEDS_CLARIFICATION` / `REJECTED` / `VERIFIED`；发明人回复“尚未测试 / 不确定 / 请勿定稿”时硬阻断清洁稿生成；历史未决阻塞项在 `round_state.json` 中只追加持续继承。
   - **二元硬件连接拓扑极性校验**：自动拦截“权利要求写连接、具体实施方式写不连接”及“串联 vs 并联”前后拓扑冲突。
   - **检索保密脱敏与对比文献独立核验（`verify_prior_art.py`）**：联网检索前拦截含未公开私密参数的长句外发，实际抓取 Google Patents 核验对比文献标题与权利要求引文，拦截虚构专利号。

---

## 二、 工作流架构图

```mermaid
flowchart TD
    A["发明人提供原始交底书/初稿 (独立归档为不可变证据)"] --> B["Stage 0: 检索词脱敏检查 + verify_prior_art.py 抓取核验对比文献"]
    B --> C["Round 1: 特征对比矩阵 + 宽/平衡/保守三套独权方案 + 五书草稿"]
    C --> D["输出审校稿 v1.docx + 只追加账本 round_state.json 记录 OPEN 阻塞项"]
    D --> E["发明人在 Word 中回复批注 / 修改正文"]
    E --> F["解析反馈并判定回复语义状态 (OPEN / HOLD / NEEDS_CLARIFICATION / REJECTED / VERIFIED)"]
    F --> G{"全部历史 🔴 均为 VERIFIED 且 五子节/真实附图/拓扑极性/指标语义溯源全部通过?"}
    G -- "否 且未达轮次上限" --> H["持续继承未决阻塞项 -> 输出下一轮审校稿"]
    H --> E
    G -- "否 但达轮次上限或用户要求停稿" --> J["输出《带遗留法定风险交付版.docx》(--mode risk_hold)"]
    G -- "是" --> I["输出《待人工终审清洁稿.docx》(--mode clean) + 《人工终审复核清单》"]
```

---

## 三、 一键安装（支持 Antigravity / Claude Code / Codex / Cursor）

### 方式 1：直接克隆到全局 Skills 目录（推荐）

```bash
# Antigravity / Codex / 通用 .agents 目录
mkdir -p ~/.agents/skills
git clone https://github.com/promisingfuture0401/Standard_Invention_Patent_China_Skill.git ~/.agents/skills/cn-patent-drafter

# 如使用 Claude Code，也可软链接或克隆至 ~/.claude/skills/
mkdir -p ~/.claude/skills
ln -s ~/.agents/skills/cn-patent-drafter ~/.claude/skills/cn-patent-drafter
```

### 方式 2：使用 `skills` CLI 安装

```bash
npx skills add promisingfuture0401/Standard_Invention_Patent_China_Skill
```

### 验证安装（运行内置五层回归测试套件）

```bash
python3 ~/.agents/skills/cn-patent-drafter/tests/run_regression.py
```

---

## 四、 仓库目录结构

```text
Standard_Invention_Patent_China_Skill/
├── SKILL.md                               # Skill 主控工作流协议与五大准则
├── README.md                              # 项目说明、安装与 CLI 手册
├── LICENSE                                # MIT 开源许可
├── docs/
│   └── ARCHITECTURE_AND_DISTILLATION.md   # v3.0 架构设计、能力边界与安全状态机说明
├── references/
│   ├── prior_art_and_novelty_sop.md       # 检索保密脱敏、特征对比矩阵、反向六问与细则第39条单一性 SOP
│   ├── invention_hardware_sop.md          # 发明专利 SOP（三套权项方案、三级概括、2023细则第25条）
│   ├── utility_model_hardware_sop.md      # 实用新型 SOP（严禁虚构硬件电路警示、客体不适格转发明预警）
│   ├── cnipa_qc_checklist.md              # L1~L4 四级规则分类与 17 项自动化核查真实能力边界表
│   └── five_sections_template.md          # 五书 JSON Schema 与六重清洁稿硬校验规范
├── scripts/                               # 100% Python 3 标准库工具链
│   ├── parse_docx_feedback.py             # 解析 .docx 正文、修订记录、原生批注回复树与附图
│   ├── build_patent_docx.py               # 生成五书 .docx（含空子节/缺图阻断与只追加 round_state 账本）
│   ├── verify_prior_art.py                # 独立现有技术专利原文抓取核验与公网检索词保密脱敏检查器
│   ├── lint_patent_docx.py                # 17 项合规、拓扑与外部证据核查 CLI 入口
│   └── cnipa_lint/                        # 模块化核查核心包（6 个职责子模块）
└── tests/
    ├── fixtures/
    │   ├── granted_cn_patents.json        # 7 件真实中国授权电子硬件专利全文零误报基准（3发明B + 4实用U）
    │   └── messy_bms_disclosure.txt       # 粗糙口语化硬件交底书端到端测试样例
    └── run_regression.py                  # 五层回归套件（授权专利零误报 + 结构化消歧 + 防绕过 + 深层反例）
```

---

## 五、 命令行工具独立用法（可选）

除了在 AI Agent 对话中直接上传技术交底书自动触发外，也可以在终端独立调用内置脚本：

```bash
# 1. 公网检索前脱敏检查 & 对比专利原文独立抓取核验
python3 scripts/verify_prior_art.py --check-query "双向反激 电池主动均衡 H02J7/00"
python3 scripts/verify_prior_art.py --patent CN117595471B --output prior_art_verified.json

# 2. 解析任意带批注/修订的 Word 文档为结构化 JSON
python3 scripts/parse_docx_feedback.py 修改稿.docx --pretty

# 3. 生成带原生 Word 批注的审校稿（自动记录只追加状态账本 round_state.json）
python3 scripts/build_patent_docx.py \
  --spec draft_v1.json --output 审校稿_v1.docx --state round_state.json --mode review

# 4. 生成《待人工终审清洁稿》（强制核验外部原始证据链、五态批注账本、真实附图与硬件拓扑极性）
python3 scripts/build_patent_docx.py \
  --spec draft_clean.json --output 待人工终审清洁稿.docx --mode clean \
  --state round_state.json --evidence 原始交底书.docx 发明人回复稿_v1.docx

# 5. 运行 17 项严格核查
python3 scripts/lint_patent_docx.py 待人工终审清洁稿.docx \
  --type invention --spec draft_clean.json --state round_state.json \
  --evidence 原始交底书.docx 发明人回复稿_v1.docx --strict
```

---

## 六、 免责声明

本仓库提供的工具与撰写规范仅用于提升电子硬件领域技术交底整理、专利初稿结构化与多轮审校沟通效率，不构成正式法律意见。正式向国家知识产权局（CNIPA）递交专利申请前，请务必由发明人核实全部技术事实并交由执业专利代理师完成最终法律终审。
