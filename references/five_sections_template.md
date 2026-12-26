# 国知局五书标准结构模板与 `build_patent_docx.py` 数据规范（v3.0）

调用 `<SKILL_DIR>/scripts/build_patent_docx.py --spec draft.json --output out.docx --mode <review|clean|risk_hold>` 生成专利 Word 文档时，遵守以下 JSON Schema 与验证规范。

---

## 一、 `draft.json` 标准 JSON Schema

```json
{
  "patent_type": "invention",
  "delivery_mode": "review",
  "title": "一种双向有源均衡电池管理硬件电路及均衡控制方法",
  "comment_author": "专利代理评审AI",
  "prior_art_analysis": {
    "retrieval_track": "dual_track_sanitized_web_and_disclosure",
    "sanitized_queries": [
      "双向反激 电池主动均衡 硬件过流锁存 H02J7/00"
    ],
    "references": [
      {
        "label": "D1",
        "pub_number": "CN117595471B",
        "title": "一种锂电池bms主动均衡电路",
        "source_url": "https://patents.google.com/patent/CN117595471B/zh",
        "verified_fulltext": true,
        "verification_method": "verify_prior_art.py",
        "verified_quote": "1.一种锂电池BMS主动均衡电路，包括电池组，所述电池组包括N个串联的单体电芯，其特征在于，还包括N+1个开关控制模块……"
      }
    ],
    "objective_technical_problem": "如何在选通切换瞬态发生磁饱和过流时，不依赖微控制器软件中断响应延迟即可实现硬件级驱动闭锁保护。",
    "minimal_distinguishing_features": [
      "耦接于双向反激变换单元原边电流采样节点与栅极驱动使能端之间的硬件过流闭锁支路"
    ]
  },
  "data_provenance": [
    {
      "parameter": "原边采样电阻阻值",
      "value": "10mΩ",
      "evidence_type": "measured",
      "source": "inventor_raw",
      "confirmed": true,
      "origin_quote": "目前样板R_sense用的是10mΩ"
    },
    {
      "parameter": "均衡转换效率",
      "value": "91.5%",
      "evidence_type": "measured",
      "source": "inventor_raw",
      "confirmed": true,
      "origin_quote": "峰值电流4.2A下测出来均衡转换效率91.5%"
    }
  ],
  "abstract": "本发明属于电池管理硬件技术领域……（单一自然段，CPC折算≤300字，不含未溯源的百分比或效率数字）。",
  "abstract_figure": {
    "image_path": "/abs/path/to/fig1.png",
    "placeholder_text": "【此处放置摘要附图：请选用说明书附图中的图1，要求纯白底、纯阿拉伯数字标号】",
    "width_cm": 13.5
  },
  "claims": [
    "1、一种双向有源均衡电池管理硬件电路，其特征在于，包括：\n单体选通开关阵列（1）；\n双向反激变换单元（2），其原边绕组电连接所述单体选通开关阵列（1）的公共选通母线；\n硬件过流闭锁支路（3），耦接于所述双向反激变换单元（2）的原边电流采样节点与栅极驱动使能端之间；\n以及微控制器MCU（4），其脉宽调制PWM输出端电连接所述栅极驱动使能端。",
    "2、根据权利要求1所述的双向有源均衡电池管理硬件电路，其特征在于，所述硬件过流闭锁支路（3）包括原边采样电阻（31）、高速电压比较器（32）及锁存触发器（33）；所述原边采样电阻（31）的阻值为10mΩ。"
  ],
  "specification": {
    "technical_field": ["本发明属于电池管理硬件技术领域，具体涉及一种双向有源均衡电池管理硬件电路及均衡控制方法。"],
    "background_art": ["串联锂离子电池组……（客观陈述现有技术结构与缺陷，结尾仅落脚于待解决的技术问题，严禁在此泄露本案解决方案）。"],
    "summary_of_invention": ["为了解决上述技术问题，本发明提供了一种……"],
    "brief_description_of_drawings": [
      "图1为本发明实施例提供的整体电路连接框图；",
      "其中，附图标记说明如下：1：单体选通开关阵列；2：双向反激变换单元；3：硬件过流闭锁支路；31：原边采样电阻；32：高速电压比较器；33：锁存触发器；4：微控制器。"
    ],
    "detailed_description": ["实施例1\n如图1所示……（所有硬件部件连接关系必须与权利要求极性一致，不可出现权项写连接、实施例写不连接的拓扑矛盾）。"]
  },
  "drawings": [
    {"label": "图 1", "image_path": "/abs/path/to/fig1.png", "placeholder_text": "", "width_cm": 13.5}
  ],
  "comments": []
}
```

---

## 二、 v3.0 清洁稿（`--mode clean`）六重硬校验规则

1. **五书与五子节完整性**：`claims` 不能为空；`specification` 的五个子节（`technical_field`、`background_art`、`summary_of_invention`、`brief_description_of_drawings`、`detailed_description`）每一个都必须包含非空正文段落。
2. **真实附图文件存在性**：`clean` 模式下，`drawings`（及有附图时的 `abstract_figure`）中的 `image_path` **必须指向磁盘上真实存在的图片文件**；若路径为空或文件不存在，直接报错退出（`Exit Code 2`），绝不静默降级为默认占位文字！
3. **二元硬件连接拓扑无矛盾**：自动比对《权利要求书》与《具体实施方式》中的连接断言，拦截“连接 vs 不连接/断开”及“串联 vs 并联”前后冲突。
4. **大小写敏感工程单位 + 物理指标语义绑定**：
   * `origin_quote` 比对**严格区分大小写**（`10mΩ` 与 `10MΩ` 绝不等价）；
   * 自动比对数值所修饰的物理参数指标与数据性质（原始证据写“良品率 98%”绝不能用于背书稿件中的“转换效率 98%”；“目标 98%”绝不能用于背书“实测 98%”）。
5. **只追加跨轮次多状态账本（`round_state.json`）**：
   * 历史未决 `🔴` 批注持续继承，重发空批注审校稿或传入不存在的 `--state` 文件均无法清除历史阻塞；
   * 发明人批注回复若包含“不能确认 / 尚未测试 / 不知道 / 请勿定稿”，状态机判定为 `HOLD_REQUESTED` 或 `NEEDS_CLARIFICATION` 并硬阻断清洁稿生成。
6. **对比文献核验防伪造**：拦截非法/全零假专利号（如 `CN000000000B`）、无效测试域名（如 `example.invalid`）以及无标题/无原文引文的空口 `verified_fulltext: true` 声明。
