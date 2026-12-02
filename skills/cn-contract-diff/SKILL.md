---
name: cn-contract-diff
description: >-
  Use this skill when the user wants to compare two versions of a Chinese contract
  (.docx or .pdf, including cross-format comparisons), filter out whitespace and
  punctuation formatting noise, and generate a structured risk-tagged substantive
  difference table highlighting changes in amounts, payment milestones, liquidated
  damages, IP ownership, jurisdiction, and unilateral termination rights.
---

# 中文合同差异比对（`cn-contract-diff`）

采用「确定性脚本逐条对齐打标 + Agent 语义复核」双阶段机制，输入两版中文合同（`.docx` / `.pdf`，支持跨格式比对），过滤纯空白、换行、页眉页码与纯标点噪音，零遗漏输出《合同实质差异表》。

风险审阅清单见 [六大核心条款与隐蔽陷阱复核清单](./references/risk-checklist.md)。

> **强制底线**：无论向用户输出简报还是完整差异表，均**必须**原样保留“仅供参考、不构成正式法律意见”的免责声明，不得省略、弱化或做出正式法律合规担保。

## 两阶段工作流

### 第一阶段：确定性脚本抽取、对齐与初筛

调用脚本 [diff-contracts.py](../../scripts/diff-contracts.py)，对两版合同执行完整文本与表格抽取、页眉页码清洗、条款智能对齐及高风险打标：

```bash
# 输出 Markdown 差异表 + 机器可读 JSON（推荐）
python scripts/diff-contracts.py contract_v1.docx contract_v2.docx \
  --format both \
  --output diff-report.md \
  --json-output diff-report.json

# 也支持 PDF vs PDF 或 DOCX vs PDF 跨格式比对
python scripts/diff-contracts.py contract_v1.pdf contract_v2.pdf --format markdown
```

异常处理规范：
- 若脚本提示“检测到疑似扫描件/纯图片 PDF”，直接告知用户该 PDF 缺乏文本层，建议先做 OCR 后再比对，切勿臆测未提取的条款内容。
- 脚本默认自动忽略纯空白、换行、全半角纯标点差异，并在摘要中统计已过滤的噪音条数；如用户需要核查纯格式改动，可追加 `--include-noise`。

### 第二阶段：Agent 语义复核与业务风险解读

读取第一阶段生成的 Markdown 与 JSON，对照 [风险复核清单](./references/risk-checklist.md) 逐条核查：

1. **金额与大小写一致性**：检查正文与付款表格中的金额、税率、大写金额是否同步修改，避免“正文改了、表格没改”或大小写冲突。
2. **主体与义务反转**：重点复核涉及 `甲方`/`乙方`、`不得`/`有权`/`无需`/`应当` 变动的条款，确认责任是否被悄悄转移。
3. **跨条款联动影响**：例如“验收周期延长”联动影响“尾款支付时点”，“知识产权归属变更”联动影响“开源/通用组件复用权”。
4. **补充可操作谈判建议**：针对每条 **高风险** 改动，给出 1–2 句务实的商谈/回退建议（例如建议恢复原赔偿上限、补充书面催告宽限期等），但明确标注为商业辅助建议而非正式法律意见。

### 输出交付要求

最终回复必须包含：
1. 顶部与底部的**法定免责声明**（明确包含“仅供参考、不构成正式法律意见”）。
2. **变更总览**：V1/V2 条款数、实质改动数（修改/新增/删除）、高风险条数、已自动忽略的纯格式/标点噪音数。
3. **《合同实质差异表》**：按风险等级降序排列，逐条列明条款编号与名称、变更类型、风险等级、命中风险维度、V1 原文摘要、V2 新文摘要、实质变动要点及复核提示。
