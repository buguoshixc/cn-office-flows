# CN Office Flows

<p align="center">
  <img src="./assets/logo.svg" alt="CN Office Flows Logo" width="112" height="112" />
</p>

面向中文真实办公场景的双发标准化工作流插件包（同时兼容 **Antigravity** 与 **Claude Code**）：一键完成 **中文公文合规排版**、**合同条款逐条实质比对** 与 **周报/财务报销明细自动化汇总**。

---

## 核心功能与边界

### 做什么（In Scope）

| 办公场景 | 技能名称 | 核心脚本 | 核心能力 |
| --- | --- | --- | --- |
| **1. 公文合规排版** | `cn-official-doc` | [`scripts/check-official-doc.py`](./scripts/check-official-doc.py) | 内置 **GB/T 9704-2012 党政机关公文（`gov`）** 与 **国企/企业通用（`soe`）** 双预设（支持 `--profile` 自定义 JSON）；提供 `check` 合规检查、`generate` 从 Markdown/JSON 生成、`fix` 自动重排修复三大模式；逐项输出合规检查表，并支持 `LibreOffice → Windows Word COM → PyMuPDF` 多引擎导出 `.pdf`。 |
| **2. 合同差异比对** | `cn-contract-diff` | [`scripts/diff-contracts.py`](./scripts/diff-contracts.py) | 支持 `.docx` 与 `.pdf`（含跨格式）两版合同比对；完整抽取段落与付款/报价表格、自动过滤纯空白/换行/页眉页码与全半角纯标点噪音；按条款智能对齐并确定性高亮 **金额与税费、付款节点、违约责任、知识产权、管辖与争议、解约与期限** 六大高风险维度，固定附带法律免责声明。 |
| **3. 周报与报销整理** | `cn-weekly-expense` | [`scripts/build-expense-xlsx.py`](./scripts/build-expense-xlsx.py) | 将零散微信/飞书/钉钉记录提炼为四段式中文周报（本周进展/关键产出/风险与需协调项/下周计划），并把 JSON / CSV / 原始中文发票文本汇总为双 Sheet 财务标准 `.xlsx`（`报销汇总` 含 `COUNTIF`/`SUMIF`/`SUM` 实时公式、人民币大写与审批栏；`报销明细` 含平面财务字段、价税分离、`SUM` 汇总与**重复发票号高亮预警**）。 |
| **4. 中文书面规范** | 规则集 `rules/` | `rules/cn-writing-style.md` + `rules/AGENTS.md` | 编辑 `.md` / `.docx` 时自动生效中文表达规范（去翻译腔、统一全角标点、规范数字/单位/金额写法），常驻规则负责路由与合同免责底线约束。 |

### 明确不做（Out of Scope）

- 不做客户端界面汉化、主题皮肤或任何 UI 注入。
- 不提供正式法律合规担保、律师背书或在线电子签章对接（合同比对结果固定标注“仅供参考、不构成正式法律意见”）。

---

## 安装与环境准备

### 1. 安装插件

**Antigravity（`agy` CLI）**：

```bash
# 从本地仓库路径安装
agy plugin install /path/to/cn-office-flows

# 或从 GitHub 仓库直接安装
agy plugin install https://github.com/buguoshixc/cn-office-flows
```

**Claude Code**：

```bash
# 在 Claude Code 会话中通过插件命令添加 GitHub 仓库或本地目录
/plugin marketplace add https://github.com/buguoshixc/cn-office-flows
/plugin install cn-office-flows
```

### 2. 安装 Python 依赖

脚本均内嵌 PEP 723 元数据（支持 `uv run` 自动隔离执行），也可直接使用 `pip` 安装轻量依赖：

```bash
pip install -r requirements.txt
# 可选：若无 LibreOffice 且非 Windows Word 环境，可额外安装 PyMuPDF 用于纯 Python PDF 渲染与高速解析
pip install PyMuPDF>=1.24.0
```

> 若系统安装了 LibreOffice（`soffice`）或 Windows 版 Microsoft Word，`check-official-doc.py` 将优先调用它们以 100% 还原 `.docx` 版式导出 `.pdf`；若两者均不可用，则自动降级为 `PyMuPDF` 嵌入系统中文字体渲染并给出降级提示。

---

## 快速上手与验收示例

仓库在 [`examples/`](./examples/) 中提供了 3 组完整脱敏中文样例，可直接运行验证：

### 场景 1：公文合规排版（检查 / 生成 / 修复）

```bash
# 从结构化 Markdown 一键生成 GB/T 9704-2012 合规 DOCX + PDF
python scripts/check-official-doc.py generate examples/official-doc/sample-notice.md \
  --output tmp/notice-compliant.docx \
  --pdf tmp/notice-compliant.pdf \
  --preset gov

# 检查不合规样例并输出逐项合规检查表
python scripts/check-official-doc.py check examples/official-doc/sample-noncompliant.docx \
  --preset gov --no-fail-exit

# 一键自动修复不合规公文并自检通过
python scripts/check-official-doc.py fix examples/official-doc/sample-noncompliant.docx \
  --output tmp/notice-fixed.docx --preset gov
```

### 场景 2：两版合同实质差异比对

```bash
# 比对两版 DOCX（包含正文与付款里程碑表格），输出 Markdown 差异表与 JSON
python scripts/diff-contracts.py \
  examples/contract-diff/contract-v1.docx \
  examples/contract-diff/contract-v2.docx \
  --format both \
  --output tmp/contract-diff.md \
  --json-output tmp/contract-diff.json

# 也支持两版 PDF 或 DOCX vs PDF 跨格式比对
python scripts/diff-contracts.py \
  examples/contract-diff/contract-v1.pdf \
  examples/contract-diff/contract-v2.pdf \
  --format markdown
```

### 场景 3：周报与带公式报销明细表

```bash
# 从混杂工作日志与电子发票的原始中文文本直接生成双 Sheet 报销表 + 财务导入 CSV
python scripts/build-expense-xlsx.py \
  --input examples/weekly-expense/raw-worklog-and-invoices.txt \
  --output tmp/expense-report.xlsx \
  --export-csv tmp/expense-flat.csv \
  --summary-json tmp/expense-summary.json \
  --applicant 陈明 \
  --department 华东解决方案部 \
  --period "2026-11-23 至 2026-11-29"
```

---

## 自动化验收与插件严格校验

```bash
# 1. 运行全量端到端自动化验收测试（覆盖全部 3 个场景与离线插件校验）
python tests/run_acceptance_tests.py

# 2. 运行内置离线严格校验器（零 error 零 warning）
python scripts/validate-plugin.py --strict .

# 3. 在已安装 Antigravity CLI 的环境中执行官方严格校验
agy plugin validate --strict .
```

---

## 仓库目录结构

```text
cn-office-flows/
├── .antigravity-plugin/plugin.json   # Antigravity 插件清单
├── .claude-plugin/plugin.json        # Claude Code 插件清单
├── assets/logo.svg                   # 128×128 深浅双主题可读矢量 Logo
├── rules/
│   ├── AGENTS.md                     # 常驻路由与免责边界规则（无 frontmatter）
│   └── cn-writing-style.md           # 中文书面表达规范（globs: "*.md, *.docx"）
├── skills/
│   ├── cn-official-doc/              # 公文合规排版技能与 GB/T 9704 速查
│   ├── cn-contract-diff/             # 合同差异比对技能与风险复核清单
│   └── cn-weekly-expense/            # 周报与报销汇总技能与模板参考
├── scripts/
│   ├── check-official-doc.py         # 公文检查 / 生成 / 修复与多引擎 PDF 导出
│   ├── diff-contracts.py             # DOCX/PDF 合同去噪对齐与六大风险打标
│   ├── build-expense-xlsx.py         # 双 Sheet 公式报销表与重复发票预警
│   └── validate-plugin.py            # 双发插件严格离线校验器
├── examples/                         # 3 组脱敏中文办公验收样例
├── tests/run_acceptance_tests.py     # 全量端到端自动化验收测试套件
├── docs/                             # 原始立项与需求设计文档（非运行时组件）
├── requirements.txt                  # Python 轻量依赖清单
└── README.md                         # 中英双语说明文档
```

> 说明：`docs/` 目录下保存了项目原始需求设计与执行 Prompt 文档（`cn-office-flows.md`、`cn-office-flows_prompt.md`），仅供开发维护与发布溯源参考，不属于插件运行时加载组件。

---

## English Overview

**CN Office Flows** (`cn-office-flows`) is a dual-release workflow plugin compatible with both **Antigravity** and **Claude Code**, tailored for real-world Chinese enterprise office operations:

1. **Official Document Compliance (`cn-official-doc`)**: Audits, formats, generates, and auto-fixes Chinese official documents (`.docx` / `.pdf`) following **GB/T 9704-2012** (`gov`) and state-owned/corporate (`soe`) standards, complete with an item-by-item compliance checklist and progressive PDF export (`LibreOffice → Windows Word COM → PyMuPDF`).
2. **Substantive Contract Diffing (`cn-contract-diff`)**: Compares two versions of Chinese contracts (`.docx` / `.pdf`, including embedded payment tables), filters whitespace/punctuation/header noise, aligns clauses across edits and renumbering, and flags six core commercial/legal risk dimensions (amounts & taxes, payment milestones, liquidated damages, IP ownership, jurisdiction, and unilateral termination). Every report permanently includes a non-legal-advice disclaimer.
3. **Weekly Report & Reimbursement Automation (`cn-weekly-expense`)**: Converts scattered Chinese chat logs and invoice snippets into structured four-section weekly reports and a finance-ready two-sheet `.xlsx` workbook featuring live `COUNTIF`/`SUMIF`/`SUM` formulas, tax splitting, uppercase RMB conversion, and duplicate-invoice alerts.

**Explicit Non-Goals**: No IDE/client UI localization, theme skins, UI injection, formal legal guarantees, or e-signature integrations.

**Quick Verification**:

```bash
pip install -r requirements.txt
python tests/run_acceptance_tests.py
python scripts/validate-plugin.py --strict .
agy plugin validate --strict .
```
