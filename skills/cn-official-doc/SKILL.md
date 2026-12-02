---
name: cn-official-doc
description: >-
  Use this skill when the user wants to inspect, format, fix, or generate Chinese
  official documents (中文公文：通知、请示、报告、函、纪要等) according to GB/T 9704-2012
  party/government or state-owned/enterprise standards, and export compliant .docx
  or .pdf files with an item-by-item compliance checklist.
---

# 中文公文合规排版（`cn-official-doc`）

按党政机关公文格式国家标准（GB/T 9704-2012）或国企/企业通用公文规范，自动检查现有公文版式、从结构化内容一键生成合规 `.docx`/`.pdf`，或直接修复不合规的 `.docx`，并输出逐项合规检查表。

详细参数对照见 [GB/T 9704-2012 与国企公文参数速查](./references/gb-t-9704-guide.md)。

## 工作流步骤

### 1. 确认场景模式与规范预设

先判断用户诉求属于以下哪类操作，以及适用的规范预设（默认 `gov`）：

- **检查模式（`check`）**：用户提供已有 `.docx` 或 `.pdf`，要求核查版式合规性。
- **生成模式（`generate`）**：用户提供正文草稿、Markdown 或结构化 JSON，要求排版并导出标准 `.docx`（及可选 `.pdf`）。
- **修复模式（`fix`）**：用户提供格式混乱的 `.docx`，要求保留正文内容并一键重排为合规公文。
- **预设选择**：
  - `gov`（默认）：严格执行 GB/T 9704-2012 党政机关公文格式。
  - `soe`：常见国企与大中型企业办公公文规范（页边距与字号略有放宽）。
  - `--profile <custom.json>`：当用户有本单位专属红头/页边距/字号规范时，用 JSON 覆盖默认预设。

### 2. 准备结构化输入（仅 `generate` 模式）

若用户只给了口语化草稿，先整理为带可选 YAML frontmatter 的 Markdown 文件再交由脚本排版：

```markdown
---
issuer: 某某集团有限公司办公室
doc_number: 某办发〔2026〕18号
title: 关于开展2026年度信息安全专项检查的通知
recipient: 各职能部门、各下属子公司：
sign_off: 某某集团有限公司办公室
date: 2026年12月2日
attachment: 1. 信息安全自查评分表
---

为全面提升公司信息系统安全防护水平……

一、检查范围与重点

（一）基础网络与边界防护

1. 核查核心业务系统访问控制策略……

（1）重点排查未授权公网暴露端口。
```

整理草稿时注意：
- 核实四级标题序号严格遵循 `一、` → `（一）` → `1.` → `（1）`，不得跳级或混用标点。
- 成文日期用阿拉伯数字且不补零（如 `2026年12月2日`，不写 `2026-12-02` 或 `2026年05月08日`）。
- 缺失的发文机关、主送机关或落款日期切勿臆造，先向用户确认或明确标注 `待确认`。

### 3. 调用排版与检查脚本

脚本路径：[check-official-doc.py](../../scripts/check-official-doc.py)

```bash
# 1) 检查已有公文（Markdown 检查表）
python scripts/check-official-doc.py check input.docx --preset gov --format markdown

# 2) 从 Markdown/JSON 生成合规 DOCX + PDF，并保存合规检查报告
python scripts/check-official-doc.py generate draft.md --output out.docx --pdf out.pdf --pdf-engine auto --preset gov --report check-report.md

# 3) 自动重排修复不合规 DOCX
python scripts/check-official-doc.py fix messy.docx --output fixed.docx --pdf fixed.pdf --preset gov --report fix-report.md
```

**PDF 导出引擎说明（`--pdf-engine`）**：
- `auto`（默认）：依次尝试 `LibreOffice (soffice)` → Windows 本机 `Microsoft Word COM`（100% 还原 `.docx` 版式）→ `PyMuPDF` 嵌入系统中文字体降级渲染（降级时会在结果中明确提示）。
- 若目标环境无任何 PDF 引擎或仅需 Word 文档，可传 `--pdf-engine none` 仅输出 `.docx`。

### 4. 交付与验收汇报

向用户汇报结果时必须包含：
1. 生成或修复后的 `.docx` / `.pdf` 文件路径（以及所用预设与 PDF 导出引擎；若触发了 PyMuPDF 降级渲染，明确提示可能与 Word 存在极细微分页差异）。
2. 脚本产出的**逐项合规检查表**（包含纸张尺寸、页边距、主标题、正文字体字号、行距与首行缩进、四级序号及层级字体、落款与成文日期、页码共 8 大项的实测结果与 `PASS` / `WARN` / `FAIL` 状态）。
3. 若存在 `FAIL` 或 `WARN`，列出具体定位段落与修复建议；在 `generate` / `fix` 模式下须确保最终产出为 **0 FAIL** 后再交付。
