---
name: cn-weekly-expense
description: >-
  Use this skill when the user wants to distill scattered Chinese chat logs,
  meeting notes, or invoice snippets into a structured Chinese weekly report
  (本周进展/关键产出/风险与需协调项/下周计划) and/or aggregate reimbursement items
  and invoices into a finance-ready .xlsx expense workbook with live SUM, SUMIF,
  and COUNTIF formulas and duplicate-invoice alerts.
---

# 中文周报与报销整理（`cn-weekly-expense`）

将零散的微信/钉钉/飞书聊天记录、工作日志与电子发票文本，一键提炼为结构化中文周报，并生成带 `SUM` / `SUMIF` / `COUNTIF` 实时公式、价税分离与重复发票预警的双 Sheet 财务标准 `.xlsx` 报销表。

模板与费用分类规范见 [周报模板与报销科目说明](./references/templates.md)。

## 联动工作流

### 场景 A：零散工作记录 → 结构化中文周报

从用户提供的聊天记录、日程或流水账中提炼周报，严格遵守以下原则：
1. **固定四大板块**（见 [模板参考](./references/templates.md)）：
   - `一、本周进展`（按项目/主题归类，结论先行、写明完成比例或量化数据）
   - `二、关键产出`（可交付物、文档、上线版本、签约金额等硬成果）
   - `三、风险与需协调项`（逐条写清风险描述、影响范围、需协助对象与期望截止时间）
   - `四、下周计划`（具象可验收目标，标注预计完成时间）
2. **去流水账与空话**：剔除“开会讨论了一下”“持续跟进”“进一步优化”等无信息量表述；未出现的数据切勿脑补，缺失信息标注 `待确认`。
3. **不混入报销明细**：如果原始材料中同时混有工作记录和发票/报销记录，先做信息分流——工作记录进周报，报销条目进财务表。

### 场景 B：发票/报销记录 → 带公式财务标准 `.xlsx`

1. **信息抽取与核对**：
   - 若原始文本极其零散（如多段口语聊天或截图 OCR 文本），先由 Agent 抽取并整理为结构化 JSON（参考下方 Schema），核对日期、类别、金额、税率、发票号与报销人；若原始文本本身较规整，也可直接把 `.txt` 传给脚本内置解析器。
   - 标准费用类别：`差旅交通`、`住宿费`、`餐饮招待`、`办公采购`、`通讯与软件服务`、`会议培训`、`其他`。

   结构化 JSON 输入示例：
   ```json
   {
     "meta": {
       "applicant": "陈明",
       "department": "华东解决方案部",
       "period": "2026-11-23 至 2026-11-29",
       "apply_date": "2026-12-02"
     },
     "items": [
       {
         "date": "2026-11-24",
         "category": "差旅交通",
         "description": "上海虹桥至杭州东往返高铁票（客户方案汇报）",
         "invoice_no": "24312000000881234501",
         "tax_rate": 0.09,
         "amount": 146.50,
         "applicant": "陈明",
         "notes": "电子客票"
       }
     ]
   }
   ```

2. **调用 Excel 生成脚本**：

   脚本路径：[build-expense-xlsx.py](../../scripts/build-expense-xlsx.py)

   ```bash
   # 从结构化 JSON 生成双 Sheet 报销表 + 财务导入 CSV + 校验摘要 JSON
   python scripts/build-expense-xlsx.py \
     --input expenses.json \
     --output 报销明细表.xlsx \
     --export-csv 报销明细_财务导入.csv \
     --summary-json summary.json

   # 也可直接从原始中文报销/发票文本或 CSV 生成
   python scripts/build-expense-xlsx.py \
     --input raw-invoices.txt \
     --output 报销明细表.xlsx \
     --applicant 陈明 \
     --department 华东解决方案部 \
     --period "2026-11-23 至 2026-11-29"
   ```

3. **结果核验与交付汇报**：
   - 检查 `--summary-json` 返回的总笔数、分类小计、含税总额与人民币大写，确认与源单据一致。
   - **重点提醒异常**：若存在**重复发票号预警**、缺失发票号或价税尾差提示，必须在回复中明确列出具体行号与发票号，提醒用户在提交财务审批前复核。
   - 说明生成的双 Sheet 结构：`报销汇总`（带 `COUNTIF`/`SUMIF`/`SUM` 公式、人民币大写与审批签字栏）与 `报销明细`（无合并单元格的平面表头 + 底部 `SUM` 汇总，便于直接导入财务系统）。
