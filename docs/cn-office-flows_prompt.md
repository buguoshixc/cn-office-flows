# CN Office Flows（`cn-office-flows`）— 执行 Prompt

> 主题：中文业务流系列包 · 双发策略：Antigravity + Claude Code
> 使用说明：可直接将下方「通用前置规范 + 专属执行 Prompt」一并复制给 Antigravity（`agy`）或 Claude Code 启动开发。

## 通用前置规范

```text
请严格遵守以下 Antigravity 插件工程规范（若为双发仓库，同时兼容 Claude Code）：
1. Manifest：
   - 仅 Antigravity 仓库放根目录 `plugin.json`；双发仓库放 `.antigravity-plugin/plugin.json` 和 `.claude-plugin/plugin.json`，组件目录（`skills/`、`agents/`、`rules/`、`scripts/`、`hooks.json`、`mcp_config.json`）统一放仓库根目录。
   - `$schema` 指向 `https://antigravity.google/schemas/v1/plugin.json`。
   - `name` 必须为小写 kebab-case；`displayName` 严禁带 Antigravity/Gemini/Claude/Cursor 前缀或 Plugin/MCP 后缀；`description` 控制在 120–160 字符；`suggestedPrompts` 最多 3 条。
2. Skills：`skills/<skill-name>/SKILL.md` 的 YAML frontmatter `name` 必须与父目录名完全一致。
3. Rules：`rules/*.md` 的 `globs` 必须是逗号分隔字符串（如 `"*.ts, *.tsx"`），绝不能写成 YAML 数组；常驻规则放 `rules/AGENTS.md`（不写 frontmatter）。
4. Hooks：`hooks.json` 的命令必须使用相对路径（如 `node ./scripts/gate.mjs`），不要用 `${PLUGIN_ROOT}`；非 0 退出码会被忽略（fail-open），因此 `PreToolUse` 拦截必须向 stdout 输出 `{"decision":"deny","reason":"..."}`，`Stop` 拦截必须向 stdout 输出 `{"decision":"continue","reason":"..."}`。
5. MCP：使用 `${PLUGIN_ROOT}` 和 `${PLUGIN_DATA}`，禁止硬编码绝对路径。
6. 交付前必须完成：编写中英双语 `README.md`（含安装命令、清晰的功能边界与验收示例）、提供 128x128 SVG Logo（深浅色可读）、编写自动化测试脚本，并确保 `agy plugin validate --strict .` 零 error 零 warning。
```

## 专属执行 Prompt

```text
请从零初始化并构建双发插件仓库 `cn-office-flows`（displayName: `CN Office Flows`，同时支持 Antigravity 与 Claude Code）。

【定位与卖点】
面向中文真实办公场景的标准化工作流包：覆盖公文合规排版、合同条款逐条比对与周报/报销自动汇总。

【功能边界】
必须实现：
1. `skills/cn-official-doc/SKILL.md` + `scripts/check-official-doc.py`：
   - 按常见中文公文/国企规范（页面边距、仿宋/黑体/楷体层级、行距、标题序号 `一、（一）1.（1）`、落款与日期格式）自动检查并生成标准 `.docx`/`.pdf`，附带逐项合规检查表。
2. `skills/cn-contract-diff/SKILL.md` + `scripts/diff-contracts.py`：
   - 输入两版中文合同（`.docx` 或 `.pdf`），忽略纯空白/排版噪音，按条款对齐输出结构化《合同实质差异表》（重点高亮金额、付款节点、违约金、知识产权、管辖法院与单方解约权变化），并固定附带"仅供参考、不构成正式法律意见"的免责声明。
3. `skills/cn-weekly-expense/SKILL.md` + `scripts/build-expense-xlsx.py`：
   - 将零散聊天记录/日志整理为结构化中文周报（本周进展/关键产出/风险与需协调项/下周计划），并将多条报销明细/发票信息汇总为带 `SUM` 公式和分类小计的 `.xlsx` 报销表。
4. `rules/cn-writing-style.md`：使用逗号分隔 `globs: "*.md, *.docx"`（注意用引号包裹），规范中文书面表达（去翻译腔、统一全角标点、规范数字与单位格式）。
5. 为上述 3 个场景各提供 1 组脱敏中文测试样例与自动验收脚本。

明确不做：
- 不做客户端界面汉化、主题皮肤或任何 UI 注入。
- 不提供正式法律合规担保或在线电子签章对接。

【目录与交付】
- 采用 `.antigravity-plugin/plugin.json` + `.claude-plugin/plugin.json` 双发结构，提供中文为主、附英文简介的 `README.md` 与 `assets/logo.svg`，跑通全部样例测试与 `agy plugin validate --strict .`。
```
