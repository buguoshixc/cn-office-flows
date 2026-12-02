#!/usr/bin/env python3
# /// script
# requires-python = ">=3.10"
# dependencies = []
# ///
"""Strict offline plugin validator for dual-release Antigravity + Claude Code plugins.

Mirrors the strict checks of `agy plugin validate --strict .` alongside Claude Code
manifest compatibility checks, skill frontmatter checks, rule globs format checks,
SVG logo validation, script syntax checks, and README completeness checks.
"""

from __future__ import annotations

import argparse
import json
import py_compile
import re
import shutil
import subprocess
import sys
import xml.etree.ElementTree as ET
from pathlib import Path

for _stream in (sys.stdout, sys.stderr):
    if hasattr(_stream, "reconfigure"):
        try:
            _stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass

EXPECTED_SCHEMA = "https://antigravity.google/schemas/v1/plugin.json"
ALLOWED_AGY_KEYS = {
    "$schema",
    "name",
    "displayName",
    "version",
    "description",
    "author",
    "logo",
    "suggestedPrompts",
    "homepage",
    "repository",
    "disabled",
}
FORBIDDEN_PREFIXES = ("antigravity", "gemini", "claude", "cursor")
FORBIDDEN_SUFFIXES = ("plugin", "mcp")
KEBAB_RE = re.compile(r"^[a-z0-9]+(?:-[a-z0-9]+)*$")
SEMVER_RE = re.compile(r"^\d+\.\d+\.\d+(?:-[0-9A-Za-z.-]+)?(?:\+[0-9A-Za-z.-]+)?$")


def parse_frontmatter(text: str) -> tuple[bool, dict[str, object], list[str]]:
    """Minimal YAML frontmatter parser that strictly preserves scalar vs list types."""
    lines = text.splitlines()
    if not lines or lines[0].strip() != "---":
        return False, {}, []
    end_idx = None
    for i in range(1, len(lines)):
        if lines[i].strip() == "---":
            end_idx = i
            break
    if end_idx is None:
        return True, {}, ["YAML frontmatter 缺少闭合的 `---` 分隔线"]

    fm_lines = lines[1:end_idx]
    data: dict[str, object] = {}
    errors: list[str] = []
    i = 0
    while i < len(fm_lines):
        raw = fm_lines[i]
        stripped = raw.strip()
        if not stripped or stripped.startswith("#"):
            i += 1
            continue
        if ":" not in raw:
            errors.append(f"frontmatter 无法解析行：{raw}")
            i += 1
            continue
        key, val = raw.split(":", 1)
        key = key.strip()
        val = val.strip()
        if val in (">-", ">", "|", "|-"):
            block_lines = []
            i += 1
            while i < len(fm_lines) and (fm_lines[i].startswith((" ", "\t")) or not fm_lines[i].strip()):
                block_lines.append(fm_lines[i].strip())
                i += 1
            data[key] = " ".join(ln for ln in block_lines if ln)
            continue
        if val == "":
            # Check for YAML list items
            arr = []
            j = i + 1
            while j < len(fm_lines) and fm_lines[j].lstrip().startswith("- "):
                arr.append(fm_lines[j].lstrip()[2:].strip())
                j += 1
            if arr:
                data[key] = arr
                i = j
                continue
            data[key] = ""
            i += 1
            continue
        if val.startswith("[") and val.endswith("]"):
            data[key] = [x.strip().strip('"').strip("'") for x in val[1:-1].split(",") if x.strip()]
            i += 1
            continue
        if (val.startswith('"') and val.endswith('"')) or (val.startswith("'") and val.endswith("'")):
            data[key] = val[1:-1]
        else:
            data[key] = val
        i += 1
    return True, data, errors


def validate_plugin(root: Path, run_agy: bool = False) -> tuple[list[str], list[str], list[str]]:
    errors: list[str] = []
    warnings: list[str] = []
    passed: list[str] = []

    agy_manifest_path = root / ".antigravity-plugin" / "plugin.json"
    claude_manifest_path = root / ".claude-plugin" / "plugin.json"
    root_manifest_path = root / "plugin.json"

    # 1. Dual-release layout check
    if root_manifest_path.exists():
        errors.append("双发仓库不应在根目录放置 plugin.json，应仅放于 .antigravity-plugin/ 与 .claude-plugin/")
    if not agy_manifest_path.exists():
        errors.append("缺少 .antigravity-plugin/plugin.json")
    if not claude_manifest_path.exists():
        errors.append("缺少 .claude-plugin/plugin.json")

    agy_data: dict = {}
    if agy_manifest_path.exists():
        try:
            agy_data = json.loads(agy_manifest_path.read_text(encoding="utf-8"))
        except Exception as exc:
            errors.append(f".antigravity-plugin/plugin.json 解析失败：{exc}")

    if agy_data:
        unknown = sorted(set(agy_data.keys()) - ALLOWED_AGY_KEYS)
        if unknown:
            errors.append(f".antigravity-plugin/plugin.json 存在未声明顶层字段：{unknown}")

        if agy_data.get("$schema") != EXPECTED_SCHEMA:
            errors.append(f"$schema 必须为 {EXPECTED_SCHEMA}，当前为 {agy_data.get('$schema')!r}")

        name = agy_data.get("name", "")
        if not isinstance(name, str) or not KEBAB_RE.match(name):
            errors.append(f"name 必须为小写 kebab-case，当前为 {name!r}")

        disp = agy_data.get("displayName", "")
        if not isinstance(disp, str) or not disp.strip():
            errors.append("缺少有效的 displayName")
        else:
            low = disp.strip().lower()
            for pre in FORBIDDEN_PREFIXES:
                if low.startswith(pre):
                    errors.append(f"displayName 严禁包含前缀 {pre!r}：{disp!r}")
            for suf in FORBIDDEN_SUFFIXES:
                if low.endswith(suf):
                    errors.append(f"displayName 严禁包含后缀 {suf!r}：{disp!r}")

        ver = agy_data.get("version", "")
        if not isinstance(ver, str) or not SEMVER_RE.match(ver):
            errors.append(f"version 必须为合法 SemVer，当前为 {ver!r}")

        desc = agy_data.get("description", "")
        if not isinstance(desc, str) or not (120 <= len(desc) <= 160):
            errors.append(
                f"description 长度必须控制在 120–160 字符，当前为 {len(desc) if isinstance(desc, str) else 'N/A'} 字符"
            )

        prompts = agy_data.get("suggestedPrompts", [])
        if not isinstance(prompts, list) or not (1 <= len(prompts) <= 3):
            errors.append(f"suggestedPrompts 需为 1–3 条非空字符串，当前条数：{len(prompts) if isinstance(prompts, list) else 'N/A'}")
        elif any(not isinstance(p, str) or not p.strip() for p in prompts):
            errors.append("suggestedPrompts 中包含空字符串或非字符串项")

        logo_rel = agy_data.get("logo")
        if not logo_rel or not isinstance(logo_rel, str):
            warnings.append("未配置 logo 字段")
        else:
            if logo_rel.startswith(("http://", "https://", "/")) or (len(logo_rel) > 1 and logo_rel[1] == ":"):
                errors.append(f"logo 必须为相对路径：{logo_rel!r}")
            else:
                logo_path = root / logo_rel
                if not logo_path.exists():
                    errors.append(f"logo 文件不存在：{logo_rel}")
                elif logo_path.suffix.lower() == ".svg":
                    try:
                        svg_root = ET.fromstring(logo_path.read_text(encoding="utf-8"))
                        w = svg_root.attrib.get("width", "")
                        h = svg_root.attrib.get("height", "")
                        vb = svg_root.attrib.get("viewBox", "")
                        if w != "128" or h != "128" or vb != "0 0 128 128":
                            errors.append(
                                f"SVG logo 需为 128x128 (viewBox='0 0 128 128')，当前 width={w!r} height={h!r} viewBox={vb!r}"
                            )
                        for elem in svg_root.iter():
                            if elem.tag.rsplit("}", 1)[-1] == "text":
                                warnings.append("SVG logo 包含 <text> 元素，可能因跨平台缺字体导致渲染差异")
                        passed.append(f"SVG Logo 128×128 矢量校验通过（{logo_rel}）")
                    except Exception as exc:
                        errors.append(f"SVG logo XML 解析失败：{exc}")
        passed.append(f"Antigravity manifest 校验完成（description={len(desc)} chars）")

    # 2. Claude Code manifest check
    if claude_manifest_path.exists():
        try:
            c_data = json.loads(claude_manifest_path.read_text(encoding="utf-8"))
            if agy_data and c_data.get("name") != agy_data.get("name"):
                errors.append("双发 manifest 的 name 字段不一致")
            if agy_data and c_data.get("version") != agy_data.get("version"):
                errors.append("双发 manifest 的 version 字段不一致")
            c_desc = c_data.get("description", "")
            if not isinstance(c_desc, str) or not (120 <= len(c_desc) <= 160):
                errors.append(f".claude-plugin/plugin.json 的 description 长度不在 120–160 区间：{len(c_desc)}")
            passed.append("Claude Code manifest 校验通过")
        except Exception as exc:
            errors.append(f".claude-plugin/plugin.json 解析失败：{exc}")

    # 3. Skills check
    skills_dir = root / "skills"
    if not skills_dir.exists():
        errors.append("缺少 skills/ 目录")
    else:
        skill_dirs = sorted([d for d in skills_dir.iterdir() if d.is_dir()])
        if not skill_dirs:
            errors.append("skills/ 下未发现任何技能目录")
        for sd in skill_dirs:
            sfile = sd / "SKILL.md"
            if not sfile.exists():
                errors.append(f"技能目录缺少 SKILL.md：{sd.relative_to(root)}")
                continue
            raw_md = sfile.read_text(encoding="utf-8")
            has_fm, fm, fm_errs = parse_frontmatter(raw_md)
            if not has_fm:
                errors.append(f"{sfile.relative_to(root)} 缺少 YAML frontmatter")
                continue
            for e in fm_errs:
                errors.append(f"{sfile.relative_to(root)}: {e}")
            if fm.get("name") != sd.name:
                errors.append(
                    f"{sfile.relative_to(root)} 的 frontmatter name ({fm.get('name')!r}) 必须与父目录名 ({sd.name!r}) 完全一致"
                )
            if not isinstance(fm.get("description"), str) or not str(fm.get("description")).strip():
                errors.append(f"{sfile.relative_to(root)} 缺少非空 description")

            # Verify relative markdown links inside SKILL.md
            for m in re.finditer(r"\[[^\]]+\]\(([^)]+)\)", raw_md):
                target = m.group(1).split("#", 1)[0].strip()
                if not target or target.startswith(("http://", "https://", "mailto:", "file://", "customization://")):
                    continue
                resolved = (sd / target).resolve()
                if not resolved.exists():
                    errors.append(f"{sfile.relative_to(root)} 存在失效相对链接：{target}")
        passed.append(f"Skills 校验完成（共 {len(skill_dirs)} 个技能）")

    # 4. Rules check
    rules_dir = root / "rules"
    if not rules_dir.exists():
        warnings.append("未找到 rules/ 目录")
    else:
        rule_files = sorted(rules_dir.glob("*.md"))
        for rf in rule_files:
            raw_r = rf.read_text(encoding="utf-8")
            size_b = len(raw_r.encode("utf-8"))
            if size_b > 24000:
                errors.append(f"{rf.relative_to(root)} 超过 24KB 规则单文件限制（当前 {size_b} B）")
            has_fm, fm, fm_errs = parse_frontmatter(raw_r)
            if rf.name in ("AGENTS.md", "GEMINI.md"):
                if has_fm:
                    errors.append(f"常驻规则 {rf.relative_to(root)} 严禁包含 YAML frontmatter")
            else:
                if not has_fm:
                    errors.append(f"条件规则 {rf.relative_to(root)} 缺少 YAML frontmatter")
                for e in fm_errs:
                    errors.append(f"{rf.relative_to(root)}: {e}")
                trig = fm.get("trigger")
                if trig not in ("always_on", "model_decision", "glob", "manual"):
                    errors.append(
                        f"{rf.relative_to(root)} 缺少合法 trigger（需为 always_on / model_decision / glob / manual），当前：{trig!r}"
                    )
                if "globs" in fm:
                    g = fm["globs"]
                    if not isinstance(g, str) or not g.strip():
                        errors.append(
                            f"{rf.relative_to(root)} 的 globs 必须是逗号分隔字符串（绝不能写成 YAML 数组），当前类型：{type(g).__name__}"
                        )
                    # Check raw line quotes around globs
                    m_glob = re.search(r"^globs\s*:\s*(.+)$", raw_r, re.MULTILINE)
                    if m_glob:
                        g_raw = m_glob.group(1).strip()
                        if g_raw.startswith("[") or not (g_raw.startswith('"') and g_raw.endswith('"')):
                            errors.append(
                                f"{rf.relative_to(root)} 的 globs 建议用双引号包裹逗号分隔字符串，当前行：globs: {g_raw}"
                            )
        passed.append(f"Rules 校验完成（共 {len(rule_files)} 份规则）")

    # 5. Hooks & MCP safety check (if present)
    hooks_path = root / "hooks.json"
    if hooks_path.exists():
        txt = hooks_path.read_text(encoding="utf-8")
        if "${PLUGIN_ROOT}" in txt:
            errors.append("hooks.json 命令禁止使用 ${PLUGIN_ROOT}，必须使用相对路径")
    mcp_path = root / "mcp_config.json"
    if mcp_path.exists():
        txt = mcp_path.read_text(encoding="utf-8")
        if re.search(r"[A-Za-z]:\\|/Users/|/home/", txt):
            errors.append("mcp_config.json 禁止硬编码绝对路径，应使用 ${PLUGIN_ROOT} / ${PLUGIN_DATA}")

    # 6. Scripts Python syntax + PEP 723 check
    scripts_dir = root / "scripts"
    if scripts_dir.exists():
        py_files = sorted(scripts_dir.glob("*.py"))
        for pf in py_files:
            try:
                py_compile.compile(str(pf), doraise=True)
            except py_compile.PyCompileError as exc:
                errors.append(f"脚本语法错误 {pf.relative_to(root)}: {exc}")
            head = pf.read_text(encoding="utf-8")[:400]
            if "# /// script" not in head:
                warnings.append(f"{pf.relative_to(root)} 缺少 PEP 723 内联元数据头")
        passed.append(f"Python 脚本语法与元数据校验完成（共 {len(py_files)} 个脚本）")

    # 7. Bilingual README check
    readme_path = root / "README.md"
    if not readme_path.exists():
        errors.append("缺少根目录 README.md")
    else:
        rm = readme_path.read_text(encoding="utf-8")
        has_cn = bool(re.search(r"[\u4e00-\u9fff]{10,}", rm))
        has_en = bool(re.search(r"[A-Za-z]{4,}\s+[A-Za-z]{4,}\s+[A-Za-z]{4,}", rm))
        if not (has_cn and has_en):
            errors.append("README.md 需为中英双语（中文为主、附英文简介）")
        if "agy plugin validate --strict" not in rm:
            warnings.append("README.md 未包含 `agy plugin validate --strict .` 校验说明")
        passed.append("中英双语 README.md 校验通过")

    # 8. Optional official `agy` CLI execution
    if run_agy:
        agy_bin = shutil.which("agy")
        if not agy_bin:
            win_cand = Path.home() / "AppData" / "Local" / "agy" / "bin" / "agy.exe"
            if win_cand.exists():
                agy_bin = str(win_cand)
        if not agy_bin:
            warnings.append("当前 PATH 未检测到 agy CLI，已跳过在线 agy plugin validate --strict .（离线全项校验已执行）")
        else:
            res = subprocess.run(
                [agy_bin, "plugin", "validate", "--strict", str(root)],
                capture_output=True,
                text=True,
            )
            if res.returncode != 0:
                errors.append(f"agy plugin validate --strict 失败：\n{res.stdout}\n{res.stderr}")
            else:
                passed.append("官方 `agy plugin validate --strict .` 零 error 零 warning 通过")

    return errors, warnings, passed


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="CN Office Flows 双发插件严格离线校验器")
    parser.add_argument("target", nargs="?", default=".", help="插件根目录（默认当前目录）")
    parser.add_argument("--strict", action="store_true", help="严格模式：存在任意 warning 也返回非 0")
    parser.add_argument("--run-agy", action="store_true", help="若本机安装了 agy CLI，额外调用官方校验")
    args = parser.parse_args(argv)

    root = Path(args.target).resolve()
    errors, warnings, passed = validate_plugin(root, run_agy=args.run_agy)

    print(f"=== CN Office Flows 插件校验报告（{root}）===")
    for p in passed:
        print(f"[PASS] {p}")
    for w in warnings:
        print(f"[WARN] {w}")
    for e in errors:
        print(f"[FAIL] {e}")
    print(f"汇总：通过 {len(passed)} 项 ｜ 警告 {len(warnings)} 项 ｜ 错误 {len(errors)} 项")

    if errors or (args.strict and warnings):
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
