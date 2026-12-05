#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""First-run setup: write skill_config.json with this machine's paths.

Usage:
    python setup.py                      # 交互式询问
    python setup.py --churuku "D:\\...\\出入库1.docx" --risk "D:\\...\\风险说明书.docx"
    python setup.py --check              # 只检查当前配置
    python setup.py --show               # 打印配置与文件是否存在

The config lives at <skill root>/skill_config.json and can be overridden with
the INVOICE_SKILL_CONFIG environment variable.
"""

import argparse
import json
import shutil
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import skill_config  # noqa: E402

ROOT = skill_config.ROOT
CONFIG = ROOT / "skill_config.json"

KNOWN_CLI = [
    Path(r"E:\DeepSeekHarness\resources\app.asar.unpacked\dsh\node_modules\@deepseek-ai\libreoffice-kit\lib\cli.js"),
]
KNOWN_NODE = [
    Path(r"E:\DeepSeekHarness\resources\runtime\primary-runtime\dependencies\node\bin\node.exe"),
]


def detect_node():
    for name in ("node", "node.exe"):
        found = shutil.which(name)
        if found:
            return found
    for candidate in KNOWN_NODE:
        if candidate.exists():
            return str(candidate)
    return ""


def detect_cli():
    for candidate in KNOWN_CLI:
        if candidate.exists():
            return str(candidate)
    return ""


def ask(label, current):
    prompt = f"{label}"
    if current:
        prompt += f" [{current}]"
    answer = input(prompt + ": ").strip().strip('"')
    return answer or current


def validate(paths):
    bad = [f"{label}: {path}" for label, path in paths.items() if path and not Path(path).exists()]
    if bad:
        print("以下路径不存在，请检查后重试：", file=sys.stderr)
        for line in bad:
            print("  " + line, file=sys.stderr)
        return False
    return True


def main(argv=None):
    parser = argparse.ArgumentParser(description="配置 invoice-procurement-forms 的本机路径")
    parser.add_argument("--churuku", help="出入库单模板 .docx 路径")
    parser.add_argument("--risk", help="采购风险说明书模板 .docx 路径")
    parser.add_argument("--node", help="node.exe 路径（渲染用，可留空）")
    parser.add_argument("--cli", help="libreoffice-kit cli.js 路径（渲染用，可留空）")
    parser.add_argument("--python", help="python 解释器路径（默认当前解释器）")
    parser.add_argument("--check", action="store_true", help="只检查配置")
    parser.add_argument("--show", action="store_true", help="打印当前配置")
    args = parser.parse_args(argv)

    if args.show or args.check:
        print(skill_config.describe())
        return 0 if "文件不存在" not in skill_config.describe() and "缺失" not in skill_config.describe() else 1

    existing = skill_config.load() if CONFIG.exists() else {}
    templates = existing.get("templates") or {}
    render_cfg = existing.get("render") or {}

    churuku = args.churuku or templates.get("churuku", "")
    risk = args.risk or templates.get("risk", "")
    node = args.node or render_cfg.get("node") or detect_node()
    cli = args.cli or render_cfg.get("cli") or detect_cli()

    if sys.stdin.isatty() and not (args.churuku and args.risk):
        print("首次配置：填空格路径（回车保留方括号里的默认值）\n")
        churuku = ask("出入库单模板 出入库1.docx", churuku)
        risk = ask("采购风险说明书模板 .docx", risk)
        node = ask("node.exe（渲染 PDF/Office 用，可留空）", node)
        cli = ask("libreoffice-kit cli.js（可留空）", cli)

    if not churuku or not risk:
        parser.error("必须提供 --churuku 和 --risk（或交互式填写）")
    if not validate({"出入库单模板": churuku, "采购风险说明书模板": risk}):
        return 2

    config = {
        "templates": {"churuku": str(Path(churuku)), "risk": str(Path(risk))},
        "python": args.python or existing.get("python") or sys.executable,
        "render": {"node": node, "cli": cli},
    }
    CONFIG.write_text(json.dumps(config, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")

    print(f"已写入 {CONFIG}\n")
    print(skill_config.describe())
    if not (node and cli):
        print("\n提示：render.node / render.cli 为空，技能不知道用哪个渲染器把 PDF 转成图片；"
              "SKILL.md 里说明了怎么手动填，或者直接改用系统自带的 LibreOffice。")
    return 0


if __name__ == "__main__":
    sys.exit(main())