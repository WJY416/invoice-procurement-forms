#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""Resolve machine-specific paths for the invoice-procurement-forms skill.

Lookup order for the config file:
  1. $INVOICE_SKILL_CONFIG
  2. <skill root>/skill_config.json
  3. <cwd>/skill_config.json

Config shape (see skill_config.example.json):
{
  "templates": {"churuku": "...\\出入库1.docx", "risk": "...\\1万以内：...docx"},
  "python": "C:\\...\\python.exe",
  "render": {"node": "C:\\...\\node.exe", "cli": "C:\\...\\libreoffice-kit\\lib\\cli.js"}
}
"""

import json
import os
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
CONFIG_NAME = "skill_config.json"
TEMPLATE_KEYS = {"churuku": "出入库单", "risk": "采购风险说明书"}


def config_path():
    env = os.environ.get("INVOICE_SKILL_CONFIG")
    if env:
        return Path(env)
    local = ROOT / CONFIG_NAME
    if local.exists():
        return local
    return Path.cwd() / CONFIG_NAME


def load():
    path = config_path()
    if not path.exists():
        return {}
    with path.open(encoding="utf-8-sig") as fh:
        return json.load(fh)


def template(kind, spec=None):
    """Return the template path: spec wins, then config, else a clear error."""
    if spec and spec.get("template"):
        return spec["template"]
    value = (load().get("templates") or {}).get(kind)
    if not value:
        raise SystemExit(
            f"没有配置{TEMPLATE_KEYS.get(kind, kind)}模板。\n"
            f"请先运行：python \"{ROOT / 'scripts' / 'setup.py'}\"\n"
            f"或手动在 {config_path()} 里填写 templates.{kind}"
        )
    return value


def python_exe():
    return load().get("python") or sys.executable


def render():
    """Return {'node': ..., 'cli': ...} or {} when not configured."""
    return load().get("render") or {}


def describe():
    cfg = load()
    templates = cfg.get("templates") or {}
    lines = [f"config: {config_path()}"]
    for kind, label in TEMPLATE_KEYS.items():
        path = templates.get(kind, "")
        state = "OK" if path and Path(path).exists() else ("缺失" if not path else "文件不存在")
        lines.append(f"  {label}({kind}): [{state}] {path}")
    render_cfg = render()
    for key in ("node", "cli"):
        value = render_cfg.get(key, "")
        state = "OK" if value and Path(value).exists() else ("未配置" if not value else "文件不存在")
        lines.append(f"  render.{key}: [{state}] {value}")
    return "\n".join(lines)


if __name__ == "__main__":
    print(describe())