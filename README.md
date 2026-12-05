# 发票 → 采购风险说明书 + 出入库单

把一张采购发票（PDF / 图片）变成两份 Word 单据：**出入库单**（入库、出库各一页）和**采购风险说明书**（按金额档位自动勾选）。
做成 Agent Skill，丢给支持技能的 Agent 就能用——它读发票、算含税单价、问你采购方式、生成文档、渲染检查。

> 模板不含在仓库里：那是各校各院自己的表格，需要自备（见 [模板](#模板要自备)）。

## 安装

### 方式一：git clone（推荐，能 `git pull` 更新）

```powershell
git clone https://github.com/<你的用户名>/invoice-procurement-forms.git "$HOME\.dsh\skills\invoice-procurement-forms"
```

把目标目录换成你那个 Agent 的技能目录（见下表），**目录名保持 `invoice-procurement-forms`**，和 `SKILL.md` 里的 `name` 一致。

### 方式二：下载 ZIP

点仓库页面的 **Code → Download ZIP**，或直接访问：

```
https://github.com/<你的用户名>/invoice-procurement-forms/archive/refs/heads/main.zip
```

解压后把文件夹**改名为 `invoice-procurement-forms`**（ZIP 里默认是 `invoice-procurement-forms-main`），再整个放进技能目录。

### 装到哪个目录

| Agent | 放哪里 |
|---|---|
| DSH | `~/.dsh/skills/`（个人）或 `<项目>/.dsh/skills/`（跟项目走） |
| Claude Code | `~/.claude/skills/`（个人）或 `<项目>/.claude/skills/` |
| Kimi CLI | `~/.kimi/skills/`，或用 `--skills-dir <路径>` 指定 |
| Hermes | `~/.hermes/skills/` |
| Codex / 其他只认 AGENTS.md 的 | 把 `SKILL.md` 正文并进 `AGENTS.md`，`scripts/`、`references/` 仍单独放 |

### 然后装依赖 + 配置

```powershell
pip install python-docx
python "<技能目录>\scripts\setup.py"
```

`setup.py` 会问两份模板在哪，并自动探测 python / node / LibreOffice Kit 的渲染命令。配置写进技能目录下的 `skill_config.json`（已被 `.gitignore` 忽略，不会误传）。

## 用法

把发票丢给 Agent，说“做单据”。Agent 会：

1. 渲染发票并读图，抄出票号、日期、销方、明细、价税合计
2. 把未税单价换算成含税单价，用「Σ含税单价 × 数量 = 价税合计」核对
3. **问你采购方式**（线下 / 网上超市 / 比价 / 单一来源）—— 这一步不会替你猜
4. 生成两份 docx，回读校验 + 渲染看图，然后交付

也可以手动跑脚本（JSON 入参见 `SKILL.md`）：

```powershell
python scripts\fill_churuku.py spec_ck.json     # 出入库单
python scripts\risk_form.py  spec_risk.json     # 风险说明书
```

## 模板要自备

仓库里**没有** Word 模板——学院名、审批栏、勾选项各校不同。到自己的采购/资产管理目录里找：

- 出入库单模板：一张 14 行 4 列的表（商品名称 / 单价 / 数量 / 价格）
- 风险说明书模板：6 行 3 列表格，带 Wingdings 2 复选框

`references/template-structure.md` 记录了这两份模板的精确结构（行列表格、字体字号、`w:sym` 勾选编码），没有模板可以照着重做一份，或让 Agent 帮你重建。

## 结构

```
invoice-procurement-forms/
├── SKILL.md                       # 技能主文件（Agent 读它）
├── skill_config.example.json      # 本机路径配置样例
├── references/
│   └── template-structure.md      # 两份 Word 模板的逐行结构、复选框编码
├── scripts/
│   ├── fill_churuku.py            # 生成出入库单
│   ├── risk_form.py               # 生成采购风险说明书
│   ├── setup.py                   # 首次配置向导（写 skill_config.json）
│   └── skill_config.py            # 读取配置
└── requirements.txt
```

## 注意

- 金额档位、采购方式、网上超市理由都是**要签字担责**的勾选，Agent 被要求先问你。
- 脚本只改内容不动版式，改完的文件建议再肉眼过一遍。
- 风险说明书在 LibreOffice 里通常渲染成 2 页（末尾小字说明溢出一行），模板本身如此；Word 打开一般 1 页。
- 渲染器只用于“把 PDF/图片变成能看的图”，没配也能出 docx，只是 Agent 看不了发票和成品。

## License

MIT