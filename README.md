# Myluck-ppt-auto-deck

**写好大纲，几秒出一份能直接讲的 PPT。全部原生可编辑，交付前自动查重叠和溢出。**

![8 页示例总览](docs/assets/deck_overview.png)

上图是仓库自带示例大纲的真实结果，由 Microsoft PowerPoint 渲染，没有手工调整。

- **不是白底黑字**：9 种版式，卡片、色块、数字指标、步骤、对比、表格都有设计好的层级和留白。
- **全部原生对象**：文字、形状、表格都能直接改；颜色绑定主题色，可以整套更换。
- **内容多也不乱**：自动调整字号，放不下自动续页，表格续页会重复表头。
- **自带版式体检**：查文字溢出、互相重叠、超出页面、字号过小、空白页、占位文字残留，也能检查别人做的 PPT。

## 两种用法，选一种就行

| | 适合谁 | 怎么开始 |
|---|---|---|
| **A. 直接复制提示词** | 不想装软件、只用豆包 / DeepSeek / Kimi / ChatGPT | 打开 [PROMPT_新手直接复制版.md](PROMPT_新手直接复制版.md)，复制、粘贴、改三处 |
| **B. AI Agent 安装法** | 用 Claude Code、Codex、Cursor、OpenClaw、Antigravity 等工具 | 看下面三步，装好后直接说人话 |

### AI Agent 安装法

**第 1 步：下载**（没有 Git 就点页面右上角 Code → Download ZIP，解压后进入文件夹）

```bash
git clone https://github.com/myluckai/Myluck-ppt-auto-deck.git
cd Myluck-ppt-auto-deck
```

**第 2 步：安装**

```powershell
# Windows：装到 Claude Code，并安装依赖
powershell -ExecutionPolicy Bypass -File .\install.ps1 -Deps
```

```bash
# macOS / Linux
bash install.sh --deps
```

想先看看会做什么，加 `-DryRun`（Windows）或 `--dry-run`（macOS / Linux），不会写入任何文件。

| 工具 | Windows 参数 | macOS / Linux 参数 | 安装位置（用户目录下） |
|---|---|---|---|
| Claude Code | `-Target claude`（默认） | `--target claude`（默认） | `.claude/skills/Myluck-ppt-auto-deck` |
| Codex 等通用目录 | `-Target agents` | `--target agents` | `.agents/skills/Myluck-ppt-auto-deck` |
| Cursor | `-Target cursor` | `--target cursor` | `.cursor/skills/Myluck-ppt-auto-deck` |
| 以上全部 | `-Target all` | `--target all` | 三处都装 |
| OpenClaw、Antigravity 等 | `-Dest 目录` | `--dest 目录` | 你指定的 skills 目录 |

也可以用社区工具安装：`npx skills add myluckai/Myluck-ppt-auto-deck`。重复安装时，旧版本会先备份到同级的 `skills-backup` 文件夹。

**第 3 步：重启工具，直接说需求**

> “根据这份材料写一份 8 页大纲，确认后用 ink 主题生成 PPT。”
>
> “检查 `方案.pptx` 有没有文字重叠和溢出。”

## 三套主题

![三套主题](docs/assets/themes.png)

## 大纲怎么写

用 `---` 分页，每页第一行写版式标签（不写会自动判断）：

```markdown
[cover]
# 2027 年度规划
> 把重复劳动交给工具
- 数字化小组
- 2026 年 12 月

---

[kpi]
# 年度目标
- 30% | 耗时下降 | 从 42 分钟降到 29 分钟
- 12 个 | 可复用流程 | 每条都有负责人

备注：这一行会进入演讲者备注。
```

可用标签：`[cover]` 封面、`[agenda]` 目录、`[section]` 章节、`[kpi]` 指标、`[compare]` 对比、`[steps]` 步骤、`[table]` 表格、`[cards]` 要点、`[summary]` 总结。完整写法见 [SKILL.md](SKILL.md) 和 [示例大纲](examples/sample_outline.md)。

## 命令速查

```bash
# 生成 PPT，完成后自动体检
python scripts/ppt_auto_deck.py build --input 大纲.md --output 汇报.pptx --theme editorial

# 体检任意 PPT
python scripts/ppt_auto_deck.py audit --input 汇报.pptx --report 体检报告.md

# 生成一份 8 页示例大纲
python scripts/ppt_auto_deck.py make-sample --output 示例大纲.md
```

示例文件：[大纲](examples/sample_outline.md) · [editorial](examples/sample_deck.pptx) · [ink](examples/sample_deck_ink.pptx) · [warm](examples/sample_deck_warm.pptx) · [体检报告](examples/sample_audit_report.md)

## 常见问题

**换了电脑字体变了？**
默认使用微软雅黑。没有这个字体的电脑会自动替换，换行可能略有变化，建议在目标电脑上翻一遍。

**体检报了 Error 怎么办？**
报告会写明第几页、哪个文本框、差多少。精简文字或拆成两页后重新生成即可。

**提示“externally-managed-environment”？**
这是新版 macOS / Linux 对系统 Python 的保护。先运行 `python3 -m venv .venv && source .venv/bin/activate`，再安装依赖。

**上传到某些平台时提示技能名不合法？**
有的平台只接受全小写的技能名。把 `SKILL.md` 里的 `name` 和文件夹名都改成小写即可，功能不受影响。

**我的文件会被上传吗？**
脚本全程在你自己的电脑上运行，不联网。但你和 AI 工具的对话内容，按对应工具的隐私规则处理。

## 能力边界

- 不生成图片、动画和图表，不套用公司专属母版。
- 体检按字符宽度估算文字尺寸，与真实渲染有少量误差；不识别图片里的字，也不判断配色对比度。
- 不处理旧版 `.ppt`。

## 自己验证一遍

```bash
pip install -r requirements.txt
python tests/test_ppt_auto_deck.py
```

测试会真实生成文件、重新解析并核对结果，还会故意放入错误样本，确认检查功能确实能发现问题。同时会扫描整个仓库，确保没有密钥、本机路径和个人信息。

## Myluck AI 效率工具箱（同系列公开 Skill）

| 仓库 | 能做什么 |
|---|---|
| [Myluck-word-auto-format](https://github.com/myluckai/Myluck-word-auto-format) | Word 智能自动排版：商务、公文、学术三套版式，修标点、做三线表、出质检报告 |
| [Myluck-excel-auto-analyst](https://github.com/myluckai/Myluck-excel-auto-analyst) | Excel 自动清洗与数据分析：去重、统一格式、标异常，原生公式汇总加洞察报告 |
| [Myluck-agent-auto-clip](https://github.com/myluckai/Myluck-agent-auto-clip) | 自动剪掉口播停顿、重算字幕，组装并体检剪映 / CapCut 草稿 |

## 许可与声明

[MIT License](LICENSE)，可免费商用。示例中的公司、人员和数据全部虚构。本项目按“现状”提供，重要文件请先备份，并在使用成果前自行核对。文中提到的软件与平台名称归各自权利人所有，本项目与它们没有隶属或合作关系。
