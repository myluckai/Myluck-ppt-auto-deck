---
name: Myluck-ppt-auto-deck
description: "PPT 一键大纲成稿与版式巡检：把 Markdown 大纲编译成 16:9 原生可编辑 .pptx（3 套主题、9 种版式、自动缩放与续页），并能体检任意 PPT 的文字溢出、重叠、越界、小字号、空白页和占位残留。Use when the user asks to create slides, turn an outline into a PowerPoint deck, or check a .pptx for layout problems，或说“做 PPT、大纲转 PPT、生成汇报、检查 PPT 有没有重叠”。不适用：套用公司专属母版、复杂动画、图片生成、旧版 .ppt。"
---

# Myluck-ppt-auto-deck · PPT 一键成稿与版式巡检

写好大纲就能出一份能直接讲的 PPT，每个字、每个色块都是原生对象；交付前自动检查版式问题。

## 适用场景

- 工作汇报、年度规划、培训课件、方案介绍，需要快速出初稿。
- 已有 PPT 想检查文字溢出、互相重叠、字太小、残留占位文字。

不适用：必须套用公司专属母版、需要复杂动画或配图生成、处理 `.ppt`。

## 环境准备

需要 Python 3.9 或更高版本。先检查，缺了再装：

```bash
python -c "import pptx; print('ok')" || python -m pip install -r requirements.txt
```

下文的 `SKILL_DIR` 指本 `SKILL.md` 所在目录。macOS / Linux 把 `python` 换成 `python3`。

## 命令速查

```bash
# 大纲生成 PPT，完成后自动体检
python SKILL_DIR/scripts/ppt_auto_deck.py build --input 大纲.md --output 汇报.pptx --theme editorial

# 体检任意 PPT，有 Error 时退出码为 1
python SKILL_DIR/scripts/ppt_auto_deck.py audit --input 汇报.pptx --report 体检报告.md

# 生成一份 8 页示例大纲
python SKILL_DIR/scripts/ppt_auto_deck.py make-sample --output 示例大纲.md
```

| 参数 | 作用 |
|---|---|
| `--theme editorial` | 米白纸面加朱红点睛（默认） |
| `--theme ink` | 墨蓝深色底加青绿点睛 |
| `--theme warm` | 奶油底加暖橙点睛 |
| `--report` | 仅用于 `audit`，输出 Markdown 体检报告 |
| `--fixed-date` | 写入固定文件日期，便于复现同一份文件 |

退出码：0 通过；1 成品或被检文件存在 Error；2 输入或参数有误。

## 大纲写法

用独占一行的 `---` 分页。每页第一行可写版式标签，不写则自动推断。

```markdown
[cover]
# 汇报标题
> 副标题
- 部门
- 日期

---

[kpi]
# 年度目标
> 一句话导语
- 30% | 耗时下降 | 从 42 分钟降到 29 分钟
- 12 个 | 可复用流程 | 每条都有负责人

备注：这里写讲稿，会进入演讲者备注。
```

| 标签 | 用途 | 写法 |
|---|---|---|
| `[cover]` | 封面 | 标题、`>` 副标题、`-` 部门或日期 |
| `[agenda]` | 目录 | `- 名称 \| 说明`，每页最多 8 条 |
| `[section]` | 章节过渡 | 标题加一句导语 |
| `[kpi]` | 数字指标 | `- 数字 \| 名称 \| 说明`，每页最多 6 个 |
| `[compare]` | 对比 | 2～3 个 `## 小标题`，下面各写 `-` 要点 |
| `[steps]` | 步骤 | `1. 名称：说明`，每页最多 5 步 |
| `[table]` | 表格 | 标准 Markdown 表格，过长自动续页并重复表头 |
| `[cards]` | 要点卡片 | `- 名称：说明`，每页最多 6 张 |
| `[summary]` | 总结 | `- 结论 \| 说明`，每页最多 5 条 |

## 工作流程

1. **定主线**：确认听众、目的、时长。没有大纲时先写大纲，请用户确认后再生成。
2. **写大纲**：一页只讲一件事；标题写结论；数字必须来自用户材料，缺的标明并询问，不编造。
3. **生成**：运行 `build`，看终端的自检结果和“提醒”。
4. **质检闭环**：有 Error 就精简对应页的文字或拆页，重新生成，直到 0 Error。
5. **看画面**：能渲染时导出图片逐页看一遍；体检只管几何和文字，不判断美感。
6. **交付**：给出 PPT 路径、页数、主题和需要用户补充的内容。

## 已知限制

- 文字尺寸按字符宽度估算，与 PowerPoint 实际渲染有少量误差，已留安全余量。
- 默认使用微软雅黑；没有该字体的电脑会替换字体，换行可能变化。
- 不生成图片、动画和图表；颜色已绑定主题色，可在“设计 → 变体 → 颜色”里整套更换。
- 体检不识别图片里的文字，也不检查配色对比度。
- 全程本地运行，不联网，不上传文件。
