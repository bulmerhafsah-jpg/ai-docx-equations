# ai-docx-equations

[![tests](https://github.com/bulmerhafsah-jpg/ai-docx-equations/actions/workflows/tests.yml/badge.svg)](https://github.com/bulmerhafsah-jpg/ai-docx-equations/actions/workflows/tests.yml)

让 AI 生成的论文 / 作业 / 报告里的数学公式，变成 WPS 里能**双击直接编辑**的公式对象。

> **English speakers:** this tool turns the OMML formulas that AI writers emit into double-click editable WPS equation objects. **Windows + WPS Writer required** — it drives WPS over COM, so a sandboxed/cloud agent cannot run it. Jump to [English README](README_EN.md).

## 问题

用 AI 写论文，公式出来是一堆不能双击的死文字。想改一个符号，得整个公式删掉重打——两百个公式就是两百次重打。

原因是两条格式链根本不通用：

- Word 存公式用 **OMML**（`<m:oMath>`），AI 输出的 docx 默认都是这个
- WPS 要双击进公式编辑器，公式必须是 **Equation 3.0 的 OLE 对象**（ProgID `Equation.KSEE3`）

OMML 在 WPS 里能显示、能打印，但双击没反应，样子也和「插入 → 公式」做出来的不一样。

## 用法

```
python scripts/convert.py 论文.docx -o 论文_可编辑公式.docx
```

跑完所有公式变成 WPS 公式编辑器对象，双击就能改。输出会打印每个公式的裁切尺寸、写入的对象数、剩余 OMML 数、zip 完整性。正常结果必须出现 `leftover m:oMath: 0`。

## 作为 AI 技能加载

这个仓库同时是一个 agent skill：`SKILL.md` 带 frontmatter，AI 读到 description 就知道什么时候该调它。

| 环境 | 放这里 |
| --- | --- |
| DeepSeek Harness | `~/.dsh/skills/` 或项目的 `.dsh/skills/` |
| Claude Code | `~/.claude/skills/` |
| Cursor | `~/.cursor/skills/`（或项目内 `.cursor/skills/`） |
| Codex CLI | `~/.codex/skills/` |

装好之后，你对 AI 说「把这份论文的公式改成能双击编辑的」，它就会自己跑这个转换，不用你碰命令行。

不用 skill 体系的话，忽略 `SKILL.md`，直接调 `scripts/convert.py` 即可。

> **注意（沙盒环境）**：这个技能需要能访问本机 WPS 的终端环境。云端沙盒或被虚拟机隔离的 agent——包括部分新版豆包/豆包工作的沙盒模式——读不到你机器上装的 WPS，会在导出 PDF 那一步直接失败。请用运行在同一台 Windows 机器上的本地 IDE / agent。

## 会转什么，不会转什么

能完整还原：文字、**分式**、**上标**、**下标**、**根号**（平方根与 n 次根）。

积分求和、矩阵、方程组、括号分组、重音、上下限——这些会退化成纯文本，字还在，排版没了。

**转换前会列出来，不会悄悄降级**：

```
2 formula(s) contain constructs that fall back to plain text:
  #3  01x
        nary（积分/求和/连乘，上下限会并进同一行）
  #4  x
        m（矩阵，所有行会并成一行）
```

看到这份清单就说明交付前得人工过一遍那几条。详见 [`references/omml-coverage.md`](references/omml-coverage.md)。

## 覆盖范围

正文（含文本框）、页眉、页脚、脚注、尾注。批注没做。

## 环境

Windows + 已安装 WPS Writer（脚本通过 `New-Object -ComObject KWps.Application` 驱动它导出 PDF 来量公式尺寸）。没有 WPS 就没有精确的裁切尺寸，转换会直接失败——这条绕不过去，所以必须跑在装了 WPS 的那台机器上。

先确认你的终端能碰到 WPS：

```powershell
New-Object -ComObject KWps.Application | Select-Object Version
```

打印出版本号就行。报 `80040154`（类未注册）或「拒绝访问」，说明当前终端在隔离沙盒里、看不到本机 WPS，这个技能跑不了。

```
pip install -r requirements.txt
```

## 测试

```
python -m unittest discover -s tests -v
```

43 个用例，不需要 pytest。其中四条拿 WPS 自己生成的 `Equation Native` 字节流做逐字节比对——这是唯一能证明容器结构、tag 树、模板选择子、字体判定全对的手段。改编码器时这几条必须保持绿。

端到端用例需要 WPS，COM 起不来时 skip 而不是 fail。CI 在 Ubuntu 上跑 Python 3.10 / 3.12，在 Windows 上跑 3.9 / 3.12（Ubuntu 26.04 的官方版本清单已不再提供 3.9），端到端那 8 条会跳过，其余 29 条必须真跑——工作流里有一步专门断言这一点，防止"全部跳过"也显示绿色。

## 踩过的坑

都在 [`SKILL.md`](SKILL.md) 的 Pitfalls 一节。几条最容易中招的：

- **每个部件的 rels 只能读一次**。在循环里重读会把上一条关系覆盖掉，表现是前面 N−1 个公式全是空白图，只有最后一个正常。
- **`[Content_Types].xml` 要补 `png` 和 `bin` 的 `Default`**。AI 用 `python-docx` 生成的源文档常常只声明了 `jpeg`，不补的话严格读取器直接 `KeyError: no content type for partname`。
- **预览图必须带 DPI 元数据**。没有 DPI 会被当成 96dpi，WPS 放大 6 倍后把分式下半截切掉——症状是分子正常、分母没了。

## 许可

MIT，见 [LICENSE](LICENSE)。
