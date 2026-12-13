---
name: ai-docx-equations
description: "把 AI 生成的论文 / 作业 / 报告里的数学公式，转成 WPS 中可双击编辑的公式对象（OMML → Equation.KSEE3）。当交付物是 Word 文档且用户需要公式能改、能双击进编辑器、或者抱怨公式是死文字/变成图片/在 WPS 里打不开时使用。也适用于任何 .docx 需要把 Word 原生公式改成 WPS 公式对象的场合。Triggers: AI 写论文公式不能编辑, 公式变死文字, 公式双击没反应, 公式变成图片, WPS 打不开 Word 公式, 论文公式要重打, 公式转 WPS, 公式变成对象, KSEE3, MathType, 所有公式都要改, OMML 转换, convert equations to WPS objects."
---

# AI 生成的公式，转成可双击编辑的 WPS 对象

AI 输出 docx 时，公式一律是 OMML（`<m:oMath>`）。WPS 能显示它，但双击进不去公式编辑器，样子也和「插入 → 公式」做出来的不一样。要可编辑，公式必须是 OLE 对象，ProgID `Equation.KSEE3`，外面包一个 `<w:object>`，里面有 VML 图形、PNG 预览、以及 `Equation Native` 字节流。

这个技能就是把 OMML 逐个换成那种对象。

## 什么时候用

用户让你交付一份带公式的 Word 文档，并且提到过下列任何一种：

- 公式要能改、要能双击编辑
- 公式是死的、是图片、改不了
- 在 WPS 里打不开、显示不对
- 和老师给的模板样子不一样

不问"要不要转"，直接转，转完把降级清单报给用户。

## 为什么没有捷径

不要在 WPS 的 COM 接口里找批量转换，没有。12.0 上实测：

- `Document.OMaths` 只有 `BuildUp` / `ConvertToLiteralText` / `ConvertToMathText` / `ConvertToNormalText` / `Linearize` / `Remove`，没有一个生成公式对象，`OMath.MathObjectType` 是空的。
- `InlineShapes.AddOLEObject("Equation.KSEE3", ...)` 能建出对象，但 `OLEFormat.Object` 返回 `None`，没有往里写内容的接口。

只能自己拼字节。

## 怎么跑

```
python <skill>/scripts/convert.py SRC.docx -o OUT.docx
```

参数：`--dpi`（量公式时的 PDF 渲染分辨率，默认 2000）、`--png-dpi`（预览 PNG 的 DPI，默认 600）、`--keep-temp`、`--only N`（只转第 N 个，1 起，越界退出码 1）。

不传 `-o` 时输出到 `SRC_objects.docx`。跑完必须出现 `leftover m:oMath: 0`。

依赖：`python-docx`、`Pillow`、`numpy`、`pymupdf`、`lxml`，以及本机装有 WPS Writer。

## 公式都从哪找

能放公式的每个部件都扫，不只是正文：

| 部件 | 覆盖 |
| --- | --- |
| `word/document.xml` | 是，含 `w:txbxContent` 文本框 |
| `word/header*.xml` | 是 |
| `word/footer*.xml` | 是 |
| `word/footnotes.xml` | 是 |
| `word/endnotes.xml` | 是 |
| `word/comments.xml` | 暂未覆盖 |

每个部件有自己的 rels 文件和自己的 `rIdEqImgN` / `rIdEqOleN` 序列，正文和页眉各有公式也不会互相踩。

## 哪些能完整还原

只有四种结构进得了 MTEF：

| OMML | MTEF | 结果 |
| --- | --- | --- |
| `m:r` | char 记录 | 文字，按字符类别选字体 |
| `m:f` | `TMPL 14` | 真分式 |
| `m:sSup` | `TMPL 15` var 0 | 真上标 |
| `m:sSub` | `TMPL 15` var 1 | 真下标 |
| `m:rad` | `TMPL 13` var 0/1 | 真根号（平方根 / n 次根） |

其余一律退化成纯文本：积分求和（`m:nary`）、矩阵（`m:m`）、方程组（`m:eqArr`）、括号（`m:d`）、重音与横线、上下限、函数名、边框。

**转换前会警告**，逐条列出受影响的公式编号和原文：

```
2 formula(s) contain constructs that fall back to plain text:
  #3  01x
        nary（积分/求和/连乘，上下限会并进同一行）
  #4  x
        m（矩阵，所有行会并成一行）
```

必须读这份清单再交付。如果文档满是积分或矩阵，转出来的对象能打开但不像原样——直接告诉用户，别硬交。

## 对象格式

三件套必须同时存在，WPS 才认它是可编辑公式：

| 部件 | 作用 |
| --- | --- |
| `v:shape` | 可见外框，`style` 里的宽高决定占位 |
| `v:imagedata` | 非编辑状态显示的 PNG 预览 |
| `o:OLEObject` | `ProgID="Equation.KSEE3"`，指向 OLE 流 |

OLE 流是个小 CFB 复合文档，含三个子流：`\x01CompObj`（类名 `DS Equation` 与 ProgID）、`\x03ObjInfo`、`Equation Native`（公式本体）。`scripts/cfb.py` 负责这个容器，`COMPOBJ` 和 `OBJINFO` 两个字节块是固定的，已内联在 `scripts/convert.py` 里。

`Equation Native` 的布局：

```
28 字节  EQNOLEFILEHDR   struct <IHHIIIII  (28, 2, 0xC310, len, 0,0,0,0)
 5 字节  版本头          03 01 01 03 1e
 1 字节                   0a   FULL
 N 字节                   记录树
 1 字节                   00   END
```

## 记录树

每条记录的 tag 字节 = 高 4 位 options + 低 4 位类型：`END=0`、`LINE=1`、`CHAR=2`、`TMPL=3`；`FULL=10`、`SUB=11`。

- char 记录：变量体用 `CHAR | 0x10`，然后是字体字节（`(typeface - 128) & 0xFF`），再是 UCS-2 码点。字体：数字 8、拉丁字母 3、运算符与括号 6、中文 1、空格 24。
- 分式：`TMPL, 14, 0, 0` + 分子行 + 分母行 + `END` + `FULL`
- 上标：`TMPL, 15, 0, 0` + `SUB` + 空下标行 + 上标行 + `END` + `FULL`
- 下标：`TMPL, 15, 1, 0` + `SUB` + 下标行 + 空上标行 + `END` + `FULL`
- 根号：`TMPL, 13, var, 0` + 次数行 + 被开方行 + `END` + `FULL`，其中平方根 var=0 且次数行用空行（`LINE|0x10`），n 次根 var=1 且次数行填次数

`scripts/mtef3.py` 出这些原语，`scripts/omml2mtef.py` 遍历 OMML 树调用它们。

## 交付前先验证

```
python -m unittest discover -s tests -v
```

43 个用例，不需要 pytest。覆盖编码器字节布局、CFB 往返、OMML 遍历、降级检测，以及一次端到端转换后用 `python-docx` 重新打开。

其中四条拿真实的 WPS `Equation Native` 流做逐字节比对。那是唯一能证明容器、tag 树、模板选择子、字体全对的手段——动编码器时这几条必须都绿。

端到端用例需要 WPS，起不来时干净 skip。

## 坑

- **每个部件的 rels 只读一次，不要在每个公式的循环里重读。** 重读会覆盖上一条加进去的 `<Relationship>`，只有最后一个公式能显示，前面 N−1 个全是空白图。症状：前 N−1 个公式看不见，最后一个正常。
- **`[Content_Types].xml` 要加 `png` 和 `bin`。** `python-docx` 生成的源文档常常只声明了 `jpeg`、`rels`、`xml`。写了 `eq01.png` 和 `eqObject01.bin` 却没对应的 `Default`，严格读取器会报 `KeyError: no content type for partname '/word/media/eq01.png'`。Word 可能容忍，`python-docx` 不容忍。
- **预览 PNG 必须带 DPI 元数据**，与它的像素/点比例一致（`canvas.save(buf, "PNG", dpi=(600, 600))`）。没有 DPI 会被读成 96dpi，WPS 放大约 6 倍，把分式下半截切掉。症状：分母被切，分子正常。
- **量尺寸时用近似精确的行距。** 固定的小 `line_spacing` 会把高个分式裁掉，导致裁切尺寸偏小。
- WPS COM 对中文路径 `Documents.Open` 会失败。走 ASCII 路径，或者用脚本（它传正斜杠路径）。
- PowerShell 辅助脚本必须写成 `utf-8-sig`，否则 PowerShell 5.1 按 GBK 解码，所有非 ASCII 路径变乱码。
- PowerShell 变量不要叫 `$lines` 或 `$pid`，都撞内置。
- 一个 WPS 进程可以循环 `Documents.Open` + `ExportAsFixedFormat(dst, 17)` 处理很多文档。每个公式起一个进程慢得多。
- 只转真正的 OMML。文档里已经是 `Equation.KSEE3` 对象的话，`oMath` 数是 0，脚本会报没活干。
- 重打包 zip 要保留原条目顺序和 `ZipInfo`，否则 WPS 可能报包损坏。
- CFB 里的空流起点必须是 `0xFFFFFFFE`，不是扇区 0。给 0 会和第一个真实流撞上，读的时候走出 mini FAT 尾部。
- `*Pr` 容器里的样式子元素（例如 `m:radPr` 下的 `m:chr`）不是结构。当成"不支持的构造"会产生假警告。
