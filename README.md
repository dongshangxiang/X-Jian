# X-Jian

**专为 AI 与人类设计的 Word 极简标记语言。**

X-Jian（`.xjian`）是一种轻量级纯文本标记语言，把纯文本直接编译为排版精美的 `.docx`。它填的是三种方案之间的夹缝：Markdown 排版能力弱、JSON/XML 嵌套复杂、HTML 冗余昂贵。

> **X-Jian** is a minimal, plain-text markup language for Word documents — designed for both humans and AI agents. One `.xjian` file compiles straight to a typeset `.docx`, covering what Markdown cannot express and what JSON/XML/HTML express at far too high a cost.

**语言设计者：东上相** ｜ license: BSD 3-Clause（与 Markdown 相同）

**源码仓库**：[github.com/dongshangxiang/X-Jian](https://github.com/dongshangxiang/X-Jian) ｜ **在线体验**：[xjian.xiangku.top](https://xjian.xiangku.top/)

---

## 30 秒

`report.xjian`

```
<纸张大小: A4>
<页边距: 上下2.5cm, 左右3cm>

<一级标题>
第一章　绪论
</一级标题>

<正文><宋体><10.5pt><首行缩进2><行距:1.5>
本文讨论一种用纯文本描述 Word 版式的方案。
版式写在标签里，正文照常写。
</正文>

<*><表格 样式:论文 居中>
<列宽:3cm,7cm>
<表头>
<行> | 项目 | 说明 |
</行>
</表头>
<表体>
<行> | 编译器 | 文本 → docx |
</行>
<行> | 反编译器 | docx → 文本 |
</行>
</表体>
</表格>
```

```
xjian2docx report.xjian -o report.docx
```

得到的是一份真正的 Word 文档：A4 纸张、页边距、标题分级、首行缩进、三线表——全部由上面这段文本决定。

反过来，任何现成的 Word 都能变成可编辑文本：

```
docx2xjian 我的报告.docx -o 我的报告.xjian
```

## 效果图

以下页面均由 `xjian2docx` 从 `.xjian` 直接编译并渲染（示例文档的作者姓名与单位已隐去）。

<p align="center">
  <img src="docs/screenshots/p1-page1.png" width="32%" alt="论文首页：页眉、标题、摘要、关键词与章节标题">
  <img src="docs/screenshots/p1-page2.png" width="32%" alt="三线表、ROC 曲线图与图注">
  <img src="docs/screenshots/p2-page3.png" width="32%" alt="多图排版：分组柱状图与箱线图">
</p>
<p align="center">
  <img src="docs/screenshots/p3-page2.png" width="32%" alt="流程图与三线表">
  <img src="docs/screenshots/p3-page3.png" width="32%" alt="精确率-召回率曲线与固定假阳性率召回率柱状图">
</p>

## 为什么再造一门语言

| 方案 | 问题 |
| --- | --- |
| Markdown | 排版能力弱：没有页边距、页眉页脚页码、三线表、浮动图、分栏分节 |
| JSON / XML | 结构能表达，但人写不动、AI 生成冗长，`diff` 全是括号 |
| HTML / OOXML | 能精确控制，但一个标题要几十行，生成成本高、可读性差 |
| 直接改 `.docx` | 二进制包：改一个字要重写整个文件，`diff` 出来全是乱码 |

X-Jian 补的是中间这层——**版式完整、纯文本、可 diff、可被程序确定性渲染**：

- 一份文档 = 一个 UTF-8 文件；长文档用 `<引合>` 拆成多文件原地展开。
- 编译器带**行号诊断**：未闭合、未知标签、表格列数不符、图片丢失，逐条指到行。
- 真实文档验证：一份 114 段 / 10 表 / 3 图的复习指南，`docx → xjian → docx` 往返后标题分级、表格、插图、引用逐项还原。

## 安装

| 方式 | 做法 |
| --- | --- |
| 在线体验 | [工作台](https://xjian.xiangku.top/editor.html) 在线编译 / 反编译；[MCP 接入](https://xjian.xiangku.top/mcp.html)（端点 `https://xjian.xiangku.top/api/mcp`） |
| 免装 Python | 下载 [Releases](../../releases) 中的 `xjian2docx.exe` / `docx2xjian.exe` |
| 源码 | `pip install python-docx lxml`，直接运行 `src/*.py`（Python 3.11+） |
| 给 AI 用 | 把 `skills/x-jian/` 放到 agent 的 skills 目录（opencode / Claude Code 均可），`SKILL.md` 内嵌完整语法规范 |

## 用法

```bash
# 编译：.xjian → .docx（省略 -o 时输出同名文件）
xjian2docx report.xjian -o report.docx
xjian2docx chapters/                 # 目录批量，产物落在同目录

# 反编译：.docx → .xjian（内嵌图片导出到 *_assets/）
docx2xjian report.docx -o report.xjian
docx2xjian report.docx -o out/report.xjian --assets out/imgs
```

- 编译时图片路径相对 **`.xjian` 所在目录**解析，把 `.xjian` 和它的 `*_assets/` 放在一起即可。
- `--strict`：出现 error 时返回非 0 码，可直接用于 CI。
- 两个 exe 也支持目录 + `outDir`，等价于上面的批量写法。

## 语法一览

| 类别 | 写法 |
| --- | --- |
| 闭合 | `</正文>`（命名闭合，推荐）；`<end>` 旧写法仍兼容 |
| 页面 | `<纸张大小: A4><横向><页边距: 上下2.5cm, 左右3cm>`、`<分栏:2>` |
| 页眉页脚 | `<页眉><居右>…</页眉>`、`<页脚><居中><页码 格式:第X页共Y页>` |
| 块 | `<大标题>/<一级标题>/<二级标题>/<三级标题>/<正文>/<引用>/<图注>/<表注>` |
| 段落字体 | 对齐、`<宋体>`/`<Consolas>`、`<22pt>`/`<小四>`、`<红>`、加粗斜体下划线、`<首行缩进2>`、`<行距:1.5>`、`<段前><段后>` |
| 内联 | `<*><红>局部强调</*>`，也可在作用域里插入表格/图片/列表 |
| 标题复用 | `<*><一级标题><20pt><颜色:#1F3864>…</*>` |
| 表格 | `<*><表格 样式:论文 居中><列宽:3cm,7cm><表头><行>| a | b |<表体>…</表格>`；单元格底色、文字色、合并列 |
| 图片 | `<*><图片 路径:a.png 宽:8cm 居中 环绕:四周 水平:2cm>` |
| 列表 | `<*><列表><项目符号>` / `<列表><编号>` |
| 结构 | `<分页>` `<水平线>` `<空行>` `<分节 方向:纵向 分栏:2>` |
| 拆分 | `<引合><内容：part1.xjian></引合>`（自包含展开，支持嵌套与循环检测） |

完整规范（唯一语法口径）：**[docs/SPEC.md](docs/SPEC.md)**

## 项目结构

```
X-Jian/
├─ src/
│  ├─ xjian2docx.py        编译器（python-docx + lxml）
│  └─ docx2xjian.py        反编译器
├─ skills/x-jian/SKILL.md  给 AI agent 的技能，内嵌完整规范
├─ docs/SPEC.md            语法规范（唯一口径）
├─ docs/screenshots/       效果图（README 展示用）
├─ samples/                真实文档往返样例（源 docx / xjian / 往返 docx）
├─ bin/                    打包出的 exe（随 Releases 发布）
├─ build_exe.bat           一键打包
├─ LICENSE  LICENSE-SPEC  NOTICE  CITATION.cff  AUTHORS
└─ README.md
```

## 已知限制

- 表格**合并行**（`<合并行:N>`）尚未渲染；合并列已支持。
- `<目录>` 是 Word 的 TOC 域，需在 Word 里「更新域」后才显示条目。
- 反编译是**尽力还原**：正文合并进一个 `<正文>` 作用域以保持简洁；复杂浮动、多栏、合并行的极端情况可能降级为普通段落，并在文末注释提示。

## 署名与引用

X-Jian 的语法、`.xjian` 扩展名与语义定义由 **东上相** 设计。

如果你在论文、产品或衍生项目里使用它，请按 [CITATION.cff](CITATION.cff) 引用。X-Jian 采用与 Markdown 相同的 **BSD 3-Clause** 协议，并加了明确的署名条款：**可以随便用、随便改、随便商用，但必须署名「X-Jian 由东上相设计」**（文档、关于页等合理位置即可）。

## License

| 对象 | 许可 |
| --- | --- |
| 全部（代码 `src/`、规范 `docs/SPEC.md`、`skills/`） | [BSD 3-Clause + 署名条款](LICENSE)（与 Markdown 相同） |

衍生作品可以自由使用、修改与商用，但**必须署名东上相为 X-Jian 的作者与设计者**，且不得声称自己是 X-Jian 的设计者或官方实现——见 [NOTICE](NOTICE)。
