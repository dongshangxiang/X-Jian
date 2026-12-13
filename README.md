# X-Jian · 简

**用纯文本写 Word。**

X-Jian（`.xjian`）是一种描述 Word 版式的纯文本标记语言，配一对双向工具：`.xjian` → `.docx` 编译，`.docx` → `.xjian` 反编译。

> X-Jian is a plain-text DSL for Word documents. `xjian2docx` compiles it; `docx2xjian` turns an existing `.docx` back into editable text. A `.docx` is a binary zip; a `.xjian` is one UTF-8 file your AI agent can read, diff and rewrite.

**语言设计者：东上相** ｜ code: Apache-2.0 · spec: CC BY 4.0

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

## 为什么再造一门语言

- `.docx` 是二进制包：AI 改一个字要重写整个文件，`diff` 出来的全是乱码。
- Markdown 能写正文，写不了页边距、页眉页脚页码、三线表、浮动图片。

X-Jian 补的是中间这层——**版式完整、纯文本、可 diff、可被程序确定性渲染**：

- 一份文档 = 一个 UTF-8 文件；长文档用 `<引合>` 拆成多文件原地展开。
- 编译器带**行号诊断**：未闭合、未知标签、表格列数不符、图片丢失，逐条指到行。
- 真实文档验证：一份 114 段 / 10 表 / 3 图的复习指南，`docx → xjian → docx` 往返后标题分级、表格、插图、引用逐项还原。

## 安装

| 方式 | 做法 |
| --- | --- |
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
x-jian/
├─ src/
│  ├─ xjian2docx.py        编译器（python-docx + lxml）
│  └─ docx2xjian.py        反编译器
├─ skills/x-jian/SKILL.md  给 AI agent 的技能，内嵌完整规范
├─ docs/SPEC.md            语法规范（唯一口径）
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

如果你在论文、产品或衍生项目里使用它，请按 [CITATION.cff](CITATION.cff) 引用。规范文本采用 CC BY 4.0——**可以随便用、随便改、随便商用，但署名是强制条件**。

## License

| 对象 | 许可 |
| --- | --- |
| 代码（`src/`、`build_exe.bat`） | [Apache-2.0](LICENSE)（含 NOTICE 署名保留条款） |
| 规范（`docs/SPEC.md`、`skills/`） | [CC BY 4.0](LICENSE-SPEC) |

衍生作品可以自由使用与修改，但不得声称自己是 X-Jian 的设计者或官方实现——见 [NOTICE](NOTICE)。
