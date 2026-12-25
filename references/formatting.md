# 排版与导出（Markdown → DOCX → PDF）

复习稿正文先写成一个 `.md` 文件，再用 `scripts/build_docx.py` 排成 DOCX，最后用 Word COM 导出 PDF。这样内容与版式分离，改稿、做挖空版或模拟卷都只改 Markdown。

## 1. 环境

- Python 3.10+，需要 `python-docx`；`pypdf` 用于 PDF 检查/OCR。
- Windows 上有 Microsoft Word（用于 `export_pdf.ps1` 刷新目录域并导出 PDF）。
- OCR 需要 Tesseract（`chi_sim` 语言包）。
- `ocr_pdf.py` 默认每 8 页一批读取图片并 OCR（`--batch-size` 可调），不会一次把整本扫描件的图片读进内存。
- 在 DSH 里先调用 `load_workspace_dependencies`，用返回的 Python 路径运行脚本（系统 python 可能缺库）。在别的环境里 `pip install python-docx pypdf`。

## 2. Markdown 方言

标准 Markdown 的直接子集，够写复习资料即可。

### 文件头（YAML 风格，可选）

```
---
title: 示例课程 期末复习基础文档
subtitle: 第2版 · 按课堂复习重点精编
cover_lines: 依据教材与课堂重点整理 | 覆盖 9 章 | 2026 年 12 月
header: 示例课程（第2版） · 期末复习基础文档
header_note: 按课堂重点整理
toc: true
---
```

- `title` 存在时会生成封面（标题 + 副标题 + 底部说明行）；`cover_lines` 用 `|` 分隔。
- `header` / `header_note` 是页眉左 / 右文字；不写 `header` 时用 `title`。
- `toc: false` 可关掉自动目录。
- 封面第一页不显示页眉页脚（`different_first_page_header_footer`）。

### 标题与章节

```
# 第1章 课程导论
## 必背
### 一、核心概念的定义
```

- `#` → 一级标题：新起一页，深青底白字。这就是目录项（TOC 取 1 级）。
- `##` → 二级标题（深青带下划线）；`###` → 三级（橙色）。
- 想在一级标题上方加一行“kicker”（章号 / 原书页码 / 题型），在标题前放一行 HTML 注释：

```
<!-- kicker: 第1章 · 原书 pp.1–20 · 选择/填空/判断/名词解释 -->
# 第1章 绪论
```

### 正文

- 普通段落：一行一段（或连续多行自动拼成一段）。
- 行内强调：`**重点**` → 深青加粗；`==高亮==` → 橙色加粗；反引号包住的文字（如 `核心概念`）会去掉反引号按普通文字排。
- 无序列表：`- 文本`；缩进两个空格 `  - 文本` → 二级列表。
- 有序列表：`1. 文本`（连续行会被合并成有序列表；起始数字可保留）。
- 引用：`> 一段话` → 灰色缩进段。`---` 分隔线会被忽略（只作视觉分隔）。

### 表格

```
| 类别 | 核心观点 |
|---|---|
| 类别 A | 要点一、要点二 |
```

- 第一行表头，第二行是 `|---|` 分隔行（必需）；每行以 `|` 开头更稳。
- 单元格里不要出现未转义的 `|`；要写竖线就用 `\|`。
- 默认等宽。想自定列宽，在表格前放：

```
<!-- widths: 2.2, 5.0, 10.0 -->
```

  （单位 cm，会按 17.2 cm 总宽缩放）。列数必须一致。
- 短表会自动设 `keep_with_next`，避免只剩表头在上一页。
- 单元格里支持 `**粗体**`、`==高亮==`，换行不支持（要分行请拆表行）。

### 浅色框（callout）

```
:::note 必背
- **核心概念**：用一句话下定义。
- 关键特征：……
:::

:::warn 易错
常见错误说法 ≠ 正确表述。
:::
```

- `note` → 青色框（重点/必背）；`warn` → 橙色框（易错/注意）；`info` → 蓝色框（课堂补充）；`muted` → 灰色框（备注）。
- 冒号后的文字是框标题（可省略）。
- 框内每行 `- ` 开头会变成真正的项目符号；否则按段落。框内不支持表格/标题。

### 代码块

````
```python
# 注释里的 # 不会被当成标题
for i in range(3):
    print(i)
```
````

- 用三个反引号单独起一行开启（可跟语言名，如 python），再用三个反引号单独一行关闭。
- 块内原样保留：`#` 不解析为标题、`**` 不解析为粗体；渲染为浅灰底等宽字体。
- 代码块不能嵌套在浅色框里。

## 3. 命令

```powershell
$py = "C:\path\to\python.exe"   # load_workspace_dependencies 返回的 python
$skill = "C:\path\to\exam-review-guide-builder"   # 本技能目录（含 SKILL.md）

# 1) Markdown -> DOCX
& $py "$skill\scripts\build_docx.py" "稿件.md" -o "输出\复习文档.docx"

# 2) DOCX -> PDF（刷新目录域、页脚页码）
#    用 Windows 自带的 Windows PowerShell；装了 PowerShell 7 的可用 pwsh 代替
powershell -NoProfile -File "$skill\scripts\export_pdf.ps1" -Docx "输出\复习文档.docx" -Pdf "输出\复习文档.pdf"
#    目标 PDF 已存在时默认报错；确认覆盖才加 -Force

# 3) 机器检查
& $py "$skill\scripts\check_guide.py" --docx "输出\复习文档.docx" --pdf "输出\复习文档.pdf" `
       --require "核心概念,关键特征,示例术语" --min-pages 20 --max-pages 60
```

- `build_docx.py` 成功时会打印 `DOCX: ...` 和 `stats: paragraphs=… tables=… headings_h1=…`。
- 导出后应得到 `PDF: ...`，且页数与预期一致。
- `export_pdf.ps1` 默认**不覆盖**已有 PDF；加 `-Force` 才覆盖（由 Word 原位覆盖，不预先删除旧文件）。
- `check_guide.py` 里“没有表格”只是提示，不算失败（内容按取舍）；`--require` 只在给了 `--pdf` 时生效。
- Word 若正好在运行，COM 可能复用现有实例；脚本会退出自己创建的 Word。超时或报错时先检查是否有残留的 `WINWORD` 进程和 `~$` 锁文件。
- 没有 Word 的环境：可用 `pandoc`、`docx2pdf` 或 LibreOffice 转 PDF；目录页码可能需要先用 Word/LibreOffice 更新。说明书里如实写明。

## 4. 版式约定（脚本内置）

- A4（21×29.7 cm），上 1.85、下 1.7、左右 1.9 cm；正文宋体 10.5pt，1.3 倍行距；标题微软雅黑。
- 主色：深青 `#0F4C5C`，辅色：金橙 `#C45A16`；浅底：`#E8F3F1` / `#FFF2E4` / `#EAF2F8` / `#F1F5F8`。
- H1 深青底白字、H2 深青带下划线、H3 橙色；表格表头深青白字、隔行浅色；浅色框左侧色条。
- 页眉：左文字 + 右 `header_note`（右对齐 tab）；页脚居中“— 页码 —”。
- 目录：Word TOC 域（只收 1 级标题），导出前由 `export_pdf.ps1` 刷新。Word 里可按 F9 手动更新。

## 5. 版式检查（人工）

`check_guide.py` 只做机器检查。交付前还应把 PDF 转成图片或打开看一遍，重点看：

- 有没有大面积空白页、只剩一两行的页面；开头的优先级地图 / 口径提醒是否溢出。
- 表格是否被拦腰截断；短表是否只剩表头或一行在下一页（`keep_with_next` / `cantSplit` 由脚本设置，但长表仍会在行间分页，这是正常的）。
- 目录的页码与正文实际页码是否一致（刷新域之后再检查）。
- 加粗/高亮是否错位；中文引号是否正常。

可以用 Windows 自带的 `Windows.Data.Pdf`（PowerShell）把 PDF 转 PNG 拼 contact sheet 来翻页检查；也可以直接用截图/PDF 阅读器看。任何方式都行，关键是真的看过版式。

## 6. 拆分可选附录

用户点名做了速查、自测等可选附录，需要单独成册时：把对应 Markdown 段落切到另一个 `.md`（`#` 一级标题保留），分别 `build_docx.py` + `export_pdf.ps1`。主文档与附录的文件名要带清用途，并重新检查主文档页数。
