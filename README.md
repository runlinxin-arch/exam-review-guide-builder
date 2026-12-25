# exam-review-guide-builder

把任何课程的教材与老师的复习范围，编成一份**能直接背、能直接写答案**的期末复习资料。

这是一个面向 AI Agent 的技能（Agent Skill）：它不是把书缩写成摘要，而是让老师范围决定篇幅、原书决定事实；有题型就按考法写，没有题型就按知识点本身整理。

## 它会产出什么

- **复习优先级地图**：逐章列出原书页码、老师原话关键词、主考题型与优先度。
- **口径提醒**：章号、术语、课堂补充、存疑口径等需要先对齐的地方。
- **分章必背与核心内容**：定义、分类、步骤、对比表、易混辨析、易错陷阱。
- **案例 / 综合题答题框架**：原理、步骤、注意事项、原创模拟案例与参考答案（有这类题时）。
- **可选变体**：挖空背诵、问答卡、模拟卷、一页速查、错题回查（用户点名才做）。
- **DOCX / PDF 导出与检查**：Markdown → DOCX → Word 更新目录并导出 PDF → 机器检查与人工看版式。

## 适用场景

当你说“按老师重点做期末复习资料”“划重点”“整理名词解释 / 案例分析模板”“出点自测题”，或直接给出教材 + 复习范围要求做复习材料时，这个技能会被触发。

普通读书摘要、单题答疑、只总结全书而不针对考试时，不触发。

## 仓库结构

```
exam-review-guide-builder/
├── SKILL.md                     # 主文件：触发条件、8 步工作流、验收清单、常见坑
├── references/
│   ├── prompt-template.md       # 可复制的「开题提示词骨架」
│   ├── templates.md             # 优先级地图 / 口径提醒 / 章节骨架 / 答题模板
│   ├── optional-modes.md        # 可选变体：挖空、问答卡、模拟卷、速查、错题回查
│   └── formatting.md            # Markdown 排版语法、脚本命令、版式约定
├── scripts/
│   ├── build_docx.py            # Markdown → 统一样式的 DOCX
│   ├── export_pdf.ps1           # Word COM：更新目录/域 → 导出 PDF
│   ├── ocr_pdf.py               # 扫描 PDF → 逐页文本
│   └── check_guide.py           # DOCX/PDF 机器检查
└── tests/
    ├── test_skill.py            # 段落/代码块/检查器/OCR/文档一致性回归测试
    └── test_export_pdf.py       # Word COM 覆盖保护集成测试（仅 Windows）
```

## 安装

```powershell
git clone https://github.com/runlinxin-arch/exam-review-guide-builder.git
```

把整个目录放到你的 Agent 技能目录下，保持目录名为 `exam-review-guide-builder`，并确保 `SKILL.md` 位于该目录根部即可。例如 DSH 常见位置是 `~/.agents/skills/exam-review-guide-builder/`。

## 使用

在对话中直接给教材和老师重点，例如：

> 按老师重点做期末复习资料：教材是《……》，第 1–4 章重点，第 5 章简单带过，第 6 章不考；题型有名词解释、简答和案例分析。

如果不知道怎么交代重点，可以把 [`references/prompt-template.md`](references/prompt-template.md) 复制到新对话里照着填。

## 依赖

- Python 3.10+，`python-docx`；`pypdf` 用于 PDF 检查与 OCR。
- 仅导出 PDF 需要：Windows + Microsoft Word（`export_pdf.ps1`）。
- 仅扫描版 PDF 的 OCR 需要：Tesseract 及 `chi_sim` 语言包。

```powershell
pip install python-docx pypdf
```

## 测试

在本目录下运行：

```powershell
python -m unittest discover -s tests -v
```

## 许可证

本项目采用 [MIT License](LICENSE)。
