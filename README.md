# 中文学术报告生成 Skill

`generate-chinese-academic-report` 是一个面向 Codex/AI Agent 的学术写作 Skill。它读取论文 Markdown 及配套图片、表格和附件，生成内容完整、证据可追溯、排版规范并经过验收的中文 Word 学术报告。

## 主要能力

- 完整梳理论文研究问题、方法流程、神经网络模块、损失函数和实验设计；
- 按原文章节、图、表、公式和附录建立证据台账，降低遗漏与幻觉风险；
- 生成 8000–15000 字中文深度报告，而非摘要式改写；
- 独立完成创新点提炼、批判性评价和两个概念级研究延伸方向；
- 按固定规范生成 A4 Word 文档，包含自动目录、页眉页码、内置标题样式、规范图表和 GB/T 7714 参考文献；
- 对最终 `.docx` 进行程序化结构检查和逐页视觉验收。

## 目录结构

```text
generate-chinese-academic-report/
├── SKILL.md
├── README.md
├── agents/
│   └── openai.yaml
├── references/
│   └── academic-report-standard.md
└── scripts/
    └── inspect_report.py
```

## 安装

将整个仓库克隆或复制到 Codex Skills 目录：

```powershell
git clone <repository-url> "$HOME/.codex/skills/generate-chinese-academic-report"
```

也可以下载仓库后，将文件夹手动放入：

```text
~/.codex/skills/generate-chinese-academic-report
```

重新启动或刷新 Codex 后即可调用。

## 使用

显式调用 Skill，并提供论文 Markdown 文件或包含论文及配套资源的文件夹：

```text
$generate-chinese-academic-report
请完整阅读论文文件夹，为这篇论文生成中文 Word 学术报告。
```

也可以追加具体要求：

```text
$generate-chinese-academic-report
基于 paper.md 及 figures 文件夹生成报告，重点分析模型的多尺度融合模块和消融实验。
```

最终输出文件名默认为：

```text
论文简称_中文学术报告.docx
```

## 工作流程

Skill 会依次完成：

1. 识别主论文和所有配套材料；
2. 完整读取正文、图表、公式、附录和参考文献；
3. 建立证据台账及原文章节覆盖矩阵；
4. 按固定结构撰写报告并反查关键事实；
5. 生成带自动目录和规范样式的 Word 文档；
6. 运行结构检查脚本并逐页渲染检查；
7. 修复发现的问题后交付最终 `.docx`。

## DOCX 结构检查

仓库提供一个仅依赖 Python 标准库的检查脚本：

```powershell
python scripts/inspect_report.py "论文简称_中文学术报告.docx"
```

脚本会检查固定章节、Word 标题样式、自动目录域、A4 页面设置、页边距、页眉页码和图片嵌入等项目。它用于发现确定性的结构问题，不能替代内容事实核验和逐页视觉检查。

## 使用要求

- 建议使用具备 DOCX 创建和渲染能力的 Codex 环境；
- 输入论文应以 Markdown 为主，相对图片路径应保持有效；
- 原文未提供的信息会明确标记，不会依据领域惯例擅自补全；
- 外部文献只有在实际读取并核验后才会进入报告参考文献。

详细写作与排版标准见 [`references/academic-report-standard.md`](references/academic-report-standard.md)。
