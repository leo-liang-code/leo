# sociology-research-review

面向《社会学研究》投稿规范的中文社会学论文 Word 审阅 Codex skill，支持格式、引文、参考文献、标题层级、图表和中文核心期刊表达检查。

## 主要功能

1. 按《社会学研究》格式要求检查标题、摘要、关键词、正文层级、图表、脚注、页眉页脚和参考文献。
2. 读取 Word 自动编号和样式，提取标题候选并构建标题层级树。
3. 审计文内引用与参考文献，检查半角标点、GB/T 标识、缺少书名号、疑似排序问题和孤立引用。
4. 按中文核心期刊审稿标准检查选题贡献、方法证据、论证链条和中文学术表达。
5. 输出适合复制到 Word 的纯文本修改意见，避免 Markdown 格式污染。

## 文件结构

```text
sociology-research-review/
  SKILL.md
  README.md
  RELEASE_NOTES.md
  agents/openai.yaml
  references/社会学研究格式要求.md
  references/中文核心期刊写作审阅规则.md
  scripts/docx_style_audit.py
```

## 使用方式

将 `sociology-research-review` 文件夹放入 Codex skills 目录后，在需要审阅中文社会学论文 Word 草稿时调用该 skill。

辅助脚本可单独运行：

```text
python scripts/docx_style_audit.py manuscript.docx --output audit.json
```

脚本只读取 `.docx` 文件并输出结构化 JSON，不会修改原始 Word 文档。

## 适用场景

1. 按《社会学研究》格式要求审阅中文论文 Word 草稿。
2. 检查标题、摘要、关键词、正文标题层级、图表、脚注、页眉页脚和参考文献。
3. 检查文内引用与文后参考文献是否对应。
4. 检查中文核心期刊语体、病句、翻译腔、空泛表达和论证链条。

## 输出原则

skill 的最终报告面向 Word 复制粘贴，要求使用纯文本，不使用 Markdown 加粗、斜体、表格、标题符号或代码块。
