# thesis-skills

可复用的论文修订 Skills 与脚本。

## 包含的 Skill

| Skill | 用途 |
|---|---|
| [`cnki-gbt7714-thesis-refs`](cnki-gbt7714-thesis-refs/SKILL.md) | 按 CNKI“引用” / GB/T 7714—2025 核对与修正中文学位论文参考文献；用“旧文红色删除线 + 新文黄色高亮”标注 Word 修改 |

## 快速使用

1. 让 AI 读取 `cnki-gbt7714-thesis-refs/SKILL.md`，按其中流程处理论文 `.docx`。
2. 机检参考文献可配合 GitHub 公开工具：
   - [`zxyasfas/gbt7714_check`](https://github.com/zxyasfas/gbt7714_check)
   - [`hc-ui/gbt7714-lint`](https://github.com/hc-ui/gbt7714-lint)
3. 给全文修改处重新标注（旧文红删除线 + 新文黄色高亮）：

```bash
python cnki-gbt7714-thesis-refs/scripts/redline_docx.py \
  --base 原始稿.docx --current 修改后.docx --out 标注稿.docx
```

4. 生成用于机检的“无红删除线”干净副本：

```bash
python cnki-gbt7714-thesis-refs/scripts/strip_strike.py \
  --input 标注稿.docx --out 干净校对稿.docx
```

> 提交学校前，请按学校要求处理或删除红删除线旧文。脚本只添加可见标记，不会自动删除旧文。