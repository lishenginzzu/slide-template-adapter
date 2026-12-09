# slide-template-adapter

学术 PPT 模板与格式适配 Skill — 郑州大学分站赛第二期第 9 题（`ppt-710fbc72`）参赛作品。

把真实的论文/图表内容套进真实的 PPTX 模板，并留下能逐页复核的证据：模板继承在包 XML 里验证，可读性在渲染页上验证。

## 这是什么

| 文件 | 说明 |
|---|---|
| `SKILL.md` | Skill 入口：YAML frontmatter + 七步闭环（冻结输入 → 指纹模板 → 页级计划 → 真实套用 → 版式约束 → 渲染复核 → 诚实版本） |
| `SUBMISSION.md` | 本题强制要求：好任务 / 好作品 / 好效果 |
| `scripts/theme_tokens.py` | 从 `presentation.xml → slideMaster → slideLayout → theme` 读出画幅、主题字体、主题色、版式占位符几何 |
| `scripts/apply_template.py` | 走真实版式对象套用；占位符语义绑定、shape id 重分配与连接线端点重映射、图表 contain-fit、页码用 `a:fld type="slidenum"` 原生域 |
| `scripts/audit_deck.py` | 包级体检 + 交付契约审计（`result.json` / `source_inventory` / `evidence_map` / 逐页复核） |
| `scripts/render_deck.py` | 导出最终 PPTX 为 PDF + 逐页 PNG；LibreOffice → PowerPoint → 受限 Python 渲染器三级降级，缺页即报错 |
| `references/` | 继承关系、版式设计系统、质量闸门、模板模式四份参考 |
| `tests/` | 23 项自测，含真实继承、占位符语义绑定、媒体/备注保留、contain-fit、固定页数失败、真实 PDF/PNG 导出、损坏输入 |

## 快速使用

```bash
python scripts/audit_deck.py init-result --case /input/case.json --output /app/output/result.json
python scripts/audit_deck.py inspect-pptx --pptx /input/template.pptx --report /app/work/template_inspection.json
python scripts/theme_tokens.py /input/template.pptx --output /app/output/design_tokens.json --require-aspect 1.7778
python scripts/apply_template.py --plan /app/output/deck_plan.json --template /input/template.pptx \
  --starting-deck /input/starting_deck.pptx --output-dir /app/output --min-font-pt 12
python scripts/render_deck.py --pptx /app/output/presentation.pptx --output-dir /app/output \
  --expected-slides 12 --exporter auto --review /app/work/page_review.json --require-reviewed
python scripts/audit_deck.py audit --case /input/case.json --output /app/output \
  --template /input/template.pptx --expected-slides 12 --expected-seconds 720 --min-font-pt 12 \
  --report /app/output/audit_report.json
```

依赖：Python 3.11+、`python-pptx`、`PyMuPDF`、`Pillow`。导出全保真 PDF/PNG 需要 LibreOffice 或 PowerPoint；缺失时自动降级为受限渲染器并在报告中标明。

自测：

```bash
python -m unittest discover -s tests -v
```

## 说明

本仓库内容为纯文本资源，不含 PDF/DOCX/PPTX 等二进制成品，符合作品提交包的类型限制。评测运行后产生的演示文件与预览属于运行产物，不在本仓库内。
