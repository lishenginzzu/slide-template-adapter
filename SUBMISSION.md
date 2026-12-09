# slide-template-adapter — 学术 PPT 模板与格式适配

一个可被 Agent 调用的 Skill：把真实的论文/图表内容套进真实的 PPTX 模板，并留下能逐页复核的证据。
技能根目录见同目录 `SKILL.md`；本次提交的内容即本目录。公开作品地址见同目录 `GITHUB_URL.txt`。

## 好任务

学术汇报里最常见的两类失败不是"不会做 PPT"，而是**看起来像套了模板，其实没有**，以及**套上了但读不了**：

- 背景图一贴，母版、版式、占位符的继承关系并没有真正发生，后续任何编辑都错位；
- 论文整段粘进默认模板，文本框溢出后靠把字号压到 8–9 pt 硬塞；
- 图表被独立缩放拉变形，图号与正文引用对不上；
- 只修封面和前三页，其余页仍是旧模板；导出 PDF 后字体被替换、图片丢失。

这些问题的共同点是：**结果看起来是 PPT，却进不了真实科研流程**——他人无法复跑，也无法逐页核对。
本题要解决的正是这条"从材料到可交付汇报"的链路：模板继承可查、页内内容与源材料对得上、整册版式与导出结果可复跑。

## 好作品

`SKILL.md` 定义一条闭环，而不是一张检查表：

```
template ──inspect──▶ design tokens ──apply──▶ deck ──render──▶ pages ──fix──▶ deck
             (XML)      (measured)             (layouts)        (PNG/PDF)
```

| 步骤 | 做什么 | 对应脚本 |
|---|---|---|
| 1 冻结输入 | 逐字提取硬约束（页数/画幅/时长/字体下限/导出格式），给每个来源记 SHA-256 与解析限制 | `audit_deck.py init-result` |
| 2 指纹模板 | 读出母版、版式、占位符几何、主题字体与主题色，并声明它**证明不了**什么 | `audit_deck.py inspect-pptx`、`theme_tokens.py` |
| 3 页级计划 | 一页一行：role、精确版式名、claim、来源定位、讲稿、秒数、fit_risk；多栏版式按 `columns` 分栏 | — |
| 4 真正套用 | 走 `slideLayout → slideMaster → theme` 真实对象；标题/正文/页码进对应占位符；图片进图片占位符 | `apply_template.py` |
| 5 版式约束 | 先删冗余文字，再回流/分栏，最后才缩字号且不低于下限；图表等比 contain-fit | `references/slide-design-system.md` |
| 6 渲染复核 | 导出最终 PPTX 的 PDF + 逐页 PNG，按 9 项逐页记录观感，未记录不得判过 | `render_deck.py`、`audit_deck.py audit` |
| 7 诚实版本 | 每次改动进 `versions/change_log.jsonl`，失败页保留到通过为止 | — |

**输入**：`/input/case.json`、`/input/task.md`、模板 PPTX、可选起始 deck、论文与图片。
**输出**：`/app/output/result.json`（含全部 `output_contract` 字段与 `case_id`）、可编辑 `presentation.pptx`、`presentation.pdf`、`previews/slide-NNN.png`、`evidence_map.json`、`source_inventory.json`、`render_report.json`、`audit_report.json`、`speaker_notes.md`。

**适用条件**：任务给了真实模板（或起始 deck）+ 论文/图表/页纲，且要求可编辑交付件。
**不适用**：纯文字摘要、只要大纲不要成稿、需要编造数据画图。

**异常处理**（`SKILL.md` 的 Failure handling 表）：模板损坏、版式或占位符缺失、字体缺失、图片失效、导出失败分别有明确处置；任何情况下不伪造 PDF/PNG、不把"看起来像"当作继承成功。

### 最小调用示例（示例，不是正式案例结果）

```bash
cd <skill-root>
python scripts/audit_deck.py init-result --case /input/case.json --output /app/output/result.json
python scripts/audit_deck.py inspect-pptx --pptx /input/template.pptx --report /app/work/template_inspection.json
python scripts/apply_template.py --plan /app/output/deck_plan.json --template /input/template.pptx \
  --starting-deck /input/starting_deck.pptx --output-dir /app/output --min-font-pt 12
python scripts/render_deck.py --pptx /app/output/presentation.pptx --output-dir /app/output \
  --expected-slides 12 --exporter auto --review /app/work/page_review.json --require-reviewed
python scripts/audit_deck.py audit --case /input/case.json --output /app/output \
  --template /input/template.pptx --expected-slides 12 --expected-seconds 720 --min-font-pt 12 \
  --report /app/output/audit_report.json
```

完整示意见 `examples/synthetic_minimal.md`（两页合成示例，全部标识与数据为虚构，**明示为示例**）。
自测：`python -m unittest discover -s tests`（23 项，覆盖真实继承、占位符语义绑定、媒体与备注保留、contain-fit、固定页数失败、真实 PDF/PNG 导出、损坏输入）。

## 好效果

本地验收用两套真实材料跑通（非官方测评，仅说明可运行性与缺陷闭环）：

| 场景 | 输入 | 结果 |
|---|---|---|
| A 从零套版 | 真实 16:9 学术模板（12 个版式）+ Nature 2014 PD-1 论文原文 + 论文 Figure 1/2 导出图 | 10 页全部落在真实版式与母版上；图片等比入占位符；两栏/比较版式双栏填充；导出 10 页 PDF + 10 张 PNG，审计 `PASS` |
| B 起始稿改编 | 同一模板 + 一份真实学术汇报 deck（13.33×7.5，组合装饰、原生图、备注） | 原生对象/媒体/备注全部保留并按 0.75 缩放迁移；缩尺后溢出的文本框被逐条点名（如"需要约 828 pt，框高 283 pt"） |

对照基础做法（直接 `python-pptx` 往默认模板里塞文字、导出后只看封面）的差异是可观测的：

- **继承**：最终册每一页的 `layout_part`／`master_part` 都指向模板自身，页脚与页码用 `a:fld type="slidenum"` 原生域而非手写数字；
- **证据**：`evidence_map.json` 每页一条，claim 与 `paper.pdf p.X Fig.Y` 绑定，`source_inventory.json` 记 SHA-256，他人可逐页回查；
- **可核验**：审计把"视觉未复核"直接判失败，而不是默认通过——`render_report` 缺一页观感就无法 `pass`。

验收中修掉的四个真实缺陷（均已被上述两套案例复现并回归）：

1. 受限渲染器把中文画成 `?`、并把溢出标题整段丢弃 → 改用系统中的中文字体、溢出先缩后弃并留痕；
2. 两栏/比较版式只填第一栏、另一栏空置，且把正文塞进 0.52 in 高的栏标题 → 新增 `columns`/`column_titles`，按版面容量分配；
3. 图片以自由形状盖在图片占位符之上，占位符留空 → 改为真实写入图片占位符并 materialize 继承几何；
4. 模板自带的样例页缺陷被当成整册失败 → 降级为 warning（最终册单独检查），同时新增起始稿缩尺后的文本容量校核。

限制：本 Skill 只证明结构与导出层面的技术事实，不认证科学结论与演示优劣；受限渲染器与 Office 的行宽仍有差异，正式复核应在有 PowerPoint/LibreOffice 的环境再跑一次。
