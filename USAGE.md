# 使用与方法说明（academic-slide-template）

## 1. 调用方式

本 Skill 面向两类使用者：

- **Agent（官方 DeepSeek Harness）**：平台把本 Skill 安装到 `/skills/weekly-skill` 后，Agent 按 `SKILL.md` 执行给定案例。输入为 `/input/case.json` 与 `/input/task.md`；材料路径由 `case.json` 给出；产物写入 `/app/output`。
- **人工/其他 Agent 复用**：把本目录放到技能库，触发语为「把这篇论文按这个模板做成学术汇报」；等价 CLI 流程见下。

## 2. 输入 / 输出

| 项 | 说明 |
|-|-|
| 输入 | 论文 PDF/文本 + 图表 + 模板 pptx +（可选）起始终稿 + 约束（观众/时长/页数） |
| 中间 | `/app/work/page_plan.json`（页级主张与证据） |
| 输出 | 可编辑 pptx；渲染 PDF + 逐页 PNG；`page_plan.json`、`evidence_map.json`、`deviations.json`、`render_report.json`；`result.json`（`presentation` / `evidence_mapping` / `render_and_version` 三段 + case_id 与全部契约字段） |

## 3. 关键方法

1. **主线提取**：研究问题 → 方法 → 结果 → 限制，每条主张带证据定位，不改写事实。
2. **模板保真套用**：用模板真实版式与占位符（`add_slide(layout)` + 占位符就地编辑），继承母版/版式的主题字体与主题色；只有缺版式才降级为文本框并记录。
3. **可解释版式约束**：字号阶梯 28→24→20→18→16→14（正文下限 14pt）；每页 ≤6 要点、每行 ≤26 中文字。
4. **图表等比适配**：`_fit_box` 等比缩放居中，不拉伸、不裁坐标轴；图号连续且与正文引用一致。
5. **批量一致性与导出校验**：同页型同版式；页脚/页码/标题位置全册一致；LibreOffice 导出 PDF、pdftoppm 导出 PNG，`check` 交叉核对页数/图/溢出。

## 4. 完整调用示例（示意，不冒充正式案例结果）

```bash
SKILL_DIR=/skills/weekly-skill          # 本 SKILL.md 所在目录
# 1) 盘点模板
python $SKILL_DIR/scripts/deck_tool.py inspect /input/template.pptx --json /app/work/template_report.json
# 2) 读论文、生成 page_plan.json（Agent 完成，schema 见 SKILL.md §6）
# 3) 套模板生成
python $SKILL_DIR/scripts/deck_tool.py build /input/template.pptx /app/work/page_plan.json /input/figures /app/output/demo.pptx
# 4) 渲染与校验
python $SKILL_DIR/scripts/deck_tool.py render /app/output/demo.pptx /app/output/preview
python $SKILL_DIR/scripts/deck_tool.py check  /app/output/demo.pptx /app/work/page_plan.json /app/output/preview/render_report.json --out /app/output/deviations.json
# 5) 契约自检
python $SKILL_DIR/scripts/verify_contract.py /input/case.json /app/output/result.json
```

示意输出（`result.json` 片段，已标注为示例）：

```json
{
  "case_id": "demo-case", "status": "success",
  "presentation": {"pptx": "output/demo.pptx", "pdf": "output/preview/demo.pdf", "previews": ["output/preview/slide-1.png"]},
  "evidence_mapping": [{"page": 1, "title": "示例标题", "sources": [{"type": "title", "locator": "论文首页", "quote": "…"}]}],
  "render_and_version": {"sources": [{"file": "paper.pdf"}], "exports": [{"file": "output/preview/demo.pdf", "pages": 6}], "changes": []},
  "uncertainty": ["示例：无"]
}
```

> 以上为**示意**；正式结果由平台 3 个固定案例运行时产生，不在提交材料中预制。

## 5. 适用场景与限制

- 适用：结构完整的论文/研究材料 + 真实母版/版式模板；中英文皆可。
- 限制：不处理无文本层的扫描件（除非有 OCR 且可复核）；不保证手绘排版的像素级还原；图片裁切默认不启用。

## 6. 失败处理与自查

失败处理见 `SKILL.md` §11 异常表（缺版式/缺占位符/溢出/缺字体/缺图/导出失败分别处置）。

自查：运行 `check` 看 `deviations.json`；运行 `verify_contract.py` 确认契约字段齐全；确认 pptx 可打开、PDF 页数与 pptx 一致、每页有证据定位。
