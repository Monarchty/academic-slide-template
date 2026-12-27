# academic-slide-template — 学术汇报模板与格式适配 Skill

一个可被 Agent 调用的 Skill：把「论文 / 研究材料 + 指定 PowerPoint 模板」变成**结构清楚、证据可追溯、可编辑、可通过渲染校验**的学术演示稿（pptx + PDF/PNG 预览 + 逐页证据映射）。

## 解决的问题

科研汇报的常见失败不是「没生成 PPT」，而是「看起来像一份 PPT，却进不了真实科研流程」：

- 论文原文被整段粘进默认模板，母版/版式没有被真正继承；
- 文本框溢出后靠把字号压到不可读来硬塞；
- 图表被拉伸变形、图号与正文引用错位；
- 只修好封面和前三页，其余页面仍是旧模板；
- 导出 PDF 后字体被替换、图片丢失。

本 Skill 针对这六类问题给出可复跑、可核对的解法：**模板套用、版式约束、字体颜色、图表适配、批量一致性、导出渲染**。

## 核心设计：思考与机械分离

1. **思考（Agent）**：从论文提取「研究问题 → 方法 → 结果 → 限制」，逐页定主张/图表/讲解顺序，产出结构化 `page_plan.json`。
2. **机械（脚本）**：`deck_tool.py` 按模板真实版式的占位符角色指纹选版式、就地编辑占位符（继承母版主题字体/主题色）、图片等比缩放居中、写入讲稿与证据，再渲染并校验。

## 目录结构

```
SKILL.md                     # Skill 本体：流程、规则、异常处理、自检
SUBMISSION.md                # 好任务 / 好作品 / 好效果
USAGE.md                     # 使用与方法说明 + 最小调用示例
docs/TEMPLATE_AND_EXPORT.md  # 模板规范、导出设置、字体要求、维护
examples/                    # 示意输入输出（非正式案例结果）
scripts/deck_tool.py         # inspect / build / render / check
scripts/verify_contract.py   # result.json 契约完整性自检
```

## 快速开始

```bash
# 1) 盘点模板（版式/占位符/主题字体色/页面尺寸）
python scripts/deck_tool.py inspect template.pptx --json template_report.json

# 2) 读论文、写 page_plan.json（schema 见 SKILL.md §6 与 examples/）

# 3) 套模板生成
python scripts/deck_tool.py build template.pptx page_plan.json figures/ output.pptx

# 4) 渲染 PDF/PNG 并校验
python scripts/deck_tool.py render output.pptx preview/
python scripts/deck_tool.py check output.pptx page_plan.json preview/render_report.json --out deviations.json

# 5) 契约自检
python scripts/verify_contract.py case.json result.json
```

依赖：Python ≥3.9、`python-pptx`、`Pillow`；渲染需 LibreOffice（`soffice`）与 poppler（`pdftotext`/`pdftoppm`）。

## 说明

- 本仓库是 Playground 题目「学术 PPT 模板与格式适配」（`ppt-710fbc72`）的参赛作品。
- `examples/` 内为**示意**输入输出，不冒充正式案例结果。
- 完整流程、异常处理与自检清单见 `SKILL.md`。
