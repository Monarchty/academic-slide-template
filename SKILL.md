---
name: academic-slide-template
description: >-
  当任务是把论文或研究材料整理成符合指定 PowerPoint 模板的可编辑学术汇报（pptx），
  并附带页级证据映射、讲稿/备注与导出渲染校验时使用。覆盖模板套用、版式约束、
  字体颜色、图表适配、批量一致性与导出渲染六类要素。Use when the task is to turn a
  paper or research material into an editable PPTX deck that genuinely applies a
  provided master/layout template, with per-slide evidence mapping, speaker notes,
  and PDF/PNG render checks. Trigger keywords: 学术汇报、幻灯片、PPT、模板、论文转PPT、
  slide deck、presentation、template adaptation、format adaptation。
---

# 学术汇报模板与格式适配 Skill

目标：把「论文 / 研究材料 + 指定模板」变成**结构清楚、证据可追溯、可编辑、可通过渲染校验**的学术演示稿。本 Skill 把任务拆成可独立验证的七步；每一步都有落盘产物，失败可定位、可复跑。

## 1. 何时使用 / 边界

- **使用**：输入含论文/研究材料（PDF 或文本）+ 可编辑 PPTX 模板（含母版/版式），要求产出可打开、可继续编辑、可导出的 pptx，且页内文字/数字/图号与源材料一致。
- **不适用**：无「源材料↔页面」对应要求的纯美化；或完全无模板（此时用通用学术模板并如实声明「未套用指定模板」）。
- **硬边界**：不伪造论文中没有的数字/图/结论；不假装有缺失的软件或字体；不把 OCR/推断结果当原文事实。

## 2. 输入 / 输出（Harbor 运行时契约）

事实依据与路径（以实际存在为准，逐项用 `ls` 核对，不按标签臆测）：

- 任务说明 `/input/task.md`；案例输入 `/input/case.json`。
- 材料路径（论文 PDF、图/表、模板 pptx、起始终稿）由 `case.json` 给出，可能是绝对路径或相对 `/input`。**读真实文件**，不要用文件名/领域标签代替内容。
- 工作目录 `/app/work`（中间产物）；最终结果与可编辑产物 `/app/output`。
- 环境与工具清单：`environment/resources.yaml`（若存在）或 `case.json.resources`；PDF 只有原始 PDF，无预提取答案层。
- **定位本 Skill**：默认 `/skills/weekly-skill/SKILL.md`，脚本在 `<SKILL_DIR>/scripts/`；若不确定，`find /skills -name SKILL.md` 或 `ls /skills/weekly-skill` 确认，记 `<SKILL_DIR>`。

必须产出 `/app/output/result.json`：含 `case_id` 与 **case.json 中 output_contract（或 outputs/required_outputs/expected_outputs）声明的全部字段**，外加第 9 节通用字段。可编辑幻灯片必须同时给出**真实渲染出的 PDF/PNG**。不完整结果写明局限；材料缺失、无法判断、运行失败分别说明。

## 3. 总流程（一次跑通，先保存再迭代）

| 步骤 | 动作 | 落盘产物 |
|-|-|-|
| 1 | 读契约 + 盘点 + 预检（§4） | `inventory.json`、`template_report.json` |
| 2 | 提取主线（§5） | `main_line.json` |
| 3 | 页面规划（§6；若有起始终稿，先 `extract` 其内容作初稿） | `page_plan.json` |
| 4 | 套模板生成（§7） | `<case_id>.pptx` |
| 5 | 渲染与校验（§8） | `preview/*.pdf`、`preview/*.png`、`deviations.json` |
| 6 | 证据映射（§9） | `evidence_map.json` |
| 7 | 写 result.json 并自检（§9） | `result.json` |

预算提示（64 次模型请求 / 900s / 16384 tokens/响应）：步骤 1–2 合并为少数命令；`page_plan.json` 一次成形；4–7 用脚本完成，不逐页回读。**每步落盘，尽早保存可交付半成品。**

## 4. 步骤 1：读契约、盘点与预检

并行完成：

1. 读 `/input/case.json` 与 `/input/task.md`；**若 `/input` 下还有 `interface-example.json` / `execution-contract.md` / `resources.yaml` 必须一并读取**——`interface-example` 是最权威的输出契约示例，`result.json` 字段名以它为准。记录：`case_id`、`audience`、`duration_min`、`slide_count_target`、`language`；材料路径字段（paper/figures/template/starting deck 等）；`output_contract` 的全部字段名（这些必须逐字出现在 result.json，见 §9）。
2. 列出材料文件并核对存在性；缺失记入 `inventory.json` 不中断。
3. 检查工具（缺则安装，失败则记录并降级见 §11）：
   `python -c "import pptx, PIL"`、`soffice --version`、`pdftotext -v`、`pdftoppm -v`；
   `python`/`pip` 无则用 `python3`/`pip3`；缺 `pptx`/`PIL` 执行 `pip install python-pptx Pillow`。
4. 读模板：`python <SKILL_DIR>/scripts/deck_tool.py inspect <template.pptx> --json /app/work/template_report.json`
   - 得到版式清单（名称 + 占位符角色指纹）、母版数、页面尺寸、主题字体与主题色。
5. 读论文：`pdftotext -layout <paper.pdf> -` 全文（保留页码）；图表优先用材料已给的图文件，否则 `pdftoppm`/`pdfimages` 提取。

## 5. 步骤 2：提取主线（研究问题—方法—结果—限制）

产出 `/app/work/main_line.json`，每条是**页级主张**（不是整段粘贴），带证据定位：

```json
{
  "research_question": "一句话 gap 与目标",
  "methods": ["方法要点 + 证据定位"],
  "results": ["数值/结论 + 证据定位（Fig./Table/§）"],
  "limitations": ["论文自述局限 + 定位"],
  "key_figures_tables": [{"id": "Fig.1", "meaning": "…", "source": "…", "vector_or_bitmap": "…"}]
}
```

规则：结果只写论文确实报告的数值/结论，**不改写事实**；图/表记录编号、含义、可复用性；不确定处标 `uncertain` 并写「依据不足」。

## 6. 步骤 3：页面规划（page_plan.json）

**起始终稿适配**：若 `case.json` 给出 starting deck（需编辑/适配的现有 pptx），先 `python <SKILL_DIR>/scripts/deck_tool.py extract <starting.pptx> --json /app/work/starting_dump.json` 读出每页版式/文字/图/备注，作为 `page_plan.json` 的初稿；但**最终内容以论文原文为准**（核对并修正数字/图号/结论），再用目标模板重建（§7）。不要只改封面和前三页，其余页也要一致地套到目标模板。

页数遵守 `slide_count_target`；每页只承担一个主张。**默认页面序列**（按材料取舍，但标题页/问题/方法/结果/结论必留）：

| 页型 type | 放什么 | 必含 |
|-|-|-|
| title | 论文标题、作者/单位 | 标题 |
| section / background | 背景与研究缺口 | 主张 + 证据 |
| content（问题） | 研究问题与目标 | 主张 + 证据 |
| picture_content（方法） | 方法 + 示意/框图 | 图 + 图注 + 证据 |
| content（结果×1–2） | 关键数值与图表引用 | 数值/图号 + 证据 |
| content（讨论/限制） | 论文自述局限 | 主张 + 证据 |
| conclusion | 结论与可复用点 | 结论 + 证据 |
| references | 参考文献（可选） | 来源列表 |

`page_plan.json` schema（`examples/page_plan.example.json` 为示意）：

```json
{
  "meta": {"title":"…","audience":"…","duration_min":12,"slide_count_target":12,
           "source":"paper.pdf","template":"template.pptx","language":"zh-CN"},
  "slides": [
    {"index":1,"type":"title|section|content|two_content|picture_content|conclusion|references|blank",
     "layout_hint":"可选版式名","title":"页级主张","subtitle":"可选",
     "bullets":["要点1","要点2"],
     "figures":[{"path":"figs/fig1.png","caption":"Fig. 1 含义"}],
     "speaker_notes":"本页主张→证据→过渡到下一页",
     "evidence":[{"type":"section|figure|table|data","locator":"§2.1 / Fig.2 / Table1 / p.5","quote":"原文短引"}]}
  ]
}
```

规划规则：标题是结论性短语；bullets ≤6 条/页、每条 ≤20 中文字或 12 英文字；正文 bullet 写「如图 1 所示」；图号全文连续并与源论文一致；每个 figure 必须有 evidence.locator；`speaker_notes` 写三段式讲解逻辑。

## 7. 步骤 4：套模板生成（模板保真规则，不可违背）

首选脚本：

```bash
python <SKILL_DIR>/scripts/deck_tool.py build <template.pptx> /app/work/page_plan.json <figures_dir> /app/output/<case_id>.pptx
```

脚本保证：打开**模板**（非新建）；每页 `add_slide(layout)` 选**模板自带版式**，按占位符角色（title/subtitle/body/picture）匹配并**就地编辑占位符**，继承母版/版式主题字体与主题色；图片 `_fit_box` 等比缩放居中（不拉伸、不裁坐标轴/图例）；讲稿与证据写入 notes。绝不把内容全塞进空白版式手排；只有缺版式才用文本框降级并记入偏差。

**脚本不可用时**（找不到文件 / python-pptx 缺失且无法安装），用以下内联代码完成核心操作（写到 `/app/work/build.py` 运行）：

```python
from pptx import Presentation
from pptx.util import Pt
prs = Presentation(template_path)
for s in plan["slides"]:
    # 按页型选版式：遍历 prs.slide_layouts，用 layout.name 或占位符类型匹配
    layout = next(l for l in prs.slide_layouts if pick(l, s["type"]))  # pick() 见下
    slide = prs.slides.add_slide(layout)
    if s.get("title"):
        ph = next((p for p in slide.placeholders if p.placeholder_format.idx == 0), None) or slide.shapes.title
        if ph: ph.text_frame.text = s["title"]
    body = [p for p in slide.placeholders if p.placeholder_format.idx in (1,)]
    if body and s.get("bullets"):
        tf = body[0].text_frame; tf.clear()
        for b in s["bullets"]: tf.add_paragraph().text = b
    for f in s.get("figures", []):
        from PIL import Image
        pic = [p for p in slide.placeholders if p.placeholder_format.idx in (1,)]
        box = pic[0] if pic else None
        iw, ih = Image.open(f["path"]).size
        # 等比缩放居中到容器
        cw, ch = (box.width, box.height) if box else (prs.slide_width//2, prs.slide_height//2)
        sc = min(cw/iw, ch/ih); w, h = int(iw*sc), int(ih*sc)
        x = (box.left if box else prs.slide_width//2) + (cw-w)//2
        y = (box.top if box else 0) + (ch-h)//2
        slide.shapes.add_picture(f["path"], x, y, w, h)
    if s.get("speaker_notes"):
        slide.notes_slide.notes_text_frame.text = s["speaker_notes"]
prs.save(out_pptx)
```

（`pick(layout, type)`：标题页→含 subtitle 占位符的版式；内容页→含 title+body；图文页→含 title+picture；小节页→仅 title；按占位符 idx/类型判断。）

## 8. 步骤 5：渲染与校验（横切关注点）

```bash
python <SKILL_DIR>/scripts/deck_tool.py render /app/output/<case_id>.pptx /app/output/preview
python <SKILL_DIR>/scripts/deck_tool.py check  /app/output/<case_id>.pptx /app/work/page_plan.json /app/output/preview/render_report.json --out /app/output/deviations.json
```

`render` 用 LibreOffice 导出 PDF、pdftoppm 导出 PNG；`check` 交叉核对页数、图存在性、估计文本溢出并输出 `deviations.json`。判定：

- 页数不符 / 图缺失 / 文本溢出 → 回 `page_plan.json` 修正后重跑 build→render→check。
- 字体被替换 → `font-discovery` 找度量相近替代，`changes` 记录「X→Y，原因：未安装」。
- pptx 与导出渲染不一致（丢图、备注错位、页溢出）→ 必须记入偏差，不静默通过。

## 9. 步骤 6–7：证据映射与 result.json

写 `/app/output/evidence_map.json`（每页 `{slide, page_type, title, sources:[{locator, quote}]}`，与 page_plan 的 evidence 一一对应）。

写 `/app/output/result.json`，**结构严格对齐题目的三类输出要求**：

```json
{
  "case_id": "…",
  "status": "success|partial|failed",
  "presentation": {
    "pptx": "output/<case_id>.pptx",
    "pdf": "output/preview/<case_id>.pdf",
    "previews": ["output/preview/slide-1.png"],
    "page_structure": [{"page":1,"type":"title","title":"…","claims":["…"],"figures":["Fig.1"]}],
    "template": {"template_file":"template.pptx","layouts_used":[{"page":1,"layout":"标题幻灯片"}],"theme_fonts":{},"theme_colors":[]}
  },
  "evidence_mapping": [
    {"page":1,"title":"…","sources":[{"type":"section","locator":"§1","quote":"原文短引"}]}
  ],
  "render_and_version": {
    "sources": [{"file":"paper.pdf"}],
    "exports": [{"file":"output/preview/<case_id>.pdf","pages":12}],
    "font_substitutions": [], "changes": [],
    "render_report": "output/preview/render_report.json", "deviations": "output/deviations.json"
  },
  "coverage": {
    "paper_mainline": {"done": true, "where": "main_line.json + page_plan.json"},
    "page_structure": {"done": true, "where": "presentation.page_structure"},
    "figure_citation": {"done": true, "where": "evidence_mapping + page_plan.figures"},
    "narration_logic": {"done": true, "where": "page_plan.speaker_notes"},
    "template_constraint": {"done": true, "where": "presentation.template"},
    "render_export": {"done": true, "where": "render_and_version"}
  },
  "uncertainty": ["…"]
}
```

**再加 case.json 中 output_contract 声明的全部字段（保持原名、逐字复制；若与上述字段同名，以契约为准，但不要丢弃上述证据字段）。** 规则：

- `coverage` 六项（论文主线 / 页结构 / 图表引用 / 讲解逻辑 / 模板约束 / 导出渲染）每项必须 `done:true` 并指向具体产物路径；任一未完成须 `done:false` 并在 `uncertainty` 说明，否则「结果完整性」必失分。
- `presentation.template.layouts_used` 逐页列出实际选用的版式名，并指向 build 自动落盘的 `<case_id>.layout_log.json`——这是「母版/版式真实继承」的可核验证据。

- `status`：全部完成且校验通过 `success`；有产物但已知缺陷 `partial`；无产物 `failed` 并写原因。
- `sources/uncertainty/changes` 不能空数组谎报；没有就写「无」并说明。
- 自检：`python <SKILL_DIR>/scripts/verify_contract.py /input/case.json /app/output/result.json`；缺字段就补齐。**提交材料不写账号凭证/API Key。**

## 10. 版式与设计规则（可解释阶梯，非魔法数字）

- **字号阶梯**：沿用模板占位符字号；溢出按 `28→24→20→18→16→14` 递减，正文下限 14pt、标题下限 18pt；低于下限拆内容而非继续缩。
- **字体/颜色**：中文思源黑体/微软雅黑，西文 Arial/Helvetica；优先主题字体与主题色；强调色只用 1 种、正文对比度 ≥4.5:1。
- **图表**：等比缩放；坐标轴与图例在目标尺寸可读；图号统一 `Fig. n`；首次引用顺序与出现顺序一致。
- **批量一致性**：同页型同版式；页脚/页码/标题位置/留白/字号层级全册一致。

## 11. 异常处理（按表处置，不静默）

| 异常 | 处置 |
|-|-|
| 模板缺某页型版式 | 用最接近版式 + 文本框降级，偏差记录写明 |
| 占位符缺失 | 文本框按 §10 阶梯自建，偏差记录写明 |
| 文本框溢出 | 按阶梯缩到下限；仍溢出则拆页/精简，记录 |
| 字体缺失 | font-discovery 找度量相近替代，changes 记录 |
| 图源失效/缺图 | 不伪造图；保留文字主张并标 `figure_missing`，记 deviations |
| 导出失败（无 soffice） | 保留 pptx 为可交付物，status=partial，写明无法导出 |
| python-pptx 缺失且无法安装 | 用 §7 内联代码（仍依赖 pptx 时降级为 zip/XML 只读盘点 + 手工 XML 编辑，逐项记录） |
| 材料缺失/无法判断 | 分别写「缺失」/「依据不足」，不中断其余页 |

## 12. 交付前自检（逐项勾选）

- [ ] result.json 含 case_id + 全部 output_contract 字段 + status/sources/uncertainty/changes
- [ ] pptx 可打开可编辑；页面用模板真实版式/占位符（非全空白页手排）
- [ ] 页内文字/数字/图号与源论文一致；无改写事实、无伪造数据
- [ ] 六类要素齐备：论文主线 / 页结构 / 图表引用 / 讲解逻辑 / 模板约束 / 导出渲染
- [ ] PDF/PNG 已真实导出且页数与 pptx 一致；deviations 如实
- [ ] evidence_map.json 每页有来源定位；notes 有讲解逻辑
- [ ] verify_contract.py 通过；提交不含凭证

## 13. 附带资源

- `scripts/deck_tool.py`：`inspect`/`build`/`render`/`check`（python-pptx + Pillow + soffice + poppler）。
- `scripts/verify_contract.py`：校验 result.json 契约完整性。
- `examples/*.json`：**示意**输入输出，不冒充正式案例结果。
- `docs/TEMPLATE_AND_EXPORT.md`：模板规范、导出设置、字体要求、维护信息。
