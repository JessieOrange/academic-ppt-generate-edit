---
name: academic-ppt-generate-edit
description: >-
  学术 PPT 生成与编辑：按页级大纲生成可编辑演示稿，支持按指令做局部编辑（压缩/扩写/换受众/换语言/插入要点），
  每轮修改打版本快照并逐页 diff，母版指纹保证编辑不破坏模板，改坏可回退；数字与术语逐字对齐来源，
  图表区分"可重绘"与"只能引用原图"；导出 PDF/PNG 核验不塌版，产出 result.json 与版本记录。
---

# 学术 PPT 生成与编辑

把"生成一版 → 多轮按指令编辑 → 版本可比对 → 改坏可回退 → 导出核验"做成可复跑流程。
页序规划与内容取舍交给模型并写入大纲/编辑指令；生成、局部编辑、版本记录、diff、核验交给脚本。

## 何时使用

- 从论文/研究材料生成一版学术演示稿（页序、每页叙事角色、备注）。
- 按指令编辑已有演示稿：压缩、扩写、换受众（导师/评审/同行）、换语言、增删要点、替换文字。
- 多轮迭代中需要知道"每轮改了什么、为什么改、如何回退"。
- 输入：论文材料 + 任务说明 + 模板/起始稿（若要求编辑已有稿）+ 受众/时长/页数约束。

## 不做什么（硬约束）

1. **不整段贴正文**：一页一个主张，要点 ≤5 条；长段落改写为短语，但不删科学限定语。
2. **不改数字/术语**：页面上的数字、单位、图表编号、图注逐字来自来源；不按印象取整。
3. **不碰母版**：编辑只作用于指定页的指定形状；母版/版式指纹在编辑前后必须一致。
4. **图表分两类**：有数据表可重绘的才重绘（并标注"重绘自 Table X"）；位图/示意图只能引用原图并保留图注，不凭空生成曲线。
5. **每轮编辑留版本**：改前快照、改后 diff；回退按版本清单，不手工覆盖。
6. **备注与页面分离**：备注写过渡/强调/被问补充，不重复页面文字。
7. **不负责**：论文精读综述、可视化算法、文字润色、PPT 软件开发（题面排除）。

## 工作流程

### Phase 0 — 读输入与起始稿

- 读 `/input/case.json` + `task.md`：受众、时长、页数上限、语言、模板/起始稿、必须保留的内容。
- 有起始稿先 `inspect`：页数、版式、占位符、字号、备注、母版指纹。

```bash
python scripts/deck_pipeline.py inspect --deck <起始稿.pptx> --out inspect.json
```

### Phase 1 — 页序规划（模型）

按 `templates/outline.json` 写大纲：每页 `role`（叙事角色：问题/方法/结果/结论/限制）、`claim`、`bullets`、
`evidence`（图/表/章节）、`speaker_note`、`chart_policy`（redraw | cite_original）。
规则见 `references/edit_rules.md`。

### Phase 2 — 生成或沿用起始稿

```bash
python scripts/deck_pipeline.py build --outline pages.json --template <模板.pptx> --out work/deck.pptx
python scripts/deck_pipeline.py snapshot --deck work/deck.pptx --dir work/versions --label v1 --note "初稿"
```

任务要求编辑起始稿时，不做 build，直接对起始稿打 v1 快照后进入 Phase 3。

### Phase 3 — 按指令局部编辑（每轮一套 ops）

模型把编辑指令翻译成 `templates/edit_ops.json` 的算子（只写要改的页与形状）：

| action | 作用 | 必填 |
| --- | --- | --- |
| `set_text` | 设置指定形状/占位符文本（可带字号） | slide, shape 或 placeholder, text |
| `replace_text` | 页内精确替换文字 | slide, find, replace |
| `set_font` | 改字号/加粗 | slide, shape, size/bold |
| `add_bullet` | 正文追加要点 | slide, text |
| `delete_shape` | 删除指定形状 | slide, shape |

```bash
python scripts/deck_pipeline.py edit --deck work/deck.pptx --ops ops_r1.json --out work/deck_r1.pptx
python scripts/deck_pipeline.py snapshot --deck work/deck_r1.pptx --dir work/versions --label v2 --note "R1: 压缩第3页"
python scripts/deck_pipeline.py diff --a work/versions/v1.pptx --b work/versions/v2.pptx --out work/diff_v1_v2.json
```

`edit` 返回 `master_unchanged` 与被跳过的算子（越界页/找不到形状）；`diff` 列出改动页与增删文字。
**每轮都记：改了什么（diff）、为什么改（snapshot note）、基于哪版（label）。**

### Phase 4 — 核验

```bash
python scripts/deck_pipeline.py verify --deck work/deck_r1.pptx --template <模板.pptx> --source <来源文本或paper_text.json> --fonts "Arial,Calibri" --max-pages <N>
```

检查：母版指纹=模板；数字/单位在来源逐字出现；字体在模板允许集内；文本溢出风险；页数上限；缺备注页。
数字告警须回来源核对：是编辑笔误就改回，是来源确有则放行并在 `uncertainty` 记录。

### Phase 5 — 回退（需要时）

```bash
python scripts/deck_pipeline.py rollback --dir work/versions --label v1 --out work/deck_restored.pptx
python scripts/deck_pipeline.py diff --a work/versions/v1.pptx --b work/deck_restored.pptx   # 应 changed=[]
```

### Phase 6 — 导出与输出

```bash
python scripts/deck_pipeline.py render --deck work/deck_final.pptx --outdir output/slides
python scripts/deck_pipeline.py assemble --case-id <id> --deck output/deck.pptx --check verify.json --diff diff_final.json --versions work/versions/manifest.json --out output
```

`/app/output` 交付：`deck.pptx`（可编辑）、`slides/*.pdf + slide-*.png`、`pages.json`（大纲=证据映射）、
`versions/manifest.json` + 各版本 pptx（版本记录）、`diff_*.json`（逐页 diff）、`result.json`。

## 异常与边界

| 异常 | 处置 |
| --- | --- |
| 论文缺图 / 图片为位图无法取数 | `chart_policy=cite_original`，引用原图+图注，不重绘不编数 |
| 模板槽位不足 | 用最接近版式；`add_bullet` 追加到正文占位符；仍不足则记录偏差 |
| 编辑指令越界（页不存在/形状找不到） | `edit` 跳过并报原因，其余算子照常执行，`status=partial` |
| 字体缺失 | `verify --fonts` 检出模板外字体；用 font-discovery 找替换后重新导出核对 |
| 页数超限 | 合并支撑性细节页，保留主线页，记录取舍 |
| 导出失败 / 字体被替换 | `render` 报错；记录 stderr，`status=partial`，不伪造导出件 |
| 数字与来源不一致 | `verify` 告警；回来源核对，笔误改回，否则记入 uncertainty |

## 自查清单

- [ ] 一页一主张，要点 ≤5，未整段贴正文，未删科学限定语。
- [ ] 数字/单位/图表编号逐字来自来源；重绘图表标注数据来源。
- [ ] 每轮编辑有快照 + diff + note；母版指纹前后一致。
- [ ] 回退可用（rollback 后 diff 为空）。
- [ ] 用了模板字体/占位符；导出 PDF/PNG 无塌版、无溢出。
- [ ] 备注与页面文字分离。
