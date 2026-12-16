# academic-ppt-generate-edit — 学术 PPT 生成与编辑 Skill

按页级大纲生成可编辑演示稿，按指令做局部编辑，每轮修改打版本快照并逐页 diff，母版指纹保证不破坏模板，
改坏可回退；数字与术语逐字对齐来源；图表区分"可重绘"与"只能引用原图"。

## 核心特性

- **局部编辑算子**：`set_text / replace_text / set_font / add_bullet / delete_shape`，只改指定页指定形状。
- **母版指纹**：编辑前后比对母版+版式 XML 哈希，`master_unchanged` 为 false 即视为破坏模板。
- **版本账本**：`snapshot`（label+sha256+note）→ `diff`（逐页增删）→ `rollback`（回退后 diff 为空）。
- **证据核验**：数字/单位在来源逐字出现；字体在模板允许集内；溢出启发式；页数上限；缺备注页。
- **导出核验**：LibreOffice 导出 PDF + PNG。

## 目录

```
SKILL.md                       工作流（Phase 0-6）+ 硬约束 + 异常表
scripts/deck_pipeline.py       build/inspect/snapshot/edit/diff/rollback/verify/render/assemble
templates/outline.json         页级大纲模板（角色/主张/证据/图表策略/备注）
templates/edit_ops.json        编辑算子模板
references/edit_rules.md       页序/编辑/图表/版本/模板规则
examples/minimal_example.md    最小调用示例（示意）
```

## 依赖

- Python：`python-pptx`（1.0.2 测试）。
- 系统工具：`soffice`（LibreOffice，导 PDF）、`pdftoppm`（PNG 预览）。
- 运行时由 environment/resources.yaml 提供：`office-renderer`、`pdf-render-tool`、`font-discovery`、`pdf-text-tool`。

## 调用方式

Agent 按 `SKILL.md` 的 Phase 执行：inspect → 写大纲 → build/snapshot → edit/snapshot/diff（每轮）→ verify → rollback（需要时）→ render → assemble。

## 适用与限制

- **适用**：论文/材料 → 学术演示稿生成；按指令压缩/扩写/换受众/换语言；多轮迭代留版本。
- **不适用**：论文精读综述、可视化算法、文字润色、PPT 软件开发。
- **限制**：数字一致性为逐字匹配启发式（合法缩写会误告警，需人工复核）；溢出检测为字符数启发式，不替代导出后目检；复杂母版的占位符映射可能需人工确认。
