# 最小调用示例（示意，非正式案例结果）

## 1. 输入（示意）

一份 3 页大纲（标题/方法/结果）+ 来源文本（含 `42.3%`）+ 编辑指令："把结果页数字核对；方法页加一条样本量"。

## 2. 调用

```bash
# 生成 + 初稿快照
python scripts/deck_pipeline.py build --outline pages.json --out work/deck.pptx
python scripts/deck_pipeline.py snapshot --deck work/deck.pptx --dir work/versions --label v1 --note "初稿"
# 编辑指令 -> ops.json，局部编辑
python scripts/deck_pipeline.py edit --deck work/deck.pptx --ops ops.json --out work/deck_r1.pptx
python scripts/deck_pipeline.py snapshot --deck work/deck_r1.pptx --dir work/versions --label v2 --note "R1"
python scripts/deck_pipeline.py diff --a work/versions/v1.pptx --b work/versions/v2.pptx --out work/diff_v1_v2.json
# 核验（来源文本 + 字体 + 页数上限）
python scripts/deck_pipeline.py verify --deck work/deck_r1.pptx --source source.txt --fonts "Arial" --max-pages 5 > verify.json
# 回退（需要时）
python scripts/deck_pipeline.py rollback --dir work/versions --label v1 --out work/restored.pptx
# 导出 + 组装
python scripts/deck_pipeline.py render --deck work/deck_r1.pptx --outdir output/slides
python scripts/deck_pipeline.py assemble --case-id demo --deck output/deck.pptx --check verify.json --diff work/diff_v1_v2.json --versions work/versions/manifest.json --out output
```

## 3. 示意输出（标为示例）

- `edit` 执行 2 条算子、跳过 1 条越界算子（slide 9 不存在）并报原因，`master_unchanged=true`；
- `diff v1→v2` 报 `changed_slides=[2,3]`，母版指纹一致；
- `verify` 对改成 `42.4%`（来源只有 `42.3%`）的页面告警"未在来源逐字出现"，对 `42.3%` 不告警；
- `rollback v1` 后 `diff` 为空，sha256 一致；
- `render` 导出 PDF + 逐页 PNG。

**注意**：以上为示意，用于说明接口与完整流程，不代表任何正式案例结果。
