#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""学术 PPT 生成与编辑的确定性辅助脚本。

职责：把"生成一版 → 多轮编辑 → 版本可比对 → 改坏可回退 → 导出核验"做成可复跑的机械流程。
语义判断（页序规划、内容取舍、改写措辞）由模型完成并写入大纲/编辑指令；
本脚本只做确定性的生成、局部编辑、版本记录、差异比对与核验，不重写数字与术语。

子命令：
  build     由页级大纲生成可编辑 PPTX（不触碰母版/版式）
  inspect   读取演示稿结构（页数/版式/占位符/文本/字号）+ 母版指纹
  snapshot  版本快照（复制 + sha256 + 清单）
  edit      按编辑指令做局部编辑（只改指定页指定形状，不动母版）
  diff      逐页差异比对（改了哪些页、增删了什么文字）+ 母版是否被改
  rollback  回退到指定版本
  verify    核验：数字与来源一致、字体在模板允许集内、文本溢出风险、母版未被改
  render    LibreOffice 导出 PDF + PNG
  assemble  组装 result.json
"""
import argparse
import difflib
import hashlib
import json
import re
import shutil
import subprocess
import sys
from pathlib import Path


def _emit(obj):
    print(json.dumps(obj, ensure_ascii=False, indent=2))


def _load(p):
    return json.loads(Path(p).read_text(encoding="utf-8"))


def _run(cmd, **kw):
    return subprocess.run(cmd, capture_output=True, text=True, **kw)


NUM_RE = re.compile(r"[-+]?\d+(?:\.\d+)?(?:[eE][-+]?\d+)?\s*(?:%|mg/L|μg/L|g/L|mol/L|μM|mM|μmol|nM|±|×|x)(?![A-Za-z0-9])")


def _master_fingerprint(prs):
    """母版与全部版式的 XML 指纹：用于判断编辑是否破坏母版。"""
    h = hashlib.sha256()
    h.update(prs.slide_master.element.xml.encode("utf-8"))
    for layout in prs.slide_layouts:
        h.update(layout.element.xml.encode("utf-8"))
    return h.hexdigest()[:16]


def _slide_text(slide):
    parts = []
    for shape in slide.shapes:
        if shape.has_text_frame and shape.text_frame.text.strip():
            parts.append(shape.text_frame.text.strip())
    return "\n".join(parts)


# --------------------------------------------------------------------------- #
def cmd_build(args):
    from pptx import Presentation
    from pptx.util import Pt

    outline = _load(args.outline)
    if args.template and Path(args.template).exists():
        prs = Presentation(args.template)
    else:
        prs = Presentation()
    layouts = prs.slide_layouts
    for pg in outline.get("pages") or []:
        layout = layouts[1] if len(layouts) > 1 else layouts[0]
        slide = prs.slides.add_slide(layout)
        if slide.shapes.title is not None:
            slide.shapes.title.text = pg.get("claim") or pg.get("id", "")
        body = None
        for ph in slide.placeholders:
            if ph.placeholder_format.idx == 1:
                body = ph
                break
        bullets = pg.get("bullets") or []
        if body is not None and bullets:
            tf = body.text_frame
            tf.clear()
            for i, b in enumerate(bullets):
                p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
                p.text = b
                for r in p.runs:
                    r.font.size = Pt(16)
        ev = pg.get("evidence") or []
        if body is not None and ev:
            p = body.text_frame.add_paragraph()
            p.text = "证据: " + "; ".join(f"{e.get('type')} {e.get('ref')}" for e in ev if e.get("ref"))
            for r in p.runs:
                r.font.size = Pt(10)
        if pg.get("speaker_note"):
            slide.notes_slide.notes_text_frame.text = pg["speaker_note"]
    out = Path(args.out)
    out.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out))
    _emit({"status": "ok", "deck": str(out), "pages": len(outline.get("pages") or []),
           "master_fingerprint": _master_fingerprint(prs)})
    return 0


def cmd_inspect(args):
    from pptx import Presentation
    prs = Presentation(args.deck)
    slides = []
    for i, slide in enumerate(prs.slides, 1):
        shapes = []
        for sh in slide.shapes:
            info = {"name": sh.name, "type": str(sh.shape_type)}
            if sh.is_placeholder:
                info["placeholder_idx"] = sh.placeholder_format.idx
            if sh.has_text_frame and sh.text_frame.text.strip():
                info["text"] = sh.text_frame.text.strip()[:200]
                sizes = sorted({r.font.size.pt for p in sh.text_frame.paragraphs for r in p.runs if r.font.size})
                if sizes:
                    info["font_sizes"] = sizes
            shapes.append(info)
        slides.append({"slide": i, "layout": slide.slide_layout.name, "shapes": shapes,
                       "has_notes": bool(slide.has_notes_slide and slide.notes_slide.notes_text_frame.text.strip())})
    out = {"deck": args.deck, "slide_count": len(prs.slides),
           "master_fingerprint": _master_fingerprint(prs), "slides": slides}
    if args.out:
        Path(args.out).write_text(json.dumps(out, ensure_ascii=False, indent=2), encoding="utf-8")
    _emit({"status": "ok", "slide_count": out["slide_count"],
           "master_fingerprint": out["master_fingerprint"],
           "pages_without_notes": [s["slide"] for s in slides if not s["has_notes"]]})
    return 0


def _sha256(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def cmd_snapshot(args):
    deck = Path(args.deck)
    vdir = Path(args.dir)
    vdir.mkdir(parents=True, exist_ok=True)
    label = args.label or f"v{len(list(vdir.glob('*.pptx'))) + 1}"
    target = vdir / f"{label}.pptx"
    shutil.copy2(deck, target)
    manifest_path = vdir / "manifest.json"
    manifest = _load(manifest_path) if manifest_path.exists() else {"versions": []}
    manifest["versions"].append({"label": label, "file": target.name, "sha256": _sha256(target),
                                 "note": args.note or ""})
    manifest_path.write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    _emit({"status": "ok", "label": label, "file": str(target), "sha256": manifest["versions"][-1]["sha256"][:16]})
    return 0


def cmd_edit(args):
    from pptx import Presentation
    from pptx.util import Pt

    prs = Presentation(args.deck)
    before = _master_fingerprint(prs)
    ops = _load(args.ops).get("ops") or []
    applied, skipped = [], []
    for op in ops:
        idx = op.get("slide")
        if not isinstance(idx, int) or not (1 <= idx <= len(prs.slides)):
            skipped.append({**op, "reason": "slide 越界"})
            continue
        slide = prs.slides[idx - 1]
        action = op.get("action")
        try:
            if action in ("set_text", "set_font", "delete_shape", "add_bullet"):
                target = None
                for sh in slide.shapes:
                    if sh.name == op.get("shape") or (op.get("placeholder") is not None
                                                       and sh.is_placeholder
                                                       and sh.placeholder_format.idx == op.get("placeholder")):
                        target = sh
                        break
                if action == "add_bullet":
                    body = target or next((ph for ph in slide.placeholders if ph.placeholder_format.idx == 1), None)
                    if body is None:
                        raise ValueError("无正文占位符")
                    p = body.text_frame.add_paragraph()
                    p.text = op["text"]
                    for r in p.runs:
                        r.font.size = Pt(op.get("size", 16))
                elif target is None:
                    raise ValueError(f"未找到形状 {op.get('shape')}")
                elif action == "set_text":
                    target.text_frame.text = op["text"]
                    if op.get("size"):
                        for p in target.text_frame.paragraphs:
                            for r in p.runs:
                                r.font.size = Pt(op["size"])
                elif action == "set_font":
                    for p in target.text_frame.paragraphs:
                        for r in p.runs:
                            if op.get("size"):
                                r.font.size = Pt(op["size"])
                            if op.get("bold") is not None:
                                r.font.bold = op["bold"]
                elif action == "delete_shape":
                    target._element.getparent().remove(target._element)
            elif action == "replace_text":
                n = 0
                for sh in slide.shapes:
                    if sh.has_text_frame and op["find"] in sh.text_frame.text:
                        for p in sh.text_frame.paragraphs:
                            for r in p.runs:
                                if op["find"] in r.text:
                                    r.text = r.text.replace(op["find"], op["replace"])
                                    n += 1
                if n == 0:
                    raise ValueError(f"未找到待替换文字『{op['find']}』")
            else:
                raise ValueError(f"未知 action: {action}")
            applied.append(op)
        except Exception as exc:  # noqa: BLE001
            skipped.append({**op, "reason": str(exc)})
    after = _master_fingerprint(prs)
    out = Path(args.out)
    out.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out))
    _emit({"status": "ok" if not skipped else "partial", "applied": len(applied),
           "skipped": skipped, "master_unchanged": before == after,
           "master_fingerprint": after, "deck": str(out)})
    return 0


def cmd_diff(args):
    from pptx import Presentation
    a, b = Presentation(args.a), Presentation(args.b)
    fa, fb = _master_fingerprint(a), _master_fingerprint(b)
    ta = [_slide_text(s) for s in a.slides]
    tb = [_slide_text(s) for s in b.slides]
    changed = []
    for i in range(max(len(ta), len(tb))):
        x = ta[i] if i < len(ta) else ""
        y = tb[i] if i < len(tb) else ""
        if x != y:
            d = [ln for ln in difflib.unified_diff(x.splitlines(), y.splitlines(), lineterm="", n=0)
                 if ln.startswith(("+", "-")) and not ln.startswith(("+++", "---"))]
            changed.append({"slide": i + 1, "changes": d[:12]})
    out = {"a": args.a, "b": args.b, "slide_count_a": len(ta), "slide_count_b": len(tb),
           "changed_slides": [c["slide"] for c in changed], "detail": changed,
           "master_fingerprint_a": fa, "master_fingerprint_b": fb, "master_unchanged": fa == fb}
    if args.out:
        Path(args.out).write_text(json.dumps(out, ensure_ascii=False, indent=2), encoding="utf-8")
    _emit({"status": "ok", "changed_slides": out["changed_slides"], "master_unchanged": out["master_unchanged"]})
    return 0


def cmd_rollback(args):
    vdir = Path(args.dir)
    manifest = _load(vdir / "manifest.json")
    ver = next((v for v in manifest["versions"] if v["label"] == args.label), None)
    if ver is None:
        _emit({"status": "error", "error": f"版本 {args.label} 不存在", "available": [v["label"] for v in manifest["versions"]]})
        return 1
    src = vdir / ver["file"]
    shutil.copy2(src, args.out)
    _emit({"status": "ok", "rolled_back_to": args.label, "out": args.out, "sha256_match": _sha256(src) == _sha256(args.out)})
    return 0


def cmd_verify(args):
    from pptx import Presentation
    prs = Presentation(args.deck)
    problems, warnings = [], []
    # 1) 母版指纹与模板一致
    if args.template and Path(args.template).exists():
        if _master_fingerprint(prs) != _master_fingerprint(Presentation(args.template)):
            problems.append("母版/版式指纹与模板不一致（母版被改动）")
    # 2) 数字与来源逐字一致
    src_text = ""
    if args.source and Path(args.source).exists():
        raw = Path(args.source).read_text(encoding="utf-8")
        try:
            data = json.loads(raw)
            src_text = "\n".join(p.get("text", "") for p in data.get("pages", [])) if "pages" in data else raw
        except json.JSONDecodeError:
            src_text = raw
    slide_texts = [_slide_text(s) for s in prs.slides]
    if src_text:
        for i, txt in enumerate(slide_texts, 1):
            for mm in NUM_RE.finditer(txt):
                if mm.group(0) not in src_text:
                    warnings.append(f"第{i}页数字/单位『{mm.group(0)}』未在来源逐字出现（疑似改写）")
    # 3) 字体在允许集内
    allowed = set(args.fonts.split(",")) if args.fonts else None
    if allowed:
        used = set()
        for slide in prs.slides:
            for sh in slide.shapes:
                if sh.has_text_frame:
                    for p in sh.text_frame.paragraphs:
                        for r in p.runs:
                            if r.font.name:
                                used.add(r.font.name)
        extra = used - allowed
        if extra:
            problems.append(f"使用了模板外字体: {sorted(extra)}")
    # 4) 溢出风险（启发式）
    for i, txt in enumerate(slide_texts, 1):
        if len(txt) > 600:
            warnings.append(f"第{i}页文本 {len(txt)} 字符，溢出风险高")
        if "\n" in txt and len(txt.splitlines()) > 12:
            warnings.append(f"第{i}页 {len(txt.splitlines())} 行，可能超出文本框")
    # 5) 页数上限
    if args.max_pages and len(prs.slides) > int(args.max_pages):
        problems.append(f"页数 {len(prs.slides)} 超过上限 {args.max_pages}")
    # 6) 缺备注
    missing = [i for i, s in enumerate(prs.slides, 1) if not (s.has_notes_slide and s.notes_slide.notes_text_frame.text.strip())]
    if missing:
        warnings.append(f"以下页缺演讲备注: {missing}")
    warnings = list(dict.fromkeys(warnings))
    _emit({"status": "ok", "problems": problems, "warnings": warnings, "clean": not problems,
           "slide_count": len(prs.slides), "master_fingerprint": _master_fingerprint(prs)})
    return 0


def cmd_render(args):
    deck = Path(args.deck)
    outdir = Path(args.outdir)
    outdir.mkdir(parents=True, exist_ok=True)
    r = _run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", str(outdir), str(deck)], timeout=240)
    pdf = outdir / (deck.stem + ".pdf")
    ok = pdf.exists()
    if ok:
        _run(["pdftoppm", "-png", "-r", "110", str(pdf), str(outdir / "slide")], timeout=180)
    _emit({"status": "ok" if ok else "error", "pdf": str(pdf) if ok else None,
           "stderr": (r.stderr or "")[-400:] if not ok else ""})
    return 0 if ok else 1


def cmd_assemble(args):
    check = _load(args.check) if (args.check and Path(args.check).exists()) else {}
    diff = _load(args.diff) if (args.diff and Path(args.diff).exists()) else {}
    versions = _load(args.versions) if (args.versions and Path(args.versions).exists()) else {}
    result = {"case_id": args.case_id or "unknown",
              "status": "success" if check.get("clean") else "partial",
              "task_type": "academic_ppt_generate_and_edit",
              "main_result": {"deck": args.deck, "slide_count": check.get("slide_count")},
              "verify": check, "version_diff": diff, "version_manifest": versions,
              "uncertainty": check.get("warnings", []), "change_records": versions.get("versions", [])}
    out = Path(args.out)
    out.mkdir(parents=True, exist_ok=True)
    (out / "result.json").write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    _emit({"status": "ok", "result_path": str(out / "result.json")})
    return 0


def main():
    p = argparse.ArgumentParser(description="学术 PPT 生成与编辑辅助脚本")
    sub = p.add_subparsers(dest="cmd", required=True)
    b = sub.add_parser("build"); b.add_argument("--outline", required=True); b.add_argument("--template"); b.add_argument("--out", required=True); b.set_defaults(func=cmd_build)
    i = sub.add_parser("inspect"); i.add_argument("--deck", required=True); i.add_argument("--out"); i.set_defaults(func=cmd_inspect)
    s = sub.add_parser("snapshot"); s.add_argument("--deck", required=True); s.add_argument("--dir", required=True); s.add_argument("--label"); s.add_argument("--note"); s.set_defaults(func=cmd_snapshot)
    e = sub.add_parser("edit"); e.add_argument("--deck", required=True); e.add_argument("--ops", required=True); e.add_argument("--out", required=True); e.set_defaults(func=cmd_edit)
    d = sub.add_parser("diff"); d.add_argument("--a", required=True); d.add_argument("--b", required=True); d.add_argument("--out"); d.set_defaults(func=cmd_diff)
    r = sub.add_parser("rollback"); r.add_argument("--dir", required=True); r.add_argument("--label", required=True); r.add_argument("--out", required=True); r.set_defaults(func=cmd_rollback)
    v = sub.add_parser("verify"); v.add_argument("--deck", required=True); v.add_argument("--template"); v.add_argument("--source"); v.add_argument("--fonts"); v.add_argument("--max-pages"); v.set_defaults(func=cmd_verify)
    rd = sub.add_parser("render"); rd.add_argument("--deck", required=True); rd.add_argument("--outdir", required=True); rd.set_defaults(func=cmd_render)
    a = sub.add_parser("assemble"); a.add_argument("--case-id", required=True); a.add_argument("--deck"); a.add_argument("--check"); a.add_argument("--diff"); a.add_argument("--versions"); a.add_argument("--out", required=True); a.set_defaults(func=cmd_assemble)
    args = p.parse_args()
    try:
        return args.func(args)
    except Exception as exc:  # noqa: BLE001
        _emit({"status": "error", "error": f"{type(exc).__name__}: {exc}"})
        return 1


if __name__ == "__main__":
    sys.exit(main())
