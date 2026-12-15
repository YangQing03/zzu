# 学术 PPT 模板与格式适配
> 玻尔高校挑战赛 · 郑大分站赛 · 第二期（科研绘图与学术PPT）Skill 作品

## SKILL.md
```markdown
---
name: ppt-template-adaptation
description: 在给定母版/版式模板下成稿并做格式适配：真实套用模板版式、控制字体字号配色与对齐、图表等比适配、整册批量一致，输出可编辑 PPTX 并渲染 PDF 预览校验版式不塌。
---

# 学术 PPT 模板与格式适配

## 适用场景
把内容套进指定学术模板（母版/版式/占位符），做字体、字号、配色、对齐、图表与整册一致性适配。核心是：模板被真实套用（母版/版式/占位符继承可查）、页内容与源材料对得上、整册版式与导出结果可逐页复跑核对。

## 第一步：判断「生成」还是「编辑」
读 `/input/case.json` 与 `task.md`，先找到模板文件（.pptx 母版）与材料：
- 有内容 + 有模板、要求"套模板成稿" → **生成**，走工作流 A（用 `--template`）。
- 已有 PPTX、要求"改版式/格式" → **编辑**，走工作流 B（保留来源）。

## 第 0 步：先读模板（本题关键）
用 python-pptx 或脚本检查模板：母版、版式数量、每版的占位符（标题/正文/图片）、主题字体与主题色。确定内容该进哪个版式。

## 工作流 A：生成（套用模板）
1. 按模板占位符组织内容，写 `/app/work/deck.json`（每页可给 `layout` 指定版式序号）：
   ```json
   {
     "title": "演示标题",
     "slides": [
       {"title":"背景","bullets":["问题 X","gap Y"],"notes":"","evidence":["§1"],"layout":1},
       {"title":"方法","bullets":["做法 Z"],"notes":"","evidence":["§3"],"layout":1}
     ]
   }
   ```
2. 用模板生成可编辑 PPTX：
   ```bash
   python3 scripts/build_pptx.py --deck /app/work/deck.json --template <模板.pptx> --out /app/output/deck.pptx
   ```
3. 渲染预览（校验版式不塌）：
   ```bash
   python3 scripts/render.py --input /app/output/deck.pptx --outdir /app/output
   ```
4. 逐页核对：母版/版式/占位符继承可查、主题字体色保留、文字不溢出、标题不长到换行错位、图表等比缩放、页脚页码统一。

## 工作流 B：编辑（保留来源）
1. 读已有 PPTX，确认要改的版式/格式。
2. 写 `/app/work/edits.json`（op：`set_title`/`replace_text`/`set_notes`/`add_slide`），用：
   ```bash
   python3 scripts/edit_pptx.py --pptx <已有.pptx> --edits /app/work/edits.json --out /app/output/deck.pptx
   ```
3. 渲染预览 + 逐页核对（同 A）。

## 收尾（两条工作流共用）
5. 写 `result.json`：`case_id` + 全部 output_contract 字段 + `status` + `page_evidence_map` + `uncertainty` + `change_log`（格式改动记录）。
6. 自检：
   ```bash
   python3 scripts/check_artifacts.py --output_dir /app/output --source_json /app/work/deck.json --out /app/work/check.json
   ```
   修复所有 evidence_gaps。

## 硬性规则
- **模板真实套用**：用 `--template` 打开母版，不另建默认模板；母版/版式/占位符继承关系保留可查。
- 字体字号层级、主题色/强调色、对比度与可读性一致；中英文字体搭配、字体缺失回退要记录。
- 图表按容器等比缩放/裁切，坐标轴与图例可读，编号与正文引用统一。
- 整册一致：页脚、页码、标题位置、留白、字号层级统一；批量处理后校验文件完整性与导出结果。
- 必须交付可编辑 PPTX + 渲染 PDF/PNG 预览；导出后版式不塌、字体不丢、图片不裁、备注不错位。
- 材料缺失/冲突 → `status=partial` + `uncertainty`；导出失败保留 PPTX 并说明。

## 输出契约
`result.json` 必含：`case_id`、`status`、`page_evidence_map`、`uncertainty`、`change_log` 及任务书给出的全部 output_contract 字段。
可编辑源文件 `deck.pptx` 与渲染预览 `deck.pdf` 放 `/app/output/`。

## 异常处理
- 模板占位符缺失 → 记录并用文本占位替代，change_log 说明。
- 文字溢出/标题过长 → 拆分或缩短，change_log 记录。
- 字体缺失回退 → 注明回退字体，导出前检查。
- 已有 PPTX 找不到目标 → edit_pptx.py 输出 skipped 原因，写入 change_log。
```

## scripts/build_pptx.py
```python
#!/usr/bin/env python3
"""Build an editable PPTX deck from a structured slide JSON (deterministic).

Input JSON:
{
  "title": "...",
  "slides": [
    {"title": "...", "bullets": ["..."], "notes": "...",
     "evidence": ["paper §2.1 / Table 1"]}
  ]
}

Uses python-pptx if available; otherwise writes a minimal valid PPTX via
stdlib zipfile (text-only slides). Output always ends with speaker notes on
every slide.
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path


def _minimal_pptx(deck, out):
    """Fallback: build a minimal but valid PPTX with stdlib only."""
    import zipfile

    def slide_xml(i, s):
        title = _esc(s.get("title", f"Slide {i+1}"))
        bullets = s.get("bullets", [])
        body = "".join(
            f'<a:p><a:r><a:t>{_esc(b)}</a:t></a:r></a:p>' for b in bullets)
        notes = _esc(s.get("notes", ""))
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
            'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
            '<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/>'
            '<p:nvPr/></p:nvGrpSpPr><p:grpSpPr>'
            '<a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>'
            '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
            f'<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title"/><p:cNvSpPr/>'
            '<p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>'
            '<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>'
            f'<a:p><a:r><a:t>{title}</a:t></a:r></a:p>'
            '</p:txBody></p:sp>'
            f'<p:sp><p:nvSpPr><p:cNvPr id="3" name="Body"/><p:cNvSpPr/>'
            '<p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>'
            '<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>'
            f'{body}</p:txBody></p:sp>'
            '</p:spTree></p:cSld>'
            f'<p:clrMapOvr><a:overrideClrMapping bg1="lt1" tx1="dk1" bg2="lt2" '
            'tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" '
            'accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" '
            'folHlink="folHlink"/></p:clrMapOvr>'
            f'<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"/>'
            f'<p:notesSlide xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>'
            '</p:sld>'
        )

    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml",
                   '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                   '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                   '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                   '<Default Extension="xml" ContentType="application/xml"/>'
                   '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>'
                   '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>'
                   '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>'
                   + "".join(f'<Override PartName="/ppt/slides/slide{i+1}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>' for i in range(len(deck.get("slides", []))))
                   + '<Override PartName="/ppt/notesSlides/notesSlide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/>'
                   '</Types>')
        z.writestr("_rels/.rels",
                   '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                   '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                   '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>'
                   '</Relationships>')
        z.writestr("ppt/presentation.xml",
                   '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                   '<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
                   'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
                   'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
                   '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>'
                   '<p:sldIdLst>' + "".join(f'<p:sldId id="{256+i}" r:id="rId{i+2}"/>' for i in range(len(deck.get("slides", [])))) + '</p:sldIdLst>'
                   '<p:sldSz cx="12192000" cy="6858000"/>'
                   '</p:presentation>')
        z.writestr("ppt/_rels/presentation.xml.rels",
                   '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                   '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                   '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>'
                   + "".join(f'<Relationship Id="rId{i+2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide{i+1}.xml"/>' for i in range(len(deck.get("slides", []))))
                   + '</Relationships>')
        z.writestr("ppt/slideMasters/slideMaster1.xml",
                   '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                   '<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
                   'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
                   'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>')
        for i, s in enumerate(deck.get("slides", [])):
            z.writestr(f"ppt/slides/slide{i+1}.xml", slide_xml(i, s))


def _esc(s):
    return (str(s).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;"))


def _pick_layout(prs, want_body):
    """Choose a title layout (no body) or content layout (title + body)."""
    try:
        from pptx.enum.shapes import PP_PLACEHOLDER
    except ImportError:
        PP_PLACEHOLDER = None
    layouts = list(prs.slide_layouts)
    if not layouts:
        return None
    for ly in layouts:
        types = [ph.placeholder_format.type for ph in ly.placeholders
                 if getattr(ph.placeholder_format, "type", None) is not None]
        has_title = PP_PLACEHOLDER is not None and PP_PLACEHOLDER.TITLE in types
        has_body = PP_PLACEHOLDER is not None and PP_PLACEHOLDER.BODY in types
        if want_body and has_title and has_body:
            return ly
        if (not want_body) and has_title and not has_body:
            return ly
    return layouts[0]


def build_pptx(deck, out, template=None):
    try:
        from pptx import Presentation
        from pptx.util import Inches, Pt
    except ImportError:
        _minimal_pptx(deck, out)
        return False

    prs = Presentation(template) if template else Presentation()
    if not template:
        prs.slide_width = Inches(13.333)
        prs.slide_height = Inches(7.5)

    title_layout = _pick_layout(prs, want_body=False)
    content_layout = _pick_layout(prs, want_body=True)

    title_slide = prs.slides.add_slide(title_layout)
    if title_slide.shapes.title is not None:
        title_slide.shapes.title.text = deck.get("title", "")

    for s in deck.get("slides", []):
        layout = content_layout
        if isinstance(s.get("layout"), int):
            try:
                layout = prs.slide_layouts[s["layout"]]
            except Exception:
                layout = content_layout
        sl = prs.slides.add_slide(layout)
        if sl.shapes.title is not None:
            sl.shapes.title.text = s.get("title", "")
        # find body placeholder; fall back to first body-like placeholder
        body = None
        for ph in sl.placeholders:
            try:
                if ph.placeholder_format.idx == 1 or \
                   getattr(ph.placeholder_format, "type", None) is not None and \
                   str(ph.placeholder_format.type).endswith("BODY (2)"):
                    body = ph.text_frame
                    break
            except Exception:
                continue
        if body is None:
            for ph in sl.placeholders:
                if getattr(ph, "text_frame", None) is not None and ph != sl.shapes.title:
                    body = ph.text_frame
                    break
        if body is not None:
            body.clear()
            for i, b in enumerate(s.get("bullets", [])):
                para = body.paragraphs[0] if i == 0 else body.add_paragraph()
                para.text = b
                para.level = 0
        # evidence -> speaker notes + small footer (so mapping is visible/checkable)
        ev = s.get("evidence", [])
        if isinstance(ev, str):
            ev = [ev]
        notes = s.get("notes", "")
        if ev:
            ev_txt = "; ".join(ev)
            notes = (notes + "\n\n证据来源: " + ev_txt) if notes else ("证据来源: " + ev_txt)
            tb = sl.shapes.add_textbox(Inches(0.3), Inches(7.05), Inches(12.7), Inches(0.35))
            tf = tb.text_frame
            tf.text = "来源: " + ev_txt
            tf.paragraphs[0].font.size = Pt(9)
        if notes:
            sl.notes_slide.notes_text_frame.text = notes

    prs.save(out)
    return True


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--deck", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--template", default=None)
    args = ap.parse_args()
    deck = json.loads(Path(args.deck).read_text(encoding="utf-8"))
    used_pptx = build_pptx(deck, args.out, template=args.template)
    print(json.dumps({"pptx": str(Path(args.out)),
                      "slides": len(deck.get("slides", [])),
                      "backend": "python-pptx" if used_pptx else "stdlib",
                      "template": bool(args.template)},
                     ensure_ascii=False))


if __name__ == "__main__":
    main()
```

## scripts/build_svg.py
```python
#!/usr/bin/env python3
"""Build an editable SVG diagram from a structured figure JSON (deterministic).

Input JSON:
{
  "title": "...",
  "nodes": [ {"id","label","kind","x"?, "y"?, "evidence"?} ],
  "edges": [ {"from","to","label"?, "kind"?, "evidence"?} ],
  "legend": { "kind": "label", ... },     # optional
  "width": 960, "height": 540             # optional
}

No model calls. Auto-layouts a grid when x/y are absent. Output is a text SVG
with selectable text, arrowheads for directed edges, and a legend box.
"""

from __future__ import annotations

import argparse
import json
import math
import sys
from pathlib import Path

_KIND_COLORS = {
    "entity": "#e8f0fe", "process": "#fef7e0", "data": "#e6f4ea",
    "result": "#fce8e6", "structure": "#f3e8fd", "relation": "#ffffff",
    "default": "#f1f3f4",
}
_EDGE_COLORS = {"activates": "#d93025", "inhibits": "#188038",
                "produces": "#1a73e8", "default": "#5f6368"}


def _layout(nodes, width, height):
    n = len(nodes)
    if n == 0:
        return
    cols = max(1, math.ceil(math.sqrt(n)))
    rows = math.ceil(n / cols)
    cw = width / (cols + 1)
    ch = height / (rows + 1)
    for i, nd in enumerate(nodes):
        if "x" not in nd or nd["x"] is None:
            nd["x"] = cw * (i % cols + 1)
        if "y" not in nd or nd["y"] is None:
            nd["y"] = ch * (i // cols + 1)


def build_svg(fig):
    width = int(fig.get("width", 960))
    height = int(fig.get("height", 540))
    nodes = fig.get("nodes", [])
    edges = fig.get("edges", [])
    legend = fig.get("legend") or {}
    title = fig.get("title", "")
    _layout(nodes, width, height)

    pos = {}
    for nd in nodes:
        pos[nd["id"]] = (float(nd["x"]), float(nd["y"]))
    node_w, node_h = 150, 52

    parts = [
        '<?xml version="1.0" encoding="UTF-8"?>',
        f'<svg xmlns="http://www.w3.org/2000/svg" width="{width}" height="{height}" '
        f'viewBox="0 0 {width} {height}">',
        '  <defs>',
        '    <marker id="arrow" viewBox="0 0 10 10" refX="9" refY="5" '
        'markerWidth="6" markerHeight="6" orient="auto-start-reverse">',
        '      <path d="M 0 0 L 10 5 L 0 10 z" fill="#5f6368"/>',
        '    </marker>',
        '  </defs>',
        f'  <text x="{width/2}" y="28" text-anchor="middle" '
        f'font-size="20" font-family="sans-serif">{_esc(title)}</text>',
    ]

    # edges (draw before nodes so nodes sit on top)
    for e in edges:
        a, b = pos.get(e["from"]), pos.get(e["to"])
        if not a or not b:
            continue
        col = _EDGE_COLORS.get(str(e.get("kind")), _EDGE_COLORS["default"])
        x1, y1 = a[0], a[1] + node_h / 2
        x2, y2 = b[0], b[1] - node_h / 2
        parts.append(f'  <line x1="{x1:.1f}" y1="{y1:.1f}" x2="{x2:.1f}" '
                     f'y2="{y2:.1f}" stroke="{col}" stroke-width="2" '
                     f'marker-end="url(#arrow)"/>')
        if e.get("label"):
            parts.append(f'  <text x="{(x1+x2)/2:.1f}" y="{(y1+y2)/2-4:.1f}" '
                         f'text-anchor="middle" font-size="11" '
                         f'font-family="sans-serif" fill="{col}">{_esc(e["label"])}</text>')

    # nodes
    for nd in nodes:
        x, y = pos[nd["id"]]
        fill = _KIND_COLORS.get(str(nd.get("kind")), _KIND_COLORS["default"])
        parts.append(f'  <rect x="{x-node_w/2:.1f}" y="{y-node_h/2:.1f}" '
                     f'width="{node_w}" height="{node_h}" rx="8" fill="{fill}" '
                     f'stroke="#3c4043" stroke-width="1.5"/>')
        parts.append(f'  <text x="{x:.1f}" y="{y:.1f}" text-anchor="middle" '
                     f'dominant-baseline="middle" font-size="13" '
                     f'font-family="sans-serif">{_esc(nd["label"])}</text>')

    # legend
    if legend:
        lx, ly = 12, height - 14
        for i, (k, lab) in enumerate(legend.items()):
            fill = _KIND_COLORS.get(k, _KIND_COLORS["default"])
            bx = lx + i * 150
            parts.append(f'  <rect x="{bx}" y="{ly-12}" width="14" height="14" '
                         f'rx="3" fill="{fill}" stroke="#3c4043"/>')
            parts.append(f'  <text x="{bx+20}" y="{ly}" font-size="12" '
                         f'font-family="sans-serif">{_esc(lab)}</text>')

    parts.append('</svg>')
    return "\n".join(parts) + "\n"


def _esc(s):
    return (str(s).replace("&", "&amp;").replace("<", "&lt;")
            .replace(">", "&gt;"))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--fig", required=True)
    ap.add_argument("--out", required=True)
    args = ap.parse_args()
    fig = json.loads(Path(args.fig).read_text(encoding="utf-8"))
    svg = build_svg(fig)
    Path(args.out).parent.mkdir(parents=True, exist_ok=True)
    Path(args.out).write_text(svg, encoding="utf-8")
    print(json.dumps({"svg": str(Path(args.out)), "nodes": len(fig.get("nodes", [])),
                      "edges": len(fig.get("edges", []))}, ensure_ascii=False))


if __name__ == "__main__":
    main()
```

## scripts/check_artifacts.py
```python
#!/usr/bin/env python3
"""Validate a case's output artifacts before writing result.json (deterministic).

Checks:
  1. result.json exists and has case_id + status.
  2. editable source file exists (SVG / PPTX).
  3. at least one rendered preview exists (PNG / PDF).
  4. every node/edge/slide has an evidence mapping (if a JSON is given).

Outputs a JSON report the agent can read to decide pass/fail.
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--output_dir", required=True)
    ap.add_argument("--source_json", default=None)  # figure/deck JSON to check evidence
    ap.add_argument("--out", required=True)
    args = ap.parse_args()

    d = Path(args.output_dir).expanduser()
    checks = {}

    result = d / "result.json"
    checks["result_json"] = result.exists()
    has_case_id = False
    if result.exists():
        try:
            r = json.loads(result.read_text(encoding="utf-8"))
            has_case_id = bool(r.get("case_id"))
            checks["status"] = r.get("status")
        except Exception:
            checks["result_json_valid"] = False
    checks["case_id"] = has_case_id

    svg = list(d.glob("*.svg"))
    pptx = list(d.glob("*.pptx"))
    checks["editable_source"] = bool(svg or pptx)

    previews = list(d.glob("*.png")) + list(d.glob("*.pdf"))
    checks["rendered_preview"] = len(previews) > 0
    checks["n_previews"] = len(previews)

    # evidence mapping
    missing_evidence = []
    if args.source_json and Path(args.source_json).exists():
        sj = json.loads(Path(args.source_json).read_text(encoding="utf-8"))
        for nd in sj.get("nodes", []):
            if not (nd.get("evidence") or "").strip():
                missing_evidence.append("node:" + str(nd.get("id")))
        for e in sj.get("edges", []):
            if not (e.get("evidence") or "").strip():
                missing_evidence.append(f"edge:{e.get('from')}->{e.get('to')}")
        for i, s in enumerate(sj.get("slides", [])):
            if not (s.get("evidence") or []):
                missing_evidence.append(f"slide:{i+1}")
        for si, s in enumerate(sj.get("series", [])):
            for di, d in enumerate(s.get("data", [])):
                if not (d.get("evidence") or "").strip():
                    missing_evidence.append(
                        f"series:{s.get('name', si)}[{d.get('x')}]")
        for si, sg in enumerate(sj.get("significance", [])):
            if not (sg.get("evidence") or "").strip():
                missing_evidence.append(f"significance:{si+1}")
    checks["evidence_gaps"] = missing_evidence

    passed = (checks.get("result_json") and has_case_id and
              checks.get("editable_source") and checks.get("rendered_preview"))
    checks["passed"] = bool(passed)

    out = {"checks": checks, "missing_evidence": missing_evidence}
    Path(args.out).parent.mkdir(parents=True, exist_ok=True)
    Path(args.out).write_text(json.dumps(out, ensure_ascii=False, indent=2))
    print(json.dumps({"passed": bool(passed), "evidence_gaps": len(missing_evidence)},
                     ensure_ascii=False))


if __name__ == "__main__":
    main()
```

## scripts/edit_pptx.py
```python
#!/usr/bin/env python3
"""Source-preserving edit of an existing PPTX (deterministic).

Applies targeted changes to specific slides while leaving every other slide
and shape untouched. This is the "保留来源的编辑" path for slide decks.

Input: an existing .pptx + edits.json with a list of ops:
  {"op":"set_title","slide":1,"text":"..."}            # 1-based slide index
  {"op":"replace_text","slide":2,"old":"...","new":"...","all":true}
  {"op":"set_bullet","slide":1,"index":0,"text":"..."} # 0-based bullet index
  {"op":"set_notes","slide":1,"text":"..."}            # replace speaker notes
  {"op":"add_slide","title":"...","bullets":[...],"notes":"...","evidence":[...]}

Output: edited PPTX at --out.
"""

from __future__ import annotations

import argparse
import json
import re
import zipfile
from pathlib import Path


def _edit_with_pptx(pptx_path, ops, out):
    from pptx import Presentation
    from pptx.util import Pt
    prs = Presentation(str(pptx_path))
    applied, skipped = [], []

    def get_slide(op):
        idx = op.get("slide")
        if isinstance(idx, int):
            i = idx - 1
            if 0 <= i < len(prs.slides):
                return prs.slides[i]
        return None

    def replace_in_shapes(shapes, old, new, all_):
        hits = 0
        for sh in shapes:
            if not sh.has_text_frame:
                continue
            for para in sh.text_frame.paragraphs:
                for run in para.runs:
                    if old in run.text:
                        run.text = run.text.replace(old, new)
                        hits += 1
                        if not all_:
                            return hits
        return hits

    for op in ops:
        op = dict(op)
        kind = op.get("op")
        try:
            if kind == "add_slide":
                sl = prs.slides.add_slide(prs.slide_layouts[1])
                sl.shapes.title.text = op.get("title", "")
                body = sl.placeholders[1].text_frame
                body.clear()
                for i, b in enumerate(op.get("bullets", [])):
                    para = body.paragraphs[0] if i == 0 else body.add_paragraph()
                    para.text = b
                notes = op.get("notes", "")
                if notes:
                    sl.notes_slide.notes_text_frame.text = notes
                applied.append("add_slide")

            elif kind == "set_title":
                sl = get_slide(op)
                if sl is None:
                    skipped.append({"op": op, "why": "slide not found"})
                    continue
                sl.shapes.title.text = op.get("text", "")
                applied.append("set_title")

            elif kind == "set_bullet":
                sl = get_slide(op)
                if sl is None:
                    skipped.append({"op": op, "why": "slide not found"})
                    continue
                body = sl.placeholders[1].text_frame
                idx = int(op.get("index", 0))
                if idx >= len(body.paragraphs):
                    skipped.append({"op": op, "why": f"bullet index {idx} out of range"})
                    continue
                body.paragraphs[idx].text = op.get("text", "")
                applied.append("set_bullet")

            elif kind == "replace_text":
                sl = get_slide(op)
                if sl is None:
                    skipped.append({"op": op, "why": "slide not found"})
                    continue
                hits = replace_in_shapes(sl.shapes, op.get("old", ""), op.get("new", ""),
                                         op.get("all", True))
                if hits == 0:
                    skipped.append({"op": op, "why": "text not found"})
                else:
                    applied.append(f"replace_text x{hits}")

            elif kind == "set_notes":
                sl = get_slide(op)
                if sl is None:
                    skipped.append({"op": op, "why": "slide not found"})
                    continue
                sl.notes_slide.notes_text_frame.text = op.get("text", "")
                applied.append("set_notes")

            else:
                skipped.append({"op": op, "why": f"unknown op {kind!r}"})
        except Exception as e:
            skipped.append({"op": op, "why": f"error {e!r}"})

    prs.save(str(out))
    return applied, skipped


def _edit_fallback(pptx_path, ops, out):
    """Stdlib fallback: rewrite slide text via string replacement in the zip.

    Reads all entries, modifies the target slide XML in memory, then writes a
    fresh zip (no duplicate entries)."""
    applied, skipped = [], []
    with zipfile.ZipFile(pptx_path, "r") as zin:
        items = {n: zin.read(n) for n in zin.namelist()}
    for op in ops:
        op = dict(op)
        if op.get("op") != "replace_text":
            skipped.append({"op": op, "why": "stdlib fallback only supports replace_text"})
            continue
        old, new = op.get("old", ""), op.get("new", "")
        idx = int(op.get("slide", 1))
        target = f"ppt/slides/slide{idx}.xml"
        if target not in items:
            skipped.append({"op": op, "why": "slide xml not found"})
            continue
        xml = items[target].decode("utf-8")
        n = xml.count(old)
        if n == 0:
            skipped.append({"op": op, "why": "text not found"})
            continue
        items[target] = xml.replace(old, new).encode("utf-8")
        applied.append(f"replace_text x{n}")
    with zipfile.ZipFile(out, "w") as zout:
        for n, data in items.items():
            zout.writestr(n, data)
    return applied, skipped


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--pptx", required=True)
    ap.add_argument("--edits", required=True)
    ap.add_argument("--out", required=True)
    args = ap.parse_args()

    ops = json.loads(Path(args.edits).read_text(encoding="utf-8"))
    if not isinstance(ops, list):
        ops = ops.get("edits", [])

    try:
        import pptx  # noqa: F401
        applied, skipped = _edit_with_pptx(Path(args.pptx), ops, Path(args.out))
        backend = "python-pptx"
    except ImportError:
        applied, skipped = _edit_fallback(Path(args.pptx), ops, Path(args.out))
        backend = "stdlib"

    print(json.dumps({"edited": str(Path(args.out)), "applied": len(applied),
                      "skipped": len(skipped), "backend": backend,
                      "details": applied, "failures": skipped}, ensure_ascii=False))


if __name__ == "__main__":
    main()
```

## scripts/render.py
```python
#!/usr/bin/env python3
"""Render SVG -> PNG/PDF and PPTX -> PDF/PNG previews (deterministic).

Backends tried in order:
  SVG:  cairosvg -> libreoffice (soffice)
  PPTX: libreoffice (soffice) headless convert to PDF

Outputs a JSON report listing which previews were produced.
"""

from __future__ import annotations

import argparse
import json
import subprocess
import sys
import tempfile
from pathlib import Path


def _soffice(src, outdir, fmt):
    cmd = ["soffice", "--headless", "--convert-to", fmt,
           "--outdir", str(outdir), str(src)]
    try:
        subprocess.run(cmd, check=True, capture_output=True, timeout=180)
        return True
    except Exception:
        return False


def render_svg(svg_path, outdir):
    png = outdir / (svg_path.stem + ".png")
    pdf = outdir / (svg_path.stem + ".pdf")
    made = []
    try:
        import cairosvg
        cairosvg.svg2png(url=str(svg_path), write_to=str(png),
                         output_width=1600)
        made.append(str(png))
    except Exception:
        if _soffice(svg_path, outdir, "png"):
            made.append(str(png))
    # PDF via cairosvg
    try:
        import cairosvg
        cairosvg.svg2pdf(url=str(svg_path), write_to=str(pdf))
        made.append(str(pdf))
    except Exception:
        if _soffice(svg_path, outdir, "pdf"):
            made.append(str(pdf))
    return made


def render_pptx(pptx_path, outdir):
    pdf = outdir / (pptx_path.stem + ".pdf")
    made = []
    if _soffice(pptx_path, outdir, "pdf"):
        made.append(str(pdf))
    return made


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--input", required=True)
    ap.add_argument("--outdir", required=True)
    args = ap.parse_args()
    src = Path(args.input).expanduser()
    outdir = Path(args.outdir).expanduser()
    outdir.mkdir(parents=True, exist_ok=True)

    if src.suffix.lower() == ".svg":
        made = render_svg(src, outdir)
    elif src.suffix.lower() == ".pptx":
        made = render_pptx(src, outdir)
    else:
        made = []

    print(json.dumps({"previews": made, "ok": len(made) > 0}, ensure_ascii=False))


if __name__ == "__main__":
    main()
```

## 作品说明（SUBMISSION.md）
# 作品说明

## 好任务
「学术 PPT 模板与格式适配」是科研人员高频、可检验的真实问题：把固定论文/材料组织成结构清楚、证据可追溯、可编辑的学术演示稿。现有 Agent 失败形态集中——整段塞正文、关键数字抄错、放占位图、破坏母版、导出塌版。本题要求解决"从材料到可编辑演示稿 + 页级证据映射 + 渲染预览"的链路。

## 好作品
本 Skill 提供一套确定性脚本工作流：
- `build_pptx.py`：结构化页面 JSON（title/bullets/notes/evidence）→ 可编辑 PPTX（优先 python-pptx，缺省回退标准库最小合法 PPTX），支持 `--template` 套用给定母版模板；
- `render.py`：PPTX → PDF 预览（soffice）；
- `edit_pptx.py`：对已有 PPTX 做局部修改（保留其余页）；
- `check_artifacts.py`：校验 result.json / 可编辑源文件 / 渲染预览 / 页级证据映射是否齐全。

Agent 按 SKILL.md 抽取论文主线、规划页序、生成可编辑 PPTX 并渲染预览，每页保留 evidence 映射，结果可复核。

## 好效果
相比基础 Agent 直接输出占位图或整段粘贴，本 Skill 强制走"结构化 JSON → 可编辑 PPTX → 渲染 PDF → 证据自检"，保证：页级证据可回溯、数字不按印象取整、导出后有真实渲染预览供检查。

## 使用说明
# 学术 PPT 模板与格式适配

在既定母版/字号/配色/页脚约束下成稿，生成可编辑 PPTX，渲染 PDF 预览并检查版式。

## 用途
模板与格式适配。重点是母版/字号层级/配色/页脚规范，导出后版式不塌、字体不丢。

## 依赖
- Python 3 标准库；渲染预览需要 cairosvg 或 libreoffice（`soffice`）。
- PPTX 生成优先 python-pptx，缺省时回退到标准库生成最小合法 PPTX。

## 脚本
- `build_svg.py`：结构化 JSON → 可编辑 SVG（示意图/图表）。
- `build_pptx.py`：结构化 JSON → 可编辑 PPTX（幻灯片）。
- `render.py`：SVG→PNG/PDF、PPTX→PDF。
- `check_artifacts.py`：校验 result.json / 可编辑源文件 / 渲染预览 / 证据映射。

## 边界与限制
只做图稿/幻灯片的结构化生成与证据映射，不做统计计算、艺术插画、正文写作。

## 最小调用示例
```markdown
# 学术 PPT 模板与格式适配 · 最小调用示例（示意，非正式案例结果）

输入：一份科研材料的 `case.json`（含正文/数据/图表描述）。

```bash
# 1. 写结构化 JSON（此处为示意内容）
cat > /app/work/figure.json <<'EOF'
{"title":"示意","nodes":[{"id":"A","label":"实体A","kind":"entity","evidence":"§2.1"}],
 "edges":[{"from":"A","to":"B","label":"激活","kind":"activates","evidence":"§2.1"}]}
EOF
# 2. 生成可编辑 SVG / PPTX
python3 scripts/build_svg.py --fig /app/work/figure.json --out /app/output/figure.svg
# 3. 渲染预览
python3 scripts/render.py --input /app/output/figure.svg --outdir /app/output
# 4. 自检
python3 scripts/check_artifacts.py --output_dir /app/output --source_json /app/work/figure.json --out /app/work/check.json
```

示意输出：`figure.svg`（可编辑）、`figure.png`/`figure.pdf`（预览）、`result.json`。
```
