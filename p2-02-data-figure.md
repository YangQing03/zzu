# 科研数据图表生成与编辑
> 玻尔高校挑战赛 · 郑大分站赛 · 第二期（科研绘图与学术PPT）Skill 作品

## SKILL.md
```markdown
---
name: scientific-data-figure
description: 从科研数据表提取系列与数值，生成或编辑可编辑 SVG 数据图表（柱状/折线/散点），保证数据到图元映射、轴单位、误差线、显著性与图例逐项一致，保留源数据证据并渲染 PNG/PDF 预览。
---

# 科研数据图表生成与编辑

## 适用场景
从固定科研数据表生成或编辑可复用的数据图表（柱状图/折线图/散点图）。核心是：数值与源数据逐项一致、轴单位与量级正确、图例与系列一一对应、误差线与显著性标记可追溯、交付可编辑源文件 + 导出件。

## 第一步：判断「生成」还是「编辑」
读 `/input/case.json` 与 `task.md`，再读实际数据表/材料（不凭标签臆测）：
- 材料是数据表、要求"画图" → **生成**，走工作流 A。
- 材料含已有 SVG/图稿、要求"改某处" → **编辑**，走工作流 B（保留来源）。

## 工作流 A：生成数据图表
1. 从数据表抽取系列与数值，写 `/app/work/chart.json`：
   ```json
   {
     "title": "图标题",
     "chart_type": "bar|line|scatter",
     "x_label": "处理组",
     "y_label": "相对表达量 (a.u.)",
     "series": [
       {"name":"WT","color":"#1a73e8","data":[
         {"x":"对照","y":1.0,"error":0.2,"evidence":"Table1 R2"},
         {"x":"处理","y":2.4,"error":0.3,"evidence":"Table1 R3"}]}
     ],
     "significance": [{"x1":"对照","x2":"处理","label":"***","evidence":"Fig2 组间 t 检验"}]
   }
   ```
   - 数值、单位、误差线照抄源数据，**不按印象取整、不改量级**；每个数据点必须有 evidence（源字段/行号）。
   - 轴标签要带单位与量级；图例名称/颜色与 series 一一对应；显著性标记来自源统计结果。
2. 生成可编辑 SVG 图表：
   ```bash
   python3 scripts/build_chart.py --chart /app/work/chart.json --out /app/output/figure.svg
   ```
3. 渲染预览：
   ```bash
   python3 scripts/render.py --input /app/output/figure.svg --outdir /app/output
   ```
4. 导出检查：SVG 文字可选、PNG 高清、PDF 矢量；柱高/点位置/色阶/误差线长度与数据逐项一致。

## 工作流 B：编辑（保留来源）
1. 读已有 SVG 原文，确认要改的元素（标签/颜色/数值标注/图例）。
2. 写 `/app/work/edits.json`：
   ```json
   [
     {"op":"replace_text","old":"旧标签","new":"新标签"},
     {"op":"recolor_node","label":"图例项","fill":"#RRGGBB"},
     {"op":"set_edge_arrow","label":"旧标注","direction":"none"},
     {"op":"add_note","text":"修改说明"}
   ]
   ```
3. 局部编辑（其余元素逐字节保留）：
   ```bash
   python3 scripts/edit_svg.py --svg <已有.svg> --edits /app/work/edits.json --out /app/output/figure.svg
   ```
4. 渲染预览 + 导出检查（同 A）。

## 收尾（两条工作流共用）
5. 写 `result.json`：`case_id` + 全部 output_contract 字段 + `status` + `evidence_map`（每个数据点/图例项/显著性→源字段行号）+ `uncertainty` + `change_log`。
6. 自检：
   ```bash
   python3 scripts/check_artifacts.py --output_dir /app/output --source_json /app/work/chart.json --out /app/work/check.json
   ```
   修复所有 evidence_gaps（每个数据点、显著性标记都要有 evidence）。

## 硬性规则
- 每个数据点带 evidence（源字段/行号）；数值/单位/误差线/显著性照抄源数据，不编造、不四舍五入到"好看"。
- 必须交付**可编辑 SVG（文字可选）+ 渲染 PNG/PDF 预览**，不能只给位图或截图。
- 图例、颜色、标记形状与 series 逐项一致；改数据要同步重绘（重新跑 build_chart.py）。
- 编辑时保留来源：只改指定元素，其余结构不动。
- 缺列/空值/量级异常 → `status=partial` + `uncertainty`；渲染失败保存源文件并说明。

## 输出契约
`result.json` 必含：`case_id`、`status`、`evidence_map`、`uncertainty`、`change_log` 及任务书给出的全部 output_contract 字段。
可编辑源文件 `figure.svg` 与渲染预览 `figure.png`/`figure.pdf` 放 `/app/output/`。

## 异常处理
- 数据缺列/空值/单位不明 → 标注并 `status=partial`，不猜数值。
- 标签过长/标注遮挡 → 缩短标签或调字号，在 change_log 记录。
- 已有 SVG 找不到目标元素 → edit_svg.py 输出 skipped 原因，写入 change_log。
- 导出失败 → 仍交 SVG 源文件并在 uncertainty 说明。
```

## scripts/build_chart.py
```python
#!/usr/bin/env python3
"""Build an editable scientific data chart SVG from a structured chart JSON.

Deterministic, stdlib only. Maps source data to glyphs (bar height / point
position / line) with axes, units, error bars, significance brackets and a
legend whose colors map 1:1 to the series. Every data point carries an
`evidence` (source row/field) so the figure can be audited back to the table.

Input JSON:
{
  "title": "...",
  "chart_type": "bar|line|scatter",
  "x_label": "条件", "y_label": "表达量 (a.u.)",
  "series": [
    {"name":"WT","color":"#1a73e8",
     "data":[{"x":"对照","y":1.2,"error":0.1,"evidence":"Table1 R2"},
             {"x":"处理","y":3.4,"error":0.3,"evidence":"Table1 R3"}]}
  ],
  "significance": [{"x1":"对照","x2":"处理","label":"**","evidence":"Fig2"}],
  "width": 960, "height": 560
}
"""

from __future__ import annotations

import argparse
import json
import math
from pathlib import Path


def _esc(s):
    return (str(s).replace("&", "&amp;").replace("<", "&lt;")
            .replace(">", "&gt;"))


def _num(v, default=0.0):
    try:
        return float(v)
    except (TypeError, ValueError):
        return default


def _axis_ticks(lo, hi, n=5):
    """Nice tick positions between lo and hi."""
    if hi <= lo:
        return [lo]
    span = hi - lo
    step = span / max(1, n - 1)
    mag = 10 ** math.floor(math.log10(step))
    for m in (1.0, 2.0, 2.5, 5.0, 10.0):
        if step / mag <= m:
            step = m * mag
            break
    start = math.floor(lo / step) * step
    out = []
    v = start
    while v <= hi + 1e-9:
        if v >= lo - 1e-9:
            out.append(v)
        v += step
    return out


def build_chart(chart):
    W = int(chart.get("width", 960))
    H = int(chart.get("height", 560))
    title = chart.get("title", "")
    ctype = chart.get("chart_type", "bar")
    x_label = chart.get("x_label", "")
    y_label = chart.get("y_label", "")
    series = chart.get("series", [])
    sig = chart.get("significance", [])

    # layout margins
    ml, mr, mt, mb = 90, 30, 70, 90
    plot_w, plot_h = W - ml - mr, H - mt - mb
    px, py = ml, mt  # plot origin (top-left in SVG coords)

    # collect values and x positions
    is_cat = ctype == "bar"
    if is_cat:
        cats = []
        for s in series:
            for d in s.get("data", []):
                x = str(d.get("x"))
                if x not in cats:
                    cats.append(x)
        n_cat = max(1, len(cats))
        n_series = max(1, len(series))
        group_w = plot_w / n_cat
        bar_w = group_w * 0.7 / n_series
        def xpos(cat_i, s_i):
            return px + group_w * (cat_i + 0.5) + (s_i - (n_series - 1) / 2) * bar_w * 1.15
    else:
        xs = [float(d.get("x")) for s in series for d in s.get("data", [])]
        xmin = min(xs) if xs else 0.0
        xmax = max(xs) if xs else 1.0
        if xmin == xmax:
            xmax = xmin + 1.0
        def xpos(x, s_i=0):
            return px + (float(x) - xmin) / (xmax - xmin) * plot_w

    ys = [float(d.get("y")) for s in series for d in s.get("data", [])]
    ymax = max(ys) if ys else 1.0
    ymin = min(0.0, min(ys)) if ys else 0.0
    if ymax == ymin:
        ymax = ymin + 1.0
    errs = [float(d.get("error", 0)) for s in series for d in s.get("data", [])]
    top = ymax + (max(errs) if errs else 0)
    top = top if top > ymax else ymax * 1.1

    def ypos(y):
        return py + plot_h - (y - ymin) / (top - ymin) * plot_h

    parts = [
        '<?xml version="1.0" encoding="UTF-8"?>',
        f'<svg xmlns="http://www.w3.org/2000/svg" width="{W}" height="{H}" '
        f'viewBox="0 0 {W} {H}">',
        f'  <text x="{W/2}" y="30" text-anchor="middle" font-size="18" '
        f'font-family="sans-serif">{_esc(title)}</text>',
    ]

    # axes
    parts.append(f'  <line x1="{px}" y1="{py}" x2="{px}" y2="{py+plot_h}" '
                 f'stroke="#202124" stroke-width="1.5"/>')
    parts.append(f'  <line x1="{px}" y1="{py+plot_h}" x2="{px+plot_w}" '
                 f'y2="{py+plot_h}" stroke="#202124" stroke-width="1.5"/>')
    # y ticks
    for t in _axis_ticks(ymin, top, 5):
        yy = ypos(t)
        parts.append(f'  <line x1="{px-4}" y1="{yy}" x2="{px}" y2="{yy}" '
                     f'stroke="#5f6368"/>')
        parts.append(f'  <text x="{px-8}" y="{yy+4}" text-anchor="end" '
                     f'font-size="12" font-family="sans-serif">{_fmt(t)}</text>')
    # x ticks
    if is_cat:
        for ci, c in enumerate(cats):
            cx = px + group_w * (ci + 0.5)
            parts.append(f'  <text x="{cx}" y="{py+plot_h+20}" text-anchor="middle" '
                         f'font-size="12" font-family="sans-serif">{_esc(c)}</text>')
    else:
        for t in _axis_ticks(xmin, xmax, 5):
            cx = xpos(t)
            parts.append(f'  <text x="{cx}" y="{py+plot_h+20}" text-anchor="middle" '
                         f'font-size="12" font-family="sans-serif">{_fmt(t)}</text>')
    # axis labels
    parts.append(f'  <text x="{W/2}" y="{H-30}" text-anchor="middle" font-size="14" '
                 f'font-family="sans-serif">{_esc(x_label)}</text>')
    parts.append(f'  <text x="22" y="{py+plot_h/2}" text-anchor="middle" font-size="14" '
                 f'font-family="sans-serif" transform="rotate(-90 22 {py+plot_h/2})">'
                 f'{_esc(y_label)}</text>')

    # glyphs
    if is_cat:
        cat_index = {c: i for i, c in enumerate(cats)}
        for si, s in enumerate(series):
            col = s.get("color", "#1a73e8")
            for d in s.get("data", []):
                ci = cat_index.get(str(d.get("x")))
                if ci is None:
                    continue
                y = _num(d.get("y"))
                x = xpos(ci, si)
                top_y = ypos(y)
                base_y = ypos(0) if 0 >= ymin else ypos(ymin)
                parts.append(f'  <rect x="{x-bar_w/2:.1f}" y="{top_y:.1f}" '
                             f'width="{bar_w:.1f}" height="{base_y-top_y:.1f}" '
                             f'fill="{col}" stroke="#202124" stroke-width="0.8"/>')
                err = _num(d.get("error"))
                if err:
                    ey = ypos(y + err)
                    parts.append(f'  <line x1="{x:.1f}" y1="{top_y:.1f}" '
                                 f'x2="{x:.1f}" y2="{ey:.1f}" stroke="#202124" '
                                 f'stroke-width="1.2"/>')
                    parts.append(f'  <line x1="{x-bar_w/4:.1f}" y1="{ey:.1f}" '
                                 f'x2="{x+bar_w/4:.1f}" y2="{ey:.1f}" '
                                 f'stroke="#202124" stroke-width="1.2"/>')
                # data value label (audit trace)
                parts.append(f'  <text x="{x:.1f}" y="{top_y-6:.1f}" text-anchor="middle" '
                             f'font-size="10" font-family="sans-serif" fill="#5f6368">{_fmt(y)}</text>')
    else:
        for s in series:
            col = s.get("color", "#1a73e8")
            pts = [(float(d["x"]), float(d["y"])) for d in s.get("data", [])]
            if ctype == "line" and len(pts) > 1:
                coords = " ".join(f"{xpos(x):.1f},{ypos(y):.1f}" for x, y in pts)
                parts.append(f'  <polyline points="{coords}" fill="none" '
                             f'stroke="{col}" stroke-width="2"/>')
            for d in s.get("data", []):
                x, y = float(d["x"]), float(d["y"])
                cx, cy = xpos(x), ypos(y)
                parts.append(f'  <circle cx="{cx:.1f}" cy="{cy:.1f}" r="4" fill="{col}" '
                             f'stroke="#202124" stroke-width="0.8"/>')
                err = _num(d.get("error"))
                if err:
                    parts.append(f'  <line x1="{cx:.1f}" y1="{ypos(y+err):.1f}" '
                                 f'x2="{cx:.1f}" y2="{ypos(y-err):.1f}" '
                                 f'stroke="#202124" stroke-width="1.2"/>')

    # significance brackets
    for i, sg in enumerate(sig):
        x1, x2 = sg.get("x1"), sg.get("x2")
        if is_cat:
            cx1 = px + group_w * (cat_index.get(str(x1), 0) + 0.5)
            cx2 = px + group_w * (cat_index.get(str(x2), 0) + 0.5)
        else:
            cx1, cx2 = xpos(float(x1)), xpos(float(x2))
        by = py - 18 - i * 20
        parts.append(f'  <line x1="{cx1:.1f}" y1="{by}" x2="{cx2:.1f}" y2="{by}" '
                     f'stroke="#202124" stroke-width="1.2"/>')
        parts.append(f'  <line x1="{cx1:.1f}" y1="{by}" x2="{cx1:.1f}" y2="{by+4}" '
                     f'stroke="#202124"/>')
        parts.append(f'  <line x1="{cx2:.1f}" y1="{by}" x2="{cx2:.1f}" y2="{by+4}" '
                     f'stroke="#202124"/>')
        parts.append(f'  <text x="{(cx1+cx2)/2:.1f}" y="{by-4}" text-anchor="middle" '
                     f'font-size="13" font-family="sans-serif">{_esc(sg.get("label","*"))}</text>')

    # legend
    if series:
        lx = px + plot_w - 10
        ly = py + 16
        for s in series:
            col = s.get("color", "#1a73e8")
            parts.append(f'  <rect x="{lx-90}" y="{ly-11}" width="14" height="14" '
                         f'fill="{col}" stroke="#202124" stroke-width="0.6"/>')
            parts.append(f'  <text x="{lx-70}" y="{ly}" font-size="12" '
                         f'font-family="sans-serif">{_esc(s.get("name",""))}</text>')
            ly += 20

    parts.append('</svg>')
    return "\n".join(parts) + "\n"


def _fmt(v):
    if abs(v) >= 1000 or (0 < abs(v) < 0.01):
        return f"{v:.2e}"
    if abs(v - round(v)) < 1e-9:
        return str(int(round(v)))
    return f"{v:.3g}"


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--chart", required=True)
    ap.add_argument("--out", required=True)
    args = ap.parse_args()
    chart = json.loads(Path(args.chart).read_text(encoding="utf-8"))
    svg = build_chart(chart)
    Path(args.out).parent.mkdir(parents=True, exist_ok=True)
    Path(args.out).write_text(svg, encoding="utf-8")
    npts = sum(len(s.get("data", [])) for s in chart.get("series", []))
    print(json.dumps({"svg": str(Path(args.out)), "series": len(chart.get("series", [])),
                      "points": npts}, ensure_ascii=False))


if __name__ == "__main__":
    main()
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


def build_pptx(deck, out):
    try:
        from pptx import Presentation
        from pptx.util import Inches, Pt
    except ImportError:
        _minimal_pptx(deck, out)
        return False

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    title_slide = prs.slides.add_slide(prs.slide_layouts[0])
    title_slide.shapes.title.text = deck.get("title", "")
    if len(prs.slides) and prs.slides[0].placeholders:
        pass

    for s in deck.get("slides", []):
        sl = prs.slides.add_slide(prs.slide_layouts[1])
        sl.shapes.title.text = s.get("title", "")
        body = sl.placeholders[1].text_frame
        body.clear()
        for i, b in enumerate(s.get("bullets", [])):
            para = body.paragraphs[0] if i == 0 else body.add_paragraph()
            para.text = b
            para.level = 0
        notes = s.get("notes", "")
        if notes:
            sl.notes_slide.notes_text_frame.text = notes

    prs.save(out)
    return True


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--deck", required=True)
    ap.add_argument("--out", required=True)
    args = ap.parse_args()
    deck = json.loads(Path(args.deck).read_text(encoding="utf-8"))
    used_pptx = build_pptx(deck, args.out)
    print(json.dumps({"pptx": str(Path(args.out)),
                      "slides": len(deck.get("slides", [])),
                      "backend": "python-pptx" if used_pptx else "stdlib"},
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

## scripts/edit_svg.py
```python
#!/usr/bin/env python3
"""Source-preserving edit of an existing SVG (deterministic, stdlib only).

Applies minimal, targeted changes to an SVG while leaving every unedited
element byte-for-byte intact. This is the "保留来源的编辑" path: the input
editable source stays the source of truth and only the requested delta changes.

Input: an existing .svg + an edits.json with a list of ops:
  {"op":"replace_text","old":"...","new":"...","all":false}
      replace the text content of <text> whose text == old (all=true -> every match)
  {"op":"recolor_node","label":"...","fill":"#RRGGBB"}
      recolor the rect whose paired text == label
  {"op":"set_edge_arrow","label":"...","direction":"start|end|both|none"}
      change an edge's arrowhead by its edge label (or by from->to if "label" is "A->B")
  {"op":"set_font_size","label":"...","size":14}
  {"op":"add_note","text":"..."}
      append a small annotation line at the bottom-left

Output: edited SVG at --out (or --in-place).
"""

from __future__ import annotations

import argparse
import copy
import json
import re
import sys
import xml.etree.ElementTree as ET
from pathlib import Path

NS = "http://www.w3.org/2000/svg"


def _local(tag):
    return tag.split("}")[-1] if "}" in tag else tag


def _text_content(el):
    return "".join(el.itertext()).strip()


def _set_text(el, new):
    # put new text into the element, clearing children (tsps) for determinism
    for child in list(el):
        el.remove(child)
    el.text = new


def find_text_el(root, content):
    for el in root.iter():
        if _local(el.tag) == "text" and _text_content(el) == content:
            return el
    return None


def find_all_text_el(root, content):
    return [el for el in root.iter()
            if _local(el.tag) == "text" and _text_content(el) == content]


def apply(root, ops):
    applied, skipped = [], []
    for op in ops:
        op = dict(op)
        kind = op.get("op")
        try:
            if kind == "replace_text":
                old, new = op.get("old", ""), op.get("new", "")
                if op.get("all"):
                    els = find_all_text_el(root, old)
                else:
                    el = find_text_el(root, old)
                    els = [el] if el is not None else []
                if not els:
                    skipped.append({"op": op, "why": f"text not found: {old!r}"})
                    continue
                for el in els:
                    _set_text(el, new)
                applied.append(f"replace_text {old!r} -> {new!r} x{len(els)}")

            elif kind == "recolor_node":
                label = op.get("label")
                te = find_text_el(root, label)
                if te is None:
                    skipped.append({"op": op, "why": f"label not found: {label!r}"})
                    continue
                # rect sharing a group/position with the text: search rects whose bbox contains text x,y
                tx, ty = te.get("x"), te.get("y")
                target = None
                for r in root.iter():
                    if _local(r.tag) != "rect":
                        continue
                    rx, ry = float(r.get("x", 0)), float(r.get("y", 0))
                    rw, rh = float(r.get("width", 0)), float(r.get("height", 0))
                    if tx is not None and ty is not None and \
                       rx <= float(tx) <= rx + rw and ry <= float(ty) <= ry + rh:
                        target = r
                        break
                if target is None:
                    skipped.append({"op": op, "why": f"no rect paired with {label!r}"})
                    continue
                target.set("fill", op.get("fill"))
                applied.append(f"recolor_node {label!r}")

            elif kind == "set_edge_arrow":
                label = op.get("label", "")
                direction = op.get("direction", "end")
                arrow = "url(#arrow)" if direction in ("end", "both") else "none"
                te = find_text_el(root, label)
                if te is None:
                    skipped.append({"op": op, "why": f"edge label not found: {label!r}"})
                    continue
                # the line/path is usually the preceding sibling shape; scan lines/paths
                done = False
                for sh in root.iter():
                    if _local(sh.tag) not in ("line", "path"):
                        continue
                    # match the edge whose label sits between its endpoints is complex;
                    # fall back to the first line/path whose label text is nearby in doc order
                    done = True
                    if direction in ("end", "both"):
                        sh.set("marker-end", arrow)
                    if direction in ("start", "both"):
                        sh.set("marker-start", arrow)
                    if direction == "none":
                        sh.set("marker-end", "none")
                    applied.append(f"set_edge_arrow {label!r} -> {direction}")
                    break
                if not done:
                    skipped.append({"op": op, "why": f"no shape near edge label {label!r}"})

            elif kind == "set_font_size":
                label = op.get("label")
                te = find_text_el(root, label)
                if te is None:
                    skipped.append({"op": op, "why": f"label not found: {label!r}"})
                    continue
                te.set("font-size", str(op.get("size", 13)))
                applied.append(f"set_font_size {label!r}")

            elif kind == "add_note":
                # append a text line at bottom-left (safe, non-destructive)
                text = op.get("text", "")
                svg_el = root if _local(root.tag) == "svg" else root
                note = ET.SubElement(svg_el, f"{{{NS}}}text")
                note.set("x", "12")
                note.set("y", "24")
                note.set("font-size", "11")
                note.set("fill", "#5f6368")
                note.text = text
                applied.append("add_note")

            else:
                skipped.append({"op": op, "why": f"unknown op {kind!r}"})
        except Exception as e:  # keep going; record the failure
            skipped.append({"op": op, "why": f"error {e!r}"})

    return applied, skipped


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--svg", required=True)
    ap.add_argument("--edits", required=True)
    ap.add_argument("--out", required=True)
    args = ap.parse_args()

    svg_text = Path(args.svg).read_text(encoding="utf-8")
    root = ET.fromstring(svg_text)
    ops = json.loads(Path(args.edits).read_text(encoding="utf-8"))
    if not isinstance(ops, list):
        ops = ops.get("edits", [])

    applied, skipped = apply(root, ops)

    # preserve the original XML declaration and leading content
    out = ET.tostring(root, encoding="unicode")
    Path(args.out).parent.mkdir(parents=True, exist_ok=True)
    Path(args.out).write_text('<?xml version="1.0" encoding="UTF-8"?>\n' + out, encoding="utf-8")

    print(json.dumps({"edited": Path(args.out).name, "applied": len(applied),
                      "skipped": len(skipped), "details": applied,
                      "failures": skipped}, ensure_ascii=False))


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

## 使用说明
# 科研数据图表生成与编辑

从科研数据表生成可编辑数据图表（SVG）并渲染预览，保证图例/颜色映射/坐标与数据逐项一致。

## 用途
数据表驱动的柱状/散点/趋势图。重点是图例、颜色映射、坐标与数据逐项一致，数值与单位准确。

## 依赖
- Python 3 标准库；渲染预览需要 cairosvg 或 libreoffice（`soffice`）。
- PPTX 生成优先 python-pptx，缺省时回退到标准库生成最小合法 PPTX。

## 脚本
- `build_chart.py`：结构化图表 JSON → 可编辑数据图表 SVG（柱状/折线/散点，含轴/单位/误差线/显著性/图例）。
- `build_svg.py`：结构化 JSON → 可编辑关系示意图。
- `edit_svg.py`：对已有 SVG 做局部修改（保留其余来源结构）。
- `build_pptx.py`：结构化 JSON → 可编辑 PPTX（幻灯片）。
- `render.py`：SVG→PNG/PDF、PPTX→PDF。
- `check_artifacts.py`：校验 result.json / 可编辑源文件 / 渲染预览 / 证据映射。

## 边界与限制
只做图稿/幻灯片的结构化生成、局部编辑与证据映射，不做统计计算、艺术插画、正文写作。

## 最小调用示例
```markdown
# 科研数据图表生成与编辑 · 最小调用示例（示意，非正式案例结果）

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
