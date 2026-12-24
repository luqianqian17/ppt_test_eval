import base64
import glob
import html
import io
import json
import os
import re
from datetime import datetime

from PIL import Image
from pptx import Presentation

HERE = os.path.dirname(os.path.abspath(__file__))
RES = os.path.normpath(os.path.join(HERE, "..", "results_v8"))
OUT_HTML = os.path.normpath(os.path.join(HERE, "..", "reports", "v8_report.html"))
ROOT = r"C:\Users\cmcc\PPTAgent\test_data"
OUTPUT_ROOT = r"C:\Users\cmcc\PPTAgent\ppteval-v1.1.38\_run\output"

ORDER = ["operation", "consumption", "workreport", "policy", "tourism", "literature", "hr", "engineering", "talk", "advertise", "economic"]
LABELS = {
    "operation": "常见操作手册",
    "consumption": "消费数据分析",
    "workreport": "工作汇报",
    "policy": "政策宣讲",
    "tourism": "文旅推介",
    "literature": "人文讲座",
    "hr": "人才盘点",
    "engineering": "故障复盘",
    "talk": "复古铜版画（TED）",
    "advertise": "产品广告（ThinkBook）",
    "economic": "财经解读（Tesla）",
}
DIM_LABELS = {
    "content": ("内容", "content"),
    "design": ("设计", "design"),
    "coherence": ("连贯", "coherence"),
    "delivery": ("交付", "delivery"),
}
GRADE_CLASS = {"A": "a", "B": "b", "C": "c", "D": "d"}


def find_slides(case: str, n_actual: int) -> list[str]:
    local = os.path.join(ROOT, case, "moma", "slides")
    if os.path.isdir(local):
        files = sorted(
            f for f in glob.glob(os.path.join(local, "*"))
            if os.path.splitext(f)[1].lower() in (".jpg", ".jpeg", ".png")
        )
        if len(files) == n_actual:
            return files
    bases = [os.path.join(OUTPUT_ROOT, f"{case}-moma")]
    if case == "talk":
        bases = [os.path.join(OUTPUT_ROOT, "moma-copperplate")]
    cands = []
    for base in bases:
        for d in glob.glob(os.path.join(base, "*")):
            s = os.path.join(d, "slides")
            if os.path.isdir(s):
                cands.append(s)
    cands.sort(key=lambda p: (0 if ("k3.1" in p or "kimi" in p) else 1, p))
    for s in cands:
        files = sorted(
            f for f in glob.glob(os.path.join(s, "*"))
            if os.path.splitext(f)[1].lower() in (".jpg", ".jpeg", ".png")
        )
        if len(files) == n_actual:
            return files
    return []


def thumb(path: str, max_w: int = 1100) -> str:
    im = Image.open(path).convert("RGB")
    if im.width > max_w:
        im = im.resize((max_w, int(im.height * max_w / im.width)), Image.LANCZOS)
    b = io.BytesIO()
    im.save(b, "JPEG", quality=82)
    return "data:image/jpeg;base64," + base64.b64encode(b.getvalue()).decode()


def esc(v) -> str:
    return html.escape("" if v is None else str(v))


ADVERTISE_QUERY_TERMS = [
    "AMD Ryzen 7000 Series",
    "AMD Ryzen 7 7735HS",
    "DDR5 memory",
    "dual-slot storage",
    "Dolby Atmos speakers",
    "Match-on-Chip",
    "self-healing BIOS",
    "FHD infrared camera",
    "privacy shutter",
    "noise-canceling audio",
    "Low Blue Light",
    "MIL-STD 810H",
    "16:10 aspect ratio",
    "16-inch display",
    "anti-glare",
    "numeric pad",
]


def rich(case: str, text, query: str = "") -> str:
    table = [
        t for t in ADVERTISE_QUERY_TERMS
        if case == "advertise" and t.lower() in (query or "").lower()
    ]
    s = esc(text)
    if not table:
        return s
    pattern = re.compile("|".join(re.escape(esc(t)) for t in sorted(table, key=len, reverse=True)))
    return pattern.sub(lambda m: f"<strong>{m.group(0)}</strong>", s)


def render_case(rec: dict) -> str:
    case = rec["case"]
    query = rec.get("query") or ""
    result = rec.get("result") or {}
    grade = result.get("grade") or "ERR"
    gclass = GRADE_CLASS.get(grade, "err")
    title = LABELS.get(case, case)
    pre = result.get("precheck") or rec.get("precheck") or {}
    actual = pre.get("pages_actual") or 0
    pptx = glob.glob(os.path.join(ROOT, case, "moma", "*.pptx"))
    if not actual and pptx:
        actual = len(Presentation(pptx[0]).slides)
    slides = find_slides(case, actual) if actual else []
    defects = result.get("defects") or []
    page_groups = [g for g in defects if g.get("page") is not None]
    deck_groups = [g for g in defects if g.get("page") is None]
    n_defects = sum(
        len(items) for g in defects for items in (g.get("dims") or {}).values() if isinstance(items, list)
    )

    parts: list[str] = []
    parts.append(f'<details class="case" id="case-{esc(case)}">')
    parts.append('<summary><div class="summary-inner"><div class="case-head">')
    parts.append(f'<div><div class="case-kicker">{esc(case)}</div><h2>{esc(title)}</h2></div>')
    parts.append(f'<div class="grade-badge grade-{gclass}">{esc(grade)}</div>')
    parts.append('</div><span class="chev">▸</span></div></summary>')
    parts.append('<div class="case-body">')

    meta = [f"共 {actual} 页"]
    if pre.get("pages_expected"):
        meta.append(f"页数要求 {esc(pre.get('pages_expected'))}")
    meta.append(f"源文档：{esc(rec.get('source_note') or '无')}")
    parts.append('<div class="meta">' + "".join(f"<span>{m}</span>" for m in meta) + "</div>")
    if query:
        parts.append(
            '<details class="query-box"><summary>查看用户 Query</summary>'
            f'<pre class="query-text">{esc(query)}</pre></details>'
        )

    if rec.get("error") and not result:
        parts.append(f'<div class="error">评测失败：{esc(rec.get("error"))}</div>')
    else:
        reason = result.get("grade_reason") or ""
        parts.append('<div class="reason">')
        parts.append(f'<div class="label">定档理由</div><p>{rich(case, reason, query)}</p>')
        if result.get("blocking_issue"):
            parts.append(f'<p class="blocking"><b>关键问题：</b>{rich(case, result.get("blocking_issue"), query)}</p>')
        parts.append("</div>")

        if not defects:
            parts.append('<div class="clean">逐页检查未发现缺陷。</div>')

        if deck_groups:
            parts.append('<div class="group-title">整稿级缺陷</div>')
            parts.append('<div class="deck-defects">')
            for g in deck_groups:
                for dim, items in (g.get("dims") or {}).items():
                    cn, _ = DIM_LABELS.get(dim, (dim, dim))
                    for it in items:
                        parts.append('<div class="defect deck-item">')
                        parts.append(f'<span class="dim dim-{esc(dim)}">{esc(cn)}</span>')
                        parts.append(f'<div class="defect-body"><p>{rich(case, it.get("desc"), query)}</p>')
                        parts.append(f'<p class="evidence"><b>证据：</b>{rich(case, it.get("evidence"), query)}</p></div>')
                        parts.append("</div>")
            parts.append("</div>")

        if page_groups:
            parts.append(f'<div class="group-title">有缺陷的页面（{len(page_groups)} 页 · {n_defects} 条问题）</div>')
            parts.append('<div class="pages">')
            for g in sorted(page_groups, key=lambda x: x.get("page")):
                page = g.get("page")
                img = ""
                idx = page - 1
                if 0 <= idx < len(slides):
                    img = thumb(slides[idx])
                parts.append('<article class="page-card">')
                parts.append('<div class="shot-wrap">')
                if img:
                    parts.append(
                        f'<img class="shot" src="{img}" alt="{esc(case)} 第{page}页" onclick="zoom(this)">'
                    )
                else:
                    parts.append('<div class="shot missing">无截图</div>')
                parts.append(f'<div class="page-no">第 {page} 页</div>')
                parts.append("</div>")
                parts.append('<div class="page-info">')
                for dim, items in (g.get("dims") or {}).items():
                    cn, _ = DIM_LABELS.get(dim, (dim, dim))
                    parts.append(f'<div class="dim-head"><span class="dim dim-{esc(dim)}">{esc(cn)}</span></div>')
                    for it in items:
                        parts.append('<div class="defect">')
                        parts.append(f'<p>{rich(case, it.get("desc"), query)}</p>')
                        parts.append(f'<p class="evidence"><b>证据：</b>{rich(case, it.get("evidence"), query)}</p>')
                        parts.append("</div>")
                parts.append("</div></article>")
            parts.append("</div>")

        if result.get("uncertain"):
            parts.append('<div class="uncertain"><b>无法确认：</b>' + "；".join(esc(x) for x in result["uncertain"]) + "</div>")

    parts.append("</div></details>")
    return "".join(parts)


def main() -> None:
    all_path = os.path.join(RES, "_all.json")
    records = json.load(open(all_path, encoding="utf-8"))
    by_case = {r["case"]: r for r in records}
    ordered = [by_case[c] for c in ORDER if c in by_case]
    ordered += [r for r in records if r["case"] not in ORDER]

    grade_counts: dict[str, int] = {}
    total_pages = 0
    total_bad_pages = 0
    total_defects = 0
    for r in ordered:
        res = r.get("result") or {}
        g = res.get("grade") or "ERR"
        grade_counts[g] = grade_counts.get(g, 0) + 1
        pre = res.get("precheck") or r.get("precheck") or {}
        total_pages += int(pre.get("pages_actual") or 0)
        defects = res.get("defects") or []
        total_bad_pages += sum(1 for x in defects if x.get("page") is not None)
        total_defects += sum(
            len(v) for x in defects for v in (x.get("dims") or {}).values() if isinstance(v, list)
        )

    rows = []
    for r in ordered:
        res = r.get("result") or {}
        g = res.get("grade") or "ERR"
        pre = res.get("precheck") or r.get("precheck") or {}
        defects = res.get("defects") or []
        bad_pages = sorted(x.get("page") for x in defects if x.get("page") is not None)
        has_deck = any(x.get("page") is None for x in defects)
        page_label = "、".join(f"P{p}" for p in bad_pages)
        if has_deck:
            page_label = (page_label + " + 整稿" if page_label else "整稿")
        if not page_label:
            page_label = "无"
        key_issue = res.get("blocking_issue") or ""
        if not key_issue and defects:
            first = defects[0]
            dims = first.get("dims") or {}
            items = next((v for v in dims.values() if v), [])
            if items:
                key_issue = items[0].get("desc", "")
        rows.append(
            '<tr>'
            f'<td><a href="#case-{esc(r["case"])}"><b>{esc(r["case"])}</b><br><span class="muted">{esc(LABELS.get(r["case"], ""))}</span></a></td>'
            f'<td><span class="mini-grade grade-{GRADE_CLASS.get(g, "err")}">{esc(g)}</span></td>'
            f'<td class="num">{esc(pre.get("pages_actual", ""))}</td>'
            f'<td class="pages-col">{esc(page_label)}</td>'
            f'<td class="issue">{esc(key_issue)}</td>'
            "</tr>"
        )

    dist = "".join(
        f'<div class="stat"><div class="stat-num grade-text-{GRADE_CLASS.get(k, "err")}">{v}</div><div class="stat-label">{k} 档</div></div>'
        for k, v in sorted(grade_counts.items())
    )

    doc = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>moma PPT 成稿评测报告（v8）</title>
<style>
* {{ box-sizing: border-box; }}
body {{ margin: 0; font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", "PingFang SC", "Microsoft YaHei", sans-serif; background: #f4f6f9; color: #1f2937; line-height: 1.65; }}
.container {{ max-width: 1160px; margin: 0 auto; padding: 32px 24px 64px; }}
header.hero {{ background: linear-gradient(135deg, #0f172a, #1e3a5f); color: #fff; border-radius: 18px; padding: 30px 34px; margin-bottom: 24px; }}
header.hero h1 {{ margin: 0 0 8px; font-size: 28px; }}
header.hero p {{ margin: 4px 0; color: #cbd5e1; font-size: 14px; }}
.stats {{ display: flex; flex-wrap: wrap; gap: 14px; margin: 22px 0 26px; }}
.stat {{ background: #fff; border: 1px solid #e5e7eb; border-radius: 12px; padding: 14px 22px; min-width: 120px; }}
.stat-num {{ font-size: 26px; font-weight: 700; line-height: 1.2; }}
.stat-label {{ font-size: 13px; color: #6b7280; }}
.grade-text-a {{ color: #15803d; }} .grade-text-b {{ color: #1d4ed8; }} .grade-text-c {{ color: #c2410c; }} .grade-text-d {{ color: #b91c1c; }} .grade-text-err {{ color: #6b7280; }}
.summary {{ background: #fff; border: 1px solid #e5e7eb; border-radius: 14px; overflow: hidden; margin-bottom: 34px; }}
.summary table {{ width: 100%; border-collapse: collapse; }}
.summary th {{ text-align: left; font-size: 13px; color: #6b7280; padding: 12px 14px; background: #f8fafc; border-bottom: 1px solid #e5e7eb; }}
.summary td {{ padding: 12px 14px; border-bottom: 1px solid #f0f2f5; font-size: 14px; vertical-align: top; }}
.summary tr:last-child td {{ border-bottom: none; }}
.summary a {{ color: #1e3a5f; text-decoration: none; }}
.muted {{ color: #9ca3af; font-size: 12px; }}
.num {{ text-align: center; font-variant-numeric: tabular-nums; }}
.issue {{ color: #4b5563; max-width: 480px; }}
.pages-col {{ font-size: 13px; color: #334155; min-width: 120px; }}
.mini-grade {{ display: inline-block; width: 30px; height: 30px; line-height: 30px; text-align: center; border-radius: 8px; font-weight: 700; color: #fff; }}
.case {{ background: #fff; border: 1px solid #e5e7eb; border-radius: 16px; margin-bottom: 18px; }}
.case > summary {{ list-style: none; cursor: pointer; padding: 18px 26px; }}
.case > summary::-webkit-details-marker {{ display: none; }}
.summary-inner {{ display: flex; align-items: center; gap: 14px; }}
.summary-inner .case-head {{ flex: 1; }}
.chev {{ color: #94a3b8; font-size: 20px; transition: transform .15s; flex-shrink: 0; }}
.case[open] .chev {{ transform: rotate(90deg); }}
.case-body {{ padding: 0 28px 26px; }}
.case-head {{ display: flex; justify-content: space-between; align-items: center; gap: 16px; }}
.case-kicker {{ font-size: 12px; letter-spacing: .08em; color: #94a3b8; text-transform: uppercase; }}
.case-head h2 {{ margin: 2px 0 0; font-size: 22px; }}
.grade-badge {{ width: 52px; height: 52px; border-radius: 14px; font-size: 26px; font-weight: 800; display: flex; align-items: center; justify-content: center; color: #fff; flex-shrink: 0; }}
.grade-a, .mini-grade.grade-a {{ background: #16a34a; }}
.grade-b, .mini-grade.grade-b {{ background: #2563eb; }}
.grade-c, .mini-grade.grade-c {{ background: #ea580c; }}
.grade-d, .mini-grade.grade-d {{ background: #dc2626; }}
.grade-err, .mini-grade.grade-err {{ background: #6b7280; }}
.meta {{ display: flex; flex-wrap: wrap; gap: 8px; margin: 10px 0 16px; }}
.meta span {{ background: #f1f5f9; color: #475569; padding: 3px 10px; border-radius: 999px; font-size: 12px; }}
.query-box {{ border: 1px solid #e2e8f0; border-radius: 10px; background: #f8fafc; margin: 0 0 16px; }}
.query-box > summary {{ cursor: pointer; padding: 9px 14px; font-size: 13px; font-weight: 600; color: #334155; }}
.query-text {{ margin: 0; padding: 0 14px 14px; white-space: pre-wrap; word-break: break-word; font-family: inherit; font-size: 13px; color: #475569; max-height: 340px; overflow: auto; }}
.reason {{ background: #f8fafc; border-left: 4px solid #94a3b8; border-radius: 0 10px 10px 0; padding: 12px 16px; margin-bottom: 16px; }}
.reason strong, .defect strong {{ color: #0f172a; font-weight: 700; }}
.reason .label {{ font-size: 12px; color: #6b7280; margin-bottom: 4px; }}
.reason p {{ margin: 4px 0; font-size: 14px; }}
.blocking {{ color: #9a3412; }}
.group-title {{ font-size: 14px; font-weight: 700; color: #334155; margin: 22px 0 10px; padding-bottom: 6px; border-bottom: 1px solid #e5e7eb; }}
.pages {{ display: flex; flex-direction: column; gap: 18px; }}
.page-card {{ display: grid; grid-template-columns: minmax(0, 1.05fr) minmax(0, 1fr); gap: 20px; border: 1px solid #e5e7eb; border-radius: 14px; padding: 14px; background: #fcfcfd; }}
.shot-wrap {{ position: relative; }}
.shot {{ width: 100%; border-radius: 10px; border: 1px solid #e2e8f0; cursor: zoom-in; display: block; background: #fff; }}
.shot.missing {{ height: 180px; display: flex; align-items: center; justify-content: center; color: #9ca3af; cursor: default; }}
.page-no {{ position: absolute; left: 10px; top: 10px; background: rgba(15,23,42,.82); color: #fff; font-size: 12px; padding: 3px 9px; border-radius: 999px; }}
.page-info {{ padding: 4px 6px 4px 0; }}
.dim-head {{ margin: 6px 0 4px; }}
.dim {{ display: inline-block; font-size: 12px; font-weight: 600; padding: 1px 8px; border-radius: 999px; }}
.dim-content {{ background: #e0f2fe; color: #075985; }}
.dim-design {{ background: #ede9fe; color: #5b21b6; }}
.dim-coherence {{ background: #fef3c7; color: #92400e; }}
.dim-delivery {{ background: #fee2e2; color: #991b1b; }}
.defect {{ border-top: 1px dashed #e5e7eb; padding: 8px 0; }}
.dim-head + .defect {{ border-top: none; padding-top: 0; }}
.defect p {{ margin: 3px 0; font-size: 14px; }}
.evidence {{ color: #4b5563; font-size: 13px !important; }}
.deck-defects {{ display: flex; flex-direction: column; gap: 8px; }}
.deck-item {{ display: flex; gap: 10px; align-items: flex-start; border: 1px solid #e5e7eb; border-radius: 10px; padding: 10px 12px; background: #fcfcfd; }}
.deck-item .defect-body p {{ margin: 2px 0; font-size: 14px; }}
.clean {{ background: #f0fdf4; color: #166534; border-radius: 10px; padding: 12px 16px; font-size: 14px; }}
.error {{ background: #fef2f2; color: #991b1b; border-radius: 10px; padding: 12px 16px; }}
.uncertain {{ margin-top: 12px; font-size: 13px; color: #92400e; background: #fffbeb; border-radius: 8px; padding: 10px 14px; }}
footer {{ text-align: center; color: #94a3b8; font-size: 12px; margin-top: 40px; }}
.lightbox {{ display: none; position: fixed; inset: 0; background: rgba(2,6,23,.9); z-index: 99; padding: 28px; cursor: zoom-out; align-items: center; justify-content: center; }}
.lightbox img {{ max-width: 96%; max-height: 94%; border-radius: 8px; box-shadow: 0 10px 40px rgba(0,0,0,.5); }}
.lightbox.show {{ display: flex; }}
@media (max-width: 860px) {{ .page-card {{ grid-template-columns: 1fr; }} }}
@media print {{ body {{ background: #fff; }} .case {{ break-inside: avoid; }} }}
</style>
</head>
<body>
<div class="container">
<header class="hero">
  <h1>moma PPT 成稿评测报告（v8）</h1>
  <p>Prompt：成稿评测Prompt_ABCD简化版_v8（缺陷清单 + 整稿 ABCD 定档）</p>
  <p>评测模型：kimi-k3.1-pro · 输入：用户 Query + 源文档 + 逐页截图 · 生成时间：{datetime.now().strftime('%Y-%m-%d %H:%M')}</p>
</header>

<div class="stats">
  {dist}
  <div class="stat"><div class="stat-num">{len(ordered)}</div><div class="stat-label">评测案例</div></div>
  <div class="stat"><div class="stat-num">{total_pages}</div><div class="stat-label">总页数</div></div>
  <div class="stat"><div class="stat-num">{total_bad_pages}</div><div class="stat-label">有缺陷页数</div></div>
  <div class="stat"><div class="stat-num">{total_defects}</div><div class="stat-label">缺陷条数</div></div>
</div>

<div class="summary">
  <table>
    <thead><tr><th>Case</th><th>定档</th><th>页数</th><th>有缺陷的页</th><th>关键问题</th></tr></thead>
    <tbody>
      {''.join(rows)}
    </tbody>
  </table>
</div>

{''.join(render_case(r) for r in ordered)}

<footer>由 momapptagent 自动生成 · 缺陷为模型视觉评测结论，建议结合截图复核</footer>
</div>
<div class="lightbox" id="lightbox" onclick="this.classList.remove('show')"><img id="lightbox-img" src="" alt=""></div>
<script>
function zoom(el) {{
  document.getElementById('lightbox-img').src = el.src;
  document.getElementById('lightbox').classList.add('show');
}}
document.querySelectorAll('a[href^="#case-"]').forEach(a => {{
  a.addEventListener('click', () => {{
    const el = document.getElementById(a.getAttribute('href').slice(1));
    if (el && el.tagName === 'DETAILS') el.open = true;
  }});
}});
document.addEventListener('keydown', e => {{
  if (e.key === 'Escape') document.getElementById('lightbox').classList.remove('show');
}});
</script>
</body>
</html>
"""
    os.makedirs(os.path.dirname(OUT_HTML), exist_ok=True)
    open(OUT_HTML, "w", encoding="utf-8").write(doc)
    print("WROTE", OUT_HTML, "cases=", len(ordered))


if __name__ == "__main__":
    main()
