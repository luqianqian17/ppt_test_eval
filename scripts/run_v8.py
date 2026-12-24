import base64
import glob
import io
import json
import os
import re
import sys
import time
import urllib.error
import urllib.request

import fitz
import openpyxl
from docx import Document
from PIL import Image
from pptx import Presentation

ROOT = r"C:\Users\cmcc\PPTAgent\test_data"
OUTPUT_ROOT = r"C:\Users\cmcc\PPTAgent\ppteval-v1.1.38\_run\output"
XLSX = r"C:\Users\cmcc\Downloads\ppt评测.xlsx"
HERE = os.path.dirname(os.path.abspath(__file__))
PROMPT_FILE = os.path.join(HERE, "..", "prompts", "成稿评测Prompt_ABCD简化版_v8.md")
RES = os.path.normpath(os.path.join(HERE, "..", "results_v8"))
WORK = r"C:\Users\cmcc\AppData\Local\Temp\ppt-eval\v8"
BASE = os.environ.get("ARK_BASE", "https://ark.cn-beijing.volces.com/api/coding/v3")
MODEL = os.environ.get("EVAL_MODEL", "kimi-k3.1-pro")

os.makedirs(RES, exist_ok=True)
os.makedirs(WORK, exist_ok=True)


def get_key() -> str:
    if os.environ.get("ARK_KEY"):
        return os.environ["ARK_KEY"]
    for p in [
        os.path.join(HERE, ".ark_key"),
        r"C:\Users\cmcc\PPTAgent\ppteval-v1.1.38\_run\ark_api_key.txt",
    ]:
        if os.path.exists(p):
            return open(p, encoding="utf-8").read().strip()
    raise RuntimeError("ARK key not found")


KEY = get_key()


def load_queries() -> dict[str, str]:
    ws = openpyxl.load_workbook(XLSX, data_only=True).worksheets[0]
    rows = list(ws.iter_rows(values_only=True))
    out: dict[str, str] = {}
    for r in rows[6:16]:
        if r[1]:
            name = str(r[1]).strip()
            name = {"operate": "operation"}.get(name, name)
            out[name] = str(r[2]).strip() if r[2] else ""
    for case in ("talk", "advertise", "economic", "education"):
        qpath = os.path.join(ROOT, case, "moma", "query.txt")
        if os.path.exists(qpath):
            out[case] = open(qpath, encoding="utf-8").read().strip()
    return out


def read_docx(path: str) -> str:
    doc = Document(path)
    parts: list[str] = []
    for p in doc.paragraphs:
        t = p.text.strip()
        if t:
            parts.append(t)
    for ti, table in enumerate(doc.tables, 1):
        parts.append(f"\n[表格 {ti}]")
        for row in table.rows:
            cells = [c.text.strip().replace("\n", " ") for c in row.cells]
            parts.append(" | ".join(cells))
    return "\n".join(parts)


def read_pdf(path: str) -> str:
    doc = fitz.open(path)
    pages = []
    for i, page in enumerate(doc, 1):
        pages.append(f"\n[第 {i} 页]\n" + page.get_text())
    return "".join(pages)


def read_xlsx(path: str) -> str:
    wb = openpyxl.load_workbook(path, data_only=True)
    parts = []
    for ws in wb.worksheets:
        parts.append(f"\n[工作表 {ws.title}]")
        for row in ws.iter_rows(values_only=True):
            vals = ["" if v is None else str(v) for v in row]
            if any(vals):
                parts.append(" | ".join(vals))
    return "\n".join(parts)


MANUAL_MATERIALS = {
    "operation": "代码跨网迁移操作手册.docx",
    "literature": "欧洲文艺复兴：一场重新发现_人_的文化变革.pdf",
    "hr": "研发中心年度人才盘点总结报告.docx",
    "engineering": "线上业务服务故障复盘报告.docx",
}


def load_source(case: str, folder: str, query: str) -> tuple[str, str]:
    """Return (source_text, source_note)."""
    if case == "workreport":
        return "无，资料已包含在用户 Query 中", "无独立源文档，数据与要求全部在用户 Query 中"
    if case == "policy":
        return "无，政策内容需根据用户 Query 搜索获取", "无独立源文档（政策材料需搜索获取）"

    material_dir = os.path.join(ROOT, case, "moma", "material")
    path = ""
    if case in MANUAL_MATERIALS:
        path = os.path.join(material_dir, MANUAL_MATERIALS[case])
    elif case == "consumption":
        path = os.path.join(material_dir, "居民消费分析.xlsx")
    elif case == "tourism":
        path = os.path.join(material_dir, "tourism_research.md")
    elif case == "talk":
        path = os.path.join(material_dir, "material.md")
    elif case == "advertise":
        md = os.path.join(material_dir, "source.md")
        path = md if os.path.exists(md) else os.path.join(material_dir, "material.pdf")
    elif case in ("economic", "education"):
        path = os.path.join(material_dir, "material.pdf")

    if not path or not os.path.exists(path):
        return "无，资料已包含在用户 Query 中", "无独立源文档"
    if path.endswith(".docx"):
        text = read_docx(path)
    elif path.endswith(".xlsx"):
        text = read_xlsx(path)
    elif path.endswith(".pdf"):
        text = read_pdf(path)
    else:
        text = open(path, encoding="utf-8").read()
    return text, os.path.basename(path)


def parse_page_requirement(query: str) -> tuple[str | None, object]:
    q = re.sub(r"[*_`]", "", query)
    m = re.search(r"(\d+)\s*[–\-—~至]\s*(\d+)\s*(?:页|slides?)", q, re.I)
    if m:
        return m.group(0).strip(), (int(m.group(1)), int(m.group(2)))
    m = re.search(r"(\d+)\s*(?:页|slides?)\s*(?:左右|上下)", q, re.I)
    if m:
        return m.group(0).strip(), ("about", int(m.group(1)))
    m = re.search(r"约\s*(\d+)\s*页", q)
    if m:
        return m.group(0).strip(), ("about", int(m.group(1)))
    m = re.search(r"(\d+)\s*(?:页|slides?)", q, re.I)
    if m:
        return m.group(0).strip(), int(m.group(1))
    return None, None


def pages_ok(req: str | None, rule: object, actual: int):
    if req is None or rule is None:
        return None
    if isinstance(rule, int):
        return actual == rule
    if isinstance(rule, tuple) and len(rule) == 2:
        if rule[0] == "about":
            return abs(actual - rule[1]) <= 1
        lo, hi = rule
        return lo <= actual <= hi
    return None


def find_slides(case: str, n_actual: int) -> list[str]:
    bases = [os.path.join(OUTPUT_ROOT, f"{case}-moma")]
    if case == "talk":
        bases = [os.path.join(OUTPUT_ROOT, "moma-copperplate")]
    candidates = []
    for base in bases:
        for d in glob.glob(os.path.join(base, "*")):
            s = os.path.join(d, "slides")
            if os.path.isdir(s):
                candidates.append(s)
    if not candidates:
        raise RuntimeError("no slides folder for " + case)
    candidates.sort(key=lambda p: (0 if ("k3.1" in p or "kimi" in p) else 1, p))

    def numbered(s: str) -> list[str]:
        files = [
            f for f in glob.glob(os.path.join(s, "*"))
            if os.path.splitext(f)[1].lower() in (".jpg", ".jpeg", ".png")
        ]
        return sorted(files)

    for s in candidates:
        files = numbered(s)
        if len(files) == n_actual:
            return files
    return numbered(candidates[0])


def blank_pages(imgs: list[str]) -> list[int]:
    out = []
    for i, p in enumerate(imgs, 1):
        im = Image.open(p).convert("L").resize((160, 90))
        px = list(im.getdata())
        if max(px) - min(px) < 12:
            out.append(i)
    return out


def enc(path: str, max_w: int = 1400) -> str:
    im = Image.open(path).convert("RGB")
    if im.width > max_w:
        im = im.resize((max_w, int(im.height * max_w / im.width)), Image.LANCZOS)
    b = io.BytesIO()
    im.save(b, "JPEG", quality=88)
    return base64.b64encode(b.getvalue()).decode()


def post(payload: dict, timeout: int = 1800) -> tuple[int, object]:
    req = urllib.request.Request(
        BASE + "/chat/completions",
        data=json.dumps(payload).encode("utf-8"),
        headers={"Authorization": "Bearer " + KEY, "Content-Type": "application/json"},
        method="POST",
    )
    try:
        with urllib.request.urlopen(req, timeout=timeout) as r:
            return 200, json.loads(r.read().decode("utf-8"))
    except urllib.error.HTTPError as e:
        return e.code, e.read().decode("utf-8", "replace")
    except Exception as e:
        return -1, repr(e)


def parse_json(txt: str) -> dict | None:
    t = txt.strip()
    if t.startswith("```"):
        t = re.sub(r"^```(?:json)?\s*", "", t)
        t = re.sub(r"\s*```$", "", t)
    try:
        return json.loads(t)
    except Exception:
        m = re.search(r"\{.*\}", t, re.S)
        if m:
            try:
                return json.loads(m.group(0))
            except Exception:
                return None
        return None


def run_case(case: str, query: str, prompt: str) -> dict:
    t0 = time.time()
    folder = os.path.join(ROOT, case, "moma")
    if case == "talk":
        pptx = os.path.join(folder, "复古铜版画", "20岁光阴不再来-复古铜版画.pptx")
    else:
        pptx = glob.glob(os.path.join(folder, "*.pptx"))[0]
    n_actual = len(Presentation(pptx).slides)
    imgs = find_slides(case, n_actual)
    if len(imgs) != n_actual:
        raise RuntimeError(f"slide count mismatch: {len(imgs)} vs {n_actual}")
    blanks = blank_pages(imgs)
    req_text, rule = parse_page_requirement(query)
    pre = {
        "generated": os.path.getsize(pptx) > 0,
        "file_open": True,
        "pages_expected": req_text,
        "pages_actual": n_actual,
        "pages_ok": pages_ok(req_text, rule, n_actual),
        "blank_pages": blanks,
        "format_ok": True,
        "export_ok": len(imgs) > 0,
    }
    source_text, source_note = load_source(case, folder, query)
    # Save input text for audit
    open(os.path.join(WORK, f"{case}_query.txt"), "w", encoding="utf-8").write(query)
    open(os.path.join(WORK, f"{case}_source.txt"), "w", encoding="utf-8").write(source_text)

    content = [
        {"type": "text", "text": prompt},
        {"type": "text", "text": "\n\n=== 本次待评估输入 ===\n\n【待评估 PPT】\n- 文件路径：" + pptx},
        {"type": "text", "text": "\n【用户 Query】\n" + query},
        {"type": "text", "text": "\n【源文档】\n" + source_text},
        {"type": "text", "text": "\n【程序预检结果（脚本实测，可直接采用）】\n" + json.dumps(pre, ensure_ascii=False)},
        {"type": "text", "text": "\n【逐页截图】共 %d 页，按顺序给出：" % len(imgs)},
    ]
    for i, p in enumerate(imgs, 1):
        content.append({"type": "text", "text": "第 %d 页：" % i})
        content.append({"type": "image_url", "image_url": {"url": "data:image/jpeg;base64," + enc(p)}})
    content.append(
        {"type": "text", "text": "\n严格按第四步输出：只输出一个合法 JSON 对象，不要 Markdown 代码围栏，不要额外文字。"}
    )
    payload = {"model": MODEL, "messages": [{"role": "user", "content": content}], "max_tokens": 32000}
    code, out = 0, None
    for attempt in range(1, 4):
        code, out = post(payload)
        if code == 200:
            break
        time.sleep(10 * attempt)
    if code != 200:
        return {"case": case, "error": str(out)[:800], "precheck": pre, "source_note": source_note}
    txt = out["choices"][0]["message"].get("content") or ""
    open(os.path.join(RES, case + ".txt"), "w", encoding="utf-8").write(txt)
    result = parse_json(txt)
    return {
        "case": case,
        "query": query,
        "source_note": source_note,
        "precheck": pre,
        "usage": out.get("usage"),
        "elapsed": round(time.time() - t0),
        "result": result,
        "result_raw": None if result is not None else txt,
    }


def main() -> None:
    prompt = open(PROMPT_FILE, encoding="utf-8").read()
    queries = load_queries()
    cases = [c for c in queries if os.path.isdir(os.path.join(ROOT, c, "moma"))]
    only = sys.argv[1:] or None
    records = []
    all_path = os.path.join(RES, "_all.json")
    if os.path.exists(all_path):
        try:
            records = json.load(open(all_path, encoding="utf-8"))
        except Exception:
            records = []
    by_case = {r["case"]: r for r in records if "case" in r}
    for case in cases:
        if only and case not in only:
            continue
        print("### RUN", case, flush=True)
        try:
            rec = run_case(case, queries[case], prompt)
        except Exception as e:
            rec = {"case": case, "error": repr(e)}
        grade = (rec.get("result") or {}).get("grade", "ERR")
        print("### DONE", case, "grade=", grade, "elapsed=", rec.get("elapsed"), flush=True)
        by_case[case] = rec
        json.dump(rec, open(os.path.join(RES, case + ".json"), "w", encoding="utf-8"), ensure_ascii=False, indent=2)
        json.dump(list(by_case.values()), open(all_path, "w", encoding="utf-8"), ensure_ascii=False, indent=2)
    print("ALL DONE", flush=True)


if __name__ == "__main__":
    main()
