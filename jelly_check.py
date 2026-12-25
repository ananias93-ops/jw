# 해파리 속보·주간보고에 위치 그림/좌표가 있는지 확인용 (임시)
import io, json, os, re, requests
KEY = os.environ["NIFS_API_KEY"].strip()
UA = {"User-Agent": "Mozilla/5.0"}
B = "https://www.nifs.go.kr/OpenAPI_json"
def call(**p):
    r = requests.get(B, params={"key": KEY, **p}, headers=UA, timeout=40); r.encoding = "utf-8"; return r.json()
def items(n, key, out=None, k=None):
    out = [] if out is None else out
    if isinstance(n, dict):
        if k == key: out.append(n)
        for kk, v in n.items(): items(v, key, out, kk)
    elif isinstance(n, list):
        for x in n: items(x, key, out, k)
    return out
os.makedirs("jelly_check", exist_ok=True)
rep = {}
lst = call(id="jellyList", sdate="20230101", edate="20261231")
rows = items(lst, "item")
rep["count"] = len(rows)
fl = [r for r in rows if str(r.get("gbn")) == "1"]
wk = [r for r in rows if str(r.get("gbn")) == "0"]
rep["flash_titles"] = [[r.get("inpt_date"), r.get("board_subject")] for r in fl]
# 주간보고 상세(칸별 자료) 연도별 1건씩
rep["weekly_detail2"] = {}
for y in ("2023", "2024", "2025"):
    w = [r for r in wk if str(r.get("inpt_date", "")).startswith(y)]
    if not w: continue
    w = sorted(w, key=lambda r: r.get("inpt_date"))[len(w)//2]
    d = call(id="jellyDetail2", srcode=w["board_idx"])
    rep["weekly_detail2"][y] = {"title": w.get("board_subject"), "resp": d}
# 2026 특보 속보: 본문 HTML 그림 여부 + 첨부 PDF 쪽 그림
import pdfplumber
rep["flash"] = []
for r in [x for x in fl if str(x.get("inpt_date","")).startswith("2026")][:8]:
    d = call(id="jellyDetail", srcode=r["board_idx"])
    it = (items(d, "item") or [{}])[0]
    html = str(it.get("board_context") or "")
    files = [x.get("board_file") for x in items(d, "item2") if x.get("board_file")]
    e = {"date": r.get("inpt_date"), "title": r.get("board_subject"), "img_in_html": len(re.findall(r"<img", html, re.I)), "pages": []}
    for fi, f in enumerate(files[:2]):
        b = requests.get(f, headers=UA, timeout=60).content
        e["head"] = b[:8].hex()
        try:
            with pdfplumber.open(io.BytesIO(b)) as doc:
                for i, pg in enumerate(doc.pages):
                    e["pages"].append({"text": (pg.extract_text() or "")[:1500], "images": len(pg.images)})
                    pg.to_image(resolution=60).original.convert("RGB").save(f"jelly_check/{r.get('inpt_date')}_{fi}_{i}.jpg", "JPEG", quality=60)
        except Exception as ex:
            e["err"] = str(ex)[:200]
    rep["flash"].append(e)
s = json.dumps(rep, ensure_ascii=False, indent=1).replace(KEY, "***")
open("jelly_check/report.json", "w", encoding="utf-8").write(s)
print("ok")
