# 해파리 광역해역도 고해상도 + 발표문 전문 (임시 확인용)
import io, json, os, re, requests, pdfplumber
KEY = os.environ["NIFS_API_KEY"].strip(); UA = {"User-Agent": "Mozilla/5.0"}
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
cache = json.load(open("jelly_cache.json", encoding="utf-8"))
lst = call(id="jellyList", sdate="20230101", edate="20261231")
fl = [r for r in items(lst, "item") if str(r.get("gbn")) == "1"]
txt = []
for r in fl:
    sid = str(r["board_idx"]); c = cache.get(sid) or {}
    f = c.get("file")
    if not f:
        d = call(id="jellyDetail", srcode=sid)
        fs = [x.get("board_file") for x in items(d, "item2") if x.get("board_file")]
        f = fs[0] if fs else ""
    if not f: continue
    b = requests.get(f, headers=UA, timeout=60).content
    try:
        with pdfplumber.open(io.BytesIO(b)) as doc:
            txt.append(f"##### {r.get('inpt_date')} {r.get('board_subject')}")
            for i, pg in enumerate(doc.pages):
                t = pg.extract_text() or ""
                txt.append(f"--- p{i}\n{t}")
                if "참고" in t and "해역" in t and pg.images and str(r.get("inpt_date","")).startswith(("2026","2025","2024")):
                    y = str(r.get("inpt_date"))
                    pg.to_image(resolution=300).original.convert("RGB").save(f"jelly_check/ref2_{y}_{i}.png")
                    for k, im in enumerate(pg.images):
                        try:
                            data = im["stream"].get_data()
                            open(f"jelly_check/ref2_{y}_{i}_img{k}.bin", "wb").write(data)
                        except Exception as e:
                            pass
    except Exception as e:
        txt.append(f"##### {r.get('inpt_date')} ERR {e}")
open("jelly_check/flash_text.txt", "w", encoding="utf-8").write("\n".join(txt).replace(KEY, "***"))
print("ok")
