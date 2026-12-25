# -*- coding: utf-8 -*-
"""해파리 정보 수집 (국립수산과학원 OpenAPI + 주간보고 PDF)

- 인증키: 저장소 Secrets 의 NIFS_API_KEY (파일에 적지 않음)
- 해파리 속보(특보 발표·해제): OpenAPI 본문에서 해역·단계를 읽음
- 주간보고: OpenAPI 에 첨부된 PDF 를 받아 표를 읽음 (한 번 읽은 회차는 jelly_cache.json 에 보관)
- 결과: jelly_data.js (window.JL_DATA), jelly_map.jpg (최근 주간보고의 분포도 쪽, 원본 그대로)
"""
import io, json, os, re, sys, time
from datetime import datetime, timedelta

import requests

KEY = os.environ.get("NIFS_API_KEY", "").strip()
BASE = "https://www.nifs.go.kr/OpenAPI_json"
UA = {"User-Agent": "Mozilla/5.0 (compatible; suon-dashboard)"}
CACHE = "jelly_cache.json"
PARSER_VER = 4              # 읽는 방식을 바꾸면 올림 (보관본을 다시 읽음)
DAYS = 400                  # 최근 며칠 치 목록을 볼지
PROV = {"전남광주통합특별시": "전남", "전남광주특별시": "전남", "부산광역시": "부산", "울산광역시": "울산", "인천광역시": "인천", "전남광주특별시": "전남", "전남광주": "전남", "전라남도": "전남",
        "전라북도": "전북", "전북특별자치도": "전북", "경상남도": "경남", "경상북도": "경북", "강원특별자치도": "강원", "강원도": "강원",
        "제주특별자치도": "제주", "충청남도": "충남", "경기도": "경기"}
REGIONS = ["인천", "경기", "충남", "전북", "전남", "경남", "부산", "울산", "경북", "강원", "제주"]


# ── OpenAPI ──
def call(**params):
    err = None
    for _ in range(3):
        try:
            r = requests.get(BASE, params={"key": KEY, **params}, headers=UA, timeout=30)
            r.encoding = "utf-8"
            return r.json()
        except Exception as e:
            err = e
            time.sleep(3)
    raise RuntimeError(f"요청 실패: {params.get('id')} {type(err).__name__}")


def items(node, key):
    """응답 안에서 key 이름의 항목(dict)을 모두 찾음"""
    out = []
    def walk(n, k):
        if isinstance(n, dict):
            if k == key:
                out.append(n)
            for kk, v in n.items():
                walk(v, kk)
        elif isinstance(n, list):
            for x in n:
                walk(x, k)
    walk(node, None)
    return out


def clean(v):
    s = str(v or "")
    s = re.sub(r"<br\s*/?>|</p>", "\n", s, flags=re.I)
    s = re.sub(r"<[^>]+>", "", s)
    for a, b in (("&nbsp;", " "), ("&lt;", "<"), ("&gt;", ">"), ("&amp;", "&"), ("\r", "")):
        s = s.replace(a, b)
    s = re.sub(r"[ \t\u3000]+", " ", s)
    return re.sub(r"\n\s*\n+", "\n", s).strip()


def ymd(s):
    s = re.sub(r"\D", "", str(s or ""))
    return f"{s[:4]}-{s[4:6]}-{s[6:8]}" if len(s) >= 8 else ""


# ── 속보(특보) 읽기 ──
def area_name(s):
    s = re.sub(r"\s+", " ", s).strip(" ,.·")
    if "부산" in s or "울산" in s:
        return "부산·울산 앞바다"
    return re.sub(r"^(및|그리고)\s*", "", s)


def title_level(title):
    if "해제" in title:
        return "해제"
    if "경보" in title:
        return "경보"
    if re.search(r"(?<!예비)주의보", title):
        return "주의보"
    return "예비주의보"


def parse_flash(title, text):
    """특보 발표·해제 글 → [[단계, 해역, 해파리]]"""
    body = text
    m = re.search(r"□[^\n]*해역[^\n]*\n", text)
    if m:
        body = text[m.end():]
    t_lv = title_level(title)
    out = []
    for line in body.split("\n"):
        line = line.strip()
        if not line.startswith("○"):
            continue
        line = line.lstrip("○ ").strip()
        lv = t_lv
        if re.search(r"[:：]", line):
            pre, line = re.split(r"[:：]", line, 1)
            if "해제" in pre:
                lv = "해제"
            elif "예비주의보" in pre:
                lv = "예비주의보"
            elif "주의보" in pre:
                lv = "주의보"
            elif "경보" in pre:
                lv = "경보"
        line = re.sub(r"부산\s*[,_·ㆍ]\s*울산", "부산·울산", line)
        for mm in re.finditer(r"([가-힣·]+(?:\s+[가-힣·]+)*?\s*앞바다)\s*(?:\(([^)]*)\))?", line):
            out.append([lv, area_name(mm.group(1)), (mm.group(2) or "").strip()])
    return out


# ── 주간보고 PDF 읽기 ──
def num(s):
    s = str(s or "").strip()
    if not s or s in ("-", "－", "—"):
        return None
    m = re.search(r"\d+(?:\.\d+)?", s)
    return float(m.group()) if m else None


def site_name(s):
    s = re.sub(r"\s+", " ", s).strip()
    for a, b in PROV.items():
        if s.startswith(a + " "):
            return b + s[len(a):]
    return s


def parse_weekly(texts, tables):
    """texts: 쪽별 글자, tables: 쪽별 표 목록 (pdfplumber)"""
    full = "\n".join(texts)
    r = {}
    m = re.search(r"(\d{4}\.\s*\d{1,2}\.\s*\d{1,2}\.?)\s*~\s*(\d{4}\.\s*\d{1,2}\.\s*\d{1,2}\.?|\d{1,2}\.\s*\d{1,2}\.?)", full)
    r["period"] = re.sub(r"\s+", "", m.group(0)) if m else ""
    # 요약 (◇ 대량출현해파리 / ◇ 독성해파리)
    summ = []
    p1 = texts[0] if texts else ""
    cur = None
    for ln in p1.split("\n"):
        t = ln.strip()
        if t.startswith("◇"):
            cur = {"h": t.lstrip("◇ ").strip(), "t": []}; summ.append(cur)
        elif cur is not None and (t.startswith("■") or t.startswith("종류")):
            cur = None
        elif cur is not None and t.startswith("-"):
            cur["t"].append(t.lstrip("- ").strip())
        elif cur is not None and t and cur["t"] and cur["t"][-1].rstrip().endswith(("/", ",", "·")):
            cur["t"][-1] = cur["t"][-1].rstrip() + " " + t
    r["summary"] = summ
    # 종류별 표
    sp = []
    hdr = None
    for pg in tables[:3]:
        for tb in pg:
            if tb and len(tb[0]) != len(hdr or []) and not any("종류" in str(c or "") for r in tb[:3] for c in r):
                hdr_ok = False
            else:
                hdr_ok = True
            for row in tb:
                cells = [re.sub(r"\s+", "", str(c or "")) for c in row]
                if "종류" in cells and any("출현율" in c or "출현률" in c for c in cells):
                    hdr = cells
                    continue
                if hdr is None or not hdr_ok or not row or not row[0]:
                    continue
                def g(key):
                    j = next((j for j, c in enumerate(hdr) if key in c), None)
                    return str(row[j] or "") if j is not None and j < len(row) else ""
                name = re.sub(r"\s+", "", str(row[0]))
                if not name.endswith("해파리"):
                    continue
                seas, sites, cur = [], [], None
                for ln in g("출현해역").split("\n"):
                    ln = ln.strip()
                    if ln.startswith("◎"):
                        seas.append(ln.lstrip("◎ ").replace("출현", "").strip())
                    elif ln.startswith("○"):
                        cur = {"d": re.sub(r"출현\s*해역", "", ln.lstrip("○ ")).strip(), "s": []}
                        sites.append(cur)
                    elif ln.startswith("-"):
                        if cur is None:
                            cur = {"d": "", "s": []}; sites.append(cur)
                        cur["s"].extend([site_name(x) for x in re.split(r"[,，]", ln.lstrip("- ")) if x.strip()])
                    elif ln and cur is not None and cur["s"] and not re.search(r"(시|군|구)$", cur["s"][-1]):
                        cur["s"][-1] = site_name(cur["s"][-1] + " " + ln)
                rc = g("출현율") or g("출현률")
                rate = []
                for mm in re.finditer(r"(\d+(?:\.\d+)?\s*%\s*미만|\d+(?:\.\d+)?\s*%|-)\s*\((\d{1,2}/\d{1,2})\)", rc):
                    v = mm.group(1)
                    rate.append([mm.group(2), 0.0 if "미만" in v else (None if v == "-" else float(re.sub(r"[^\d.]", "", v)))])
                if any(x["name"] == name for x in sp):
                    continue
                sites = [x for x in sites if x["s"]]
                sp.append({"name": name, "tox": re.sub(r"\s+", "", g("독성")), "seas": seas, "sites": sites, "rate": rate})
    r["species"] = sp
    # 웹 신고, 조치사항, 금후전망
    m = re.search(r"웹\s*\(web\)\s*신고\s*\(([^)]*)\)\s*총\s*:?\s*(\d+)\s*건", full)
    r["web"] = {"p": m.group(1), "n": int(m.group(2))} if m else None
    def sect(a):
        m = re.search(a + r"[^\n]*\n(.*?)(?=\n\s*□|\n-\s*\d+\s*-|\n【|$)", full, re.S)
        if not m:
            return ""
        return re.sub(r"\n(?![○\-])", " ", m.group(1).strip())
    r["act"] = sect(r"□\s*조치\s*사항")
    r["outlook"] = sect(r"□\s*금후\s*전망")
    # 지역별 출현율 표
    reg = {}
    for pg in tables:
        for tb in pg:
            if not tb or not any("노무라" in str(c or "") for c in tb[0]):
                continue
            hd = [str(c or "") for c in tb[0]]
            ci = {k: next((j for j, c in enumerate(hd) if w in c), None) for k, w in (("nom", "노무라"), ("bor", "보름달물"), ("etc", "기타"))}
            for row in tb[1:]:
                nm = re.sub(r"\s+", "", str(row[0] or ""))
                key = next((x for x in REGIONS if nm.startswith(x)), None)
                if key:
                    reg[key] = [num(row[ci[k]]) if ci[k] is not None and ci[k] < len(row) else None for k in ("nom", "bor", "etc")]
    r["region"] = reg
    return r


def read_pdf(url, want_map=False):
    import pdfplumber
    pdf = requests.get(url, headers=UA, timeout=90).content
    texts, tables, map_page = [], [], None
    with pdfplumber.open(io.BytesIO(pdf)) as doc:
        for i, pg in enumerate(doc.pages):
            t = pg.extract_text() or ""
            texts.append(t)
            tables.append(pg.extract_tables() or [])
            if map_page is None and "분포도" in t and "붙임" in t:
                map_page = i
        if want_map and map_page is not None:
            im = doc.pages[map_page].to_image(resolution=110).original.convert("RGB")
            im.save("jelly_map.jpg", "JPEG", quality=72, optimize=True)
    return texts, tables, map_page is not None


# ── 특보 발표문 PDF: 발표 시군 범위 + 그림 쪽 ──
PROV_RE = "|".join(sorted(list(PROV) + ["경남", "전남", "전북", "경북", "충남", "강원", "제주", "부산", "울산", "인천", "경기"], key=len, reverse=True))


def flash_sgg(text):
    """'- 경상남도 고성군, 통영시' 같은 줄 → {'경남': ['경남 고성군', ...]} ('*' 는 그 시도 전체)"""
    out = {}
    head = text.split("출현량")[0]
    for ln in head.split("\n"):
        ln = ln.strip()
        if not ln.startswith("-"):
            continue
        parts = re.split(r"(" + PROV_RE + r")", ln)
        for i in range(1, len(parts), 2):
            pv = PROV.get(parts[i], parts[i])
            seg = parts[i + 1] if i + 1 < len(parts) else ""
            seg = seg.split(":")[0]
            names = re.findall(r"([가-힣]{1,4}(?:시|군|구))(?![가-힣])", seg)
            lst = out.setdefault(pv, [])
            if "포함" in seg or not names and "인근" not in seg and "일대" not in seg:
                lst.append("*")
            for n in names:
                if n.endswith("특별시") or n.endswith("광역시"):
                    continue
                full = pv + " " + n
                if full not in lst:
                    lst.append(full)
    return {k: v for k, v in out.items() if v}


def read_flash_pdf(url, sid):
    import pdfplumber
    pdf = requests.get(url, headers=UA, timeout=90).content
    os.makedirs("jelly_flash", exist_ok=True)
    pics, texts = [], []
    with pdfplumber.open(io.BytesIO(pdf)) as doc:
        for i, pg in enumerate(doc.pages):
            t = pg.extract_text() or ""
            texts.append(t)
            if i == 0 or not pg.images:
                continue
            if not (("해역" in t and ("발표" in t or "참고" in t)) or "출현" in t or "분포" in t):
                continue
            caps = re.findall(r"<([^<>\n]{3,40})>", t)
            cap = caps[0] if caps else t.strip().split("\n")[0][:40]
            if "참고" in t and "해역" in t:
                cap = "특보 발표 해역 (광역해역)"
            f = f"jelly_flash/{sid}_{i}.jpg"
            pg.to_image(resolution=100).original.convert("RGB").save(f, "JPEG", quality=68, optimize=True)
            pics.append({"f": f, "cap": cap.strip()})
    body = "\n".join(texts[1:3]) if len(texts) > 1 else "\n".join(texts)
    return {"sgg": flash_sgg(body), "pics": pics}


def main():
    if not KEY:
        sys.exit("NIFS_API_KEY 가 없습니다. 저장소 Settings > Secrets 에 넣어 주세요.")
    today = datetime.utcnow() + timedelta(hours=9)
    lst = call(id="jellyList", sdate=(today - timedelta(days=DAYS)).strftime("%Y%m%d"), edate=today.strftime("%Y%m%d"))
    rows, seen = [], set()
    for it in items(lst, "item"):
        k = str(it.get("board_idx") or "")
        if k and k not in seen:
            seen.add(k); rows.append(it)
    rows.sort(key=lambda it: (re.sub(r"\D", "", str(it.get("inpt_date", ""))), str(it.get("board_idx"))), reverse=True)
    print("목록:", len(rows), "건")

    try:
        cache = json.load(open(CACHE, encoding="utf-8"))
    except Exception:
        cache = {}
    if cache.get("_v") != PARSER_VER:
        cache = {"_v": PARSER_VER}

    weekly, flash = [], []
    first_weekly = True
    for it in rows:
        sid, title, date = str(it["board_idx"]), clean(it.get("board_subject")), ymd(it.get("inpt_date"))
        is_week = str(it.get("gbn")) == "0"
        c = cache.get(sid)
        need_map = is_week and first_weekly and (cache.get("_map") != sid or not os.path.exists("jelly_map.jpg"))
        if c is None or need_map:
            d = call(id="jellyDetail", srcode=sid)
            it1 = (items(d, "item") or [{}])[0]
            files = [x.get("board_file") for x in items(d, "item2") if x.get("board_file")]
            c = {"file": files[0] if files else "", "text": clean(it1.get("board_context"))[:3000]}
            if is_week and c["file"]:
                try:
                    texts, tables, has_map = read_pdf(c["file"], want_map=first_weekly)
                    c["w"] = parse_weekly(texts, tables)
                    if first_weekly and has_map:
                        cache["_map"] = sid
                except Exception as e:
                    print("PDF 읽기 실패:", title, type(e).__name__, e)
                    c["w"] = None
            cache[sid] = c
            time.sleep(0.4)
        if not is_week and c.get("file") and c.get("fv") != 1:
            try:
                c.update(read_flash_pdf(c["file"], sid)); c["fv"] = 1
            except Exception as e:
                print("특보 PDF 읽기 실패:", title, type(e).__name__, e)
        if is_week:
            first_weekly = False
            m = re.search(r"(\d+)\s*(?:회차|호)", title)
            weekly.append({"id": sid, "title": title, "date": date, "no": int(m.group(1)) if m else None,
                           "pdf": c.get("file", ""), **(c.get("w") or {})})
        else:
            flash.append({"id": sid, "title": title, "date": date, "file": c.get("file", ""),
                          "sgg": c.get("sgg") or {}, "pics": c.get("pics") or [],
                          "ev": parse_flash(title, c.get("text", "")), "text": c.get("text", "")})

    # 특보 상태 (발표·해제를 날짜순으로 반영)
    state = {}
    for f in sorted(flash, key=lambda x: (x["date"], x["id"])):
        for lv, area, sp in f["ev"]:
            if lv == "해제":
                state.pop(area, None)
            else:
                state[area] = {"lv": lv, "sp": sp, "since": f["date"]}

    data = {"up": today.strftime("%Y-%m-%d %H:%M"), "weekly": weekly, "flash": flash, "state": state,
            "map_of": cache.get("_map", "")}
    def scrub(t):
        return t.replace(KEY, "***") if len(KEY) >= 8 else t
    with open("jelly_data.js", "w", encoding="utf-8") as f:
        f.write(scrub("window.JL_DATA=" + json.dumps(data, ensure_ascii=False, separators=(",", ":")) + ";"))
    with open(CACHE, "w", encoding="utf-8") as f:
        f.write(scrub(json.dumps(cache, ensure_ascii=False, separators=(",", ":"))))
    print("주간보고", len(weekly), "건 / 속보", len(flash), "건 / 현재 특보", len(state), "곳")


if __name__ == "__main__":
    main()
