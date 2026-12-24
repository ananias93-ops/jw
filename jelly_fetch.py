# -*- coding: utf-8 -*-
"""해파리 정보 수집 (국립수산과학원 OpenAPI)

- 인증키는 저장소 Secrets 의 NIFS_API_KEY 에서 읽음 (파일에 적지 않음)
- 결과: jelly_data.js  (window.JL_DATA = {...})
        jelly_raw.json (구조 확인용 — 최근 보고 1건 원본, 인증키 없음)
"""
import json, os, re, sys, time
from datetime import datetime, timedelta

import requests

KEY = os.environ.get("NIFS_API_KEY", "").strip()
BASE = "https://www.nifs.go.kr/OpenAPI_json"
UA = {"User-Agent": "Mozilla/5.0 (compatible; suon-dashboard)"}
REGIONS = {"01": "인천", "02": "경기", "03": "충남", "04": "전북", "05": "전남(서해)", "06": "전남(남해)",
           "07": "경남", "08": "부산", "09": "울산", "10": "경북", "11": "강원", "12": "제주"}
TOX = {"1": "유해성", "2": "무해성", "3": "약독성", "4": "강독성", "5": "무독성"}
KEEP_WEEKLY = 12      # 주간보고 최근 몇 회차까지
KEEP_FLASH = 15       # 속보(특보 발표 등) 최근 몇 건까지


def call(**params):
    p = {"key": KEY, **params}
    for i in range(3):
        try:
            r = requests.get(BASE, params=p, headers=UA, timeout=30)
            r.encoding = "utf-8"
            return r.json()
        except Exception as e:
            err = e
            time.sleep(3)
    raise RuntimeError(f"요청 실패: {params.get('id')} {type(err).__name__}")


def header(j):
    h = j.get("header") or {}
    return str(h.get("resultCode", "")), str(h.get("resultMsg", ""))


def items(node, key=None):
    """응답 안에서 dict 목록을 찾아 돌려줌 (구조가 item / items.item / 단일 dict 등 어느 것이든)"""
    out = []
    def walk(n, k):
        if isinstance(n, list):
            if n and all(isinstance(x, dict) for x in n):
                out.append((k, n))
            for x in n:
                walk(x, "__inlist__")
        elif isinstance(n, dict):
            scalar = [v for v in n.values() if not isinstance(v, (dict, list))]
            if k in ("item", "Item", "item2", "Item2") and scalar:
                out.append((k, [n]))
            for kk, v in n.items():
                walk(v, kk)
    walk(node, None)
    if key is None:
        return out
    return [x for k, lst in out if (k or "").lower() == key.lower() for x in lst]


def num(v):
    if v is None:
        return None
    m = re.search(r"-?\d+(?:\.\d+)?", str(v))
    return float(m.group()) if m else None


def clean(v):
    if v is None:
        return ""
    s = str(v)
    s = re.sub(r"<br\s*/?>", "\n", s, flags=re.I)
    s = re.sub(r"<[^>]+>", "", s)
    s = s.replace("&nbsp;", " ").replace("&lt;", "<").replace("&gt;", ">").replace("&amp;", "&")
    return re.sub(r"[ \t]+\n", "\n", s).strip()


def ymd(s):
    s = re.sub(r"\D", "", str(s or ""))
    return f"{s[:4]}-{s[4:6]}-{s[6:8]}" if len(s) >= 8 else ""


def main():
    if not KEY:
        sys.exit("NIFS_API_KEY 가 없습니다. 저장소 Settings > Secrets 에 넣어 주세요.")
    today = datetime.utcnow() + timedelta(hours=9)
    lst = call(id="jellyList", sdate=(today - timedelta(days=400)).strftime("%Y%m%d"), edate=today.strftime("%Y%m%d"))
    code, msg = header(lst)
    print("jellyList:", code, msg)
    if code not in ("00", "0", "") and not items(lst):
        sys.exit(f"목록 요청 실패: {code} {msg}")

    rows = []
    for _, group in items(lst):
        for it in group:
            if "board_idx" in it or "board_subject" in it:
                rows.append(it)
    seen, uniq = set(), []
    for it in rows:
        k = str(it.get("board_idx"))
        if k not in seen:
            seen.add(k); uniq.append(it)
    uniq.sort(key=lambda it: (re.sub(r"\D", "", str(it.get("inpt_date", ""))), str(it.get("board_idx"))), reverse=True)
    print("목록 건수:", len(uniq))

    weekly_list = [it for it in uniq if str(it.get("gbn")) == "0"][:KEEP_WEEKLY]
    flash_list = [it for it in uniq if str(it.get("gbn")) == "1"][:KEEP_FLASH]

    raw_sample = {"list_first": uniq[:3]}
    weekly = []
    for n, it in enumerate(weekly_list):
        d = call(id="jellyDetail2", srcode=str(it.get("board_idx")))
        if n == 0:
            raw_sample["weekly_detail"] = d
        main_items = items(d, "item") or [x for _, g in items(d) for x in g if "rdate" in x][:1]
        file_url = ""
        if not main_items:  # 상세 칸이 비어 있으면(최근 보고는 PDF만 올림) 첨부 PDF 주소라도 받음
            d1 = call(id="jellyDetail", srcode=str(it.get("board_idx")))
            fl = [x.get("board_file") for x in items(d1, "item2") if x.get("board_file")]
            file_url = fl[0] if fl else ""
            if n == 0 and file_url and os.environ.get("JELLY_PDF_SAMPLE"):
                try:
                    import pdfplumber, io
                    pdf = requests.get(file_url, headers=UA, timeout=60).content
                    with pdfplumber.open(io.BytesIO(pdf)) as doc:
                        txt = "\n\n=== PAGE ===\n".join((pg.extract_text() or "") for pg in doc.pages)
                        tbl = [pg.extract_tables() for pg in doc.pages]
                    with open("jelly_pdf_sample.txt", "w", encoding="utf-8") as f:
                        f.write(txt + "\n\n=== TABLES ===\n" + json.dumps(tbl, ensure_ascii=False))
                    print("PDF 쪽수:", len(tbl))
                except Exception as e:
                    print("PDF 읽기 실패:", type(e).__name__, e)
        sp_items = items(d, "item2")
        m = main_items[0] if main_items else {}
        reg = {}
        for c, name in REGIONS.items():
            vals = {sp: num(m.get(f"{sp}_ratio_{c}")) for sp in ("nom", "bor", "etc")}
            if any(v is not None for v in vals.values()):
                reg[name] = vals
        week = {}
        for sp in ("nom", "bor", "etc"):
            seq = []
            for i in ("01", "02", "03"):
                v = num(m.get(f"week_{sp}_{i}"))
                dt = clean(m.get(f"week_{sp}_dt_{i}"))
                if v is not None or dt:
                    seq.append([dt, v])
            week[sp] = seq
        species = []
        for s in sp_items:
            if not (s.get("jf_name") or s.get("news_desc")):
                continue
            species.append({"name": clean(s.get("jf_name")), "area": clean(s.get("news_desc")),
                            "temp": clean(s.get("wtr_tmp_desc")), "tox": TOX.get(str(s.get("jf_kbn")), clean(s.get("jf_kbn")))})
        weekly.append({
            "id": str(it.get("board_idx")), "title": clean(it.get("board_subject")), "date": ymd(it.get("inpt_date")),
            "rdate": clean(m.get("rdate")), "note": clean(m.get("news_etc")),
            "act": clean(m.get("news_desc_01")), "coop": clean(m.get("news_desc_02")), "outlook": clean(m.get("news_desc_03")),
            "nomRate": clean(m.get("news_nom_nam")), "borRate": clean(m.get("news_bor_nam")),
            "picDesc": clean(m.get("news_pic_desc")), "pic": clean(m.get("news_pic_nam")),
            "track": clean(m.get("news_track")), "trackDesc": clean(m.get("news_track_desc")),
            "pdf": clean(m.get("pdf_nam")) or file_url, "xlsx": clean(m.get("xlsx_nam")), "region": reg, "week": week, "species": species,
        })
        time.sleep(0.5)

    flashes = []
    for n, it in enumerate(flash_list):
        d = call(id="jellyDetail", srcode=str(it.get("board_idx")))
        if n == 0:
            raw_sample["flash_detail"] = d
        m = (items(d, "item") or [{}])[0]
        files = [x.get("board_file") for x in items(d, "item2") if x.get("board_file")]
        flashes.append({"file": files[0] if files else "","id": str(it.get("board_idx")), "title": clean(it.get("board_subject")),
                        "date": ymd(it.get("inpt_date")), "writer": clean(it.get("board_writer")),
                        "text": clean(m.get("board_context"))[:4000]})
        time.sleep(0.5)

    def scrub(t):  # 혹시 응답에 인증키가 섞여 있으면 지움
        return t.replace(KEY, "***") if len(KEY) >= 8 else t
    data = {"up": today.strftime("%Y-%m-%d %H:%M"), "weekly": weekly, "flash": flashes}
    with open("jelly_data.js", "w", encoding="utf-8") as f:
        f.write(scrub("window.JL_DATA=" + json.dumps(data, ensure_ascii=False, separators=(",", ":")) + ";"))
    with open("jelly_raw.json", "w", encoding="utf-8") as f:
        f.write(scrub(json.dumps(raw_sample, ensure_ascii=False, indent=1)))
    print("주간보고", len(weekly), "건 / 속보", len(flashes), "건 저장")


if __name__ == "__main__":
    main()
