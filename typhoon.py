# -*- coding: utf-8 -*-
"""기상청_태풍정보 조회서비스(공공데이터포털)에서 태풍의 현재 위치와 예상 경로를 받아 typhoon.js 로 저장합니다.
- 인증키는 환경변수 KMA_API_KEY (저장소 Secrets). 화면 기록에 주소나 인증키가 남지 않게 오류는 종류만 적습니다.
- 최근 3일 통보문에서 태풍별 마지막 통보문을 쓰고, 마지막 통보 뒤 24시간이 지난 태풍은 뺍니다. 없으면 빈 목록을 저장합니다.
- 시험: python typhoon.py --sample 20260901 20260915 ...  (자료가 있는 첫 날짜를 typhoon_sample.js 로 저장)
"""
import json, os, sys, time
from datetime import datetime, timedelta, timezone
from urllib.parse import unquote

import requests

HERE = os.path.dirname(os.path.abspath(__file__))
KST = timezone(timedelta(hours=9))
BASE = "https://apis.data.go.kr/1360000/TyphoonInfoService/"
KEY = unquote(os.environ.get("KMA_API_KEY", "").strip())


def call(op, **q):
    """항목 목록. 자료가 없으면 빈 목록"""
    msg = ""
    for i in range(3):
        try:
            r = requests.get(BASE + op, params={"serviceKey": KEY, "pageNo": 1, "numOfRows": 100, "dataType": "JSON", **q}, timeout=30)
        except requests.RequestException as e:
            msg = type(e).__name__
        else:
            try:
                d = r.json()["response"]
                code = d["header"]["resultCode"]
                if code == "03":
                    return []
                if code == "00":
                    it = d["body"]["items"]
                    it = it.get("item", []) if isinstance(it, dict) else []
                    return it if isinstance(it, list) else [it]
                raise RuntimeError(f"{op}: 결과코드 {code} {d['header'].get('resultMsg', '')}")
            except (ValueError, KeyError, TypeError):
                msg = f"HTTP {r.status_code} " + r.text[:200].replace(KEY, "***").replace("\n", " ")
        time.sleep(3 * (i + 1))
    raise RuntimeError(f"{op}: {msg}")


def num(v):
    try:
        f = float(v)
        return f if f > -900 else None
    except (TypeError, ValueError):
        return None


def txt(v):
    v = str(v if v is not None else "").strip()
    return "" if v in ("-", "None", "null") else v


def point(r, a):
    """통보문과 예상 자료의 항목 이름이 달라 a 로 맞춤"""
    p = {k: num(r.get(n)) for k, n in a.items()}
    return p if p["lat"] and p["lon"] else None


NOW = {"lat": "typLat", "lon": "typLon", "ps": "typPs", "ws": "typWs", "sp": "typSp", "r15": "typ15", "r25": "typ25", "e15": "typ15er"}
FC = {"lat": "lat", "lon": "lon", "ps": "ps", "ws": "ws", "sp": "sp", "r15": "rad15", "r70": "radPr", "e15": "er15"}


def collect(day, now=None):
    """day 까지 3일 통보문으로 태풍 목록을 만듦"""
    rows = call("getTyphoonInfo", fromTmFc=(day - timedelta(days=2)).strftime("%Y%m%d"), toTmFc=day.strftime("%Y%m%d"))
    by = {}
    for r in rows:
        if point(r, NOW):
            by.setdefault(txt(r.get("typSeq")), []).append(r)
    out = []
    for seq, rs in by.items():
        rs.sort(key=lambda r: (txt(r.get("tmFc")), txt(r.get("typTm"))))
        last = rs[-1]
        tm = txt(last.get("tmFc"))
        if now and now - datetime.strptime(tm[:12], "%Y%m%d%H%M").replace(tzinfo=KST) > timedelta(hours=24):
            continue
        track = {txt(r.get("typTm"))[:12]: [num(r.get("typLat")), num(r.get("typLon"))] for r in rs}
        fc = []
        for r in call("getTyphoonFcst", tmFc=tm[:12], typSeq=seq):
            p = point(r, FC)
            if p:
                p.update(t=txt(r.get("tm"))[:12], dir=txt(r.get("dir")), d15=txt(r.get("ed15")), loc=txt(r.get("fcLocKo")))
                fc.append(p)
        p = point(last, NOW)
        p.update(t=txt(last.get("typTm"))[:12], dir=txt(last.get("typDir")), d15=txt(last.get("typ15ed")), loc=txt(last.get("typLoc")))
        out.append({"seq": seq, "name": txt(last.get("typName")), "en": txt(last.get("typEn")), "tm": tm[:12], "rem": txt(last.get("rem"))[:600],
                    "track": [[t, *v] for t, v in sorted(track.items())], "now": p, "fc": sorted(fc, key=lambda x: x["t"])})
    return out


def past_track(ty):
    """3일보다 앞선 경로는 전에 저장한 파일에서 이어받음"""
    try:
        old = json.loads(open(os.path.join(HERE, "typhoon.js"), encoding="utf-8").read().split("=", 1)[1].strip().rstrip(";"))
    except (OSError, ValueError, IndexError):
        return
    for t in ty:
        for o in old.get("ty", []):
            if (o["seq"], o["en"]) == (t["seq"], t["en"]):
                m = {x[0]: x for x in o["track"] + t["track"]}
                t["track"] = [m[k] for k in sorted(m)]


def save(name, ty, now):
    d = {"up": now.strftime("%Y-%m-%d %H:%M"), "ty": ty}
    p = os.path.join(HERE, name)
    with open(p + ".tmp", "w", encoding="utf-8") as fp:
        fp.write("window.TYPHOON=" + json.dumps(d, ensure_ascii=False, separators=(",", ":")) + ";\n")
    os.replace(p + ".tmp", p)


def main():
    if not KEY:
        sys.exit("KMA_API_KEY 가 없습니다")
    now = datetime.now(KST)
    if "--sample" in sys.argv:
        print("오늘 조회 정상, 최근 3일 통보문", len(call("getTyphoonInfo", fromTmFc=(now - timedelta(days=2)).strftime("%Y%m%d"), toTmFc=now.strftime("%Y%m%d"))), "건")
        for a in sys.argv[sys.argv.index("--sample") + 1:]:
            try:
                ty = collect(datetime.strptime(a, "%Y%m%d"))
            except RuntimeError as e:
                print(a, e)
                continue
            print(a, "태풍", len(ty), "개", [(t["seq"], t["name"], len(t["track"]), len(t["fc"])) for t in ty])
            if any(t["fc"] for t in ty):
                save("typhoon_sample.js", ty, now)
                return
        return
    ty = collect(now, now)
    past_track(ty)
    save("typhoon.js", ty, now)
    print("태풍:", ", ".join(t["name"] for t in ty) or "현재 발효 중인 태풍 없음")


if __name__ == "__main__":
    main()
