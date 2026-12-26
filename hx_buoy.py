# -*- coding: utf-8 -*-
"""
빈산소(용존산소) 실시간 관측소 18곳 자료 수집
- 출처: 국립수산과학원 수온정보서비스 관측소 화면 (www.nifs.go.kr/nts/buoy_info.do)
  (수과원 OpenAPI의 실시간 관측 API는 수온만 제공해서 화면을 읽음)
- 결과: hx_buoy.js  (window.HX_BUOY = {up, off, st:[{c,n,a,b,t,off,L:[[층, 수심, 값, 상태]]}]})
- 매시간 수온 대시보드 갱신(hourly.yml)에서 함께 실행. 실패해도 수온 갱신에는 영향 없음.
"""
import json, re, sys, time
from datetime import datetime
import requests
from bs4 import BeautifulSoup

URL = "https://www.nifs.go.kr/nts/buoy_info.do"
# 관측소 코드, 이름, 위도, 경도 (수온정보서비스 '지도에서 찾기'의 표시 위치)
STATIONS = [
    ("AI51", "자란1", 34.9189, 128.2586), ("AI52", "고성1", 34.9281, 128.3145),
    ("AI53", "진동1", 35.0872, 128.4803), ("AI54", "진동2", 35.0896, 128.5494),
    ("AI56", "자란3", 34.9082, 128.2209), ("AI57", "가막1", 34.7339, 127.6713),
    ("AI58", "가막2", 34.7175, 127.6509), ("AI59", "당동1", 34.9877, 128.4469),
    ("AI60", "원문1", 34.9385, 128.4447), ("AI61", "가조1", 34.9837, 128.5387),
    ("AI62", "마산1", 35.1906, 128.5686), ("AI63", "북신1", 34.8663, 128.3833),
    ("AI64", "거제1", 34.8205, 128.5727), ("AI65", "당항1", 35.0533, 128.4890),
    ("AI67", "심리1", 35.0577, 128.6129), ("AI68", "칠천2", 35.0059, 128.6172),
    ("AI69", "남해강진1", 34.9107, 127.9436), ("AI70", "남해강진2", 34.8836, 127.9616),
]
LAYER_NAMES = ["표층", "중층", "저층"]
HEADERS = {"User-Agent": "Mozilla/5.0 (jw water-temperature dashboard; hourly)"}


def parse(html):
    """관측소 화면 HTML → (기준시각 'YYYY-MM-DD HH:MM' 또는 None, 미운영 여부, 층 목록)"""
    soup = BeautifulSoup(html, "html.parser")
    t = None
    tm = soup.select_one(".location-info .time")
    if tm:
        m = re.search(r"(\d{4})\s*년\s*(\d{1,2})\s*월\s*(\d{1,2})\s*일\s*(\d{1,2}):(\d{2})", tm.get_text(" ", strip=True))
        if m:
            y, mo, d, hh, mm = map(int, m.groups())
            t = f"{y:04d}-{mo:02d}-{d:02d} {hh:02d}:{mm:02d}"
    layers = []
    wraps = soup.select(".temperature.info .temperature-wrap") or soup.select(".temperature-wrap")
    all_empty = bool(wraps)
    for i, w in enumerate(wraps[:3]):
        cls = w.get("class") or []
        if "empty" not in cls:
            all_empty = False
        tit = w.select_one(".l-cont .tit")
        name = (tit.get_text(strip=True) if tit else "") or (LAYER_NAMES[i] if i < 3 else f"{i+1}층")
        num = w.select_one(".l-cont .num")
        txt = num.get_text(" ", strip=True) if num else ""
        txt = txt.replace("mg/L", "").strip()
        v = None
        flag = ""
        if re.fullmatch(r"-?\d+(?:\.\d+)?", txt):
            v = float(txt)
        else:
            flag = txt or "자료 없음"
        unit = w.select_one(".r-cont .unit")
        depth = unit.get_text(strip=True) if unit else ""
        layers.append([name, depth, v, flag])
    page_text = soup.get_text(" ", strip=True)
    off = ("미운영" in page_text) and all_empty
    if off:  # 미운영 기간에는 값이 0으로 나와서 비움
        for L in layers:
            if L[2] is not None:
                L[2] = None
                L[3] = "미운영"
    return t, off, layers


def main():
    out = []
    ok = 0
    for code, name, lat, lng in STATIONS:
        rec = {"c": code, "n": name, "a": lat, "b": lng, "t": None, "off": True, "L": []}
        try:
            r = requests.get(URL, params={"loc_code": code}, headers=HEADERS, timeout=25)
            r.raise_for_status()
            r.encoding = r.apparent_encoding or "utf-8"
            t, off, layers = parse(r.text)
            rec.update(t=t, off=off, L=layers)
            ok += 1
        except Exception as e:
            rec["err"] = type(e).__name__
            print(f"[!!] {code} {name}: {e}", file=sys.stderr)
        out.append(rec)
        time.sleep(0.6)
    if ok == 0:
        print("[!!] 빈산소 관측소를 하나도 못 읽음 — 이전 자료 유지", file=sys.stderr)
        sys.exit(1)
    data = {"up": datetime.now().strftime("%Y-%m-%d %H:%M"),
            "off": all(s["off"] for s in out), "st": out}
    with open("hx_buoy.js", "w", encoding="utf-8") as f:
        f.write("window.HX_BUOY=" + json.dumps(data, ensure_ascii=False, separators=(",", ":")) + ";")
    print(f"빈산소 관측소 {ok}/{len(STATIONS)}곳 읽음, 미운영={data['off']}")


if __name__ == "__main__":
    main()
