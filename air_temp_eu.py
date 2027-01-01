# -*- coding: utf-8 -*-
"""연안 12개 지점의 유럽중기예보센터(ECMWF IFS 9km) 일 최고·최저기온과 강수량·눈 예보를 Open-Meteo에서 받아 air_temp_eu.js 로 저장합니다.
- 지난 7일은 관측이 아니라 모델이 계산한 값(phi, plo)이며, 화면에서는 흐린 선으로만 보여줍니다.
- 기상청이 강수량(mm)을 발표하지 않는 글피 이후를 채우려고 미국 기상청 GFS 모델의 강수량·눈도 함께 받습니다("us"). 이것만 실패하면 앞서 받은 값을 이어 씁니다.
- 인증키 없음. 출처 표시 필요(CC BY 4.0). 지점은 air_temp.py 의 STATIONS 를 그대로 씁니다.
- 기상청 자료(air_temp.js)와 같은 시간대(0시, 7시, 19시 이후 첫 실행)에만 새로 받습니다. --force 를 주면 바로 받습니다.
- 한 지점이라도 이상하면 파일을 바꾸지 않습니다. 이 파일이 없어도 기상청 화면은 그대로 나옵니다.
"""
import json, os, re, sys, time
from datetime import datetime, timedelta

import requests

from air_temp import KST, PAST, STATIONS, slot

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "air_temp_eu.js")
DAYS = 11


def get(url, **params):
    for i in range(3):
        try:
            r = requests.get(url, params=params, timeout=30)
            r.raise_for_status()
            return r.json()
        except (requests.RequestException, ValueError):
            if i == 2:
                raise
            time.sleep(3 * (i + 1))


def american(now):
    """미국 기상청 GFS 일 강수량(mm)·눈(cm), 오늘부터 DAYS일"""
    res = get("https://api.open-meteo.com/v1/forecast",
              latitude=",".join(str(s[2]) for s in STATIONS), longitude=",".join(str(s[3]) for s in STATIONS),
              daily="precipitation_sum,snowfall_sum", models="gfs_seamless", timezone="Asia/Seoul", forecast_days=DAYS)
    if len(res) != len(STATIONS):
        raise ValueError("지점 수가 다름")
    st = []
    for (name, _, lat, lon, _), r in zip(STATIONS, res):
        d = r["daily"]
        pr, sn = d["precipitation_sum"], d["snowfall_sum"]
        if d["time"] != [str(now.date() + timedelta(days=i)) for i in range(DAYS)] or abs(r["latitude"] - lat) > .3 or abs(r["longitude"] - lon) > .3:
            raise ValueError(f"{name}: 날짜나 위치가 다름")
        if None in pr[:DAYS - 1] or any(v is not None and not 0 <= v < 1500 for v in pr + sn):
            raise ValueError(f"{name}: 강수량 이상 {pr}")
        st.append({"n": name, "pr": pr, "sn": sn})
    return {"up": now.strftime("%Y-%m-%d %H:%M"), "today": str(now.date()), "st": st}


def main():
    now = datetime.now(KST)
    if "--force" not in sys.argv and os.path.exists(OUT):
        old = open(OUT, encoding="utf-8").read()
        m = re.search(r'"slot":"([^"]+)"', old)
        if m and m.group(1) == slot(now) and f'"us":{{"up":"{now:%Y-%m-%d}' in old:   # 오늘 받은 미국 값이 없으면 다시 받음
            print("유럽 기온: 이번 시간대 자료가 이미 있음")
            return
    res = get("https://api.open-meteo.com/v1/forecast",
              latitude=",".join(str(s[2]) for s in STATIONS), longitude=",".join(str(s[3]) for s in STATIONS),
              daily="temperature_2m_max,temperature_2m_min,precipitation_sum,snowfall_sum", models="ecmwf_ifs", timezone="Asia/Seoul", past_days=PAST, forecast_days=DAYS)
    if len(res) != len(STATIONS):
        raise ValueError("유럽 기온: 지점 수가 다름")
    want = [str(now.date() + timedelta(days=i)) for i in range(-PAST, DAYS)]
    st = []
    for (name, _, lat, lon, _), r in zip(STATIONS, res):
        d = r["daily"]
        hi, lo = d["temperature_2m_max"], d["temperature_2m_min"]
        if d["time"] != want or abs(r["latitude"] - lat) > .3 or abs(r["longitude"] - lon) > .3:
            raise ValueError(f"유럽 기온 {name}: 날짜나 위치가 다름")
        if any(a is None or b is None or a < b or a > 45 or b < -35 for a, b in zip(hi[:PAST + 10], lo[:PAST + 10])):
            raise ValueError(f"유럽 기온 {name}: 값 이상 {hi} {lo}")
        st.append({"n": name, "hi": hi[PAST:], "lo": lo[PAST:], "phi": hi[:PAST], "plo": lo[:PAST],
                   "pr": d["precipitation_sum"][:PAST + 10], "sn": d["snowfall_sum"][:PAST + 10]})
    data = {"up": now.strftime("%Y-%m-%d %H:%M"), "slot": slot(now), "today": want[PAST], "st": st}
    try:
        data["us"] = american(now)
    except (requests.RequestException, ValueError, KeyError, TypeError) as e:
        print("미국 강수량을 받지 못해 앞서 받은 값을 씀:", type(e).__name__, e)
        try:
            data["us"] = json.loads(open(OUT, encoding="utf-8").read().split("=", 1)[1].strip().rstrip(";"))["us"]
        except (OSError, ValueError, KeyError, IndexError):
            pass
    with open(OUT + ".tmp", "w", encoding="utf-8") as fp:
        fp.write("window.AIR_TEMP_EU=" + json.dumps(data, ensure_ascii=False, separators=(",", ":")) + ";\n")
    os.replace(OUT + ".tmp", OUT)
    print(f"유럽 기온: {len(st)}개 지점, {DAYS}일 저장")


if __name__ == "__main__":
    main()
