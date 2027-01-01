# -*- coding: utf-8 -*-
"""연안 12개 지점의 기온·강수(지난 7일 관측 + 앞으로 10일 예보)을 기상청 날씨누리에서 받아 air_temp.js 로 저장합니다.
- 관측: 날씨누리 과거관측 일별자료(관측소 1곳씩)의 일 최고·최저기온, 일강수량
- 강수 예보: 시간별 강수량·적설을 하루로 더함(모레까지). 그 뒤는 강수확률만 있음. "1mm 미만"은 0.5mm 로 셈
- 예보: 관측소에서 가장 가까운 읍면동의 일별 최고·최저기온(단기예보 + 중기예보)
- 매시간 불러도 되지만 실제로는 하루 세 번(0시, 7시, 19시 이후 첫 실행)만 새로 받습니다. --force 를 주면 바로 받습니다.
- 한 지점이라도 제대로 못 받으면 파일을 바꾸지 않고, 다음 실행 때 다시 시도합니다.
"""
import html, json, os, re, sys, time
from datetime import datetime, timedelta, timezone

import requests

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "air_temp.js")
KST = timezone(timedelta(hours=9))
BASE = "https://www.weather.go.kr/w/"
PAST = 7
# 이름, 관측소 번호, 관측소 위도, 경도, 예보 읍면동 코드
STATIONS = [
    ("부산", 159, 35.1047, 129.0320, "2611053000"),
    ("거제", 294, 34.8882, 128.6046, "4831057000"),
    ("남해", 295, 34.8166, 127.9264, "4884025000"),
    ("여수", 168, 34.7393, 127.7406, "1213051500"),
    ("고흥", 262, 34.6183, 127.2757, "1274025000"),
    ("완도", 170, 34.3959, 126.7018, "1285031000"),
    ("진도", 268, 34.4731, 126.2585, "1286025000"),
    ("영광", 252, 35.2837, 126.4778, "1283034000"),
    ("보령", 235, 36.3272, 126.5574, "4418052500"),
    ("인천", 112, 37.4777, 126.6249, "2812558000"),
    ("제주 서부", 185, 33.2938, 126.1628, "5011031000"),  # 고산 관측소, 한경면
    ("제주 동부", 188, 33.3868, 126.8802, "5013025900"),  # 성산 관측소, 성산읍
]
S = requests.Session()
S.headers["User-Agent"] = "Mozilla/5.0"


def text(path, **params):
    err = None
    for i in range(3):
        try:
            r = S.get(BASE + path, params=params, timeout=30)
            r.raise_for_status()
            r.encoding = "utf-8"
            return r.text
        except requests.RequestException as e:
            err = e
            time.sleep(3 * (i + 1))
    raise err


def plain(t):
    return re.sub(r"\s+", " ", html.unescape(re.sub(r"<[^>]+>", " ", t)))


def num(s):
    return float(s) if re.fullmatch(r"-?\d+(\.\d+)?", s or "") else None


def observed(stn, y, m):
    """{일: (최고, 최저, 강수량)}. 강수량 '-' 는 비가 오지 않은 날(0)"""
    t = text("weather/land/past-obs/obs-by-day.do", stn=stn, yy=y, mm=m, obs=1)
    if f'<option value="{stn}" selected="selected">' not in t:
        raise ValueError(f"관측 화면의 지점이 다름: {stn}")
    x = t[t.rfind("<table"):]
    x = plain(x[: x.find("</table>")]).split("토요일", 1)[1]
    out, days = {}, []
    pat = r"(\d+)일 |평균기온:(\S*) 최고기온:(\S*) 최저기온:(\S*)(?: 평균운량:(?:(?!평균기온).)*?일강수량: ?(-|[\d.]+)?)?"
    for g in re.finditer(pat, x):
        if g.group(1):
            if days and days[0] is None:
                days = []
            days.append(int(g.group(1)))
        else:
            if days and days[0] is not None:
                days = [None] + days
            if len(days) > 1:
                d = days.pop(1)
                out[d] = tuple(num(v.replace("℃", "")) for v in (g.group(3), g.group(4))) + (0.0 if g.group(5) == "-" else num(g.group(5)),)
    return out


def amount(v):
    """시간 강수량·적설 글자를 숫자로. 빈칸은 모름(None)"""
    if v is None or v == "":
        return None
    n = [float(x) for x in re.findall(r"\d+(?:\.\d+)?", v)]
    if not n:
        return 0.0          # '-', '빗방울', '눈날림'
    if v.startswith("~"):
        return n[0] / 2     # 1mm 미만, 0.5cm 미만
    return sum(n) / len(n)  # '3' 또는 '30~50'


def rain(raw):
    """{날짜: (강수량mm, 눈cm, 강수확률%)}. 못 읽으면 빈 값(기온은 그대로 씀)"""
    out = {}
    try:
        i = raw.index("rawDailyItems = ") + 16
        for d in json.JSONDecoder().raw_decode(raw[i:])[0]:
            if d.get("duplicated"):
                continue
            a = [[amount(x.get(k)) for x in d.get("items", [])] for k in ("pcp", "sno")]
            pr, sn = (round(sum(v), 1) if v and None not in v else None for v in a)
            pop = [int(p) for p in (d.get("popAmText"), d.get("popPmText"), *(x.get("pop") for x in d.get("items", []))) if str(p).isdigit()]
            out[d["date"]] = (pr, sn, max(pop) if pop else None)
    except (ValueError, KeyError, TypeError, AttributeError) as e:
        print("강수 예보를 읽지 못함:", type(e).__name__)
    return out


def forecast(code, today):
    """[(날짜, 최고, 최저)], 발표시각, 강수"""
    raw = text("wnuri-fct2021/main/digital-forecast.do", code=code, unit="m/s", hr1="Y")
    h = plain(raw)
    rows = re.findall(r"(\d+)일 \([^)]\)(?:(?!\d+일 \().)*?최저 : (-?\d+|-)(?:℃)? 최고 : (-?\d+|-)", h)
    out, d = [], today
    for dd, lo, hi in rows:
        while d.day != int(dd):
            d += timedelta(days=1)
            if (d - today).days > 15:
                raise ValueError("예보 날짜를 읽지 못함")
        out.append((d, num(hi), num(lo)))
        d += timedelta(days=1)
    pub = {k: v for k, v in re.findall(r"(?<!초)(단기예보|중기예보)\([^)]*\): (\d+\.\d+\.\(.\) \d+:\d+)", h)}
    return out, pub, rain(raw)


def slot(t):
    h = 0 if t.hour < 7 else 7 if t.hour < 19 else 19
    return t.strftime("%Y-%m-%d ") + f"{h:02d}"


def last_today(day):
    """앞서 저장한 파일이 같은 날짜 것이면 {지점: (오늘 최고, 오늘 최저, 오늘 강수량, 오늘 눈)}"""
    try:
        d = json.loads(open(OUT, encoding="utf-8").read().split("=", 1)[1].strip().rstrip(";"))
        return {s["n"]: tuple((s.get(k) or [None] * 99)[d["past"]] for k in ("hi", "lo", "pr", "sn")) for s in d["st"]} if d["today"] == day else {}
    except (OSError, ValueError, KeyError, IndexError):
        return {}


def main():
    now = datetime.now(KST)
    if "--force" not in sys.argv and os.path.exists(OUT):
        m = re.search(r'"slot":"([^"]+)"', open(OUT, encoding="utf-8").read())
        if m and m.group(1) == slot(now):
            print("기온: 이번 시간대 자료가 이미 있음")
            return
    today = now.date()
    past = [today - timedelta(days=i) for i in range(PAST, 0, -1)]
    prev = last_today(str(today))
    st, pub, ndays = [], {}, None
    for name, stn, lat, lon, code in STATIONS:
        obs = {ym: observed(stn, *ym) for ym in sorted({(d.year, d.month) for d in past})}
        o = [obs[(d.year, d.month)].get(d.day, (None, None, None)) for d in past]
        f, p, w = forecast(code, today)
        # 저녁에는 오늘 최고·최저 예보가 '-'로 바뀔 수 있어, 같은 날 앞서 받아 둔 값을 이어 씀
        if f and f[0][0] == today and None in f[0][1:]:
            old = prev.get(name, (None, None))[:2]
            f[0] = (today, *(v if v is not None else w for v, w in zip(f[0][1:], old)))
        f = [x for x in f if x[0] == today or (x[0] > today and x[1] is not None and x[2] is not None)]
        if sum(a is not None and b is not None for a, b, _ in o) < PAST - 1:
            raise ValueError(f"{name}: 관측값 부족 {o}")
        if len(f) < 5 or f[0][0] != today or any((f[i][0] - today).days != i for i in range(len(f))):
            raise ValueError(f"{name}: 예보 날짜 이상 {f}")
        hi, lo = [x[0] for x in o] + [x[1] for x in f], [x[1] for x in o] + [x[2] for x in f]
        if any(a is not None and b is not None and (a < b or a > 45 or b < -35) for a, b in zip(hi, lo)):
            raise ValueError(f"{name}: 기온값 이상 {hi} {lo}")
        wet = [w.get(str(x[0]), (None, None, None)) for x in f]
        # 오늘 예보는 남은 시간만 나오므로, 같은 날 앞서 받은 값이 더 크면 그 값을 씀
        old = prev.get(name, (None,) * 4)[2:]
        wet[0] = tuple(max((v for v in z if v is not None), default=None) for z in zip(wet[0][:2], old)) + (wet[0][2],) if len(old) == 2 else wet[0]
        pr = [x[2] for x in o] + [x[0] for x in wet]
        sn, pop = ([None] * PAST + [x[i] for x in wet] for i in (1, 2))
        pub = pub or p
        ndays = min(ndays or 99, len(f))
        st.append({"n": name, "s": stn, "lat": lat, "lon": lon, "hi": hi, "lo": lo, "pr": pr, "sn": sn, "pop": pop})
        time.sleep(0.3)
    for s in st:
        for k in ("hi", "lo", "pr", "sn", "pop"):
            s[k] = s[k][: PAST + ndays]
    data = {"up": now.strftime("%Y-%m-%d %H:%M"), "slot": slot(now), "start": str(past[0]), "today": str(today),
            "past": PAST, "short": pub.get("단기예보", ""), "mid": pub.get("중기예보", ""), "st": st}
    tmp = OUT + ".tmp"
    with open(tmp, "w", encoding="utf-8") as fp:
        fp.write("window.AIR_TEMP=" + json.dumps(data, ensure_ascii=False, separators=(",", ":")) + ";\n")
    os.replace(tmp, OUT)
    print(f"기온: {len(st)}개 지점, 관측 {PAST}일 + 예보 {ndays}일 저장")


if __name__ == "__main__":
    main()
