# -*- coding: utf-8 -*-
"""유럽중기예보센터(ECMWF) 공개 자료로 동아시아 기압선을 만들어 press.js 로 저장합니다. 하루 한 장(오전 9시), 지난 7일 + 앞으로 10일.
- s: 해면기압(hPa) 4hPa 간격 등압선. 1032hPa 이상을 고기압 세력으로 칠함(시베리아 고기압용)
- u: 500hPa 고도(gpm) 60gpm 간격 등고선. 5880gpm 이상을 고기압 세력으로 칠함(북태평양 고기압용)
- 지난 날은 그날 분석값, 앞으로는 가장 최근 예측. 인증키 없음, 출처 표시 필요(CC BY 4.0)
- 새 예측이 나왔을 때만 다시 만듭니다(하루 두 번). 실패하면 파일을 바꾸지 않습니다.
"""
import json, os, re, sys, time
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime, timedelta, timezone

import contourpy, eccodes, numpy as np, requests
from scipy.ndimage import gaussian_filter, maximum_filter, minimum_filter

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "press.js")
KST = timezone(timedelta(hours=9))
BASES = ("https://storage.googleapis.com/ecmwf-open-data", "https://data.ecmwf.int/forecasts")
PAST, AHEAD = 7, 10
LAT, LON = np.arange(78, -10.1, -.5), np.arange(55, 195.1, .5)   # 화면보다 넉넉하게
S_LEV, S_HI = range(960, 1085, 4), 1032
U_LEV, U_HI = range(4800, 6001, 60), 5880


def url(run, step):
    return f"{run:%Y%m%d}/{run:%H}z/ifs/0p25/oper/{run:%Y%m%d%H}0000-{step}h-oper-fc"


def fetch(path, tries=3, **kw):
    err = None
    for i in range(tries):
        for b in BASES:
            try:
                r = requests.get(f"{b}/{path}", timeout=60, **kw)
                if r.status_code in (200, 206):
                    return r
                err = RuntimeError(f"{r.status_code} {path}")
            except requests.RequestException as e:
                err = e
        time.sleep(2 * i)
    raise err


def latest(now):
    """10일 뒤까지 다 올라온 가장 최근 예측(00시, 12시 UTC)"""
    t = now.astimezone(timezone.utc).replace(minute=0, second=0, microsecond=0, tzinfo=None)
    t = t.replace(hour=12 if t.hour >= 12 else 0)
    for i in range(6):
        run = t - timedelta(hours=12 * i)
        try:
            fetch(url(run, 240) + ".index", tries=1)
            return run
        except Exception:
            continue
    raise RuntimeError("최근 예측을 찾지 못함")


def grid(run, step):
    """(해면기압 hPa, 500hPa 고도 gpm)"""
    out = {}
    for line in fetch(url(run, step) + ".index").text.splitlines():
        j = json.loads(line)
        k = "s" if j["param"] == "msl" else "u" if j["param"] == "gh" and j.get("levelist") == "500" else None
        if not k:
            continue
        a, n = j["_offset"], j["_length"]
        b = fetch(url(run, step) + ".grib2", headers={"Range": f"bytes={a}-{a + n - 1}"}).content
        if len(b) != n:
            raise ValueError("받은 크기가 다름")
        h = eccodes.codes_new_from_message(b)
        ni, nj = eccodes.codes_get(h, "Ni"), eccodes.codes_get(h, "Nj")
        la, lo = (eccodes.codes_get(h, x + "OfFirstGridPointInDegrees") for x in ("latitude", "longitude"))
        v = eccodes.codes_get_values(h).reshape(nj, ni)
        eccodes.codes_release(h)
        if (ni, nj, la) != (1440, 721, 90.0):
            raise ValueError("격자 모양이 바뀜")
        r = np.rint((la - LAT) / .25).astype(int)
        c = np.rint(((LON - lo) % 360) / .25).astype(int) % ni
        v = gaussian_filter(v, 3, mode=("nearest", "wrap"))
        out[k] = v[np.ix_(r, c)] / (100 if k == "s" else 1)
    if set(out) != {"s", "u"}:
        raise ValueError("기압 항목이 없음")
    if not (900 < out["s"].min() and out["s"].max() < 1100 and 4500 < out["u"].min() and out["u"].max() < 6200):
        raise ValueError("기압 값 범위 이상")
    return out


def thin(p, tol=.08):
    """점 줄이기(더글러스-포이커)"""
    keep = np.zeros(len(p), bool)
    keep[[0, -1]] = True
    st = [(0, len(p) - 1)]
    while st:
        a, b = st.pop()
        if b - a < 2:
            continue
        q, d = p[a + 1:b] - p[a], p[b] - p[a]
        n = np.hypot(*d)
        e = np.abs(q[:, 0] * d[1] - q[:, 1] * d[0]) / n if n > 1e-9 else np.hypot(q[:, 0], q[:, 1])
        i = int(e.argmax())
        if e[i] > tol:
            keep[a + 1 + i] = True
            st += [(a, a + 1 + i), (a + 1 + i, b)]
    return p[keep]


def smooth(p):
    """모서리를 둥글게(차이킨)"""
    if len(p) < 4:
        return p
    q = np.empty((2 * len(p) - 2, 2))
    q[0::2], q[1::2] = .75 * p[:-1] + .25 * p[1:], .25 * p[:-1] + .75 * p[1:]
    return np.vstack([q, q[:1]]) if np.allclose(p[0], p[-1]) else np.vstack([p[:1], q, p[-1:]])


def flat(p):
    """[위도,경도,위도,경도...] 0.1도 단위 정수"""
    p = thin(smooth(p))
    return np.rint(p[:, ::-1] * 10).astype(int).ravel().tolist()


def shape(v, levels, hi):
    g = contourpy.contour_generator(LON, LAT, v, fill_type=contourpy.FillType.OuterOffset)
    lines = {}
    for lv in levels:
        ls = [flat(p) for p in g.lines(lv) if len(p) > 14 or lv == hi]
        ls = [x for x in ls if len(x) >= 8]
        if ls:
            lines[lv] = ls
    area = []
    for p, off in zip(*g.filled(hi, 1e9)):
        area.append([flat(p[a:b]) for a, b in zip(off[:-1], off[1:])])
    return {"l": lines, "a": area}


def centers(v):
    """고기압(H)·저기압(L) 중심"""
    out = []
    n = 25   # 약 12도 안에서 가장 높거나 낮은 곳
    for tag, m, sg in (("H", maximum_filter(v, n), 1), ("L", minimum_filter(v, n), -1)):
        ring = gaussian_filter(v, 14)
        for r, c in zip(*np.where(v == m)):
            if 20 < r < len(LAT) - 31 and 16 < c < len(LON) - 17 and sg * (v[r, c] - ring[r, c]) > 2.5 and (sg < 0 or v[r, c] >= 1016) and (sg > 0 or v[r, c] <= 1016):
                out.append([tag, float(LAT[r]), float(LON[c]), int(round(v[r, c]))])
    # 산악지대에서 잘게 쪼개진 중심은 가장 강한 것만
    keep = []
    for c in sorted(out, key=lambda c: -abs(c[3] - 1016)):
        if all(k[0] != c[0] or np.hypot(k[1] - c[1], (k[2] - c[2]) * .7) > 13 for k in keep):
            keep.append(c)
    return keep


def main():
    now = datetime.now(KST)
    run = latest(now)
    key = f"{run:%Y%m%d%H}/{now:%Y%m%d}"
    if "--force" not in sys.argv and os.path.exists(OUT):
        m = re.search(r'"key":"([^"]+)"', open(OUT, encoding="utf-8").read(400))
        if m and m.group(1) == key:
            print("기압선: 새 예측 없음")
            return
    day0 = datetime(now.year, now.month, now.day)   # 그날 09시(KST) = 00시(UTC)
    job = []
    for i in range(-PAST, AHEAD + 1):
        t = day0 + timedelta(days=i)
        if t <= run:
            job.append((t, t, 0))
        elif (t - run) <= timedelta(hours=240):
            job.append((t, run, int((t - run).total_seconds() // 3600)))
    with ThreadPoolExecutor(4) as ex:
        G = list(ex.map(lambda j: grid(j[1], j[2]), job))
    days = []
    for (t, r, step), g in zip(job, G):
        s, u = shape(g["s"], S_LEV, S_HI), shape(g["u"], U_LEV, U_HI)
        s["c"] = centers(g["s"])
        days.append({"d": f"{t:%Y-%m-%d}", "f": int(step > 0), "s": s, "u": u})
    data = {"key": key, "up": f"{now:%Y-%m-%d %H:%M}", "today": f"{now:%Y-%m-%d}", "run": f"{run + timedelta(hours=9):%Y-%m-%d %H}", "days": days}
    with open(OUT + ".tmp", "w", encoding="utf-8") as fp:
        fp.write("window.PRESS=" + json.dumps(data, ensure_ascii=False, separators=(",", ":")) + ";\n")
    os.replace(OUT + ".tmp", OUT)
    print(f"기압선: {days[0]['d']} ~ {days[-1]['d']} {len(days)}장, 예측 {data['run']}시, {os.path.getsize(OUT) // 1024}KB")


if __name__ == "__main__":
    main()
