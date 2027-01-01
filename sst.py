# -*- coding: utf-8 -*-
"""미국 해양대기청(NOAA) CoralTemp 위성 표층수온으로 우리나라 주변 수온 지도를 만들어 sst.js 로 저장합니다. 최근 7일, 하루 한 장.
- 5km 격자(여러 위성 합성, 구름 빈 곳 없음). 0.1도로 줄여 담음. 평년은 같은 자료의 평년(NOAA 기준)
- 인증키 없음, 출처 표시. 새 날짜가 올라왔을 때만 다시 만듭니다. 실패하면 파일을 바꾸지 않습니다.
"""
import base64, json, os, re, sys, time
from datetime import datetime, timedelta, timezone

import contourpy, netCDF4, numpy as np, requests
from scipy.ndimage import distance_transform_edt, gaussian_filter

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "sst.js")
KST = timezone(timedelta(hours=9))
BASE = "https://www.star.nesdis.noaa.gov/pub/socd/mecb/crw/data/5km/v3.1_op/nc/v1.0/daily"
S, N, W, E = 18, 48, 110, 150      # 화면 범위
DAYS = 7


def get(url):
    err = None
    for i in range(4):
        try:
            r = requests.get(url, timeout=120)
            if r.status_code == 200:
                return r.content
            err = RuntimeError(f"{r.status_code} {url}")
            if r.status_code == 404:
                break
        except requests.RequestException as e:
            err = e
        time.sleep(3 * (i + 1))
    raise err


def grid(d, kind):
    """북→남, 서→동 0.05도 격자. 육지는 nan"""
    n = f"coraltemp_v3.1_{d:%Y%m%d}.nc" if kind == "sst" else f"ct5km_ssta_v3.1_{d:%Y%m%d}.nc"
    ds = netCDF4.Dataset("m", memory=get(f"{BASE}/{kind}/{d:%Y}/{n}"))
    la, lo = np.asarray(ds["lat"][:]), np.asarray(ds["lon"][:])
    r, c = np.where((la > S) & (la < N))[0], np.where((lo > W) & (lo < E))[0]
    v = ds["analysed_sst" if kind == "sst" else "sea_surface_temperature_anomaly"][0, r[0]:r[-1] + 1, c[0]:c[-1] + 1]
    v = np.ma.filled(v.astype(float), np.nan)
    if la[0] < la[1]:
        v = v[::-1]
    if v.shape != ((N - S) * 20, (E - W) * 20):
        raise ValueError(f"격자 모양이 바뀜 {v.shape}")
    return v


def fill(v):
    """육지 칸을 가장 가까운 바다 값으로 채움(해안선에서 색이 끊기지 않게)"""
    i = distance_transform_edt(np.isnan(v), return_distances=False, return_indices=True)
    return v[tuple(i)]


def pack(v):
    """0.1도 격자로 줄여 0.15℃ 단위 한 글자로"""
    h, w = v.shape
    q = v.reshape(h // 2, 2, w // 2, 2).mean((1, 3))
    return base64.b64encode(np.clip(np.rint((q + 3) / .15), 0, 255).astype(np.uint8).tobytes()).decode()


def lines(v, sea):
    """5℃ 간격 등수온선 [위도,경도,...] 0.01도 단위"""
    z = np.where(sea, gaussian_filter(v, 3), np.nan)
    y, x = N - .025 - .05 * np.arange(v.shape[0]), W + .025 + .05 * np.arange(v.shape[1])
    g = contourpy.contour_generator(x, y, np.ma.masked_invalid(z))
    o = {}
    for t in range(0, 35, 5):
        ls = [np.rint(p[::3, ::-1] * 100).astype(int).ravel().tolist() for p in g.lines(t) if len(p) > 60]
        if ls:
            o[t] = ls
    return o


def main():
    now = datetime.now(KST)
    last = None
    for i in range(1, 8):
        d = (now - timedelta(days=i)).replace(tzinfo=None)
        try:
            v0 = grid(d, "sst")
            last = d
            break
        except RuntimeError:
            continue
    if last is None:
        raise RuntimeError("최근 위성 수온을 찾지 못함")
    if "--force" not in sys.argv and os.path.exists(OUT):
        m = re.search(r'"key":"([^"]+)"', open(OUT, encoding="utf-8").read(200))
        if m and m.group(1) == f"{last:%Y-%m-%d}":
            print("위성 수온: 새 자료 없음")
            return
    sea = ~np.isnan(v0)
    if not (-3 < np.nanmin(v0) and np.nanmax(v0) < 36 and .4 < sea.mean() < .95):
        raise ValueError("수온 값 범위 이상")
    days, c0 = [], fill(v0 - grid(last, "ssta"))
    for i in range(DAYS - 1, -1, -1):
        d = last - timedelta(days=i)
        v = fill(grid(d, "sst") if i else v0)
        days.append({"d": f"{d:%Y-%m-%d}", "v": pack(v), "l": lines(v, sea)})
    c1 = c0 if DAYS < 2 else fill(grid(last - timedelta(days=DAYS - 1), "sst") - grid(last - timedelta(days=DAYS - 1), "ssta"))
    data = {"key": f"{last:%Y-%m-%d}", "up": f"{now:%Y-%m-%d %H:%M}", "box": [S, W, N, E], "nx": (E - W) * 10, "ny": (N - S) * 10,
            "m": base64.b64encode(np.packbits(sea).tobytes()).decode(), "c": [pack(c1), pack(c0)], "days": days}
    with open(OUT + ".tmp", "w", encoding="utf-8") as fp:
        fp.write("window.SST=" + json.dumps(data, ensure_ascii=False, separators=(",", ":")) + ";\n")
    os.replace(OUT + ".tmp", OUT)
    print(f"위성 수온: {days[0]['d']} ~ {days[-1]['d']}, {os.path.getsize(OUT) // 1024}KB")


if __name__ == "__main__":
    main()
