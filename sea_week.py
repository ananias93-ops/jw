# -*- coding: utf-8 -*-
"""국립수산과학원 기후변화연구과 「주간 해황정보」 PDF 1쪽 표(근해 8곳의 위성 관측·예측 수온)를 읽어 sea_week.js 로 저장합니다.
- 해어황예보 게시판에서 가장 최근 호를 찾음. 매주 월·화요일에 올라오므로, 다음 호가 나올 때가 됐을 때만 낮(9~18시)에 확인합니다.
- 해역 이름 8곳의 순서, 표 4줄, 값 범위가 모두 맞을 때만 저장합니다. 하나라도 이상하면 파일을 바꾸지 않습니다.
- 지도 위치는 지명을 보고 정한 대략값입니다.
"""
import html, io, json, os, re, sys, time
from datetime import date, datetime, timedelta, timezone

import pdfplumber, requests

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "sea_week.js")
KST = timezone(timedelta(hours=9))
SITE = "https://www.nifs.go.kr"
UA = {"User-Agent": "Mozilla/5.0 (compatible; suon-dashboard; weekly)"}
PLACES = [("동해퇴", 39.5, 134.5), ("울릉도·독도", 37.4, 131.4), ("대마도", 34.4, 129.0), ("제주도", 33.2, 126.9),
          ("이어도", 32.1, 125.2), ("가거초", 33.9, 124.6), ("어청도", 36.1, 125.7), ("백령도", 37.8, 124.3)]
HEAD = "동해퇴울릉도독도대마도제주도이어도가거초어청도백령도"


def get(path, **params):
    for i in range(3):
        try:
            r = requests.get(SITE + path, params=params or None, headers=UA, timeout=60)
            r.raise_for_status()
            return r
        except requests.RequestException:
            if i == 2:
                raise
            time.sleep(5 * (i + 1))


def issues():
    """[(글 번호, 제목, PDF 주소)] 최신순"""
    h = get("/board/actionBoard0014List.do", COND_SE="BBS_SUBJ_NM", COND_TEXT="주간 해황").text
    out = []
    for tr in re.findall(r"<tr\b.*?</tr>", h, re.S):
        t = re.search(r"주간\s*해황\s*정보\s*\([^)]*\)", tr)
        i = re.search(r"fnPopupPrevew\('(\w+)'\)", tr)
        f = re.search(r"""["'](/cmmnFile/fileDownloadStat\.do\?[^"']+)["']""", tr)
        if t and i and f:
            out.append((i.group(1), t.group(0), html.unescape(f.group(1))))
    if not out:
        raise ValueError("게시판에서 주간 해황정보를 찾지 못함")
    return out


def read(pdf):
    """PDF 1쪽 → 화면용 자료. 모양이 다르면 ValueError"""
    with pdfplumber.open(io.BytesIO(pdf)) as d:
        raw = d.pages[0].extract_text() or ""
    raw = raw.replace("−", "-").replace("–", "-").replace("∼", "~").replace("～", "~")
    flat = re.sub(r"\s+", "", raw)
    per = re.findall(r"(20\d\d)\.(\d+)\.(\d+)\.?~(20\d\d)\.(\d+)\.(\d+)", flat)
    if len(per) < 2:
        raise ValueError("관측·예측 기간을 읽지 못함")
    o0, o1, f0, f1 = (date(*map(int, x)) for p in per[:2] for x in (p[:3], p[3:]))
    if (o1 - o0).days != 6 or (f1 - f0).days != 6 or not 3 <= (f0 - o1).days <= 14:
        raise ValueError(f"기간 이상 {o0}~{o1}, {f0}~{f1}")
    if HEAD not in re.sub(r"[^가-힣]", "", flat):
        raise ValueError("해역 이름이나 순서가 다름")
    rows = []
    for ln in raw.splitlines():
        v = re.findall(r"(?<![\d.])[-+]?\d{1,2}\.\d(?![\d.])", re.sub(r"\([^)]*\)", " ", ln))
        if len(v) == len(PLACES):
            rows.append([float(x) for x in v])
    if len(rows) != 4:
        raise ValueError(f"표 줄 수가 {len(rows)}")
    ob, fc, an, yr = rows
    if any(not -2 <= v <= 34 for v in ob + fc) or any(abs(a - b) > 8 for a, b in zip(ob, fc)) or any(abs(v) > 8 for v in an + yr):
        raise ValueError(f"값 범위 이상 {rows}")
    no = re.search(r"(20\d\d)년(\d{1,2})호", flat)
    md = lambda a, b: f"{a.month}/{a.day}~{b.month}/{b.day}"
    return {"no": f"{no.group(1)}년 {no.group(2)}호" if no else "", "obs": md(o0, o1), "fc": md(f0, f1), "end": str(f1),
            "p": [[n, la, lo, *v] for (n, la, lo), *v in zip(PLACES, ob, fc, an, yr)]}


def main():
    now = datetime.now(KST)
    try:
        old = open(OUT, encoding="utf-8").read()
    except OSError:
        old = ""
    first = '"id":' not in old
    if not first and "--force" not in sys.argv:
        end = date.fromisoformat(re.search(r'"end":"([\d-]+)"', old).group(1))
        if (end - now.date()).days > 5 or not 9 <= now.hour <= 18:
            print("주간 해황정보: 확인할 때가 아님")
            return
    it = issues()
    bid, title, url = it[0]
    if f'"id":"{bid}"' in old and "--force" not in sys.argv:
        print("주간 해황정보: 새 호 없음")
        return
    data = {"id": bid, "up": f"{now:%Y-%m-%d %H:%M}", **read(get(url).content)}
    with open(OUT + ".tmp", "w", encoding="utf-8") as fp:
        fp.write("window.SEA_WEEK=" + json.dumps(data, ensure_ascii=False, separators=(",", ":")) + ";\n")
    os.replace(OUT + ".tmp", OUT)
    print("주간 해황정보:", title, data)
    if first:   # 처음 한 번은 지난 호도 읽히는지 점검해 기록만 남김
        for _, t, u in it[1:6]:
            time.sleep(2)
            try:
                print("점검", t, [x[3:] for x in read(get(u).content)["p"]])
            except ValueError as e:
                print("점검 실패", t, e)


if __name__ == "__main__":
    main()
