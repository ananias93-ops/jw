"""
NIFS 전국 수온 관측소 데이터 수집기 및 피해현황 자동 갱신 통합 마스터 스크립트
- 탭1: 금일수온 (00~13시 평균, 24°C 이상 관측소 마커 표시)
- 탭2: 최근관측수온 (최근 수신 관측 시각 기준 수온 마커 표시)
- 탭3: 피해현황 및 특보 대시보드
      • 1행: [좌] 2026 특보 발표 현황(해역도) + [우] 위기경보 추이(현재 상태 하이라이트)
      • 2행: 2026 일자별 누계 추이 콤보 차트 + 지역별·품종별 스택 차트
      • 3행: 역대 고수온 피해 통계 + 역대 저수온 피해 통계 (축 색상 일치화)
- 우측 상단 [저수온|고수온] 토글 (기본: 저수온): 마커 색·범례·통계·피해현황 1~2행이 모드에 따라 전환
  · 저수온 마커: 8~7℃ 하늘 / 7~4℃ 파랑 / 4℃ 이하 보라 (저수온 주의보 기준 4℃)
- 기능:
  1. .py 동일 폴더 및 바탕화면 폴더의 HWPX 보고서/사진 자동 감지 및 캐싱
  2. 엑셀 보고서(.xlsx) 및 대시보드 웹페이지(.html) 동시 생성
  3. GitHub Pages 자동 업로드 및 배포
  4. GitHub Actions(서버)에서 매시간 자동 실행 가능
     - 서버에는 HWPX 보고서가 없으므로, 지금 게시된 대시보드에서 피해현황 숫자와 특보 해역도를 가져와 그대로 이어 씀
     - 컴퓨터에서 HWPX 보고서로 실행해 대시보드를 올리면, 다음 서버 실행부터 그 새 피해현황을 이어 씀
"""

import os
import requests
import time
import json
import glob
import base64
import zipfile
import xml.etree.ElementTree as ET
import re
import math
import sys
import hashlib
from datetime import date, datetime, timedelta
from collections import defaultdict

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    HAS_EXCEL = True
except ImportError:
    HAS_EXCEL = False
    print("※ openpyxl 미설치 — 엑셀 저장 불가. pip install openpyxl 으로 설치하세요.")

# ── 1. 기본 경로 및 수온 API 설정 ──────────────────────────
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
BASE_URL   = "https://www.nifs.go.kr/risa/risa/risaA"
DELAY      = 0.3
_today     = date.today()
TODAY      = _today.isoformat()
YESTERDAY  = (_today - timedelta(days=1)).isoformat()
AVG_TIME_FROM = "0000"
AVG_TIME_TO   = "1315"

# ── HWPX 보고서 및 데이터 캐시 설정 ──────────────────────
HWPX_REPORTS_DIR = r"C:\Users\anani\Desktop\고수온상황 및 일일전망"
CACHE_FILE_PATH  = os.path.join(SCRIPT_DIR, "damage_history_cache.json")

# ── 관측 데이터(일자별) 캐시 설정 ─────────────────────────
# 이미 지나간 날짜(어제, 2일전 등)의 데이터는 다시 조회해도 값이 바뀌지 않으므로
# 파일로 저장해두고, 다음 실행부터는 API 재요청 없이 캐시에서 읽어온다.
OBS_CACHE_DIR = os.path.join(SCRIPT_DIR, "obs_cache")
TWO_DAYS_AGO  = (_today - timedelta(days=2)).isoformat()

# ── 저수온/고수온 기본 화면: 한국시간 기준 5~10월은 고수온, 11~4월은 저수온 ──
_KST_MONTH   = (datetime.utcnow() + timedelta(hours=9)).month
DEFAULT_MODE = "high" if 5 <= _KST_MONTH <= 10 else "low"


def _obs_cache_path(obs_date: str) -> str:
    return os.path.join(OBS_CACHE_DIR, f"obs_{obs_date}.json")


def load_obs_cache(obs_date: str) -> dict | None:
    """해당 날짜의 캐시 파일이 있으면 {관측소코드: [레코드...]} 형태로 반환, 없으면 None."""
    path = _obs_cache_path(obs_date)
    if not os.path.exists(path):
        return None
    try:
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return None


def save_obs_cache(obs_date: str, data_by_station: dict) -> None:
    """오늘이 아닌(이미 확정된) 날짜의 관측 데이터를 캐시 파일로 저장."""
    os.makedirs(OBS_CACHE_DIR, exist_ok=True)
    path = _obs_cache_path(obs_date)
    try:
        with open(path, "w", encoding="utf-8") as f:
            json.dump(data_by_station, f, ensure_ascii=False)
    except Exception as e:
        print(f"[!!] 관측 데이터 캐시 저장 실패({obs_date}): {e}")

# HWPX 및 이미지 탐색 경로 (.py 폴더 최우선)
SEARCH_DIRS = [SCRIPT_DIR]
if os.path.exists(HWPX_REPORTS_DIR) and os.path.abspath(HWPX_REPORTS_DIR) != SCRIPT_DIR:
    SEARCH_DIRS.append(HWPX_REPORTS_DIR)

# ── GitHub 자동 업로드 설정 ───────────────────────────
# 토큰은 코드에 적지 않습니다 (공개 저장소에 올라가면 바로 유출됨).
#  - GitHub 서버(Actions): 저장소 Secrets의 GH_TOKEN 값을 사용
#  - 내 컴퓨터: 이 .py 파일과 같은 폴더의 github_token.txt 파일에 토큰 한 줄만 적어 두면 사용
IN_CI = os.environ.get("GITHUB_ACTIONS") == "true"

def _read_github_token() -> str:
    t = os.environ.get("GH_TOKEN", "").strip()
    if t:
        return t
    p = os.path.join(SCRIPT_DIR, "github_token.txt")
    if os.path.exists(p):
        with open(p, encoding="utf-8") as f:
            return f.read().strip()
    return ""

GITHUB_TOKEN  = _read_github_token()
GITHUB_USER   = "ananias93-ops"
GITHUB_REPO   = "jw"
GITHUB_BRANCH = "main"
FARMS_ASSET_FILENAME = "aquaculture_farms.js"  # 양식장 원본 스냅샷: 별도 갱신 전까지 유지

# ── 백색지도(브이월드) 설정 ───────────────────────────
# 국토교통부 산하 국토지리정보플랫폼 브이월드(V-World)의 오픈 API 키.
# 1) https://www.vworld.kr 회원가입 → 오픈API → 인증키 발급 (무료)
# 2) 신청 시 "서비스 URL(도메인)"에 이 대시보드가 올라갈 GitHub Pages 주소
#    (예: https://ananias93-ops.github.io) 를 등록해야 정상 작동합니다.
# 3) 발급받은 키를 아래에 붙여넣으면 지도 왼쪽 상단 스위치로 흑백 지도를 전환할 수 있습니다.
VWORLD_API_KEY = "157B3208-B2B2-3F62-91D0-A3C82B0ACF1F"

HEADERS = {
    "Content-Type": "application/x-www-form-urlencoded",
    "Referer": "https://www.nifs.go.kr/risa/risa/risaA/actionRisaInfo.do",
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
}

# ── 관측소 좌표 테이블 ────────────────────────────────
STATION_COORDS: dict = {
    "강릉": (37.799, 128.9492), "거제 가배": (34.7851, 128.5664), "거제 일운": (34.8038, 128.7094),
    "고성 가진": (38.3681, 128.5239), "고흥 소록도": (34.5049, 127.1228), "구룡포 하정": (35.9607, 129.5497),
    "군산 신시도": (35.8168, 126.4422), "기장": (35.187, 129.227), "남해 강진": (34.8746, 127.9522),
    "남해 미조": (34.7255, 128.0497), "목포": (34.7892, 126.3653), "백령도": (37.9505, 124.7295),
    "삼척": (37.3023, 129.3127), "서산 지곡": (36.8935, 126.3524), "서산 창리": (36.6163, 126.3717),
    "서제주": (33.3104, 126.164), "양양": (38.0808, 128.6998), "여수 신월": (34.687, 127.708),
    "영덕": (36.5737, 129.437), "완도 감목": (34.342, 127.0101), "완도 금일": (34.3786, 127.0654),
    "완도 노화도": (34.2214, 126.5414), "완도 일정": (34.3674, 126.9941), "완도 청산": (34.1698, 126.8547),
    "태안 고남": (36.4158, 126.4333), "통영 비산도": (34.8082, 128.4951), "통영 사량": (34.8022, 128.2463),
    "통영 수월": (34.8222, 128.345), "통영 영운": (34.7904, 128.4293), "통영 풍화": (34.8348, 128.3353),
    "통영 학림": (34.7498, 128.4151), "해남 임하": (34.6069, 126.2672), "나곡": (37.1191, 129.3958),
    "덕천": (37.1, 129.4041), "온양": (37.0194, 129.425), "고리": (35.3186, 129.3147),
    "진하": (35.3847, 129.368), "기장(한수원)": (35.1825, 129.2352), "거제 해금강": (34.7358, 128.6908),
    "고흥 부아도": (34.3753, 127.1786), "남해 상주": (34.6964, 127.9925), "여수 금오도": (34.5667, 127.7767),
    "제주 가파도": (33.1626, 126.2639), "제주 김녕": (33.5817, 126.7636), "제주 신산": (33.3778, 126.9058),
    "제주 영락": (33.2386, 126.1947), "제주 용담": (33.5253, 126.4939), "제주 우도": (33.5222, 126.967),
    "제주 중문": (33.2254, 126.3928), "제주 협재": (33.4005, 126.2091), "진도 불무도": (34.3178, 126.1742),
    "진도 조도": (34.2872, 126.1153), "진해 잠도": (35.058, 128.6808), "추자도": (33.9731, 126.2783),
    "통영 두미도": (34.71, 128.1492), "통영 연화도": (34.6733, 128.3653), "통영 한산도": (34.7056, 128.4961),
    "부산 다대포": (35.0224, 128.9561), "부산 장안": (35.2958, 129.2883), "울산 간절곶": (35.3667, 129.375),
    "울진 후포": (36.7192, 129.4881), "포항 월포": (36.2169, 129.4017), "군산 비안도": (35.7404, 126.3523),
    "군산 횡경도": (35.8881, 126.4256), "보령 삽시도": (36.3714, 126.3383), "부안 변산": (35.6592, 126.4592),
    "부안 위도": (35.6584, 126.261), "서천 마량": (36.1669, 126.3328), "영광 낙월": (35.2006, 126.2103),
    "영광 안마도": (35.4358, 126.1764), "인천 이작도": (37.1649, 126.2065), "인천 자월도": (37.3044, 126.1581),
    "인천 장봉도": (37.4906, 126.3536), "진도 불도": (34.4425, 126.0569), "태안 내포": (36.4672, 126.4394),
    "태안 신진도": (36.605, 126.1261), "태안 안면도": (36.5369, 126.2981), "태안 대야도": (36.4808, 126.4202),
    "태안 파도리": (36.7123, 126.147), "보령 소도": (36.3969, 126.4328), "완도 가교": (34.4347, 126.8083),
    "완도 동백": (34.3275, 127.035), "완도 망남": (34.3013, 126.768), "완도 백도": (34.1636, 126.6269),
    "완도 사동": (34.3373, 127.0837), "완도 대창": (34.3825, 126.7364), "사천 월등1": (34.97, 128.0011),
    "사천 월등2": (34.9656, 128.0002), "사천 비토1": (34.965, 127.9961), "사천 비토3": (34.9641, 127.9956),
    "사천 비토2": (34.964, 127.9965), "통영 욕지": (34.6365, 128.275), "통영 함박": (34.841, 128.343),
    "통영 모상": (34.8232, 128.3565), "통영 해란": (34.8137, 128.3688), "통영 곤리": (34.785, 128.3719),
    "통영 삼덕3": (34.793, 128.3726), "통영 삼덕2": (34.7901, 128.3819), "통영 삼덕1": (34.7848, 128.388),
    "통영 저림": (34.7512, 128.4051), "통영 동좌": (34.7974, 128.5118), "통영 좌도": (34.8013, 128.5103),
    "통영 저림3": (34.7498, 128.4178), "통영 저림2": (34.7512, 128.4178), "통영 연곡": (34.7385, 128.3966),
    "통영 달아": (34.7696, 128.3951), "통영 삼덕4": (34.8026, 128.3738), "통영 오비": (34.8167, 128.3614),
    "통영 장구도": (34.8742, 128.351), "거제 가배2": (34.7694, 128.5519), "거제 저구": (34.7271, 128.5906),
    "거제 가배3": (34.7656, 128.5567), "거제 가배4": (34.7729, 128.5514), "거제 구도": (34.7858, 128.5335),
    "거제 복섬": (34.8081, 128.5118), "남해 설천": (34.936, 127.8608), "남해 창선": (34.8972, 128.0403),
    "해남 화산": (34.4235, 126.4216), "강진 마량": (34.4439, 126.8125), "강진 사초": (34.459908, 126.76908),
    "고흥 금산": (34.45258, 127.097), "고흥 남열": (34.571285, 127.46555), "고흥 동촌": (34.43298, 127.22576),
    "고흥 발포": (34.44157, 127.37014), "고흥 시산": (34.385, 127.2768), "고흥 신촌": (34.473755, 127.1017),
    "고흥 연소": (34.43651, 127.11808), "고흥 염포": (34.427094, 127.48958), "고흥 영남": (34.634468, 127.49454),
    "고흥 월하": (34.687668, 127.23173), "고흥 익금": (34.496323, 127.39597), "고흥 지죽": (34.441685, 127.29616),
    "고흥 화도": (34.502983, 127.146095), "목포 외달": (34.77523, 126.29895), "무안 도리포": (35.154137, 126.34794),
    "무안 서북": (35.152016, 126.27908), "무안 성내": (34.914722, 126.34817), "보성 동율": (34.6618, 127.0993),
    "보성 해평": (34.72887, 127.22212), "신안 다물도": (34.734608, 125.44935), "신안 다수": (34.59274, 126.14085),
    "신안 대리": (34.6035, 126.0567), "신안 마리": (34.688545, 125.40743), "신안 반월": (34.692055, 126.0926),
    "신안 사리": (34.6406, 125.4225), "신안 소신": (34.692, 126.0198), "신안 송공": (34.841896, 126.230415),
    "신안 안좌": (34.698437, 126.158966), "신안 어의": (35.1151, 126.1926), "신안 읍동": (34.762318, 126.131996),
    "신안 장산": (34.6677, 126.16908), "신안 하의": (34.6398, 126.0239), "신안 흑산": (34.6625, 125.3946),
    "여수 군내": (34.617943, 127.71232), "여수 나발": (34.57307, 127.73699), "여수 나진": (34.703186, 127.62541),
    "여수 대율": (34.609753, 127.794365), "여수 덕촌": (34.032036, 127.30178), "여수 돌산": (34.72362, 127.73814),
    "여수 동두": (34.6188, 127.6496), "여수 백야": (34.624817, 127.63411), "여수 송고": (34.547443, 127.72363),
    "여수 신월2": (34.718952, 127.71381), "여수 여자": (34.749435, 127.51497), "여수 월호": (34.57388, 127.72588),
    "여수 중앙": (34.672222, 127.787994), "여수 항대": (34.647552, 127.6863), "여수 화산": (34.577194, 127.68967),
    "여수 화태": (34.5927, 127.7269), "완도 가학": (34.440197, 127.01102), "완도 고마": (34.408993, 126.7147),
    "완도 군외": (34.39063, 126.64401), "완도 내리": (34.1895, 126.5248), "완도 당목": (34.381683, 126.94849),
    "완도 당인": (34.315613, 126.65128), "완도 덕동": (34.386787, 126.8637), "완도 동촌": (34.31277, 126.86956),
    "완도 모동": (34.197712, 126.77613), "완도 미라": (34.151653, 126.67209), "완도 방축": (34.168114, 126.483),
    "완도 송곡": (34.33734, 126.77633), "완도 신흥": (34.189964, 126.91618), "완도 양지": (34.30169, 126.85975),
    "완도 예송": (34.143414, 126.57915), "완도 중도": (34.28985, 126.73879), "완도 회룡": (34.364594, 126.79556),
    "장흥 내저": (34.435463, 126.86277), "장흥 노력": (34.45892, 126.96955), "장흥 사촌": (34.58817, 127.0272),
    "장흥 이진목": (34.428795, 126.927826), "진도 가사": (34.489338, 126.0671), "진도 금갑": (34.383602, 126.27543),
    "진도 도목": (34.4019, 126.315), "진도 모도": (34.39815, 126.358955), "진도 신전": (34.267807, 126.07843),
    "진도 옥도": (34.3418, 126.02297), "진도 회동": (34.399124, 126.40348), "함평 석두": (35.082153, 126.41558),
    "해남 궁항": (34.630554, 126.26237), "해남 남성": (34.31732, 126.610725), "해남 문내": (34.590206, 126.292015),
    "해남 북일": (34.43936, 126.73434), "해남 삼정": (34.560192, 126.34117), "해남 상마": (34.468678, 126.40344),
    "해남 송지": (34.31599, 126.58411), "해남 송호": (34.3214, 126.508), "해남 어란": (34.350025, 126.462715),
    "해남 옥동": (34.5614, 126.3548), "해남 학가": (34.404167, 126.48045), "해남 황산": (34.54145, 126.3752),
}

EAST_NAMES  = ["강릉","삼척","양양","영덕","나곡","덕천","온양","기장","울산","울진","진하","포항","고리","고성 가진","구룡포"]
WEST_NAMES  = ["군산","보령","부안","서산","서천","태안","인천","백령","영광","목포 외달"]
SOUTH_NAMES = ["여수","통영","거제","고흥","완도","진도","해남","신안","장흥","보성","사천","남해","제주","추자","진해","부산","기장","무안","목포","함평"]

def guess_sea(nm: str) -> str:
    for n in EAST_NAMES:
        if nm.startswith(n): return "동해"
    for n in WEST_NAMES:
        if n in nm: return "서해"
    for n in SOUTH_NAMES:
        if nm.startswith(n): return "남해"
    return "기타"

def get_stations(session: requests.Session) -> list[dict]:
    url = f"{BASE_URL}/getRisaStationCode.do"
    resp = session.post(url, data={"obsrvnGroupNm": "", "useY": "T"}, headers=HEADERS, timeout=15)
    resp.raise_for_status()
    data = resp.json()
    return data.get("retList") or data.get("list") or (data if isinstance(data, list) else [])

def get_obs(session: requests.Session, cd: str, obs_from: str, obs_to: str | None = None,
            time_from: str = "0000", time_to: str = "2330") -> list[dict]:
    """obs_from~obs_to 날짜 범위의 관측 기록을 한 번에 조회 (obs_to 생략 시 obs_from 하루치)."""
    url = f"{BASE_URL}/searchRisaInfoList.do"
    payload = {
        "obsrvnGroupNm":  "", "obsvtrCd": cd, "ord": "1", "ordType": "A",
        "obsFrom": obs_from, "obsTo": obs_to or obs_from, "rst-sel": "on",
        "obsTimeFrom": time_from, "obsTimeTo": time_to, "obsTimeDefault": "N",
    }
    try:
        resp = session.post(url, data=payload, headers=HEADERS, timeout=15)
        resp.raise_for_status()
        data = resp.json()
        return data.get("retList") or data.get("list") or (data if isinstance(data, list) else [])
    except Exception:
        return []

def avg_temp(recs: list[dict], temp_key: str | None) -> float | None:
    temps = [extract_temp(r, temp_key) for r in recs]
    temps = [t for t in temps if t is not None]
    return round(sum(temps) / len(temps), 1) if temps else None

def extract_temp(record: dict, temp_key: str | None) -> float | None:
    """레코드에서 수온 1개를 꺼낸다.
    - 수온 칸(temp_key, 예: 표층 wtrTempS)이 있으면 그 값만 쓴다. 빈칸이면 None (그 시각은 계산에서 빠짐).
    - 이전 버전은 빈칸일 때 다른 숫자 칸을 찾아 읽어서, 표층 수심 칸(sfclyrDpwt = 5m)을
      수온 5.0°C로 잘못 읽는 문제가 있었다. 이제 수심·좌표 등 다른 숫자 칸은 절대 읽지 않는다."""
    def _val(v):
        try:
            f = float(v)
        except (TypeError, ValueError):
            return None
        return f if -5 < f < 45 else None
    if temp_key and temp_key in record:
        return _val(record[temp_key])
    # 수온 칸 이름을 아직 모를 때만: 이름에 '수온'/'temp'가 들어간 칸만 본다 (수심 dpwt·depth 제외)
    for k, v in record.items():
        kl = k.lower()
        if ("수온" in k or "temp" in kl) and "dpwt" not in kl and "depth" not in kl:
            f = _val(v)
            if f is not None:
                return f
    return None

def extract_time(record: dict, time_key: str | None) -> str:
    keys = [time_key] if time_key else []
    keys += [k for k in record if any(x in k.lower() for x in ["obsdt","obstime","일시","time","dt","date"])]
    for k in keys:
        if k and k in record:
            s = str(record[k] or "")
            digits = "".join(c for c in s if c.isdigit())
            if len(digits) >= 12: return f"{digits[8:10]}:{digits[10:12]}"
            if len(digits) == 4: return f"{digits[:2]}:{digits[2:]}"
    return "—"

def extract_date(record: dict, time_key: str | None) -> str:
    """레코드에서 'YYYY-MM-DD' 형태의 날짜만 추출 (날짜 범위 응답을 날짜별로 나눌 때 사용)."""
    keys = [time_key] if time_key else []
    keys += [k for k in record if any(x in k.lower() for x in ["obsdt","obstime","일시","time","dt","date"])]
    for k in keys:
        if k and k in record:
            s = str(record[k] or "")
            digits = "".join(c for c in s if c.isdigit())
            if len(digits) >= 8: return f"{digits[:4]}-{digits[4:6]}-{digits[6:8]}"
    return ""

# 상세 그래프 자료 (collect()에서 채움)
HISTORY: dict = {}
_now_hour = datetime.now().replace(minute=0, second=0, microsecond=0)
HISTORY_HOURS = [(_now_hour - timedelta(hours=k)).strftime("%Y-%m-%d %H:%M") for k in range(71, -1, -1)]

def build_history_json() -> str:
    days = [(_today - timedelta(days=k)).isoformat() for k in range(OBS_CACHE_KEEP_DAYS, -1, -1)]
    return json.dumps({"at": datetime.now().strftime("%Y-%m-%dT%H:%M"), "days": days,
                       "h0": HISTORY_HOURS[0].replace(" ", "T"), "s": HISTORY},
                      ensure_ascii=False, separators=(",", ":"))

def collect() -> list[dict]:
    session = requests.Session()
    session.verify = False
    import urllib3
    urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

    print(f"\n{'='*60}\n  NIFS 전국 수온 관측소 데이터 수집기\n{'='*60}\n")
    try:
        stations = get_stations(session)
    except Exception as e:
        print(f"[오류] 관측소 목록 조회 실패: {e}")
        return []

    results = []
    temp_key = None
    time_key = None

    now_hhmm = datetime.now().strftime("%H%M")
    AVG_TIME_TO_HHMM = f"{AVG_TIME_TO[:2]}:{AVG_TIME_TO[2:]}"

    # ── 캐시 확인: 지난 10일 중 이미 저장된 날짜는 API에서 다시 받지 않는다 ──
    past_dates = [(_today - timedelta(days=k)).isoformat() for k in range(1, OBS_CACHE_KEEP_DAYS + 1)]
    caches = {d: load_obs_cache(d) for d in past_dates}
    missing = [d for d in past_dates if caches[d] is None]
    cache_yesterday = caches[YESTERDAY]
    cache_2days_ago = caches[TWO_DAYS_AGO]

    # 아직 캐시가 없는 가장 오래된 날짜부터 오늘까지 한 번에 요청 (오늘은 항상 새로 받음)
    fetch_from = min(missing) if missing else TODAY
    print(f"  캐시 확인 완료 — API 요청 범위: {fetch_from} ~ {TODAY} (관측소당 1회)")
    print(f"    · 지난 {OBS_CACHE_KEEP_DAYS}일 중 {OBS_CACHE_KEEP_DAYS - len(missing)}일은 저장된 자료 사용")
    new_caches: dict = {d: {} for d in missing}

    for i, st in enumerate(stations, 1):
        cd = st.get("obsvtrCd", "")
        nm = st.get("obsvtrKornNm") or st.get("obsvtrNm") or cd
        sea = guess_sea(nm)

        pct = int(i / len(stations) * 100)
        bar = "█" * (pct // 5) + "░" * (20 - pct // 5)
        print(f"\r  [{bar}] {pct:3d}%  ({i:3d}/{len(stations)})  {nm[:14]:<14}", end="", flush=True)

        # 관측소당 딱 1번의 요청으로 필요한 날짜 범위를 전부 받는다
        recs_range = get_obs(session, cd, fetch_from, TODAY, "0000", "2330")
        time.sleep(DELAY)

        all_sample = recs_range or (cache_yesterday or {}).get(cd) or (cache_2days_ago or {}).get(cd)
        if all_sample and temp_key is None:
            for k in all_sample[0]:
                kl = k.lower()
                if ("수온" in k or "temp" in kl) and "dpwt" not in kl and "depth" not in kl:
                    temp_key = k   # 보통 wtrTempS (표층 수온)
                    break
        if all_sample and time_key is None:
            for k in all_sample[0]:
                if any(x in k.lower() for x in ["obsdt","obstime","일시","time"]):
                    time_key = k
                    break

        # 이번에 새로 받은 레코드를 날짜별로 분리
        by_date: dict = {}
        for r in recs_range:
            by_date.setdefault(extract_date(r, time_key), []).append(r)
        recs_today = by_date.get(TODAY, [])
        # 지난 날짜는 캐시가 있으면 캐시를, 없으면 이번에 받은 것을 쓰고 캐시 대상으로 저장
        recs_past = {}
        for d in past_dates:
            if caches[d] is not None:
                recs_past[d] = caches[d].get(cd, [])
            else:
                recs_past[d] = by_date.get(d, [])
                new_caches[d][cd] = recs_past[d]
        recs_yesterday = recs_past[YESTERDAY]
        recs_2days_ago = recs_past[TWO_DAYS_AGO]

        recs_for_avg = [r for r in recs_today if extract_time(r, time_key) <= AVG_TIME_TO_HHMM]
        today_avg = avg_temp(recs_for_avg, temp_key)
        yest_avg = avg_temp(recs_yesterday, temp_key)
        day2_avg = avg_temp(recs_2days_ago, temp_key)
        diff_vs_yesterday = round(today_avg - yest_avg, 2) if today_avg is not None and yest_avg is not None else None
        diff_vs_2days_ago = round(today_avg - day2_avg, 2) if today_avg is not None and day2_avg is not None else None

        last_time = "—"
        last_temp = None
        cnt = len(recs_today)
        if recs_today:
            temps_today = [extract_temp(r, temp_key) for r in recs_today]
            if any(t is not None for t in temps_today):
                last_time = extract_time(recs_today[-1], time_key)
                for rec in reversed(recs_today):
                    t = extract_temp(rec, temp_key)
                    if t is not None:
                        last_temp = t
                        break

        # 상세 그래프용: 지난 10일+오늘의 00:00~13:15 평균, 최근 72시간 매시 정각 수온
        def _day_avg(recs):
            return avg_temp([r for r in recs if extract_time(r, time_key) <= AVG_TIME_TO_HHMM], temp_key)
        hourly_map = {}
        for d in [past_dates[2], TWO_DAYS_AGO, YESTERDAY, TODAY]:
            for r in (recs_past.get(d) if d != TODAY else recs_today) or []:
                hm = extract_time(r, time_key)
                if hm.endswith(":00"):
                    t_h = extract_temp(r, temp_key)
                    if t_h is not None:
                        hourly_map[f"{d} {hm}"] = t_h
        HISTORY[nm] = {
            "d": [_day_avg(recs_past[d]) for d in reversed(past_dates)] + [today_avg],
            "h": [hourly_map.get(k) for k in HISTORY_HOURS],
        }

        results.append({
            "관측소코드": cd, "관측소명": nm, "해역": sea,
            "금일수온": today_avg, "전일수온": yest_avg, "전일대비": diff_vs_yesterday,
            "2일전수온": day2_avg, "2일전대비": diff_vs_2days_ago,
            "최근관측": last_time, "최근관측온도": last_temp, "관측건수": cnt,
        })

    print(f"\r  {'█'*20}  100%  완료!{' '*30}")

    # 이번에 새로 수집한 (이미 지나간) 날짜 데이터를 캐시로 저장 — 다음 실행부터는 재요청 안 함
    for d, data in new_caches.items():
        save_obs_cache(d, data)
    if new_caches:
        print(f"  💾 지난 날짜 {len(new_caches)}일치 캐시 저장 완료")

    return results

def save_excel(results: list[dict], filename: str):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"수온_{TODAY}"

    HDR_FILL = PatternFill("solid", fgColor="1A56A5")
    SEA_COLORS = {"동해": "E6F1FB", "남해": "E1F5EE", "서해": "FAEEDA", "기타": "F5F5F5"}
    UP_FILL = PatternFill("solid", fgColor="FAECE7")
    DOWN_FILL = PatternFill("solid", fgColor="E6F1FB")
    WATCH_FILL = PatternFill("solid", fgColor="D6F5D6")
    WARN_FILL = PatternFill("solid", fgColor="FFF3B0")
    ORNG_FILL = PatternFill("solid", fgColor="FFE0B2")
    CRIT_FILL = PatternFill("solid", fgColor="FFCCCC")
    thin = Side(style="thin", color="CCCCCC")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    headers = ["#", "관측소명", "해역", f"금일수온(°C)\n(00~13시 평균)", f"전일대비(°C)\n(전일 00~13시 대비)", f"2일전대비(°C)\n(2일전 00~13시 대비)", "최근 관측", "관측 건수"]
    col_widths = [5, 22, 8, 18, 18, 18, 12, 10]

    for ci, (h, w) in enumerate(zip(headers, col_widths), 1):
        cell = ws.cell(row=1, column=ci, value=h)
        cell.font = Font(bold=True, color="FFFFFF", size=10)
        cell.fill = HDR_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border
        ws.column_dimensions[get_column_letter(ci)].width = w
    ws.row_dimensions[1].height = 36

    sorted_results = sorted(results, key=lambda r: r["금일수온"] if r["금일수온"] is not None else -999, reverse=True)

    for ri, r in enumerate(sorted_results, 2):
        sea, today, diff, diff2 = r["해역"], r["금일수온"], r["전일대비"], r.get("2일전대비")
        values = [
            ri - 1, r["관측소명"], sea,
            f"{today:.1f}" if today is not None else "—",
            f"+{diff:.1f}" if diff is not None and diff >= 0 else (f"{diff:.1f}" if diff is not None else "—"),
            f"+{diff2:.1f}" if diff2 is not None and diff2 >= 0 else (f"{diff2:.1f}" if diff2 is not None else "—"),
            r["최근관측"], r["관측건수"] if r["관측건수"] else "—",
        ]
        sea_fill = PatternFill("solid", fgColor=SEA_COLORS.get(sea, "F5F5F5"))

        for ci, val in enumerate(values, 1):
            cell = ws.cell(row=ri, column=ci, value=val)
            cell.border = border
            cell.alignment = Alignment(horizontal="center" if ci != 2 else "left", vertical="center")

            if ci == 4 and today is not None:
                if today >= 28.0: cell.fill, cell.font = CRIT_FILL, Font(bold=True, color="CC0000")
                elif today >= 27.0: cell.fill, cell.font = ORNG_FILL, Font(bold=True, color="B85C00")
                elif today >= 25.0: cell.fill, cell.font = WARN_FILL, Font(bold=True, color="996600")
                elif today >= 24.0: cell.fill, cell.font = WATCH_FILL, Font(bold=True, color="1A7A1A")
            elif ci == 5 and diff is not None:
                cell.fill = UP_FILL if diff > 0 else DOWN_FILL
                cell.font = Font(bold=True, color="993C1D" if diff > 0 else "185FA5")
            elif ci == 6 and diff2 is not None:
                cell.fill = UP_FILL if diff2 > 0 else DOWN_FILL
                cell.font = Font(bold=True, color="993C1D" if diff2 > 0 else "185FA5")
            elif ci == 3:
                cell.fill = sea_fill
            elif ri % 2 == 0:
                cell.fill = PatternFill("solid", fgColor="F9F9F9")
        ws.row_dimensions[ri].height = 18

    wb.save(filename)

def upload_farms_asset_if_missing() -> bool:
    """양식장 정적 스냅샷은 저장소에 없을 때만 한 번 업로드한다."""
    asset_path = os.path.join(SCRIPT_DIR, FARMS_ASSET_FILENAME)
    if not os.path.exists(asset_path):
        print(f"  [!] 양식장 자산 없음: {asset_path}")
        return False
    if not GITHUB_TOKEN or GITHUB_TOKEN == "여기에_토큰_붙여넣기":
        return False

    api_url = f"https://api.github.com/repos/{GITHUB_USER}/{GITHUB_REPO}/contents/{FARMS_ASSET_FILENAME}"
    headers = {
        "Authorization": f"token {GITHUB_TOKEN}",
        "Accept": "application/vnd.github.object+json",
    }
    try:
        existing = requests.get(api_url, headers=headers, timeout=20)
        if existing.status_code == 200:
            return True
        if existing.status_code != 404:
            print(f"  [!] 양식장 자산 확인 실패: HTTP {existing.status_code}")
            return False
    except Exception as e:
        print(f"  [!] 양식장 자산 확인 오류: {e}")
        return False

    try:
        with open(asset_path, "rb") as f:
            encoded = base64.b64encode(f.read()).decode("utf-8")
        payload = {
            "message": "양식장 정적 데이터 최초 배포",
            "content": encoded,
            "branch": GITHUB_BRANCH,
        }
        response = requests.put(api_url, headers=headers, json=payload, timeout=60)
        if response.status_code in (200, 201):
            return True
        print(f"  [!] 양식장 자산 업로드 실패: HTTP {response.status_code}")
    except Exception as e:
        print(f"  [!] 양식장 자산 업로드 오류: {e}")
    return False


def upload_to_github(html_path: str) -> bool:
    if not GITHUB_TOKEN or GITHUB_TOKEN == "여기에_토큰_붙여넣기": return False
    api_url = f"https://api.github.com/repos/{GITHUB_USER}/{GITHUB_REPO}/contents/index.html"
    headers = {"Authorization": f"token {GITHUB_TOKEN}", "Accept": "application/vnd.github.v3+json"}
    with open(html_path, "rb") as f:
        encoded = base64.b64encode(f.read()).decode("utf-8")
    sha = None
    try:
        resp = requests.get(api_url, headers=headers, timeout=10)
        if resp.status_code == 200: sha = resp.json().get("sha")
    except Exception: pass

    payload = {"message": f"대시보드 업데이트 ({TODAY} {datetime.now().strftime('%H:%M')})", "content": encoded, "branch": GITHUB_BRANCH}
    if sha: payload["sha"] = sha
    try:
        resp = requests.put(api_url, headers=headers, json=payload, timeout=30)
        return resp.status_code in (200, 201)
    except Exception: return False

def build_stations_json(results: list[dict], generated_at: str) -> str:
    """아이폰 위젯용 요약 파일. 관측소 하나당 [코드, 이름, 해역, 금일, 전일, 2일전, 최근관측온도, 최근관측시각]."""
    def r1(v):
        return None if v is None else round(float(v), 1)
    rows = []
    for r in results:
        today, last = r.get("금일수온"), r.get("최근관측온도")
        if today is None and last is None:
            continue
        when = r.get("최근관측")
        rows.append([str(r["관측소코드"]), r["관측소명"], r["해역"], r1(today), r1(r.get("전일수온")),
                     r1(r.get("2일전수온")), r1(last), None if when in (None, "—") else when])
    return json.dumps({"at": f"{TODAY}T{generated_at[:5]}", "m": DEFAULT_MODE, "d": rows}, ensure_ascii=False, separators=(",", ":"))

def restore_from_live_dashboard() -> None:
    """GitHub 서버 실행용: 게시된 대시보드(index.html)에서 피해현황 숫자와 특보 해역도를 꺼내
    damage_history_cache.json / special_alert_map.jpg 로 저장한다. 이후 과정은 컴퓨터 실행과 같다."""
    url = f"https://{GITHUB_USER}.github.io/{GITHUB_REPO}/index.html?t={int(time.time())}"
    try:
        h = requests.get(url, timeout=60).content.decode("utf-8")
    except Exception as e:
        print(f"  [!] 게시된 대시보드를 읽지 못했습니다: {e}")
        return
    m = re.search(r'<img src="data:image/(\w+);base64,([A-Za-z0-9+/=]+)" alt="고수온 특보 해역도">', h)
    if m:
        with open(os.path.join(SCRIPT_DIR, "special_alert_map.jpg"), "wb") as f:
            f.write(base64.b64decode(m.group(2)))
    def grab(name):
        key = "const " + name + " = "
        i = h.find(key)
        if i < 0: return None
        i += len(key); depth = 0; j = i
        while j < len(h):
            if h[j] == "{": depth += 1
            elif h[j] == "}":
                depth -= 1
                if depth == 0: return h[i:j + 1]
            j += 1
        return None
    try:
        daily = json.loads(re.sub(r'([{,]\s*)([A-Za-z_][A-Za-z0-9_]*)\s*:', r'\1"\2":', grab("dailyData2026")))
        trend = json.loads(grab("regionTrendData2026"))
    except Exception as e:
        print(f"  [!] 대시보드에서 피해현황 숫자를 읽지 못했습니다: {e}")
        return
    timeline = {d: {"cum_damage_eok": a, "cum_dead_fish_k": b}
                for d, a, b in zip(daily["labels"], daily["damageEok"], daily["deadFishK"])}
    history: dict = {}
    for reg, t in trend.items():
        for k, d in enumerate(t["labels"]):
            e = history.setdefault(d, {"regions": [], "species": {}})
            for sp, vals in t["damage"].items():
                dm, qt = vals[k], t["qty"][sp][k]
                if dm > 0 or qt > 0:
                    e["species"].setdefault(sp, {})[reg] = {"damage": dm, "qty": qt}
                    if reg not in e["regions"]: e["regions"].append(reg)
    for e in history.values():
        e["regions"] = _ordered_regions(e["regions"])
    with open(CACHE_FILE_PATH, "w", encoding="utf-8") as f:
        json.dump({"schema_version": CACHE_SCHEMA, "last_updated": "게시된 대시보드에서 복원", "basis": "총계(어류+패류+멍게)",
                   "timeline": timeline, "region_species": {}, "region_species_history": history}, f, ensure_ascii=False, indent=2)
    print(f"  ♻ 게시된 대시보드에서 피해현황({len(timeline)}일)과 해역도를 이어받았습니다.")

OBS_CACHE_KEEP_DAYS = 10   # 저장소에 보관할 지난 관측 자료 일수
OBS_CACHE_REMOTE    = "obs_cache.json"

def restore_obs_cache_from_live() -> None:
    """GitHub 서버 실행용: 저장소에 올려 둔 지난 관측 자료(obs_cache.json)를 받아
    obs_cache 폴더에 날짜별 캐시 파일로 풀어 둔다. 그러면 지난 날짜는 다시 요청하지 않는다."""
    url = f"https://{GITHUB_USER}.github.io/{GITHUB_REPO}/{OBS_CACHE_REMOTE}?t={int(time.time())}"
    try:
        resp = requests.get(url, timeout=60)
        if resp.status_code != 200:
            print(f"  [i] 저장된 지난 관측 자료가 아직 없습니다 (처음 한 번은 3일치를 받습니다).")
            return
        days = resp.json().get("days", {})
    except Exception as e:
        print(f"  [!] 저장된 지난 관측 자료를 읽지 못했습니다: {e}")
        return
    oldest = (_today - timedelta(days=OBS_CACHE_KEEP_DAYS)).isoformat()
    n = 0
    for d, by_station in days.items():
        if not (oldest <= d < TODAY):
            continue
        save_obs_cache(d, {cd: [{"obsrvnDt": f"{d} {hm}", "wtrTempS": t} for hm, t in rows]
                           for cd, rows in by_station.items()})
        n += 1
    print(f"  ♻ 저장된 지난 관측 자료 {n}일치를 이어받았습니다.")

def build_obs_cache_json() -> bytes | None:
    """obs_cache 폴더의 지난 날짜 자료를 [시각, 수온] 목록으로 줄여 한 파일로 묶는다."""
    if not os.path.isdir(OBS_CACHE_DIR):
        return None
    oldest = (_today - timedelta(days=OBS_CACHE_KEEP_DAYS)).isoformat()
    days = {}
    for fn in sorted(os.listdir(OBS_CACHE_DIR)):
        if not (fn.startswith("obs_") and fn.endswith(".json")):
            continue
        d = fn[4:-5]
        if not (oldest <= d < TODAY):
            continue
        cache = load_obs_cache(d) or {}
        days[d] = {cd: [[extract_time(r, None), extract_temp(r, "wtrTempS")] for r in recs]
                   for cd, recs in cache.items()}
    if not days:
        return None
    return json.dumps({"days": days}, ensure_ascii=False, separators=(",", ":")).encode("utf-8")

def upload_bytes_if_changed(filename: str, data: bytes, message: str) -> bool:
    """저장소의 파일과 내용이 다를 때만 올립니다 (같으면 커밋하지 않음)."""
    if not GITHUB_TOKEN: return False
    api_url = f"https://api.github.com/repos/{GITHUB_USER}/{GITHUB_REPO}/contents/{filename}"
    headers = {"Authorization": f"token {GITHUB_TOKEN}", "Accept": "application/vnd.github.v3+json"}
    local_sha = hashlib.sha1(b"blob %d\0" % len(data) + data).hexdigest()
    sha = None
    try:
        resp = requests.get(api_url, headers=headers, timeout=20)
        if resp.status_code == 200: sha = resp.json().get("sha")
    except Exception: pass
    if sha == local_sha:
        return True
    payload = {"message": message, "content": base64.b64encode(data).decode("utf-8"), "branch": GITHUB_BRANCH}
    if sha: payload["sha"] = sha
    try:
        resp = requests.put(api_url, headers=headers, json=payload, timeout=60)
        return resp.status_code in (200, 201)
    except Exception: return False

def upload_text_to_github(filename: str, text: str) -> bool:
    """upload_to_github 와 같은 방식으로 텍스트 파일 1개를 같은 저장소에 올립니다."""
    if not GITHUB_TOKEN or GITHUB_TOKEN == "여기에_토큰_붙여넣기": return False
    api_url = f"https://api.github.com/repos/{GITHUB_USER}/{GITHUB_REPO}/contents/{filename}"
    headers = {"Authorization": f"token {GITHUB_TOKEN}", "Accept": "application/vnd.github.v3+json"}
    encoded = base64.b64encode(text.encode("utf-8")).decode("utf-8")
    sha = None
    try:
        resp = requests.get(api_url, headers=headers, timeout=10)
        if resp.status_code == 200: sha = resp.json().get("sha")
    except Exception: pass
    payload = {"message": f"위젯 데이터 ({TODAY} {datetime.now().strftime('%H:%M')})", "content": encoded, "branch": GITHUB_BRANCH}
    if sha: payload["sha"] = sha
    try:
        resp = requests.put(api_url, headers=headers, json=payload, timeout=30)
        return resp.status_code in (200, 201)
    except Exception: return False

def _build_markers_js(hot: list[dict], field: str, fmt_diff_fn, mode: str = "high", group_var: str = "layerGroup") -> tuple[str, list[dict]]:
    marker_lines, no_coord = [], []
    for i, r in enumerate(hot, 1):
        nm = r["관측소명"]
        coords = STATION_COORDS.get(nm)
        if coords is None:
            no_coord.append(r)
            continue
        lat, lng = coords
        t = r[field]
        sea = r["해역"]

        if mode == "low":
            # 저수온: 청록 → 파랑 → 보라 (8~7℃ / 7~4℃ / 4℃ 이하, 주의보 기준 4℃)
            # 바다색과 겹치지 않도록 가장 위험한 구간을 보라로 표시
            if t <= 4.0:    bg, size, label, font_size = "#a63cff", 30, f"{t:.1f}", 9
            elif t <= 7.0:  bg, size, label, font_size = "#2f6bff", 10, "", 0
            elif t <= 8.0:  bg, size, label, font_size = "#3fd0e6", 10, "", 0
            else:           bg, size, label, font_size = "#7a8a9a", 10, "", 0
        elif t >= 28.0: bg, size, label, font_size = "#e63946", 30, f"{t:.1f}", 9
        elif t >= 27.0: bg, size, label, font_size = "#e07020", 10, "", 0
        elif t >= 25.0: bg, size, label, font_size = "#e6b800", 10, "", 0
        elif field == "최근관측온도": bg, size, label, font_size = "#7a8a9a", 10, "", 0
        elif t <= 23.9: bg, size, label, font_size = "#7a8a9a", 10, "", 0
        else: bg, size, label, font_size = "#2d9e2d", 10, "", 0

        z_offset = int(t * 10) if mode != "low" else int((40 - t) * 10)
        border_css = "none"
        extra_row = f"<div class='popup-row'><span>관측시각</span><span style='color:#7ec8e3'>{r['최근관측']}</span></div>" if field == "최근관측온도" else ""

        # 전일/2일전 비교 행은 '금일수온' 탭(field == "금일수온")에서만 표시하고,
        # 실제 온도 값까지 함께 보여준다 (기존엔 차이값만 표시).
        diff_rows = ""
        if field == "금일수온":
            yest_t = r.get("전일수온")
            diff_val = r["전일대비"]
            diff = fmt_diff_fn(diff_val)
            diff_color = "#e63946" if (diff_val is not None and diff_val >= 0) else "#457b9d"
            diff_arrow = "▲" if (diff_val is not None and diff_val >= 0) else "▼"
            yest_t_str = f"{yest_t:.1f}°C" if yest_t is not None else "—"

            day2_t = r.get("2일전수온")
            diff2_val = r.get("2일전대비")
            diff2 = fmt_diff_fn(diff2_val)
            diff2_color = "#e63946" if (diff2_val is not None and diff2_val >= 0) else "#457b9d"
            diff2_arrow = "▲" if (diff2_val is not None and diff2_val >= 0) else "▼"
            day2_t_str = f"{day2_t:.1f}°C" if day2_t is not None else "—"

            diff_rows = (
                f"<div class='popup-row'><span>전일</span><span>{yest_t_str} "
                f"<span style='color:{diff_color};font-weight:700'>({diff_arrow} {diff}°C)</span></span></div>"
                f"<div class='popup-row'><span>2일전</span><span>{day2_t_str} "
                f"<span style='color:{diff2_color};font-weight:700'>({diff2_arrow} {diff2}°C)</span></span></div>"
            )

        popup_html = (
            f"<div class='popup-inner' data-k='{'h' if field == '최근관측온도' else 'd'}'>"
            f"<div class='popup-head'><div class='popup-name'>{nm}</div><button class='detail-btn' type='button'>상세</button></div>"
            f"<div class='popup-body'><div class='popup-temp'>{t:.1f}<span class='unit'> °C</span></div>{extra_row}"
            f"{diff_rows}</div></div>"
        )
        icon_html = f"<div class='temp-marker' style='width:{size}px;height:{size}px;background:{bg};border:{border_css};font-size:{font_size}px;'>{label}</div>"
        marker_lines.append(
            f"  L.marker([{lat},{lng}],{{zIndexOffset:{z_offset},icon:L.divIcon({{className:'',html:{repr(icon_html)},iconSize:[{size},{size}],iconAnchor:[{size//2},{size//2}],popupAnchor:[0,-{size//2+6}]}})}})"
            f".addTo({group_var}).bindPopup({repr(popup_html)},{{className:'custom-popup',maxWidth:220}});"
        )
    return "\n".join(marker_lines), no_coord


# ── 관측소 팝업 '상세' 그래프 (대시보드에 그대로 들어가는 CSS·JS) ──
# ── 적조 / 산소부족 물덩어리 화면 (좌측 상단 타이틀 버튼으로 전환) ──
# 자료는 저장소의 redtide_data.js, hypoxia_data.js, hypoxia_png_1.js, hypoxia_png_2.js 에서
# 그 화면을 처음 열 때 불러온다. (나중에 적조·산소부족 수집 프로그램이 이 파일들만 새로 만들면 됨)
VIEWS_HTML = r"""<!-- ── 적조 / 산소부족 물덩어리 / 해파리 화면 (타이틀 버튼으로 전환) ── -->
<div class="vside" id="side-rt">
 <div class="v-hd"><span class="v-lbl">적조생물</span><select class="v-year" id="rt-year" aria-label="연도" hidden></select></div>
 <div class="v-seg" id="rt-tox" role="group" aria-label="적조생물"></div>
 <button class="v-sp" id="rt-sp" aria-expanded="false" hidden></button>
 <div class="v-spl" id="rt-spl" role="group" aria-label="종 선택" hidden></div>
 <div class="v-date"><button id="rt-prev" aria-label="이전 속보">‹</button><button class="v-day" id="rt-day" aria-label="날짜 선택" aria-expanded="false"></button><button id="rt-next" aria-label="다음 속보">›</button></div>
 <div class="v-cal" id="rt-cal" hidden></div>
 <div class="v-bar"><button class="v-play" id="rt-play" aria-label="재생"></button><input type="range" class="v-range" id="rt-range" step="any" min="0" value="0" aria-label="속보 날짜"></div>
 <div class="v-body" id="rt-body"><p class="v-empty">자료를 불러오는 중이에요…</p></div>
 <p class="v-up" id="rt-up"></p>
</div>
<div class="vside" id="side-hx">
 <div class="v-hd"><span class="v-lbl">해역</span><select class="v-year" id="hx-year" aria-label="연도" hidden></select></div>
 <div class="v-seg v-seg4" id="hx-tox" role="group" aria-label="해역"></div>
 <div class="v-date"><button id="hx-prev" aria-label="이전 속보">‹</button><button class="v-day" id="hx-day" aria-label="날짜 선택" aria-expanded="false"></button><button id="hx-next" aria-label="다음 속보">›</button></div>
 <div class="v-cal" id="hx-cal" hidden></div>
 <div class="v-bar"><button class="v-play" id="hx-play" aria-label="재생"></button><input type="range" class="v-range" id="hx-range" step="any" min="0" value="0" aria-label="속보 날짜"></div>
 <div class="v-body" id="hx-body"><p class="v-empty">자료를 불러오는 중이에요…</p></div>
</div>
<div class="vside" id="side-jf">
 <div class="v-hd"><span class="v-lbl">해파리 모니터링 주간보고</span></div>
 <div class="v-date"><button id="jf-prev" aria-label="이전 주">‹</button><button class="v-day" id="jf-day" aria-label="주간보고 고르기" aria-expanded="false"></button><button id="jf-next" aria-label="다음 주">›</button></div>
 <div class="v-spl" id="jf-wl" role="group" aria-label="주간보고 목록" hidden></div>
 <div class="v-bar"><button class="v-play" id="jf-play" aria-label="재생"></button><input type="range" class="v-range" id="jf-range" step="any" min="0" value="0" aria-label="주간보고"></div>
 <div class="v-seg" id="jf-sp" role="group" aria-label="해파리 종류"></div>
 <div class="v-body" id="jf-body"><p class="v-empty">자료를 불러오는 중이에요…</p></div>
 <p class="v-up" id="jf-up"></p>
</div>
<div class="vpanel" id="vp-rt">
 <div class="v-map" id="rt-map"></div>
 <div class="basemap-btn-group v-bm" aria-label="배경지도 선택"><button type="button" class="basemap-btn" data-mode="night">흑색지도</button><button type="button" class="basemap-btn" data-mode="white">백색지도</button><button type="button" class="basemap-btn" data-mode="satellite">영상지도</button></div>
 <div class="v-ov"><button type="button" id="rt-farm" aria-pressed="false">양식장</button></div>
</div>
<div class="vpanel" id="vp-hx">
 <div class="v-map" id="hx-map"></div>
 <div class="basemap-btn-group v-bm" aria-label="배경지도 선택"><button type="button" class="basemap-btn" data-mode="night">흑색지도</button><button type="button" class="basemap-btn" data-mode="white">백색지도</button><button type="button" class="basemap-btn" data-mode="satellite">영상지도</button></div>
 <div class="v-ov"><button type="button" id="hx-obs" aria-pressed="true" title="빈산소 실시간 관측소 18곳 (수온정보서비스)">실시간 관측</button><button type="button" id="hx-name" aria-pressed="false">정점 이름</button><button type="button" id="hx-fld" aria-pressed="true">분포도</button><button type="button" id="hx-farm" aria-pressed="false">양식장</button></div>
 <div class="hxb-lg" id="hxb-lg" hidden></div>
</div>
<div class="vpanel" id="vp-jf">
 <div class="v-map" id="jf-map"></div>
 <div class="basemap-btn-group v-bm" aria-label="배경지도 선택"><button type="button" class="basemap-btn" data-mode="night">흑색지도</button><button type="button" class="basemap-btn" data-mode="white">백색지도</button><button type="button" class="basemap-btn" data-mode="satellite">영상지도</button></div>
 <div class="v-ov"><button type="button" id="jf-wrn" aria-pressed="true" title="특보 해역 (발표문 해역도를 옮긴 참고용 경계)">특보<sup class="jf-ref">참고</sup></button><button type="button" id="jf-farm" aria-pressed="false">양식장</button></div>
 <div class="jf-lg" id="jf-lg"></div>
</div>
<div class="v-hist" id="jf-pic" hidden><div class="box jf-picbox" role="dialog" aria-modal="true" aria-label="원문 분포도" tabindex="-1"></div></div>
<div class="v-hist" id="hx-hist" hidden><div class="box" role="dialog" aria-modal="true" aria-label="해역 추이" tabindex="-1"></div></div>
<style>
/* ── 화면 전환: 고·저수온 / 적조 / 산소부족 물덩어리 / 해파리 ── */
.vside,.vpanel{display:none;}
body.v-rt .map-panel,body.v-rt .damage-panel,body.v-hx .map-panel,body.v-hx .damage-panel,body.v-jf .map-panel,body.v-jf .damage-panel{display:none!important;}
body.v-rt header>*:not(.fd-title):not(#side-rt),body.v-hx header>*:not(.fd-title):not(#side-hx),body.v-jf header>*:not(.fd-title):not(#side-jf){display:none!important;}
body.v-rt #side-rt,body.v-hx #side-hx,body.v-jf #side-jf{display:block;}
body.v-rt #vp-rt,body.v-hx #vp-hx,body.v-jf #vp-jf{display:block;}
.vpanel{position:relative;flex:1;width:100%;height:100vh;height:100dvh;min-width:0;}
.v-map{position:absolute;inset:0;background:#1b1b1b;}
.vpanel .basemap-btn-group{transition:margin-left .2s;}
@media (min-width:701px){ body:not(.side-closed) .vpanel .basemap-btn-group{margin-left:256px;} }

/* 지도 위 버튼 */
.v-ov{position:absolute;top:10px;right:10px;z-index:1200;display:flex;gap:6px;}
.v-ov button{height:36px;padding:0 14px;border:1px solid #ffffff1a;border-radius:12px;background:#262626;color:#d4d4d4;font-size:12.5px;font-weight:600;cursor:pointer;box-shadow:0 2px 8px #0003;white-space:nowrap;}
.v-ov button:hover{color:#fff;border-color:#777;}
.v-ov button[aria-pressed="true"]{background:#f1f1f1;border-color:#f1f1f1;color:#1b1b1b;}
@media (max-width:700px){ .v-ov{top:52px;right:7px;flex-direction:column;align-items:flex-end;} .v-ov button{height:32px;padding:0 11px;font-size:11.5px;} }

/* 왼쪽 메뉴 */
.vside{color:#fff;font-size:13px;line-height:1.5;padding:0 2px;}
.vside button{font:inherit;color:inherit;background:none;border:0;padding:0;cursor:pointer;text-align:left;}
.vside [hidden]{display:none!important;}
.v-hd{display:flex;align-items:center;justify-content:space-between;gap:8px;padding:0 8px;min-height:34px;}
.v-lbl{font-size:11px;color:#777;}
.v-year{-webkit-appearance:none;appearance:none;height:32px;padding:0 26px 0 12px;border:1px solid #ffffff1a;border-radius:10px;color:#fff;font-size:12.5px;cursor:pointer;background:#1b1b1b url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='10' height='7'%3E%3Cpath d='M1 1l4 4 4-4' fill='none' stroke='%239e9e9e' stroke-width='2'/%3E%3C/svg%3E") no-repeat right 10px center;}
.v-seg{display:flex;flex-wrap:wrap;gap:3px;margin-top:8px;padding:3px;background:#1b1b1b;border:1px solid #ffffff1a;border-radius:12px;}
.v-seg button{flex:1 1 0;min-width:0;height:32px;text-align:center;border-radius:8px;color:#9e9e9e;font-size:12px;font-weight:600;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;}
.v-seg4 button{flex:0 0 calc(25% - 3px);}
.v-seg button:hover{color:#fff;}
.v-seg button[aria-pressed="true"]{background:#f1f1f1;color:#1b1b1b;}
.v-sp{display:flex!important;align-items:center;justify-content:space-between;width:100%;min-height:40px;margin-top:6px;padding:6px 12px!important;background:#262626!important;border:1px solid #ffffff1a!important;border-radius:10px;font-weight:600;}
.v-sp[hidden]{display:none!important;}
.v-sp:after{content:"";width:6px;height:6px;border:solid #9e9e9e;border-width:0 2px 2px 0;transform:rotate(45deg);margin:-4px 2px 0 10px;flex-shrink:0;}
.v-sp small,.v-spl small{display:block;color:#9e9e9e;font-size:11px;font-weight:400;}
.v-spl{background:#262626;border:1px solid #ffffff1a;border-radius:12px;padding:4px;margin-top:4px;max-height:300px;overflow-y:auto;scrollbar-width:thin;scrollbar-color:#525252 transparent;}
.v-spl button{display:flex;justify-content:space-between;align-items:center;width:100%;padding:7px 9px;border-radius:8px;font-size:12.5px;}
.v-spl button:hover{background:#303030;}
.v-spl button[aria-pressed="true"]{background:#f1f1f1;color:#1b1b1b;}
.v-spl button[aria-pressed="true"] small{color:#525252;}
.v-spl u{text-decoration:none;text-align:right;font-size:12px;white-space:nowrap;margin-left:10px;}
.v-date{display:flex;align-items:center;margin-top:10px;}
.v-date button{width:36px;height:36px;text-align:center!important;font-size:20px;line-height:1;color:#9e9e9e;border-radius:10px;}
.v-date button:hover{background:#262626;color:#fff;}
.v-date button:disabled{opacity:.25;cursor:default;background:none;}
.v-date .v-day{flex:1;width:auto;font-size:14px;font-weight:700;color:#fff;text-align:center!important;}
.v-day:after{content:"";display:inline-block;width:5px;height:5px;border:solid #9e9e9e;border-width:0 2px 2px 0;transform:rotate(45deg);margin:0 0 3px 8px;}
.v-cal{background:#262626;border:1px solid #ffffff1a;border-radius:12px;padding:8px;margin:4px 0 8px;}
.v-cal .mv{display:flex;align-items:center;}
.v-cal .mv button{width:32px;height:32px;text-align:center;font-size:18px;color:#9e9e9e;border-radius:8px;}
.v-cal .mv button:hover{background:#303030;}
.v-cal .mv button:disabled{opacity:.25;}
.v-cal .mv span{flex:1;text-align:center;font-weight:600;}
.v-cal table{width:100%;border-collapse:collapse;table-layout:fixed;margin-top:4px;}
.v-cal th{font-size:10.5px;font-weight:400;color:#9e9e9e;padding:3px 0;}
.v-cal td{padding:1px;text-align:center;font-size:12px;color:#525252;height:30px;}
.v-cal td button{width:28px;height:28px;text-align:center;border-radius:50%;color:#fff;font-weight:600;background:#3a3a3a;font-size:12px;}
.v-cal td button:hover{background:#4d4d4d;}
.v-cal td button.ar{color:#f66570;}
.v-cal td button[aria-pressed="true"]{background:#f1f1f1;color:#1b1b1b;}
.v-cal td button.ar[aria-pressed="true"]{color:#e42939;}
.v-cal p{margin:6px 4px 0;font-size:11px;color:#9e9e9e;}
.v-bar{display:flex;align-items:center;margin-top:4px;padding:0 4px;}
.v-play{width:34px;height:34px;flex-shrink:0;border-radius:50%;background:#303030!important;display:flex;align-items:center;justify-content:center;margin-right:10px;}
.v-play:hover{background:#3a3a3a!important;}
.v-play:disabled{opacity:.3;cursor:default;}
.v-play:before{content:"";border-style:solid;border-width:6px 0 6px 9px;border-color:transparent transparent transparent #fff;margin-left:3px;}
.v-play.on:before{width:9px;height:11px;border-width:0 3px;border-color:#fff;margin:0;}
.v-range{-webkit-appearance:none;appearance:none;width:100%;height:22px;background:none;margin:0;cursor:pointer;}
.v-range::-webkit-slider-runnable-track{height:4px;border-radius:2px;background:#525252;}
.v-range::-moz-range-track{height:4px;border-radius:2px;background:#525252;}
.v-range::-webkit-slider-thumb{-webkit-appearance:none;width:16px;height:16px;border-radius:50%;background:#fff;margin-top:-6px;}
.v-range::-moz-range-thumb{width:16px;height:16px;border:0;border-radius:50%;background:#fff;}
.v-body h2{font-size:13.5px;margin:18px 8px 4px;font-weight:700;color:#fff;}
.v-body .it{display:flex;align-items:center;width:100%;padding:8px;border-radius:10px;}
.v-body button.it:hover{background:#262626;}
.v-body .it i{margin-right:10px;width:9px;height:9px;border-radius:50%;flex-shrink:0;}
.v-body .it span{flex:1;min-width:0;}
.v-body .it b{display:block;font-weight:600;font-size:13px;word-break:keep-all;}
.v-body .it small{display:block;color:#9e9e9e;font-size:11.5px;}
.v-body .it u{margin-left:10px;text-decoration:none;font-weight:700;font-variant-numeric:tabular-nums;white-space:nowrap;text-align:right;}
.v-body .it u small{font-weight:400;}
.v-empty{color:#9e9e9e;margin:8px;}
.v-body .big{background:#262626;border:1px solid #ffffff1a;border-radius:12px;padding:12px 14px;margin-top:14px;}
.v-body .big small{display:block;color:#9e9e9e;font-size:11.5px;}
.v-body .big strong{display:block;font-size:20px;letter-spacing:-.02em;margin:2px 0;}
.v-body .ha{font-style:normal;color:#f66570;font-size:12px;font-weight:600;}
.v-body .cap{color:#9e9e9e;font-size:11.5px;margin:0 8px 4px;}
.v-body .src{white-space:pre-line;color:#d4d4d4;font-size:12px;line-height:1.65;margin:4px 0 0;}
.v-body .lnk{display:inline-block;margin:8px 8px 0;color:#8fc4ff;font-size:12px;}
.v-body .so .lnk{margin-left:0;}
.v-body details{margin:12px 0 0;}
.v-body summary{list-style:none;cursor:pointer;display:flex;justify-content:space-between;align-items:center;font-size:13.5px;font-weight:700;padding:6px 8px;border-radius:10px;}
.v-body summary:hover{background:#262626;}
.v-body summary::-webkit-details-marker{display:none;}
.v-body summary:after{content:"";width:6px;height:6px;border:solid #9e9e9e;border-width:0 2px 2px 0;transform:rotate(45deg);margin:-3px 4px 0;}
.v-body details[open] summary:after{transform:rotate(225deg);margin-top:4px;}
.v-body summary em{font-style:normal;color:#9e9e9e;font-weight:500;margin-left:6px;font-size:12px;}
.v-body .so{background:#262626;border:1px solid #ffffff1a;border-radius:12px;padding:4px 6px 10px;margin-top:6px;}
.v-body .so summary{font-size:12.5px;}
.v-body .so .src,.v-body .so .lnk{padding:0 8px;}
.v-up{color:#777;font-size:11px;margin:18px 8px 0;}

/* 지도 안 글자·팝업 */
.vpanel .leaflet-container{background:#1b1b1b;}
.vpanel .leaflet-popup-content-wrapper{background:#262626;color:#fff;border:1px solid #ffffff1a;border-radius:12px;box-shadow:0 4px 20px #0008;}
.vpanel .leaflet-popup-tip{background:#262626;}
.vpanel .leaflet-popup-content{margin:14px 16px;min-width:200px;max-height:280px;overflow:auto;font-size:13px;line-height:1.5;}
.vpanel .leaflet-container a.leaflet-popup-close-button{color:#9e9e9e;top:6px;right:6px;}
.vpanel .leaflet-control-attribution{background:none!important;color:#777!important;font-size:10px;}
.vpanel .leaflet-control-attribution a{color:#888!important;}
.vpanel .pp b{font-size:14px;display:block;padding-right:14px;}
.vpanel .pp .r{margin-top:10px;display:flex;justify-content:space-between;gap:16px;}
.vpanel .pp .r span:last-child{text-align:right;font-weight:600;white-space:nowrap;}
.vpanel .pp small{display:block;color:#9e9e9e;font-weight:400;font-size:11.5px;}
.vpanel .more{display:block;width:100%;height:34px;margin-top:12px;border:0;border-radius:10px;background:#3a3a3a;color:#fff;font-weight:600;font-size:12.5px;text-align:center;cursor:pointer;}
.vpanel .more:hover{background:#4a4a4a;}
.vpanel .lb,.vpanel .city{background:none;border:0;box-shadow:none;padding:0;white-space:nowrap;text-shadow:0 0 4px #000,0 0 4px #000,0 0 6px #000;}
.vpanel .lb:before{display:none;}
.vpanel .lb{color:#fff;font-size:12px;font-weight:600;transition:opacity .35s ease;}
.vpanel .city{color:#9e9e9e;font-size:11.5px;text-align:center;}
.vpanel .lb.off,.vpanel .city.off{opacity:0!important;}
.vpanel .lb.hv{opacity:1!important;}
.vpanel.no-city .leaflet-city-pane{display:none;}
.vpanel .leaflet-image-layer{image-rendering:auto;}

/* 해역 추이 창 */
.v-hist{position:fixed;inset:0;z-index:2000;background:#0009;display:flex;align-items:center;justify-content:center;padding:20px;}
.v-hist[hidden]{display:none;}
.v-hist .box{width:560px;max-width:100%;max-height:100%;overflow-y:auto;background:#262626;border:1px solid #ffffff1a;border-radius:16px;padding:20px 22px 22px;outline:none;color:#fff;font-size:13px;scrollbar-width:thin;scrollbar-color:#525252 transparent;}
.v-hist .top{display:flex;justify-content:space-between;align-items:center;}
.v-hist .top h2{margin:0;font-size:18px;}
.v-hist .x{width:32px;height:32px;border:1px solid #ffffff1a;border-radius:8px;background:#303030;color:#d4d4d4;font-size:18px;line-height:1;cursor:pointer;}
.v-hist .x:hover{background:#3a3a3a;color:#fff;}
.v-hist .ch{position:relative;}
.v-hist .tip{position:absolute;top:14px;z-index:2;background:#3a3a3a;border-radius:10px;padding:8px 12px;font-size:12px;white-space:nowrap;pointer-events:none;box-shadow:0 4px 16px #0008;}
.v-hist .tip div{margin-top:3px;}
.v-hist .tip small{display:block;color:#b8b8b8;font-size:11px;}
.v-hist .go{cursor:pointer;}
.v-hist .go:hover td{background:#303030;}
.v-hist .note{color:#9e9e9e;font-size:11.5px;margin:6px 0 0;}
.v-hist .sum{color:#d4d4d4;margin:12px 0 0;font-size:12.5px;}
.v-hist svg{display:block;width:100%;height:auto;margin-top:10px;}
.v-hist h3{font-size:13.5px;margin:18px 0 4px;}
.v-hist table{width:100%;border-collapse:collapse;font-size:12.5px;}
.v-hist td{padding:8px 0;border-top:1px solid #ffffff1a;vertical-align:top;}
.v-hist td+td{padding-left:10px;}
.v-hist td:last-child{text-align:right;font-weight:600;white-space:nowrap;}
.v-hist td small{display:block;color:#9e9e9e;font-weight:400;font-size:11px;}
.v-hist .yc{display:inline-block;width:9px;height:9px;border-radius:50%;margin-right:7px;}
@media (max-width:700px){ .v-hist{padding:0;align-items:flex-end;} .v-hist .box{border-radius:16px 16px 0 0;max-height:92%;padding:18px 16px;} }

/* ── 해파리 ── */
#jf-wl{max-height:340px;}
#jf-sp{margin-top:10px;display:grid;grid-template-columns:repeat(3,1fr);gap:3px;}
#jf-sp button{height:30px;padding:0 6px;font-size:11.5px;text-align:left;display:flex;align-items:center;justify-content:flex-start;}
#jf-sp button i{display:inline-block;width:8px;height:8px;border-radius:50%;margin-right:5px;flex-shrink:0;}
#jf-sp button{color:#d4d4d4;background:#262626;font-weight:600;}
#jf-sp button.na{background:none;opacity:.32;cursor:default;font-weight:500;}
#jf-sp button.na i{background:#777!important;}
#jf-sp button[aria-pressed="true"]{background:#f1f1f1;color:#1b1b1b;}
.v-body .wn{background:#262626;border:1px solid #ffffff1a;border-radius:12px;padding:12px 14px;margin-top:14px;}
.v-body .wn>small{display:block;color:#9e9e9e;font-size:11.5px;}
.v-body .wn strong{display:block;font-size:17px;letter-spacing:-.02em;margin:2px 0 4px;}
.v-body .wn .ar{display:flex;align-items:center;gap:8px;padding:5px 0;border-top:1px solid #ffffff12;font-size:12.5px;}
.v-body .wn .ar:first-of-type{border-top:0;}
.v-body .wn .ar span{flex:1;min-width:0;}
.v-body .wn .ar small{display:block;color:#9e9e9e;font-size:11px;}
.jf-lv{display:inline-block;font-style:normal;padding:2px 8px;border-radius:999px;font-size:11px;font-weight:700;color:#1b1b1b;white-space:nowrap;}
.v-body .spc{background:#1f1f1f;border:1px solid #ffffff14;border-radius:12px;padding:10px 12px;margin-top:8px;}
.v-body .spc .t{display:flex;align-items:center;gap:8px;}
.v-body .spc .t i{width:10px;height:10px;border-radius:50%;flex-shrink:0;}
.v-body .spc .t b{flex:1;font-size:13.5px;}
.v-body .tx{font-size:10.5px;padding:1px 7px;border-radius:999px;border:1px solid #ffffff30;color:#d4d4d4;white-space:nowrap;}
.v-body .tx.k{border-color:#ff6b70;color:#ff8a84;}
.v-body .spc .rt{display:flex;align-items:flex-end;gap:10px;margin-top:6px;}
.v-body .spc .rt strong{font-size:20px;letter-spacing:-.02em;}
.v-body .spc .rt small{color:#9e9e9e;font-size:11px;}
.v-body .spc .rt svg{margin-left:auto;}
.v-body .spc .up{color:#ff8a84;font-weight:700;font-size:12px;}
.v-body .spc .dn{color:#6ea8ff;font-weight:700;font-size:12px;}
.v-body .spc .st{margin-top:6px;font-size:12px;color:#d4d4d4;line-height:1.6;}
.v-body .spc .st em{font-style:normal;font-size:11px;color:#9e9e9e;margin-right:4px;}
.v-body .spc .st button{display:inline;color:#d4d4d4;text-decoration:underline dotted #777;text-underline-offset:3px;}
.v-body .spc .st button:hover{color:#fff;}
.v-body .sm{margin:4px 8px 0;padding:0;list-style:none;font-size:12px;color:#d4d4d4;}
.v-body .sm li{padding:3px 0;}
.v-body .sm b{color:#fff;font-weight:600;}
.v-body table.rg{width:calc(100% - 8px);margin:4px 4px 0;border-collapse:collapse;font-size:12px;font-variant-numeric:tabular-nums;}
.v-body table.rg th{font-weight:400;color:#9e9e9e;font-size:11px;padding:4px 2px;text-align:right;}
.v-body table.rg th:first-child,.v-body table.rg td:first-child{text-align:left;}
.v-body table.rg td{padding:5px 2px;border-top:1px solid #ffffff12;text-align:right;}
.v-body table.rg td span{display:inline-block;min-width:38px;padding:1px 4px;border-radius:5px;}
.v-body .txt{white-space:pre-line;color:#d4d4d4;font-size:12px;line-height:1.65;margin:4px 8px 0;}
.v-body .fl{display:flex;gap:10px;padding:7px 8px;border-top:1px solid #ffffff12;font-size:12px;}
.v-body .fl:first-child{border-top:0;}
.v-body .fl>small{color:#9e9e9e;white-space:nowrap;min-width:44px;}
.v-body .fl a{color:#d4d4d4;}
.v-body .fl.cur{background:#ffffff0d;border-radius:8px;}
.jf-lg{position:absolute;left:10px;bottom:22px;z-index:1100;background:#262626e6;border:1px solid #ffffff1a;border-radius:12px;padding:8px 10px;font-size:11.5px;color:#d4d4d4;line-height:1.7;pointer-events:none;transition:margin-left .2s;}
.jf-lg i{display:inline-block;width:9px;height:9px;border-radius:50%;margin-right:5px;vertical-align:0;}
.jf-lg i.h{box-shadow:0 0 0 2px #fff;}
.jf-lg:empty{display:none;}
@media (min-width:701px){ body:not(.side-closed) .jf-lg{margin-left:256px;} }
@media (max-width:700px){ .jf-lg{bottom:40px;left:7px;font-size:10.5px;} }
.vpanel .jf-zone{background:none;border:0;}
.vpanel .jf-zone span{display:inline-block;transform:translate(-50%,-50%);padding:3px 9px;border-radius:999px;font-size:11.5px;font-weight:700;color:#1b1b1b;white-space:nowrap;box-shadow:0 2px 8px #0008;}
.jf-picbox{width:760px!important;padding:16px!important;}
.jf-picbox img{display:block;width:100%;height:auto;border-radius:8px;background:#fff;margin-top:10px;}
.jf-picbox p{color:#9e9e9e;font-size:11.5px;margin:8px 0 0;}

.vpanel .jfm{background:none;border:0;}
.vpanel .jfm span{display:flex;gap:2px;padding:3px;border-radius:999px;background:#1b1b1bd0;border:1px solid #ffffff30;transform:translate(-50%,-50%);width:max-content;cursor:pointer;}
.vpanel .jfm i{display:block;width:10px;height:10px;border-radius:50%;}
.vpanel .jfm i.h{width:12px;height:12px;margin:-1px 0;box-shadow:0 0 0 2px #fff;}

.v-body .wn .pic,.v-body .fl .pic{display:inline-block;margin-top:4px;padding:2px 9px;border:1px solid #ffffff30!important;border-radius:999px;font-size:11px;color:#d4d4d4;}
.v-body .fl .pic{margin-left:6px;margin-top:0;}
.v-body .wn .pic:hover,.v-body .fl .pic:hover{background:#3a3a3a;color:#fff;}
.jf-picbox .cap{color:#d4d4d4;font-size:12.5px;margin:14px 0 0;}

.v-ov .jf-ref{font-size:9px;font-weight:500;margin-left:2px;vertical-align:super;line-height:0;opacity:.75;}
#jf-map .leaflet-interactive:focus,#jf-map path:focus,#jf-map .leaflet-marker-icon:focus{outline:none;}
.pp .zh{margin-top:8px;padding-top:6px;border-top:1px solid #ffffff1f;}
.pp .zh>small{display:block;color:#9e9e9e;font-size:11px;margin-bottom:2px;}
.pp .zh .r.fut{opacity:.45;}

/* 빈산소 실시간 관측소 */
.hxb-lg{position:absolute;right:10px;bottom:22px;z-index:1000;background:#262626;border:1px solid #ffffff1a;border-radius:10px;color:#d4d4d4;padding:8px 10px 6px;font-size:11px;line-height:1.45;width:124px;box-sizing:border-box;}
.hxb-lg .t{font-weight:700;color:#fff;font-size:11.5px;margin-bottom:3px;white-space:nowrap}
.hxb-lg .t span{font-weight:500;color:#9e9e9e;font-size:10px}
.hxb-lg .r{display:flex;align-items:center;gap:6px;font-weight:600;white-space:nowrap}
.hxb-lg .r i{width:10px;height:10px;border-radius:50%;flex-shrink:0}
.hxb-lg .f{margin-top:5px;padding-top:4px;border-top:1px solid #ffffff14;color:#9e9e9e;font-size:10.5px;white-space:normal}
.hxb-pop .h{font-weight:700;font-size:13px}
.hxb-pop .h span{font-weight:500;color:#9e9e9e;font-size:11px}
.hxb-pop .t{color:#9e9e9e;font-size:11px;margin:2px 0 6px}
.hxb-pop table{border-collapse:collapse;width:100%;font-size:12px}
.hxb-pop td{padding:2px 0}
.hxb-pop td.d{color:#9e9e9e;font-size:11px;padding:0 8px}
.hxb-pop td.v{text-align:right;font-weight:700;white-space:nowrap}
.hxb-pop td.v small{font-weight:500;font-size:10px;color:#9e9e9e}
.hxb-pop td .x{font-weight:500;color:#9e9e9e;font-size:11px}
.hxb-pop .s{margin-top:6px;color:#777;font-size:10px}
.hxb-tip{background:#262626!important;border:1px solid #ffffff1a!important;color:#fff!important;font-size:11px!important;padding:2px 7px!important;box-shadow:none!important}
.hxb-tip::before{display:none!important}
@media (max-width:760px){.hxb-lg{right:7px;bottom:18px;width:118px;padding:7px 9px 5px}}
</style>
<script>
/* ── 화면 전환: 고·저수온 / 적조 / 산소부족 물덩어리 / 해파리 ── */
(function(){
var TITLES={suon:'고·저수온 현황',redtide:'적조 현황',hypoxia:'산소부족 물덩어리 현황',jelly:'해파리 현황'};
var CLS={redtide:'v-rt',hypoxia:'v-hx',jelly:'v-jf'};
var header=document.querySelector('header');
['side-rt','side-hx','side-jf'].forEach(function(id){header.appendChild(document.getElementById(id))});
var V={cur:'suon',redtide:{key:'rt'},hypoxia:{key:'hx'},jelly:{key:'jf'}};
var mobile=matchMedia('(max-width:700px)');

/* ── 공통: 배경지도, 양식장, 도시 이름, 지도 맞춤 ── */
function sidePad(){return(!document.body.classList.contains('side-closed')&&!mobile.matches)?256:0}
function fitTo(map,b,o){o=o||{};var p=o.padding||[24,24];map.fitBounds(b,{paddingTopLeft:[p[0]+sidePad(),p[1]+44],paddingBottomRight:[p[0],p[1]],maxZoom:o.maxZoom,animate:false})}
function setBM(v,mode){if(!v.map||v.bm===mode)return;var ls=v.layers;Object.keys(ls).forEach(function(m){if(m!==mode&&v.map.hasLayer(ls[m]))v.map.removeLayer(ls[m])});if(!v.map.hasLayer(ls[mode]))ls[mode].addTo(v.map);v.bm=mode;if(v.onBM)v.onBM(mode);
 var p=document.getElementById('vp-'+v.key);p.classList.toggle('no-city',mode==='white');
 p.querySelectorAll('.v-bm .basemap-btn').forEach(function(b){b.classList.toggle('active',b.getAttribute('data-mode')===mode)})}
function mkBase(v,map){v.map=map;v.layers=buildBaseLayers();setBM(v,V.bm||'night');
 document.querySelector('#vp-'+v.key+' .v-bm').addEventListener('click',function(e){var b=e.target.closest('[data-mode]');if(b)setBM(v,b.getAttribute('data-mode'))})}
function mkCities(map,labels){return labels.map(function(c){return L.marker([c[1],c[2]],{pane:'city',interactive:false,keyboard:false,icon:L.divIcon({className:'city',html:c[0],iconSize:[56,18]})}).addTo(map)})}
function mkFarms(map,pane,renderer){var g=window.AQUACULTURE_FARMS_GEOJSON;if(!g||!g.features)return null;
 var st=function(f){var m=FARM_CATEGORY_META[(f.properties||{}).cat]||FARM_CATEGORY_META.mixed;return{color:m.color,weight:1,opacity:.9,fillColor:m.color,fillOpacity:.3}};
 var lay=L.geoJSON(g,{pane:pane,renderer:renderer,coordsToLatLng:function(c){return L.latLng(c[1]+FARM_OFFSET.lat,c[0]+FARM_OFFSET.lng)},style:st,
  onEachFeature:function(f,l){l.bindPopup(function(){return farmPopupHtml(f.properties)},{className:'farm-popup',maxWidth:290});l.on('mouseover',function(){l.setStyle({weight:2.5,fillOpacity:.65})});l.on('mouseout',function(){lay.resetStyle(l)})}});
 return lay}
function load(src,ready,cb,fail){if(ready())return cb();var s=document.createElement('script');s.src=src;s.onload=function(){ready()?cb():fail()};s.onerror=fail;document.head.appendChild(s)}
function failMsg(id){return function(){var b=document.getElementById(id);if(b)b.innerHTML='<p class="v-empty">자료를 불러오지 못했어요. 잠시 뒤 새로고침해 주세요.</p>'}}

/* ── 화면 바꾸기 ── */
function curBM(){if(V.cur==='suon'){var i=document.getElementById('panel-1').classList.contains('active')?1:0;return basemapMode[i]}return V[V.cur].bm||'night'}
function setView(v,quiet){if(!TITLES[v])v='suon';var bm=curBM();V.bm=bm;V.cur=v;
 document.body.classList.remove('v-rt','v-hx','v-jf');if(CLS[v])document.body.classList.add(CLS[v]);
 var tb=document.querySelector('.fd-title-btn');if(tb)tb.firstChild.nodeValue=TITLES[v];
 document.querySelectorAll('.fd-menu [data-view]').forEach(function(b){if(b.getAttribute('data-view')===v)b.setAttribute('aria-current','page');else b.removeAttribute('aria-current')});
 document.title=v==='suon'?'수산재해현황':TITLES[v]+' · 수산재해현황';
 if(v==='suon'){[0,1].forEach(function(i){if(maps[i])setBasemap(i,bm);else basemapMode[i]=bm});
  var dmg=document.getElementById('panel-2');document.body.style.overflow=dmg&&dmg.classList.contains('active')?'auto':'hidden';
  setTimeout(function(){maps.forEach(function(m){if(m)m.invalidateSize()})},30)}
 else{document.body.style.overflow='hidden';var o=V[v];if(o.map){setBM(o,bm);setTimeout(function(){o.map.invalidateSize()},30)}else({redtide:startRT,hypoxia:startHX,jelly:startJF}[v])()}
 if(!quiet&&mobile.matches&&!document.body.classList.contains('side-closed'))document.getElementById('side-btn').click()}
window.fdSetView=setView;window.fdViews=V;
var tm=document.querySelector('.fd-menu');
if(tm)tm.addEventListener('click',function(e){var b=e.target.closest('[data-view]');if(b)setView(b.getAttribute('data-view'))});

/* ════════ 적조 ════════ */
function startRT(){load('redtide_data.js',function(){return!!window.RT_DATA},initRT,failMsg('rt-body'))}
function initRT(){if(V.redtide.map)return;
var $=function(i){return document.getElementById('rt-'+i)},esc=function(s){return String(s==null?'':s).replace(/[&<>"]/g,function(c){return{'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]})};
var each=function(q,f,r){[].forEach.call((r||document).querySelectorAll(q),f)};
var D=RT_DATA.D,UP=RT_DATA.up;
var md=function(d){var p=d.split('-');return+p[1]+'월 '+ +p[2]+'일'},ymd=function(d){return d.slice(0,4)+'년 '+md(d)},dot=function(d){var p=d.split('-');return+p[0]+'.'+ +p[1]+'.'+ +p[2]+'.'};
var map=L.map('rt-map',{zoomControl:false,preferCanvas:true,maxBounds:[[31,121],[41,135]],minZoom:7,maxZoom:16}).setView([34.72,127.9],9);
map.attributionControl.setPrefix('Leaflet').addAttribution('자료: 국립수산과학원 적조정보시스템');
map.createPane('farm').style.zIndex=350;map.createPane('cell').style.zIndex=370;map.createPane('city').style.zIndex=360;map.getPane('city').style.pointerEvents='none';map.getPane('cell').style.pointerEvents='none';
mkBase(V.redtide,map);
var PAD=Math.min(innerWidth,innerHeight)<700?1:.5,fr=L.canvas({pane:'farm',padding:PAD});
var cities=[];
var farms=null;
$('farm').onclick=function(){if(!farms)farms=mkFarms(map,'farm',fr);if(!farms)return;var on=!map.hasLayer(farms);if(on)farms.addTo(map);else map.removeLayer(farms);this.setAttribute('aria-pressed',on)};
map.getPane('cell').style.opacity=.78;
var CO='코클로디니움',TAB={all:'전체',co:CO,etc:'그 외'},link=function(b){return'https://www.nifs.go.kr/rtm/TRS/450/view.do?codNews='+b.id};
var nf=function(v){return String(v).replace(/\B(?=(\d{3})+$)/g,',')},num=function(s){s=String(s);var p=s.split('.');return nf(p[0])+(p[1]?'.'+p[1]:'')};
var dens=function(s){if(s[0]=='없음')return'미출현';var p=s[2].split('~');if(!s[2]||!p[0]&&!p[1])return'수치 없음';if(+p[1]===0&&+p[0]===0)return'미출현';return p[0]==p[1]?num(p[0]):num(p[0])+'~'+num(p[1])};
/* 15초 칸: 원본 페이지와 같은 크기 */
D.forEach(function(b){var o=[],c=b.c,i,k;for(i=0;i<c.length;i+=3)for(k=0;k<c[i+2];k++)o.push(c[i]*1e5+c[i+1]+k);b.k=o});
var km=function(y){var a=(y+.5)/240*Math.PI/180;return .46250*.46383*Math.cos(a)};
var area=function(ks){var s=0;ks.forEach(function(k){s+=km(Math.floor(k/1e5))});return s},ar=function(v){return v<10?v.toFixed(1):nf(Math.round(v))};
var union=function(bs){var u={},o=[];bs.forEach(function(b){b.k.forEach(function(k){if(!u[k]){u[k]=1;o.push(k)}})});return o.sort(function(a,b){return a-b})};
var shape=function(ks){var o=[],i=0;while(i<ks.length){var n=1;while(ks[i+n]==ks[i]+n)n++;var y=Math.floor(ks[i]/1e5)/240,x=ks[i]%1e5/240,w=n/240,h=1/240;o.push([[[y,x],[y+h,x],[y+h,x+w],[y,x+w]]]);i+=n}return o};
var cr=L.canvas({pane:'cell',padding:PAD}),red=null;
var paint=function(ks,pane,rd,c){return ks.length?L.polygon(shape(ks),{pane:pane,renderer:rd,interactive:false,smoothFactor:0,color:c,weight:1,opacity:1,fillColor:c,fillOpacity:1}).addTo(map):null};
function tidy(){var used=[],z=map.getZoom();cities.forEach(function(c){var el=c.getElement();if(!el)return;var r=el.getBoundingClientRect(),no=z>=12||used.some(function(u){return r.left<u.right+4&&r.right>u.left-4&&r.top<u.bottom&&r.bottom>u.top});el.classList.toggle('off',no);if(!no)used.push(r)})}
map.on('zoomend moveend',function(){requestAnimationFrame(tidy)});
map.on('move',function(){if(map._animatingZoom)return;var a=map.containerPointToLayerPoint([-60,-60]),b=map.containerPointToLayerPoint(map.getSize().add([60,60]));
 [fr,cr].forEach(function(r){if(r._map&&r._bounds&&r._zoom===map.getZoom()&&!r._bounds.contains(L.bounds(a,b)))r._update()})});
var scope='all',kind='',list=[],at=0,lo=0,hi=0,whole=false,playing=false,raf=0,now=[];
var sk=function(s){return s[1].replace(/ sp\.$/,' spp.')},isEtc=function(s){return s[0]!=CO&&s[0]!='없음'};
var okB=function(b){return scope=='all'||b.s.some(function(s){return scope=='co'?s[0]==CO:isEtc(s)&&(!kind||sk(s)==kind)})};
var hasA=function(x){return x.b.some(function(b){return b.k.length})};
var yr=function(s){return s.date.slice(0,4)};
function toArea(){var a=at;while(a>0&&(whole||yr(list[a])==yr(list[at]))&&!hasA(list[a]))a--;if(hasA(list[a])&&(whole||yr(list[a])==yr(list[at])))at=a}
function pick(s,keep){scope=s;var d={};D.filter(okB).forEach(function(b){(d[b.d]=d[b.d]||[]).push(b)});
 list=Object.keys(d).sort().map(function(k){return{date:k,b:d[k]}});at=list.length-1;if(keep)while(at>0&&list[at].date>keep)at--;else toArea();
 each('#rt-tox button',function(b){b.setAttribute('aria-pressed',b.getAttribute('data-t')==s)});
 var ys=[];list.forEach(function(x){if(ys.indexOf(yr(x))<0)ys.unshift(yr(x))});
 $('year').hidden=false;$('year').innerHTML=(ys.length>1?'<option value="all">전체 '+ys[ys.length-1]+'~'+ys[0]+'</option>':'<option value="all">'+ys[0]+'년</option>')+(ys.length>1?ys:[]).map(function(y){return'<option value="'+y+'">'+y+'년</option>'}).join('');year()}
function year(){var y=yr(list[at]);if(whole){lo=0;hi=list.length-1}else{lo=0;while(yr(list[lo])!=y)lo++;hi=list.length-1;while(yr(list[hi])!=y)hi--}
 $('year').value=whole?'all':y;$('range').min=lo;$('range').max=hi;draw()}
function card(b){var pair=b.n.length==b.s.length,h='';
 if(pair)h=b.n.map(function(n,i){var s=b.s[i];return'<div class="it"><span><b>'+esc(n[0]=='-'?'전 해역':n[0])+'</b><small>'+esc(s[0])+(n[1]?', '+n[1]+'℃':'')+'</small></span><u>'+dens(s)+(/\d/.test(dens(s))?'<small>개체/mL</small>':'')+'</u></div>'}).join('');
 else h=b.n.map(function(n){return'<div class="it"><span><b>'+esc(n[0])+'</b>'+(n[1]?'<small>'+n[1]+'℃</small>':'')+'</span></div>'}).join('')+b.s.map(function(s){return'<div class="it"><span>'+esc(s[0])+'</span><u>'+dens(s)+(/\d/.test(dens(s))?'<small>개체/mL</small>':'')+'</u></div>'}).join('');
 return h+'<a class="lnk" target="_blank" rel="noopener" href="'+link(b)+'">수과원 속보 열기</a>'}
function draw(){if(at<lo||at>hi)return year();
 var S=list[at];if(!playing)$('range').value=at;$('range').disabled=$('play').disabled=hi-lo<1;$('prev').disabled=at<=0;$('next').disabled=at>=list.length-1;
 $('day').textContent=ymd(S.date);if(!$('cal').hidden)calendar(S.date);
 now=S.b;var ks=union(now);map.closePopup();if(red)map.removeLayer(red);red=paint(ks,'cell',cr,'#f04452');
 if(red&&!playing&&!map.getBounds().intersects(red.getBounds()))fitTo(map,red.getBounds(),{padding:[60,60],maxZoom:10});
 $('body').innerHTML='<div class="big"><small>이날 표시된 적조 면적</small><strong>'+(ks.length?'약 '+ar(area(ks))+' km²':'없음')+'</strong>'+(ks.length?'':'<small>이날 속보에는 면적이 입력되지 않았어요</small>')+'</div>'+S.b.map(function(b){return'<h2>속보 내용'+(S.b.length>1&&b.k.length?' <em class="ha">'+ar(area(b.k))+' km²</em>':'')+'</h2>'+card(b)}).join('');
 requestAnimationFrame(tidy)}
map.on('click',function(e){var k=Math.floor(e.latlng.lat*240+1e-6)*1e5+Math.floor(e.latlng.lng*240+1e-6);if(!now.some(function(b){return b.k.indexOf(k)>=0}))return;
 var r=D.filter(function(b){return okB(b)&&b.k.indexOf(k)>=0});
 L.popup({maxWidth:320}).setLatLng(e.latlng).setContent('<div class="pp"><b>적조 기록 '+r.length+'회</b><small>이 칸(약 0.4×0.5 km)이 포함된 모든 속보</small>'+r.slice().reverse().map(function(b){var o=[];b.s.forEach(function(s){if(o.indexOf(s[0])<0)o.push(s[0])});return'<div class="r"><span>'+dot(b.d)+'<small>'+esc(b.n.length?b.n[0][0]+(b.n.length>1?' 외 '+(b.n.length-1)+'곳':''):'')+'</small></span><span>'+esc(o.join(', '))+'</span></div>'}).join('')+'</div>').openOn(map)});
function stop(){if(!playing)return;playing=false;cancelAnimationFrame(raf);$('play').classList.remove('on');$('play').setAttribute('aria-label','재생')}
$('play').onclick=function(){if(playing){stop();draw();return}if(at>=hi)at=lo;playing=true;this.classList.add('on');this.setAttribute('aria-label','일시정지');draw();var p=at,t0=performance.now(),step=whole?200:450;
 var go=function(t){if(!playing)return;p=Math.min(hi,p+Math.max(0,Math.min(t-t0,step))/step);t0=t;$('range').value=p;var k=Math.floor(p+1e-6);if(k!=at){at=k;if(at>=hi)stop();draw()}if(playing)raf=requestAnimationFrame(go)};raf=requestAnimationFrame(go)};
$('prev').onclick=function(){stop();at--;draw()};$('next').onclick=function(){stop();at++;draw()};
$('range').oninput=function(){var v=this.value;stop();var k=Math.round(+v);if(k!=at){at=k;draw();this.value=v}};$('range').onchange=function(){if(!playing){at=Math.round(+this.value);draw()}};
$('range').onkeydown=function(e){var d={ArrowLeft:-1,ArrowDown:-1,ArrowRight:1,ArrowUp:1}[e.key];if(!d)return;e.preventDefault();stop();at=Math.max(lo,Math.min(hi,at+d));draw()};
$('tox').innerHTML=Object.keys(TAB).map(function(k){return'<button type="button" data-t="'+k+'">'+TAB[k]+'</button>'}).join('');
var KD={};D.forEach(function(b){var u={};b.s.forEach(function(s){var k=sk(s);if(isEtc(s)&&!u[k]){u[k]=1;var o=KD[k]=KD[k]||{k:k,ko:s[0],n:0,a:0};o.n++;if(b.k.length)o.a++}})});
var KL=Object.keys(KD).map(function(k){return KD[k]}).sort(function(a,b){return b.n-a.n||(a.k<b.k?-1:1)});
var etcN=D.filter(function(b){return b.s.some(isEtc)}).length;
var nm=function(o){return'<span>'+esc(o.ko)+(o.ko!=o.k?'<small><i>'+esc(o.k)+'</i></small>':'')+'</span>'};
function kinds(open){var e=scope=='etc';$('sp').hidden=!e;$('spl').hidden=!e||!open;$('sp').setAttribute('aria-expanded',!!open);if(!e)return;
 $('sp').innerHTML=kind?nm(KD[kind]):'<span>그 외 모든 종</span>';
 $('spl').innerHTML='<button type="button" data-k="" aria-pressed="'+!kind+'"><span>그 외 모든 종</span><u>'+etcN+'건</u></button>'+KL.map(function(o){return'<button type="button" data-k="'+esc(o.k)+'" aria-pressed="'+(kind==o.k)+'">'+nm(o)+'<u>'+o.n+'건<small>'+(o.a?'면적 '+o.a+'건':'면적 없음')+'</small></u></button>'}).join('');$('spl').scrollTop=0}
$('sp').onclick=function(){kinds($('spl').hidden)};
$('spl').onclick=function(e){var t=e.target;while(t&&t!=this&&t.getAttribute('data-k')==null)t=t.parentNode;if(!t||t==this)return;stop();kind=t.getAttribute('data-k');whole=true;pick('etc');kinds(false);$('sp').focus()};
each('#rt-tox button',function(b){b.onclick=function(){stop();var t=b.getAttribute('data-t');if(t=='etc'){if(scope=='etc')return kinds($('spl').hidden);kind='';whole=true;pick('etc');kinds(true)}else{var d=list[at].date;if(scope=='etc')whole=false;pick(t,scope=='etc'?null:d);kinds(false)}}});
$('year').onchange=function(){stop();var y=this.value;whole=y=='all';at=list.length-1;while(!whole&&at>0&&yr(list[at])!=y)at--;toArea();year()};
var cy=0,cm=0;
function calendar(d){if(d){cy=+d.slice(0,4);cm=+d.slice(5,7)}var p2=function(n){return(n<10?'0':'')+n},f=list[0].date,l=list[list.length-1].date,ym=cy*12+cm,mn=+f.slice(0,4)*12+ +f.slice(5,7),mx=+l.slice(0,4)*12+ +l.slice(5,7),on={};
 list.forEach(function(s,i){if(s.date.slice(0,7)==cy+'-'+p2(cm))on[+s.date.slice(8)]=i});
 var first=new Date(cy,cm-1,1).getDay(),n=new Date(cy,cm,0).getDate(),t='<tr>',i;for(i=0;i<first;i++)t+='<td></td>';
 for(i=1;i<=n;i++){t+='<td>'+(on[i]!=null?'<button type="button" class="'+(list[on[i]].b.some(function(x){return x.k.length})?'ar':'')+'" data-at="'+on[i]+'" aria-pressed="'+(on[i]==at)+'" aria-label="'+cm+'월 '+i+'일">'+i+'</button>':i)+'</td>';if((first+i)%7==0&&i<n)t+='</tr><tr>'}
 $('cal').innerHTML='<div class="mv"><button type="button" data-mv="-1" aria-label="이전 달"'+(ym<=mn?' disabled':'')+'>‹</button><span>'+cy+'년 '+cm+'월</span><button type="button" data-mv="1" aria-label="다음 달"'+(ym>=mx?' disabled':'')+'>›</button></div><table><tr>'+'일월화수목금토'.split('').map(function(x){return'<th>'+x+'</th>'}).join('')+'</tr>'+t+'</tr></table><p>'+(Object.keys(on).length?'붉은 숫자는 면적이 있는 날이에요':'이 달에는 속보가 없어요')+'</p>';
 each('[data-mv]',function(b){b.onclick=function(){cm+= +b.getAttribute('data-mv');if(cm<1){cm=12;cy--}if(cm>12){cm=1;cy++}calendar()}},$('cal'));
 each('[data-at]',function(b){b.onclick=function(){stop();at=+b.getAttribute('data-at');closeCal();draw();$('day').focus()}},$('cal'))}
function closeCal(){$('cal').hidden=true;$('day').setAttribute('aria-expanded',false)}
$('day').onclick=function(){if(!$('cal').hidden)return closeCal();stop();$('cal').hidden=false;this.setAttribute('aria-expanded',true);calendar(list[at].date)};
document.addEventListener('keydown',function(e){if(V.cur!=='redtide'||e.key!='Escape')return;if(!$('spl').hidden)kinds(false);else if(!$('cal').hidden)closeCal()});
$('up').textContent='자료 기준 '+UP+' · 국립수산과학원 적조정보시스템';pick('all');fitTo(map,[[34.2,126.9],[35.2,129.2]]);requestAnimationFrame(tidy);
}

/* ════════ 산소부족 물덩어리 ════════ */
function startHX(){load('hypoxia_data.js',function(){return!!window.HX_DATA},function(){initHX();hxBuoy();
 load('hypoxia_png_1.js',function(){return!!(window.HX_PNG&&window.HX_PNG.__1)},function(){},function(){});
 load('hypoxia_png_2.js',function(){return!!(window.HX_PNG&&window.HX_PNG.__2)},function(){},function(){})},failMsg('hx-body'))}
function initHX(){if(V.hypoxia.map)return;
var $=function(i){return document.getElementById('hx-'+i)},esc=function(s){return String(s==null?'':s).replace(/[&<>"]/g,function(c){return{'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]})};
var each=function(q,f,r){[].forEach.call((r||document).querySelectorAll(q),function(e,i){f(e,i)})};
var D=HX_DATA.D,PNG=function(){return window.HX_PNG||{}};
var BAY=['진해만','자란만','고성만','북신만','한산만','가막만','진주만','천수만'],TY=['자란만','고성만','북신만'];
var SC={all:['전체',BAY],jin:['진해만',['진해만']],ty:['통영',TY],han:['한산만',['한산만']],ga:['가막만',['가막만']],jj:['진주만',['진주만']],cs:['천수만',['천수만']],bu:['부이',[]]};
var VIEW={all:[[34.62,127.58],[35.22,128.75]],jin:[[34.88,128.40],[35.14,128.76]],ty:[[34.80,128.16],[34.98,128.44]],han:[[34.74,128.48],[34.87,128.62]],ga:[[34.64,127.60],[34.77,127.76]],jj:[[34.79,127.86],[35.05,128.07]],cs:[[36.34,126.30],[36.63,126.56]],bu:[[34.66,127.60],[35.22,128.75]]};
var RED='#ff5f57',GRY='#7f8b96',KEEP=21;
var col=function(v,occ){return occ||v!=null&&v<=3?RED:GRY};
var N2=function(v){return(+v).toFixed(2)};
var rng=function(b){return b.lo==null?'':b.hi!=null&&b.hi!=b.lo?N2(b.lo)+'~'+N2(b.hi):N2(b.lo)+(b.le?' 이하':'')};
var md=function(d){var p=d.split('-');return+p[1]+'월 '+ +p[2]+'일'},ymd=function(d){return d.slice(0,4)+'년 '+md(d)},dot=function(d){var p=d.split('-');return+p[0]+'.'+ +p[1]+'.'+ +p[2]+'.'},days=function(a,b){return Math.round((new Date(a)-new Date(b))/864e5)};
var link=function(b){return'https://www.nifs.go.kr/board/actionBoard0056PopupPrevew.do?BBS_ID='+b.id};
var map=L.map('hx-map',{zoomControl:false,preferCanvas:true,maxBounds:[[31,121],[41,135]],minZoom:7,maxZoom:16}).setView([34.93,128.2],10);
map.attributionControl.setPrefix('Leaflet').addAttribution('자료: 국립수산과학원 산소부족 물덩어리 속보');
map.createPane('dof').style.zIndex=300;map.createPane('farm').style.zIndex=350;map.createPane('city').style.zIndex=360;map.getPane('city').style.pointerEvents='none';map.getPane('dof').style.pointerEvents='none';
map.createPane('mask').style.zIndex=320;map.getPane('mask').style.pointerEvents='none';
/* 분포도 가장자리 정리: 분포도가 있는 만의 해안선 바로 안쪽 띠(약 200 m)만 육지색으로 덮음 (흑색지도 + 분포도 켰을 때만) */
var mr=L.canvas({pane:'mask',padding:.5}),mask=L.layerGroup((HX_DATA.mask||[]).map(function(r){return L.polygon(r.map(function(ring){return ring.map(function(p){return[p[1],p[0]]})}),{pane:'mask',renderer:mr,stroke:false,fillColor:'#474749',fillOpacity:1,interactive:false})}));
var updMask=function(){var on=V.hypoxia.bm==='night'&&field;if(on&&!map.hasLayer(mask))mask.addTo(map);else if(!on&&map.hasLayer(mask))map.removeLayer(mask)};
V.hypoxia.onBM=function(){updMask()};
var field=true;mkBase(V.hypoxia,map);
var cities=[];
var fr=L.canvas({pane:'farm',padding:.3}),farms=null;
$('farm').onclick=function(){if(!farms)farms=mkFarms(map,'farm',fr);if(!farms)return;var on=!map.hasLayer(farms);if(on)farms.addTo(map);else map.removeLayer(farms);this.setAttribute('aria-pressed',on)};
var names=false,imgs={};
$('fld').onclick=function(){field=!field;this.setAttribute('aria-pressed',field);updMask();draw()};
$('name').onclick=function(){names=!names;this.setAttribute('aria-pressed',names);tidy()};
/* 정점 */
var dots=L.svg({padding:.3}),layer=L.layerGroup().addTo(map),mk={},pops={};
var ST=[];Object.keys(D.st).forEach(function(g){Object.keys(D.st[g]).forEach(function(s){var p=D.st[g][s],bay=g=='통영'?TY.filter(function(b){return D.tyst[b].indexOf(s)>=0})[0]:g;ST.push({k:g+'|'+s,g:g,s:s,bay:bay,a:p[0],b:p[1]})})});
var stn=function(p){return p.g=='부이'?p.s:p.bay+' '+(/^\d/.test(p.s)?'St.'+p.s:p.s)};
ST.forEach(function(p){var m=mk[p.k]=L.circleMarker([p.a,p.b],{renderer:dots,radius:5,stroke:false,fillColor:GRY,fillOpacity:1}).bindTooltip(p.s,{permanent:true,direction:'right',offset:[7,0],className:'lb'}).bindPopup(function(){return pops[p.k]||''});
 var hv=function(on){return function(){var e=m.getTooltip().getElement();if(e)e.classList.toggle('hv',on)}};m.on('mouseover',hv(true)).on('mouseout',hv(false))});
var labs=[];
function tidy(){var used=[],z=map.getZoom(),put=function(el,ok){if(!el)return;var r=el.getBoundingClientRect(),no=!ok||used.some(function(u){return r.left<u.right+4&&r.right>u.left-4&&r.top<u.bottom&&r.bottom>u.top});el.classList.toggle('off',no);if(!no)used.push(r)};
 labs.forEach(function(m){put(m.getTooltip().getElement(),names||scope=='bu')});cities.forEach(function(c){put(c.getElement(),z<12)})}
map.on('zoomend moveend',function(){requestAnimationFrame(tidy)});
var scope='all',list=[],at=0,lo=0,hi=0,whole=false,playing=false,raf=0;
var has=function(b,bay){return b.bays.some(function(x){return x.b==bay})},cover=function(b,bay){return has(b,bay)||b.g=='통영'&&TY.indexOf(bay)>=0};
var inScope=function(b){return scope=='all'?b.g!='부이':scope=='bu'?b.g=='부이':SC[scope][1].some(function(x){return cover(b,x)})};
var yr=function(s){return s.date.slice(0,4)};
function pick(s,keep,noMove){scope=s;var d={};D.bul.filter(inScope).forEach(function(b){(d[b.d]=d[b.d]||[]).push(b)});
 list=Object.keys(d).sort().map(function(k){return{date:k,b:d[k]}});at=list.length-1;
 if(keep)while(at>0&&list[at].date>keep)at--;
 each('#hx-tox button',function(b){b.setAttribute('aria-pressed',b.getAttribute('data-t')==s)});
 var ys=[];list.forEach(function(x){if(ys.indexOf(yr(x))<0)ys.unshift(yr(x))});
 $('year').hidden=ys.length<2;$('year').innerHTML=ys.map(function(y){return'<option value="'+y+'">'+y+'년</option>'}).join('')+(ys.length>1?'<option value="all">전체</option>':'');
 if(ys.length<2)whole=false;
 layer.clearLayers();ST.forEach(function(p){if(scope=='bu'?p.g=='부이':p.g!='부이'&&SC[scope][1].indexOf(p.bay)>=0)mk[p.k].addTo(layer)});
 map.closePopup();if(!noMove)fitTo(map,VIEW[s]);year()}
function year(){var y=yr(list[at]);lo=0;while(yr(list[lo])!=y)lo++;hi=list.length-1;while(yr(list[hi])!=y)hi--;if(whole){lo=0;hi=list.length-1}
 $('year').value=whole?'all':y;$('range').min=lo;$('range').max=hi;draw()}
var latest=function(bay,date){for(var i=D.bul.length-1;i>=0;i--){var b=D.bul[i];if(b.d<=date&&b.g!='부이'&&cover(b,bay))return b}return null};
var info=function(b,bay){return b.bays.filter(function(x){return x.b==bay})[0]};
var clean=function(s){return s.replace(/^\n+/,'')};
function srcBox(b,open){return'<details class="so"'+(open?' open':'')+'><summary><span>'+b.y+'년 제'+b.ho+'호<em>'+esc(b.lab)+'</em></span></summary><p class="src">'+esc(clean(b.src))+'</p><a class="lnk" target="_blank" rel="noopener" href="'+link(b)+'">수과원 누리집에서 원문 보기</a></details>'}
function draw(){if(at<lo||at>hi)return year();
 var S=list[at],date=S.date;if(!playing)$('range').value=at;$('range').disabled=$('play').disabled=hi-lo<1;$('prev').disabled=at<=0;$('next').disabled=at>=list.length-1;
 $('day').textContent=ymd(date);if(!$('cal').hidden)calendar(date);
 var bays=SC[scope][1],act=[],old=[],use={};
 bays.forEach(function(b){var x=latest(b,date);if(!x)return;var r={b:b,x:x,i:info(x,b),age:days(date,x.d)};if(r.age<KEEP){use[x.n]=x;if(r.i)act.push(r)}else old.push(r)});
 /* 분포도 (그림 자료가 다 받아지면 다시 그림) */
 var want={},png=PNG();if(field)Object.keys(use).forEach(function(n){(D.ov[n]||[]).forEach(function(o){if(png[o[0]])want[o[0]]={o:o,d:use[n].d}})});
 Object.keys(imgs).forEach(function(k){if(!want[k]){map.removeLayer(imgs[k]);delete imgs[k]}});
 Object.keys(want).forEach(function(k){var w=want[k],q=w.o[1];if(!imgs[k])imgs[k]=L.imageOverlay(png[k],[[q[1],q[0]],[q[3],q[2]]],{pane:'dof',interactive:false}).addTo(map);imgs[k].setOpacity(w.d==date?.9:.5);imgs[k].setZIndex(+w.d.replace(/-/g,''))});
 /* 정점 */
 labs=[];ST.forEach(function(p){var m=mk[p.k];if(!layer.hasLayer(m))return;var h='';
  if(p.g=='부이'){pops[p.k]='<div class="pp"><b>'+esc(p.s)+'</b><small>실시간 산소부족물덩어리 관측시스템 (2024년 18개소)</small></div>';labs.push(m);return}
  var x=latest(p.bay,date),i=x&&info(x,p.bay),fresh=x&&days(date,x.d)<KEEP,hit=fresh&&i&&i.st.indexOf(p.s)>=0,one=hit&&i.st.length==1&&i.hi==null;
  m.setStyle({fillColor:hit&&i.occ?RED:GRY,fillOpacity:fresh?1:.3,stroke:!!(hit&&i.occ),color:'#fff',weight:1.2,opacity:.95});if(hit){m.bringToFront();labs.unshift(m)}else labs.push(m);
  if(fresh&&x){h='<div class="r"><span>'+md(x.d)+' 속보<small>제'+x.ho+'호 '+esc(x.lab)+'</small></span><span>'+(hit?(one?'<span style="color:'+col(i.lo,i.occ)+'">'+rng(i)+' mg/L</span><small>'+(i.occ?'산소부족':'3 mg/L 초과')+'</small>':'<span style="color:'+RED+'">산소부족 발생</span><small>이날 '+p.bay+' '+rng(i)+' mg/L</small>'):'<small>본문에 이 정점 수치 없음</small>')+'</span></div>'}
  else h='<div class="r"><span>최근 '+KEEP+'일 속보 없음</span></div>';
  var c=D.bul.filter(function(b){var q=info(b,p.bay);return q&&q.occ&&q.st.indexOf(p.s)>=0}).length;
  pops[p.k]='<div class="pp"><b>'+esc(stn(p))+'</b>'+h+'<div class="r"><span>산소부족 발생 횟수<small>2024~2026년 속보 기준</small></span><span>'+c+'회</span></div><button type="button" class="more" data-more="'+p.bay+'">'+p.bay+' 추이</button></div>';if(m.isPopupOpen())m.setPopupContent(pops[p.k])});
 /* 옆 목록 */
 var row=function(r){var i=r.i;return'<button type="button" class="it" data-bay="'+r.b+'"><i style="background:'+col(i&&i.lo,i&&i.occ)+'"></i><span><b>'+r.b+'</b><small>'+dot(r.x.d).replace(/^\d+\./,'')+' 제'+r.x.ho+'호'+(i&&i.st.length?', '+(i.st.length>1?'정점 '+i.st.length+'곳':(/^\d/.test(i.st[0])?'St.':'')+i.st[0]):'')+'</small></span><u>'+(i&&i.lo!=null?rng(i):'')+'<small>'+(i&&i.lo!=null?'mg/L':'발생 없음')+'</small></u></button>'};
 var on=act.filter(function(r){return r.i.occ}).sort(function(a,b){return a.i.lo-b.i.lo}),off=act.filter(function(r){return!r.i.occ}),h='';
 if(scope!='bu'){h+='<h2>산소부족 물덩어리 발생 지점</h2>'+(on.length?on.map(row).join(''):'<p class="v-empty">발생한 지점이 없어요</p>');
  if(off.length)h+='<details><summary><span>3 mg/L 초과<em>'+off.length+'</em></span></summary>'+off.map(row).join('')+'</details>';
  if(old.length)h+='<details><summary><span>최근 3주 속보 없음<em>'+old.length+'</em></span></summary>'+old.map(function(r){return'<button type="button" class="it" data-bay="'+r.b+'"><i style="background:#525252"></i><span><b>'+r.b+'</b><small>마지막 속보 '+dot(r.x.d)+'</small></span></button>'}).join('')+'</details>'}
 h+='<h2>이날 나온 속보</h2>'+S.b.map(function(b){return srcBox(b,S.b.length<2)}).join('');
 $('body').innerHTML=h;
 requestAnimationFrame(tidy)}
/* 옆 목록의 해역을 누르면 지도를 그 해역으로 옮김 */
function goBay(bay){var pts=ST.filter(function(p){return p.g!='부이'&&p.bay==bay}).map(function(p){return[p.a,p.b]});if(!pts.length)return;
 var b=L.latLngBounds(pts).pad(.25);if(mobile.matches&&!document.body.classList.contains('side-closed'))document.getElementById('side-btn').click();
 setTimeout(function(){fitTo(map,b,{padding:[40,40],maxZoom:13})},mobile.matches?260:0)}
$('body').addEventListener('click',function(e){var t=e.target.closest('[data-bay]');if(t){stop();goBay(t.getAttribute('data-bay'))}});
window.HX_PNG_READY=function(){if(V.hypoxia.map&&list.length)draw()};
function stop(){playing=false;cancelAnimationFrame(raf);$('play').classList.remove('on');$('play').setAttribute('aria-label','재생')}
$('play').onclick=function(){if(playing){stop();draw();return}if(at>=hi)at=lo;playing=true;this.classList.add('on');this.setAttribute('aria-label','일시정지');draw();var p=at,t0=performance.now(),step=whole?450:800;
 var go=function(t){if(!playing)return;p=Math.min(hi,p+Math.max(0,Math.min(t-t0,step))/step);t0=t;$('range').value=p;var k=Math.floor(p+1e-6);if(k!=at){at=k;if(at>=hi)stop();draw()}if(playing)raf=requestAnimationFrame(go)};raf=requestAnimationFrame(go)};
$('prev').onclick=function(){stop();at--;draw()};$('next').onclick=function(){stop();at++;draw()};
$('range').oninput=function(){var v=this.value;stop();var k=Math.round(+v);if(k!=at){at=k;draw();this.value=v}};$('range').onchange=function(){if(!playing){at=Math.round(+this.value);draw()}};
$('range').onkeydown=function(e){var d={ArrowLeft:-1,ArrowDown:-1,ArrowRight:1,ArrowUp:1}[e.key];if(!d)return;e.preventDefault();stop();at=Math.max(0,Math.min(list.length-1,at+d));draw()};
$('tox').innerHTML=Object.keys(SC).map(function(k){return'<button type="button" data-t="'+k+'">'+SC[k][0]+'</button>'}).join('');
each('#hx-tox button',function(b){b.onclick=function(){stop();pick(b.getAttribute('data-t'),list[at]&&list[at].date)}});
$('year').onchange=function(){stop();var y=this.value;whole=y=='all';at=list.length-1;while(!whole&&at>0&&yr(list[at])!=y)at--;year()};
/* 달력 */
var cy=0,cm=0;
function calendar(d){if(d){cy=+d.slice(0,4);cm=+d.slice(5,7)}var p2=function(n){return(n<10?'0':'')+n},f=list[0].date,l=list[list.length-1].date,ym=cy*12+cm,mn=+f.slice(0,4)*12+ +f.slice(5,7),mx=+l.slice(0,4)*12+ +l.slice(5,7),on={};
 list.forEach(function(s,i){if(s.date.slice(0,7)==cy+'-'+p2(cm))on[+s.date.slice(8)]=i});
 var first=new Date(cy,cm-1,1).getDay(),n=new Date(cy,cm,0).getDate(),t='<tr>',i;for(i=0;i<first;i++)t+='<td></td>';
 for(i=1;i<=n;i++){t+='<td>'+(on[i]!=null?'<button type="button" data-at="'+on[i]+'" aria-pressed="'+(on[i]==at)+'" aria-label="'+cm+'월 '+i+'일">'+i+'</button>':i)+'</td>';if((first+i)%7==0&&i<n)t+='</tr><tr>'}
 $('cal').innerHTML='<div class="mv"><button type="button" data-mv="-1" aria-label="이전 달"'+(ym<=mn?' disabled':'')+'>‹</button><span>'+cy+'년 '+cm+'월</span><button type="button" data-mv="1" aria-label="다음 달"'+(ym>=mx?' disabled':'')+'>›</button></div><table><tr>'+'일월화수목금토'.split('').map(function(x){return'<th>'+x+'</th>'}).join('')+'</tr>'+t+'</tr></table><p>'+(Object.keys(on).length?'속보가 나온 날만 고를 수 있어요':'이 달에는 속보가 없어요')+'</p>';
 each('[data-mv]',function(b){b.onclick=function(){cm+= +b.getAttribute('data-mv');if(cm<1){cm=12;cy--}if(cm>12){cm=1;cy++}calendar()}},$('cal'));
 each('[data-at]',function(b){b.onclick=function(){stop();at=+b.getAttribute('data-at');closeCal();draw();$('day').focus()}},$('cal'))}
function closeCal(){$('cal').hidden=true;$('day').setAttribute('aria-expanded',false)}
$('day').onclick=function(){if(!$('cal').hidden)return closeCal();stop();$('cal').hidden=false;this.setAttribute('aria-expanded',true);calendar(list[at].date)};
/* 해역별 추이 */
var YC={2024:'#8b9bab',2025:'#5aa9ff',2026:'#ffffff'},back=null;
function detail(bay){var rs=[];D.bul.forEach(function(b){var i=info(b,bay);if(i&&i.lo!=null)rs.push({b:b,i:i})});if(!rs.length)return;
 var W=544,H=230,x0=34,x1=536,y0=14,y1=200;var top=Math.max(4,Math.ceil(Math.max.apply(0,rs.map(function(r){return r.i.lo}))));
 var doy=function(d){return(new Date(2001,+d.slice(5,7)-1,+d.slice(8))-new Date(2001,4,15))/864e5},X=function(d){return x0+doy(d)/184*(x1-x0)},Yv=function(v){return y1-v/top*(y1-y0)};
 var s='<svg viewBox="0 0 '+W+' '+H+'" role="img" aria-label="'+bay+' 최저 용존산소 추이">';for(var v=0;v<=top;v++)s+='<line x1="'+x0+'" x2="'+x1+'" y1="'+Yv(v)+'" y2="'+Yv(v)+'" stroke="'+(v==3?'#ff8a84':'#3a3a3a')+'"'+(v==3?' stroke-dasharray="5 4"':'')+'/><text x="'+(x0-8)+'" y="'+(Yv(v)+4)+'" fill="'+(v==3?'#ff8a84':'#9e9e9e')+'" font-size="12" text-anchor="end">'+v+'</text>';
 [6,7,8,9,10,11].forEach(function(m){var x=X('2001-'+(m<10?'0':'')+m+'-01');s+='<text x="'+x+'" y="'+(H-8)+'" fill="#9e9e9e" font-size="12" text-anchor="middle">'+m+'월</text><line x1="'+x+'" x2="'+x+'" y1="'+y1+'" y2="'+(y1+5)+'" stroke="#525252"/>'});
 var ys=[2024,2025,2026];ys.forEach(function(y){var q=rs.filter(function(r){return r.b.y==y});if(!q.length)return;s+='<polyline fill="none" stroke="'+YC[y]+'" stroke-width="2" stroke-linejoin="round" points="'+q.map(function(r){return X(r.b.d).toFixed(1)+','+Yv(r.i.lo).toFixed(1)}).join(' ')+'"/>'+q.map(function(r){return'<circle cx="'+X(r.b.d).toFixed(1)+'" cy="'+Yv(r.i.lo).toFixed(1)+'" r="4" fill="'+YC[y]+'" stroke="#262626" stroke-width="1.5"/>'}).join('')});s+='</svg>';
 var sum=ys.map(function(y){var q=rs.filter(function(r){return r.b.y==y&&r.i.occ});if(!q.length)return'';var m=q.reduce(function(a,b){return b.i.lo<a.i.lo?b:a});return'<tr><td><i class="yc" style="background:'+YC[y]+'"></i>'+y+'년</td><td>'+md(q[0].b.d)+' ~ '+md(q[q.length-1].b.d)+'<small>발생 속보 '+q.length+'회</small></td><td>'+N2(m.i.lo)+' mg/L<small>최저, '+md(m.b.d)+'</small></td></tr>'}).join('');
 var h='<div class="top"><h2>'+bay+'</h2><button type="button" class="x" aria-label="닫기">×</button></div><p class="sum">속보에 실린 저층 최저 용존산소(mg/L). 붉은 점선 3 이하가 산소부족이에요.</p><div class="ch"><div class="tip" hidden></div>'+s+'</div><table>'+sum+'</table><p class="note">속보는 주로 발생했을 때 나와서, 속보가 없는 기간이 곧 정상이라는 뜻은 아니에요.</p><h3>속보 '+rs.length+'건</h3><table>'+rs.slice().reverse().map(function(r){return'<tr class="go" tabindex="0" data-go="'+rs.indexOf(r)+'"><td>'+dot(r.b.d)+'<small>제'+r.b.ho+'호 '+esc(r.b.lab)+'</small></td><td>'+(r.i.st.length?r.i.st.map(function(q){return(/^\d/.test(q)?'St.':'')+q}).join(', '):'')+'</td><td style="color:'+col(r.i.lo,r.i.occ)+'">'+rng(r.i)+'</td></tr>'}).join('')+'</table>';
 var box=$('hist').firstChild;box.innerHTML=h;box.scrollTop=0;$('hist').hidden=false;box.focus();box.querySelector('.x').onclick=closeHist;
 var tip=box.querySelector('.tip'),sv=box.querySelector('svg'),mv=function(e){var c=e.touches?e.touches[0]:e,q=sv.getBoundingClientRect(),k=W/q.width,mx=(c.clientX-q.left)*k,my=(c.clientY-q.top)*k,z=null,m=900;rs.forEach(function(r){var dx=X(r.b.d)-mx,dy=Yv(r.i.lo)-my,d=dx*dx+dy*dy;if(d<m){m=d;z=r}});if(!z){tip.hidden=true;return}tip.innerHTML='<b>'+ymd(z.b.d)+'</b><div>'+rng(z.i)+' mg/L</div><small>제'+z.b.ho+'호 '+esc(z.b.lab)+'</small>';tip.hidden=false;var px=X(z.b.d)/k;tip.style.left=Math.max(0,Math.min(q.width-tip.offsetWidth,px+(px>q.width/2?-tip.offsetWidth-12:12)))+'px'};
 sv.addEventListener('mousemove',mv);sv.addEventListener('touchstart',mv);sv.addEventListener('mouseleave',function(){tip.hidden=true});
 each('[data-go]',function(t){t.onclick=function(){var r=rs[+t.getAttribute('data-go')];closeHist();stop();var s=Object.keys(SC).filter(function(k){return k!='all'&&SC[k][1].indexOf(bay)>=0})[0];whole=false;pick(s,r.b.d)};t.onkeydown=function(e){if(e.key=='Enter'||e.key==' '){e.preventDefault();t.onclick()}}},box)}
function closeHist(){$('hist').hidden=true;if(back&&document.body.contains(back))back.focus()}
$('hist').onclick=function(e){if(e.target==$('hist'))closeHist()};
document.addEventListener('keydown',function(e){if(V.cur!=='hypoxia'||e.key!='Escape')return;if(!$('hist').hidden)closeHist();else if(!$('cal').hidden)closeCal()});
document.addEventListener('click',function(e){if(V.cur!=='hypoxia')return;var t=e.target;while(t&&t!=document&&!(t.getAttribute&&t.getAttribute('data-more')))t=t.parentNode;if(!t||t==document)return;stop();back=t;detail(t.getAttribute('data-more'))},true);
pick('all');
}

/* ════════ 해파리 ════════ */
function startJF(){load('jelly_data.js',function(){return!!window.JL_DATA},initJF,failMsg('jf-body'))}
function initJF(){if(V.jelly.map)return;
var $=function(i){return document.getElementById('jf-'+i)},esc=function(s){return String(s==null?'':s).replace(/[&<>"]/g,function(c){return{'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]})};
var J=JL_DATA,W=(J.weekly||[]).filter(function(w){return w.period||w.species}).slice().reverse(),F=(J.flash||[]).slice().sort(function(a,b){return a.date<b.date?-1:a.date>b.date?1:0});
if(!W.length){$('body').innerHTML='<p class="v-empty">주간보고 자료가 없어요.</p>';return}
/* 시군 위치(양식장 자료로 잡은 대략 위치) */
var SGG={"경북 영덕군":[36.535,129.462],"경남 고성군":[34.884,128.245],"전남 여수시":[34.708,127.645],"전남 완도군":[34.297,126.787],"경남 거제시":[34.936,128.571],"경기 안산시":[37.171,126.543],"경남 남해군":[34.86,127.949],"경남 통영시":[34.837,128.367],"경북 울릉군":[37.537,130.93],"충남 태안군":[36.65,126.271],"충남 홍성군":[36.54,126.444],"경기 화성시":[37.098,126.595],"제주 제주시":[33.5,126.315],"전남 신안군":[34.76,126.059],"전남 진도군":[34.351,126.217],"경북 경주시":[35.795,129.511],"충남 보령시":[36.346,126.391],"인천 중구":[37.385,126.389],"제주 서귀포시":[33.252,126.728],"강원 양양군":[38.076,128.704],"경남 창원시":[35.094,128.542],"경기 김포시":[37.6,126.48],"전남 고흥군":[34.504,127.246],"강원 고성군":[38.353,128.527],"경북 울진군":[36.906,129.445],"경북 포항시":[35.936,129.561],"부산 강서구":[35.031,128.88],"부산 기장군":[35.255,129.271],"인천 옹진군":[37.238,126.307],"전남 해남군":[34.417,126.476],"전남 강진군":[34.519,126.763],"전남 목포시":[34.803,126.316],"전남 순천시":[34.832,127.491],"전남 무안군":[35.051,126.338],"전남 보성군":[34.668,127.184],"전남 영광군":[35.196,126.32],"전남 함평군":[35.083,126.416],"전남 장흥군":[34.557,127.016],"전북 고창군":[35.565,126.575],"전북 군산시":[35.883,126.421],"전북 부안군":[35.592,126.357],"충남 당진시":[37.057,126.528],"강원 강릉시":[37.805,128.946],"강원 속초시":[38.22,128.614],"강원 삼척시":[37.335,129.305],"강원 동해시":[37.557,129.13],"경남 하동군":[34.961,127.911],"경남 사천시":[34.955,127.979],"울산 북구":[35.634,129.472],"부산 해운대구":[35.166,129.206],"울산 울주군":[35.33,129.36],"부산 사하구":[35.024,128.946],"부산 서구":[35.066,129.046],"인천 강화군":[37.657,126.389],"충남 서산시":[36.908,126.357],"충남 서천군":[36.102,126.563],"울산 동구":[35.546,129.479],"부산 영도구":[35.045,129.061],"부산 남구":[35.102,129.07],"부산 수영구":[35.136,129.137],"부산 중구":[35.071,129.032],"부산 동구":[35.105,129.067],"부산 사상구":[35.084,128.944],"인천 연수구":[37.481,126.594],"인천 서구":[37.593,126.584],"인천 동구":[37.47,126.58],"경기 평택시":[36.957,126.812],"경기 시흥시":[37.33,126.67],"충남 아산시":[36.913,126.897],"전북 김제시":[35.83,126.58],"전남 광양시":[34.909,127.719],"전남 영암군":[34.75,126.36],"경남 김해시":[35.038,128.812],"경남 마산":[35.12,128.6],"인천 영종구":[37.527,126.475]};
/* 10개 광역해역: 발표문 '참고 2' 해역도를 실제 해안선에 맞춰 옮긴 경계 (원본 개략도 기준) */
var ZONE={"인천·경기 앞바다":[37.409,126.302],"충남 서해 앞바다":[36.477,126.008],"전북 서해 앞바다":[35.725,126.206],"전남 서해 앞바다":[34.462,125.86],"전남 남해 앞바다":[34.31,127.111],"경남 남해 앞바다":[34.578,128.473],"부산·울산 앞바다":[35.237,129.416],"경북 동해 앞바다":[36.38,129.593],"강원 동해 앞바다":[38.005,129.048],"제주 앞바다":[33.648,126.853]},ZPOLY={"인천·경기 앞바다":[[[[37.761,126.212],[37.751,126.226],[37.751,126.237],[37.761,126.247],[37.761,126.352],[37.729,126.348],[37.698,126.357],[37.7,126.34],[37.714,126.333],[37.716,126.321],[37.728,126.321],[37.744,126.333],[37.753,126.326],[37.746,126.287],[37.718,126.286],[37.715,126.269],[37.708,126.268],[37.68,126.316],[37.669,126.324],[37.655,126.322],[37.643,126.337],[37.663,126.374],[37.678,126.382],[37.696,126.377],[37.697,126.383],[37.653,126.407],[37.643,126.398],[37.639,126.367],[37.632,126.366],[37.622,126.374],[37.612,126.371],[37.597,126.393],[37.589,126.462],[37.6,126.483],[37.596,126.499],[37.58,126.509],[37.579,126.52],[37.585,126.527],[37.599,126.527],[37.604,126.52],[37.617,126.55],[37.596,126.55],[37.602,126.565],[37.597,126.585],[37.583,126.575],[37.561,126.586],[37.557,126.598],[37.543,126.593],[37.496,126.601],[37.493,126.611],[37.481,126.596],[37.461,126.59],[37.437,126.591],[37.438,126.607],[37.433,126.608],[37.416,126.598],[37.419,126.59],[37.426,126.59],[37.419,126.59],[37.415,126.599],[37.413,126.606],[37.381,126.609],[37.36,126.64],[37.358,126.581],[37.346,126.58],[37.341,126.592],[37.337,126.581],[37.343,126.655],[37.354,126.674],[37.38,126.696],[37.376,126.714],[37.352,126.696],[37.351,126.686],[37.335,126.682],[37.315,126.605],[37.299,126.584],[37.298,126.572],[37.282,126.563],[37.289,126.533],[37.264,126.557],[37.239,126.557],[37.236,126.541],[37.26,126.526],[37.261,126.517],[37.252,126.51],[37.245,126.52],[37.237,126.521],[37.235,126.509],[37.228,126.508],[37.227,126.518],[37.234,126.52],[37.231,126.538],[37.22,126.546],[37.199,126.534],[37.201,126.553],[37.193,126.563],[37.198,126.573],[37.218,126.58],[37.208,126.602],[37.198,126.595],[37.208,126.603],[37.208,126.617],[37.222,126.616],[37.214,126.628],[37.202,126.626],[37.214,126.628],[37.211,126.641],[37.194,126.64],[37.17,126.655],[37.153,126.65],[37.151,126.655],[37.142,126.644],[37.155,126.663],[37.156,126.685],[37.143,126.673],[37.142,126.666],[37.138,126.66],[37.143,126.673],[37.127,126.678],[37.117,126.674],[37.057,126.75],[37.038,126.743],[37.039,126.74],[37.038,126.734],[37.038,126.743],[37.028,126.747],[37.025,126.791],[37.017,126.792],[37.011,126.779],[37.002,126.779],[36.994,126.785],[36.996,126.801],[36.988,126.803],[36.983,126.822],[36.971,126.828],[36.968,126.818],[36.958,126.818],[36.94,126.828],[36.943,126.852],[36.931,126.866],[36.932,126.892],[36.923,126.9],[36.897,126.908],[36.891,126.905],[36.882,126.862],[36.889,126.835],[36.903,126.819],[36.928,126.813],[36.934,126.798],[36.979,126.782],[37.001,126.706],[37.001,126.645],[37.056,126.555],[37.06,126.566],[37.001,126.729],[37.001,126.738],[37.011,126.738],[37.115,126.448],[37.111,126.4],[37.117,126.394],[37.118,126.378],[37.107,126.369],[37.082,126.092],[37.084,126.083],[37.092,126.09],[37.104,126.09],[37.11,126.078],[37.107,126.064],[37.08,126.059],[37.072,125.957],[37.136,125.998],[37.148,126.015],[37.165,126.018],[37.242,126.059],[37.306,126.067],[37.339,126.044],[37.367,126.017],[37.364,125.998],[37.459,125.884],[37.469,125.883],[37.627,125.653],[37.695,125.545],[37.75,125.432],[37.754,125.437],[37.753,126.161],[37.761,126.17],[37.761,126.212]],[[37.499,126.468],[37.497,126.418],[37.472,126.374],[37.474,126.361],[37.457,126.356],[37.457,126.367],[37.445,126.371],[37.442,126.364],[37.442,126.377],[37.435,126.381],[37.446,126.395],[37.44,126.404],[37.434,126.4],[37.436,126.413],[37.423,126.42],[37.42,126.412],[37.416,126.413],[37.422,126.419],[37.421,126.443],[37.444,126.485],[37.466,126.506],[37.479,126.564],[37.491,126.583],[37.514,126.565],[37.525,126.525],[37.534,126.517],[37.535,126.501],[37.508,126.494],[37.499,126.468]],[[37.273,126.438],[37.263,126.428],[37.258,126.433],[37.233,126.432],[37.231,126.453],[37.224,126.459],[37.239,126.471],[37.242,126.483],[37.254,126.476],[37.254,126.487],[37.26,126.486],[37.254,126.497],[37.258,126.502],[37.27,126.494],[37.277,126.498],[37.288,126.47],[37.28,126.45],[37.277,126.454],[37.272,126.448],[37.273,126.438]],[[37.272,126.1],[37.222,126.085],[37.23,126.103],[37.222,126.101],[37.223,126.112],[37.216,126.116],[37.213,126.11],[37.209,126.117],[37.214,126.147],[37.222,126.144],[37.231,126.166],[37.239,126.15],[37.238,126.141],[37.252,126.128],[37.248,126.118],[37.273,126.109],[37.272,126.1]]]],"충남 서해 앞바다":[[[[36.847,126.355],[36.849,126.346],[36.864,126.348],[36.864,126.329],[36.842,126.313],[36.844,126.297],[36.855,126.3],[36.861,126.315],[36.882,126.318],[36.883,126.33],[36.892,126.333],[36.895,126.323],[36.904,126.322],[36.919,126.305],[36.938,126.315],[36.978,126.307],[36.972,126.284],[36.936,126.286],[36.93,126.291],[36.905,126.28],[36.903,126.27],[36.915,126.254],[36.915,126.243],[36.905,126.202],[36.89,126.194],[36.89,126.178],[36.882,126.177],[36.875,126.187],[36.866,126.182],[36.851,126.192],[36.837,126.178],[36.849,126.159],[36.847,126.147],[36.834,126.144],[36.826,126.156],[36.804,126.138],[36.79,126.141],[36.788,126.129],[36.776,126.124],[36.775,126.11],[36.754,126.118],[36.743,126.13],[36.728,126.12],[36.708,126.12],[36.728,126.154],[36.745,126.153],[36.755,126.167],[36.733,126.205],[36.722,126.199],[36.723,126.217],[36.716,126.218],[36.708,126.198],[36.719,126.165],[36.703,126.146],[36.688,126.145],[36.687,126.126],[36.676,126.123],[36.666,126.13],[36.677,126.162],[36.672,126.197],[36.685,126.202],[36.7,126.242],[36.716,126.238],[36.714,126.251],[36.722,126.269],[36.705,126.27],[36.691,126.257],[36.671,126.263],[36.67,126.282],[36.639,126.298],[36.62,126.295],[36.622,126.283],[36.591,126.283],[36.584,126.29],[36.585,126.308],[36.553,126.324],[36.482,126.329],[36.467,126.322],[36.441,126.329],[36.437,126.352],[36.422,126.35],[36.41,126.367],[36.41,126.381],[36.419,126.39],[36.402,126.41],[36.398,126.427],[36.409,126.426],[36.423,126.439],[36.45,126.426],[36.456,126.413],[36.466,126.421],[36.506,126.405],[36.539,126.38],[36.55,126.382],[36.571,126.372],[36.595,126.387],[36.606,126.387],[36.603,126.37],[36.62,126.359],[36.615,126.408],[36.603,126.411],[36.604,126.423],[36.591,126.455],[36.56,126.466],[36.536,126.464],[36.529,126.482],[36.488,126.477],[36.431,126.495],[36.382,126.479],[36.372,126.519],[36.351,126.551],[36.341,126.54],[36.338,126.519],[36.329,126.502],[36.297,126.513],[36.295,126.525],[36.264,126.544],[36.262,126.536],[36.242,126.528],[36.203,126.533],[36.185,126.52],[36.171,126.523],[36.163,126.516],[36.161,126.49],[36.135,126.489],[36.132,126.493],[36.129,126.507],[36.146,126.506],[36.15,126.524],[36.141,126.546],[36.125,126.55],[36.127,126.562],[36.138,126.57],[36.129,126.587],[36.098,126.606],[36.097,126.628],[36.086,126.631],[36.085,126.622],[36.078,126.619],[36.075,126.629],[36.055,126.629],[36.049,126.637],[36.048,126.632],[36.049,126.646],[36.033,126.662],[36.004,126.662],[36.009,126.643],[36.01,125.988],[36.142,125.938],[36.476,125.765],[36.628,125.695],[36.639,125.695],[36.639,125.701],[36.649,125.688],[36.668,125.68],[36.785,125.649],[36.855,125.649],[36.898,125.659],[36.936,125.68],[36.972,125.719],[36.994,125.756],[37.017,125.821],[37.038,125.974],[37.017,125.989],[37.015,126.003],[37.046,126.038],[37.098,126.442],[37.069,126.495],[37.025,126.463],[37.025,126.448],[37.008,126.448],[37.015,126.434],[37.026,126.433],[37.027,126.422],[37.016,126.413],[37.01,126.371],[37.014,126.354],[37.006,126.349],[37.0,126.324],[36.983,126.328],[36.977,126.373],[36.97,126.372],[36.974,126.335],[36.969,126.33],[36.96,126.33],[36.959,126.346],[36.947,126.355],[36.93,126.353],[36.927,126.365],[36.917,126.37],[36.917,126.389],[36.929,126.397],[36.928,126.415],[36.922,126.404],[36.896,126.404],[36.889,126.391],[36.893,126.381],[36.889,126.391],[36.884,126.391],[36.878,126.361],[36.86,126.368],[36.847,126.355]]]],"전북 서해 앞바다":[[[[35.985,125.995],[35.984,126.498],[35.978,126.491],[35.986,126.508],[35.985,126.641],[35.98,126.627],[35.975,126.513],[35.972,126.518],[35.925,126.525],[35.852,126.497],[35.848,126.477],[35.842,126.473],[35.838,126.484],[35.826,126.472],[35.834,126.441],[35.813,126.439],[35.834,126.411],[35.834,126.4],[35.817,126.389],[35.807,126.392],[35.792,126.419],[35.792,126.43],[35.811,126.461],[35.808,126.478],[35.731,126.518],[35.704,126.549],[35.695,126.545],[35.69,126.529],[35.67,126.514],[35.647,126.478],[35.643,126.461],[35.633,126.458],[35.629,126.466],[35.61,126.458],[35.6,126.464],[35.597,126.48],[35.583,126.49],[35.576,126.506],[35.587,126.596],[35.58,126.658],[35.569,126.664],[35.576,126.625],[35.572,126.611],[35.545,126.594],[35.545,126.555],[35.537,126.545],[35.53,126.498],[35.52,126.493],[35.519,126.479],[35.453,126.437],[35.452,126.421],[35.444,126.418],[35.447,125.892],[35.672,125.956],[35.79,125.982],[35.898,125.997],[35.958,126.0],[35.985,125.995]]]],"전남 서해 앞바다":[[[[35.434,125.89],[35.426,126.414],[35.407,126.399],[35.38,126.404],[35.375,126.391],[35.304,126.373],[35.288,126.361],[35.288,126.336],[35.279,126.324],[35.253,126.321],[35.253,126.306],[35.216,126.293],[35.208,126.302],[35.201,126.333],[35.191,126.338],[35.201,126.364],[35.19,126.367],[35.184,126.354],[35.168,126.358],[35.129,126.403],[35.108,126.415],[35.099,126.46],[35.091,126.457],[35.086,126.436],[35.072,126.448],[35.058,126.439],[35.044,126.414],[35.029,126.421],[35.033,126.405],[35.047,126.402],[35.064,126.41],[35.087,126.394],[35.085,126.379],[35.072,126.373],[35.081,126.368],[35.082,126.348],[35.1,126.353],[35.094,126.348],[35.095,126.338],[35.111,126.335],[35.133,126.348],[35.16,126.346],[35.152,126.324],[35.139,126.326],[35.13,126.317],[35.14,126.311],[35.138,126.285],[35.148,126.277],[35.148,126.263],[35.135,126.249],[35.116,126.241],[35.1,126.25],[35.109,126.215],[35.127,126.211],[35.129,126.201],[35.12,126.199],[35.119,126.188],[35.1,126.156],[35.083,126.154],[35.094,126.148],[35.092,126.128],[35.097,126.121],[35.118,126.121],[35.134,126.129],[35.134,126.143],[35.146,126.164],[35.145,126.113],[35.109,126.08],[35.113,126.042],[35.096,126.047],[35.078,126.042],[35.073,126.052],[35.073,126.036],[35.064,126.034],[35.06,126.054],[35.054,126.057],[35.06,126.069],[35.045,126.104],[35.055,126.109],[35.057,126.118],[35.081,126.127],[35.078,126.142],[35.068,126.148],[35.053,126.125],[35.038,126.126],[35.039,126.139],[35.031,126.147],[35.03,126.163],[35.023,126.166],[35.029,126.127],[35.02,126.117],[35.028,126.115],[35.029,126.106],[35.017,126.096],[35.001,126.096],[34.995,126.103],[34.998,126.132],[34.967,126.133],[34.947,126.124],[34.949,126.141],[34.967,126.148],[34.965,126.165],[34.955,126.157],[34.947,126.161],[34.938,126.156],[34.945,126.168],[34.96,126.161],[34.965,126.165],[34.973,126.183],[34.998,126.18],[35.011,126.167],[35.023,126.17],[35.023,126.181],[35.005,126.188],[35.005,126.202],[35.016,126.198],[35.052,126.211],[35.053,126.23],[35.032,126.218],[35.029,126.225],[35.016,126.226],[35.015,126.243],[34.975,126.244],[34.967,126.259],[34.955,126.253],[34.958,126.229],[34.941,126.236],[34.937,126.221],[34.927,126.215],[34.915,126.218],[34.908,126.232],[34.912,126.254],[34.949,126.258],[34.952,126.271],[34.94,126.277],[34.927,126.275],[34.932,126.277],[34.932,126.303],[34.925,126.302],[34.925,126.286],[34.915,126.28],[34.906,126.28],[34.889,126.3],[34.889,126.278],[34.86,126.261],[34.864,126.23],[34.852,126.216],[34.846,126.215],[34.847,126.239],[34.838,126.25],[34.838,126.264],[34.853,126.279],[34.853,126.288],[34.848,126.293],[34.848,126.33],[34.838,126.334],[34.807,126.313],[34.786,126.313],[34.783,126.291],[34.778,126.288],[34.774,126.3],[34.765,126.303],[34.759,126.283],[34.713,126.272],[34.706,126.256],[34.639,126.257],[34.625,126.282],[34.612,126.28],[34.612,126.259],[34.612,126.28],[34.594,126.277],[34.589,126.294],[34.582,126.295],[34.589,126.236],[34.565,126.236],[34.56,126.246],[34.542,126.235],[34.532,126.213],[34.516,126.204],[34.513,126.185],[34.484,126.163],[34.467,126.123],[34.451,126.114],[34.441,126.094],[34.418,126.086],[34.4,126.097],[34.394,126.106],[34.379,126.112],[34.375,126.129],[34.358,126.128],[34.359,126.151],[34.351,126.16],[34.349,126.18],[34.359,126.215],[34.365,126.218],[34.368,126.241],[34.376,126.246],[34.376,126.269],[34.393,126.264],[34.388,126.279],[34.369,126.277],[34.364,126.283],[34.368,126.306],[34.374,126.312],[34.398,126.307],[34.399,126.32],[34.384,126.328],[34.4,126.34],[34.413,126.341],[34.44,126.366],[34.459,126.364],[34.463,126.373],[34.471,126.374],[34.48,126.361],[34.481,126.385],[34.496,126.379],[34.5,126.384],[34.514,126.381],[34.531,126.356],[34.54,126.355],[34.552,126.339],[34.546,126.315],[34.561,126.31],[34.559,126.328],[34.568,126.337],[34.557,126.361],[34.559,126.38],[34.547,126.383],[34.536,126.378],[34.53,126.385],[34.534,126.404],[34.546,126.409],[34.548,126.431],[34.535,126.432],[34.532,126.442],[34.52,126.44],[34.519,126.459],[34.509,126.465],[34.503,126.455],[34.485,126.46],[34.477,126.453],[34.465,126.465],[34.458,126.466],[34.451,126.456],[34.435,126.449],[34.44,126.43],[34.423,126.431],[34.353,126.343],[34.355,126.33],[34.336,126.304],[34.336,126.293],[34.324,126.289],[34.239,126.179],[34.255,126.187],[34.263,126.183],[34.234,126.173],[34.227,126.164],[34.227,126.149],[34.217,126.153],[34.181,126.108],[33.825,125.654],[33.812,125.629],[33.836,125.602],[33.883,125.571],[33.929,125.552],[33.991,125.539],[34.05,125.534],[34.158,125.537],[34.327,125.56],[34.515,125.602],[34.711,125.656],[35.424,125.883],[35.434,125.89]],[[34.629,126.122],[34.62,126.129],[34.624,126.114],[34.619,126.11],[34.613,126.13],[34.628,126.163],[34.622,126.174],[34.63,126.181],[34.635,126.201],[34.641,126.202],[34.638,126.185],[34.652,126.187],[34.673,126.153],[34.66,126.13],[34.652,126.127],[34.648,126.109],[34.642,126.132],[34.629,126.122]],[[34.772,126.087],[34.763,126.082],[34.769,126.064],[34.751,126.082],[34.742,126.071],[34.72,126.081],[34.709,126.075],[34.706,126.081],[34.717,126.083],[34.721,126.098],[34.722,126.11],[34.715,126.118],[34.724,126.124],[34.729,126.137],[34.714,126.15],[34.696,126.138],[34.688,126.14],[34.692,126.147],[34.702,126.146],[34.701,126.175],[34.724,126.183],[34.742,126.176],[34.747,126.168],[34.748,126.174],[34.753,126.174],[34.758,126.157],[34.752,126.144],[34.771,126.125],[34.766,126.108],[34.772,126.087]],[[34.797,126.148],[34.789,126.082],[34.778,126.106],[34.781,126.127],[34.761,126.141],[34.766,126.165],[34.779,126.163],[34.782,126.157],[34.79,126.161],[34.788,126.169],[34.777,126.172],[34.785,126.175],[34.789,126.168],[34.794,126.172],[34.798,126.169],[34.801,126.152],[34.823,126.159],[34.812,126.155],[34.812,126.147],[34.797,126.148]],[[34.813,126.071],[34.828,126.048],[34.825,126.043],[34.794,126.076],[34.798,126.08],[34.813,126.072],[34.819,126.08],[34.815,126.091],[34.797,126.094],[34.8,126.118],[34.812,126.123],[34.826,126.115],[34.834,126.12],[34.827,126.142],[34.835,126.139],[34.844,126.151],[34.86,126.133],[34.861,126.157],[34.866,126.157],[34.881,126.144],[34.875,126.138],[34.883,126.115],[34.879,126.109],[34.865,126.11],[34.858,126.12],[34.851,126.115],[34.859,126.083],[34.851,126.074],[34.849,126.061],[34.819,126.08],[34.813,126.071]],[[34.561,126.06],[34.565,126.047],[34.561,126.031],[34.553,126.028],[34.557,126.053],[34.549,126.061],[34.545,126.037],[34.541,126.048],[34.538,126.045],[34.544,126.03],[34.534,126.028],[34.53,126.056],[34.54,126.063],[34.546,126.086],[34.556,126.083],[34.552,126.099],[34.558,126.102],[34.569,126.092],[34.589,126.111],[34.597,126.099],[34.608,126.1],[34.608,126.088],[34.626,126.075],[34.63,126.056],[34.628,126.049],[34.61,126.047],[34.612,126.06],[34.584,126.075],[34.584,126.087],[34.561,126.06]],[[34.887,126.0],[34.874,125.986],[34.874,125.967],[34.873,125.98],[34.867,125.982],[34.864,125.977],[34.865,125.998],[34.859,126.008],[34.872,126.025],[34.862,126.02],[34.845,126.046],[34.855,126.05],[34.864,126.085],[34.881,126.079],[34.877,126.095],[34.889,126.099],[34.896,126.084],[34.91,126.099],[34.911,126.084],[34.922,126.091],[34.92,126.078],[34.931,126.079],[34.939,126.056],[34.921,126.061],[34.912,126.055],[34.911,126.041],[34.919,126.04],[34.92,126.035],[34.909,126.032],[34.912,126.014],[34.887,126.0]],[[34.309,126.023],[34.304,126.032],[34.296,126.016],[34.293,126.026],[34.285,126.023],[34.284,126.049],[34.274,126.055],[34.278,126.059],[34.287,126.052],[34.289,126.062],[34.274,126.067],[34.285,126.078],[34.276,126.095],[34.299,126.086],[34.311,126.088],[34.304,126.054],[34.319,126.039],[34.317,126.03],[34.312,126.035],[34.309,126.023]],[[34.63,126.04],[34.636,126.017],[34.629,126.01],[34.618,126.017],[34.596,126.011],[34.6,126.02],[34.593,126.027],[34.586,126.014],[34.574,126.022],[34.564,126.019],[34.572,126.034],[34.568,126.056],[34.583,126.064],[34.605,126.055],[34.602,126.046],[34.611,126.033],[34.63,126.04]],[[34.715,125.947],[34.711,125.916],[34.678,125.916],[34.679,125.923],[34.67,125.924],[34.679,125.933],[34.665,125.941],[34.672,125.955],[34.659,125.954],[34.657,125.96],[34.659,125.975],[34.673,125.98],[34.685,126.007],[34.698,126.014],[34.703,126.013],[34.703,126.0],[34.711,125.991],[34.719,125.991],[34.722,125.982],[34.716,125.978],[34.737,125.961],[34.715,125.947]],[[34.757,125.89],[34.748,125.896],[34.74,125.886],[34.731,125.896],[34.728,125.893],[34.717,125.918],[34.72,125.936],[34.733,125.942],[34.734,125.95],[34.748,125.936],[34.755,125.939],[34.755,125.957],[34.747,125.961],[34.759,125.969],[34.754,125.977],[34.761,125.984],[34.762,125.998],[34.774,125.999],[34.775,125.985],[34.789,126.001],[34.805,125.997],[34.802,125.974],[34.787,125.964],[34.789,125.952],[34.784,125.953],[34.777,125.938],[34.78,125.9],[34.772,125.902],[34.773,125.894],[34.767,125.889],[34.76,125.898],[34.757,125.89]]]],"전남 남해 앞바다":[[[[34.413,126.45],[34.437,126.508],[34.413,126.512],[34.407,126.503],[34.409,126.487],[34.391,126.486],[34.385,126.468],[34.367,126.473],[34.364,126.463],[34.35,126.468],[34.339,126.463],[34.331,126.474],[34.352,126.483],[34.363,126.507],[34.36,126.516],[34.339,126.516],[34.331,126.522],[34.324,126.512],[34.312,126.515],[34.297,126.508],[34.291,126.521],[34.302,126.546],[34.32,126.561],[34.313,126.608],[34.336,126.606],[34.356,126.622],[34.386,126.617],[34.392,126.626],[34.391,126.633],[34.376,126.639],[34.328,126.644],[34.324,126.661],[34.293,126.689],[34.295,126.714],[34.284,126.731],[34.291,126.742],[34.288,126.778],[34.301,126.769],[34.315,126.774],[34.321,126.754],[34.331,126.755],[34.315,126.794],[34.324,126.807],[34.324,126.829],[34.297,126.837],[34.311,126.866],[34.307,126.881],[34.315,126.888],[34.329,126.883],[34.329,126.9],[34.345,126.9],[34.341,126.884],[34.352,126.873],[34.35,126.845],[34.359,126.835],[34.356,126.823],[34.337,126.807],[34.346,126.787],[34.339,126.779],[34.337,126.747],[34.353,126.735],[34.363,126.741],[34.381,126.732],[34.398,126.709],[34.403,126.669],[34.397,126.649],[34.408,126.635],[34.407,126.649],[34.424,126.662],[34.415,126.671],[34.417,126.69],[34.434,126.695],[34.432,126.713],[34.442,126.716],[34.445,126.732],[34.473,126.755],[34.486,126.743],[34.49,126.764],[34.521,126.761],[34.531,126.774],[34.527,126.786],[34.485,126.791],[34.477,126.783],[34.467,126.784],[34.466,126.792],[34.461,126.789],[34.465,126.8],[34.447,126.81],[34.444,126.825],[34.434,126.803],[34.434,126.784],[34.41,126.76],[34.4,126.762],[34.393,126.753],[34.381,126.75],[34.378,126.773],[34.368,126.763],[34.357,126.763],[34.352,126.78],[34.376,126.793],[34.381,126.801],[34.377,126.834],[34.39,126.856],[34.386,126.863],[34.371,126.861],[34.364,126.883],[34.356,126.888],[34.354,126.92],[34.368,126.93],[34.366,126.949],[34.388,126.945],[34.403,126.955],[34.416,126.954],[34.414,126.939],[34.404,126.941],[34.394,126.931],[34.396,126.917],[34.404,126.912],[34.405,126.889],[34.41,126.88],[34.429,126.89],[34.454,126.88],[34.444,126.941],[34.454,126.947],[34.474,126.947],[34.464,126.956],[34.445,126.959],[34.445,126.97],[34.472,126.968],[34.47,126.976],[34.476,126.981],[34.49,126.981],[34.493,126.97],[34.538,126.991],[34.559,126.991],[34.558,127.009],[34.571,127.008],[34.569,126.99],[34.574,126.986],[34.6,127.002],[34.61,127.019],[34.623,127.02],[34.634,127.05],[34.65,127.066],[34.659,127.067],[34.676,127.112],[34.69,127.115],[34.699,127.127],[34.689,127.155],[34.691,127.184],[34.704,127.2],[34.743,127.219],[34.756,127.232],[34.756,127.241],[34.731,127.258],[34.735,127.272],[34.729,127.297],[34.747,127.304],[34.749,127.323],[34.709,127.331],[34.683,127.316],[34.671,127.315],[34.675,127.281],[34.69,127.288],[34.718,127.281],[34.714,127.249],[34.698,127.236],[34.658,127.225],[34.653,127.195],[34.644,127.184],[34.626,127.168],[34.595,127.165],[34.598,127.143],[34.584,127.139],[34.561,127.112],[34.547,127.109],[34.54,127.119],[34.524,127.122],[34.522,127.105],[34.508,127.096],[34.502,127.115],[34.505,127.132],[34.52,127.14],[34.518,127.173],[34.528,127.181],[34.53,127.192],[34.516,127.206],[34.516,127.215],[34.526,127.221],[34.516,127.232],[34.511,127.263],[34.499,127.279],[34.492,127.269],[34.48,127.267],[34.475,127.286],[34.455,127.302],[34.448,127.301],[34.45,127.288],[34.44,127.287],[34.43,127.307],[34.431,127.328],[34.444,127.339],[34.479,127.341],[34.482,127.388],[34.493,127.394],[34.491,127.398],[34.502,127.387],[34.503,127.403],[34.515,127.411],[34.509,127.423],[34.515,127.434],[34.513,127.448],[34.502,127.45],[34.495,127.44],[34.473,127.436],[34.461,127.447],[34.448,127.448],[34.447,127.459],[34.431,127.474],[34.43,127.488],[34.412,127.485],[34.422,127.532],[34.443,127.545],[34.449,127.541],[34.473,127.504],[34.469,127.507],[34.467,127.476],[34.474,127.464],[34.483,127.468],[34.481,127.496],[34.489,127.508],[34.506,127.504],[34.512,127.48],[34.524,127.474],[34.544,127.479],[34.549,127.442],[34.559,127.425],[34.581,127.429],[34.576,127.439],[34.564,127.443],[34.562,127.471],[34.589,127.501],[34.589,127.51],[34.602,127.51],[34.616,127.5],[34.634,127.497],[34.637,127.49],[34.651,127.492],[34.656,127.479],[34.673,127.479],[34.673,127.454],[34.693,127.464],[34.7,127.441],[34.721,127.448],[34.721,127.442],[34.707,127.437],[34.714,127.423],[34.71,127.398],[34.714,127.394],[34.724,127.399],[34.732,127.381],[34.749,127.382],[34.752,127.396],[34.761,127.404],[34.772,127.404],[34.777,127.397],[34.793,127.4],[34.81,127.43],[34.817,127.429],[34.815,127.416],[34.822,127.402],[34.842,127.468],[34.84,127.488],[34.871,127.498],[34.871,127.514],[34.847,127.52],[34.836,127.535],[34.82,127.52],[34.809,127.52],[34.806,127.552],[34.783,127.561],[34.763,127.556],[34.758,127.587],[34.735,127.572],[34.749,127.566],[34.749,127.556],[34.723,127.558],[34.72,127.548],[34.707,127.553],[34.681,127.548],[34.673,127.556],[34.662,127.548],[34.649,127.566],[34.64,127.566],[34.642,127.546],[34.636,127.544],[34.635,127.533],[34.623,127.528],[34.63,127.518],[34.641,127.52],[34.636,127.507],[34.621,127.512],[34.619,127.519],[34.6,127.523],[34.593,127.552],[34.602,127.566],[34.615,127.567],[34.621,127.552],[34.63,127.554],[34.631,127.583],[34.646,127.578],[34.65,127.588],[34.637,127.62],[34.625,127.625],[34.613,127.623],[34.606,127.631],[34.604,127.648],[34.584,127.646],[34.568,127.633],[34.555,127.637],[34.553,127.676],[34.561,127.68],[34.561,127.752],[34.597,127.739],[34.584,127.772],[34.584,127.803],[34.59,127.81],[34.598,127.809],[34.61,127.794],[34.663,127.807],[34.68,127.782],[34.697,127.784],[34.7,127.792],[34.716,127.789],[34.733,127.759],[34.74,127.759],[34.741,127.771],[34.754,127.771],[34.756,127.759],[34.776,127.748],[34.784,127.758],[34.795,127.759],[34.801,127.771],[34.86,127.779],[34.865,127.769],[34.861,127.733],[34.871,127.728],[34.872,127.75],[34.893,127.748],[34.901,127.72],[34.892,127.696],[34.883,127.692],[34.869,127.698],[34.844,127.676],[34.84,127.652],[34.846,127.648],[34.846,127.625],[34.861,127.616],[34.866,127.626],[34.882,127.635],[34.916,127.698],[34.907,127.715],[34.901,127.759],[34.89,127.761],[34.884,127.786],[34.916,127.787],[34.936,127.772],[34.936,127.79],[34.922,127.798],[34.922,127.809],[34.934,127.808],[34.935,127.819],[34.92,127.814],[34.888,127.819],[34.85,127.806],[34.832,127.809],[34.808,127.827],[34.725,127.835],[34.698,127.845],[34.359,127.857],[34.226,127.467],[33.968,126.751],[33.882,126.482],[33.83,126.296],[33.779,126.069],[33.758,125.9],[33.761,125.768],[33.774,125.703],[33.791,125.659],[33.798,125.659],[33.819,125.685],[34.346,126.354],[34.413,126.45]],[[34.551,127.758],[34.553,127.74],[34.538,127.712],[34.539,127.696],[34.523,127.72],[34.527,127.732],[34.516,127.725],[34.51,127.741],[34.503,127.735],[34.505,127.754],[34.499,127.754],[34.496,127.767],[34.5,127.773],[34.49,127.764],[34.487,127.79],[34.496,127.798],[34.497,127.791],[34.508,127.787],[34.51,127.767],[34.512,127.782],[34.52,127.78],[34.535,127.762],[34.551,127.758]],[[34.48,127.117],[34.469,127.102],[34.471,127.093],[34.455,127.106],[34.443,127.099],[34.448,127.116],[34.439,127.116],[34.42,127.142],[34.429,127.144],[34.431,127.154],[34.426,127.158],[34.435,127.167],[34.429,127.209],[34.437,127.218],[34.472,127.231],[34.474,127.239],[34.496,127.216],[34.488,127.199],[34.494,127.189],[34.491,127.179],[34.473,127.142],[34.478,127.128],[34.49,127.121],[34.485,127.111],[34.48,127.117]],[[34.358,127.008],[34.359,126.986],[34.349,127.007],[34.355,127.013],[34.35,127.025],[34.341,127.032],[34.339,127.018],[34.339,127.031],[34.332,127.031],[34.34,127.037],[34.338,127.053],[34.329,127.051],[34.325,127.037],[34.308,127.041],[34.33,127.057],[34.334,127.082],[34.341,127.062],[34.347,127.068],[34.336,127.094],[34.338,127.101],[34.362,127.076],[34.351,127.045],[34.368,127.045],[34.381,127.03],[34.373,127.028],[34.377,127.014],[34.368,127.017],[34.367,127.008],[34.358,127.008]],[[34.186,126.853],[34.178,126.858],[34.174,126.847],[34.169,126.851],[34.171,126.859],[34.163,126.848],[34.151,126.856],[34.162,126.86],[34.166,126.869],[34.15,126.881],[34.154,126.915],[34.175,126.925],[34.186,126.921],[34.19,126.928],[34.183,126.908],[34.195,126.912],[34.202,126.904],[34.206,126.912],[34.213,126.91],[34.217,126.891],[34.2,126.858],[34.194,126.862],[34.186,126.853]],[[34.169,126.652],[34.146,126.628],[34.123,126.638],[34.13,126.65],[34.115,126.65],[34.111,126.66],[34.131,126.672],[34.143,126.669],[34.139,126.68],[34.149,126.683],[34.148,126.67],[34.162,126.668],[34.164,126.657],[34.172,126.656],[34.182,126.685],[34.194,126.668],[34.198,126.646],[34.187,126.643],[34.188,126.633],[34.184,126.641],[34.18,126.635],[34.169,126.652]],[[34.205,126.553],[34.203,126.559],[34.189,126.549],[34.189,126.563],[34.179,126.561],[34.173,126.59],[34.181,126.584],[34.191,126.587],[34.181,126.613],[34.2,126.603],[34.196,126.611],[34.203,126.625],[34.224,126.607],[34.223,126.589],[34.228,126.579],[34.222,126.574],[34.235,126.563],[34.233,126.553],[34.232,126.563],[34.22,126.567],[34.213,126.554],[34.212,126.564],[34.205,126.553]],[[34.182,126.54],[34.158,126.504],[34.122,126.512],[34.126,126.542],[34.135,126.564],[34.144,126.565],[34.145,126.576],[34.158,126.58],[34.153,126.587],[34.162,126.59],[34.146,126.603],[34.161,126.603],[34.148,126.616],[34.155,126.621],[34.164,126.621],[34.161,126.61],[34.17,126.584],[34.161,126.573],[34.173,126.567],[34.176,126.559],[34.17,126.564],[34.168,126.556],[34.174,126.555],[34.182,126.54]]]],"경남 남해 앞바다":[[[[34.713,128.013],[34.72,128.02],[34.694,128.019],[34.689,128.038],[34.681,128.043],[34.68,128.064],[34.714,128.06],[34.722,128.052],[34.721,128.041],[34.729,128.037],[34.743,128.06],[34.78,128.053],[34.798,128.066],[34.819,128.068],[34.827,128.038],[34.837,128.035],[34.835,128.058],[34.828,128.061],[34.828,128.089],[34.839,128.088],[34.849,128.066],[34.876,128.071],[34.89,128.051],[34.898,128.05],[34.898,128.032],[34.886,128.025],[34.887,128.02],[34.914,128.035],[34.928,128.052],[34.923,128.081],[34.917,128.083],[34.918,128.098],[34.9,128.103],[34.902,128.121],[34.887,128.128],[34.888,128.137],[34.902,128.156],[34.885,128.181],[34.891,128.178],[34.895,128.208],[34.913,128.2],[34.918,128.21],[34.933,128.208],[34.935,128.216],[34.926,128.217],[34.924,128.224],[34.94,128.233],[34.931,128.253],[34.913,128.259],[34.91,128.273],[34.9,128.271],[34.91,128.301],[34.896,128.298],[34.877,128.316],[34.874,128.337],[34.862,128.345],[34.869,128.382],[34.858,128.382],[34.854,128.366],[34.837,128.371],[34.835,128.364],[34.845,128.356],[34.843,128.335],[34.825,128.328],[34.815,128.332],[34.808,128.372],[34.797,128.364],[34.789,128.369],[34.787,128.354],[34.774,128.354],[34.773,128.372],[34.789,128.379],[34.789,128.384],[34.778,128.385],[34.761,128.403],[34.757,128.39],[34.727,128.399],[34.727,128.409],[34.741,128.407],[34.749,128.427],[34.763,128.427],[34.802,128.445],[34.826,128.445],[34.834,128.438],[34.842,128.45],[34.822,128.467],[34.817,128.455],[34.809,128.455],[34.805,128.46],[34.778,128.457],[34.774,128.47],[34.758,128.469],[34.756,128.493],[34.764,128.504],[34.754,128.521],[34.747,128.56],[34.764,128.562],[34.772,128.573],[34.772,128.588],[34.753,128.574],[34.738,128.573],[34.73,128.602],[34.724,128.582],[34.701,128.574],[34.707,128.641],[34.719,128.642],[34.728,128.631],[34.734,128.641],[34.736,128.659],[34.728,128.67],[34.728,128.687],[34.738,128.688],[34.747,128.679],[34.746,128.653],[34.769,128.642],[34.777,128.648],[34.779,128.672],[34.81,128.674],[34.805,128.686],[34.796,128.689],[34.796,128.7],[34.808,128.707],[34.781,128.713],[34.789,128.723],[34.787,128.74],[34.799,128.74],[34.818,128.724],[34.832,128.73],[34.838,128.724],[34.841,128.737],[34.859,128.732],[34.866,128.747],[34.887,128.745],[34.893,128.752],[34.891,128.739],[34.898,128.72],[34.913,128.727],[34.933,128.722],[34.936,128.729],[34.948,128.729],[34.953,128.722],[34.964,128.721],[34.977,128.699],[35.004,128.709],[35.01,128.722],[35.034,128.716],[35.042,128.675],[35.026,128.666],[35.001,128.667],[34.999,128.652],[35.016,128.657],[35.024,128.65],[35.024,128.637],[35.011,128.629],[35.011,128.619],[35.004,128.622],[34.968,128.594],[34.955,128.596],[34.953,128.584],[34.942,128.584],[34.916,128.603],[34.918,128.577],[34.904,128.566],[34.91,128.55],[34.926,128.533],[34.945,128.536],[34.955,128.521],[34.969,128.536],[34.976,128.518],[34.965,128.512],[34.95,128.519],[34.939,128.509],[34.925,128.524],[34.913,128.513],[34.912,128.497],[34.9,128.481],[34.917,128.482],[34.923,128.475],[34.922,128.463],[34.91,128.458],[34.916,128.454],[34.916,128.433],[34.925,128.44],[34.937,128.433],[34.953,128.433],[34.967,128.445],[34.983,128.445],[34.992,128.436],[34.986,128.47],[35.013,128.505],[35.023,128.502],[35.029,128.487],[35.039,128.489],[35.044,128.482],[35.063,128.482],[35.072,128.477],[35.079,128.483],[35.076,128.497],[35.094,128.497],[35.097,128.487],[35.103,128.49],[35.089,128.517],[35.101,128.524],[35.104,128.533],[35.093,128.544],[35.091,128.57],[35.077,128.56],[35.069,128.542],[35.051,128.554],[35.06,128.638],[35.074,128.639],[35.077,128.627],[35.088,128.629],[35.105,128.606],[35.114,128.603],[35.135,128.604],[35.135,128.613],[35.133,128.621],[35.133,128.629],[35.133,128.621],[35.146,128.631],[35.134,128.642],[35.133,128.658],[35.118,128.663],[35.123,128.68],[35.142,128.675],[35.143,128.684],[35.123,128.697],[35.113,128.694],[35.109,128.685],[35.1,128.685],[35.101,128.709],[35.083,128.716],[35.089,128.733],[35.078,128.74],[35.076,128.759],[35.06,128.764],[35.059,128.779],[35.061,128.773],[35.08,128.778],[35.075,128.811],[35.062,128.8],[35.061,128.788],[35.053,128.788],[35.039,128.808],[35.021,128.803],[35.014,128.821],[35.009,128.816],[34.992,128.819],[34.989,128.834],[34.996,128.843],[35.019,128.844],[35.014,128.857],[34.736,129.064],[34.667,128.921],[34.568,128.657],[34.511,128.458],[34.432,128.097],[34.369,127.889],[34.722,127.87],[34.719,127.893],[34.726,127.907],[34.736,127.916],[34.765,127.909],[34.774,127.947],[34.735,127.943],[34.733,127.933],[34.724,127.933],[34.723,127.953],[34.706,127.955],[34.713,128.013]]]],"부산·울산 앞바다":[[[[35.097,129.071],[35.101,129.091],[35.09,129.095],[35.097,129.126],[35.122,129.13],[35.151,129.12],[35.151,129.154],[35.158,129.163],[35.153,129.185],[35.158,129.197],[35.178,129.206],[35.183,129.227],[35.195,129.233],[35.213,129.228],[35.219,129.243],[35.239,129.254],[35.268,129.249],[35.275,129.259],[35.317,129.265],[35.324,129.279],[35.316,129.288],[35.316,129.302],[35.343,129.325],[35.346,129.336],[35.353,129.338],[35.357,129.365],[35.378,129.35],[35.388,129.35],[35.405,129.365],[35.428,129.368],[35.431,129.375],[35.46,129.373],[35.477,129.393],[35.498,129.386],[35.496,129.402],[35.47,129.405],[35.48,129.439],[35.49,129.445],[35.554,129.461],[35.58,129.456],[35.584,129.466],[35.598,129.469],[35.625,129.448],[35.641,129.445],[35.672,129.469],[35.647,129.834],[35.555,129.811],[35.382,129.754],[35.141,129.653],[35.004,129.492],[34.913,129.368],[34.822,129.226],[34.749,129.091],[35.059,128.859],[35.065,128.864],[35.052,128.923],[35.046,128.929],[35.044,128.962],[35.032,128.961],[35.031,128.971],[35.05,128.987],[35.044,128.999],[35.051,129.018],[35.082,129.031],[35.067,129.061],[35.059,129.062],[35.056,129.076],[35.048,129.081],[35.048,129.093],[35.061,129.096],[35.069,129.089],[35.072,129.096],[35.08,129.096],[35.08,129.087],[35.088,129.085],[35.097,129.071]]]],"경북 동해 앞바다":[[[[37.169,129.372],[37.22,129.605],[37.034,129.679],[36.854,129.744],[36.769,129.767],[36.727,129.77],[36.669,129.759],[36.604,129.733],[36.456,129.651],[36.405,129.636],[36.374,129.635],[36.34,129.649],[36.305,129.68],[36.273,129.758],[36.236,129.808],[36.181,129.842],[36.109,129.868],[36.016,129.883],[35.931,129.883],[35.81,129.87],[35.672,129.84],[35.694,129.48],[35.704,129.476],[35.707,129.484],[35.726,129.489],[35.742,129.487],[35.752,129.497],[35.787,129.494],[35.806,129.515],[35.822,129.512],[35.846,129.52],[35.866,129.536],[35.872,129.535],[35.876,129.523],[35.88,129.53],[35.895,129.528],[35.898,129.536],[35.928,129.523],[35.93,129.532],[35.947,129.546],[35.96,129.554],[35.977,129.554],[36.006,129.582],[36.048,129.585],[36.081,129.571],[36.088,129.546],[36.07,129.537],[36.039,129.502],[36.027,129.5],[36.005,129.455],[35.995,129.45],[36.003,129.425],[36.033,129.434],[36.04,129.412],[36.033,129.388],[36.041,129.381],[36.058,129.382],[36.071,129.421],[36.085,129.42],[36.096,129.443],[36.115,129.442],[36.116,129.429],[36.131,129.404],[36.182,129.396],[36.195,129.376],[36.205,129.376],[36.213,129.388],[36.221,129.389],[36.229,129.383],[36.243,129.386],[36.255,129.376],[36.273,129.383],[36.286,129.378],[36.295,129.383],[36.338,129.384],[36.425,129.44],[36.438,129.435],[36.47,129.44],[36.479,129.435],[36.488,129.448],[36.505,129.453],[36.56,129.44],[36.586,129.415],[36.605,129.42],[36.622,129.415],[36.67,129.441],[36.675,129.465],[36.697,129.479],[36.721,129.474],[36.734,129.479],[36.755,129.471],[36.77,129.479],[36.826,129.456],[36.855,129.428],[36.888,129.417],[36.892,129.422],[36.93,129.42],[36.943,129.425],[36.978,129.412],[36.991,129.42],[37.011,129.42],[37.027,129.412],[37.051,129.418],[37.053,129.429],[37.062,129.433],[37.085,129.4],[37.109,129.379],[37.121,129.381],[37.126,129.374],[37.136,129.376],[37.156,129.363],[37.169,129.372]]]],"강원 동해 앞바다":[[[[38.962,128.665],[38.95,128.678],[38.773,128.756],[38.528,128.885],[38.327,129.011],[38.048,129.207],[37.904,129.292],[37.439,129.512],[37.251,129.592],[37.243,129.588],[37.186,129.348],[37.201,129.345],[37.216,129.35],[37.226,129.345],[37.231,129.355],[37.248,129.353],[37.267,129.33],[37.282,129.332],[37.294,129.304],[37.314,129.298],[37.322,129.276],[37.345,129.27],[37.365,129.255],[37.38,129.257],[37.417,129.201],[37.46,129.19],[37.476,129.165],[37.5,129.151],[37.521,129.126],[37.584,129.117],[37.607,129.075],[37.627,129.063],[37.637,129.048],[37.65,129.051],[37.652,129.058],[37.675,129.061],[37.708,129.018],[37.741,128.991],[37.759,128.966],[37.773,128.96],[37.776,128.948],[37.816,128.899],[37.842,128.88],[37.88,128.837],[37.908,128.833],[37.935,128.793],[37.946,128.792],[37.967,128.767],[37.982,128.766],[38.007,128.733],[38.024,128.738],[38.025,128.729],[38.057,128.687],[38.069,128.679],[38.083,128.678],[38.118,128.636],[38.146,128.615],[38.181,128.615],[38.195,128.604],[38.216,128.604],[38.258,128.563],[38.277,128.56],[38.291,128.55],[38.307,128.552],[38.32,128.535],[38.335,128.536],[38.338,128.525],[38.349,128.516],[38.375,128.513],[38.432,128.46],[38.44,128.457],[38.448,128.469],[38.455,128.47],[38.476,128.444],[38.506,128.431],[38.512,128.421],[38.524,128.423],[38.542,128.411],[38.556,128.413],[38.567,128.405],[38.585,128.38],[38.614,128.36],[38.614,128.343],[38.604,128.333],[38.597,128.31],[38.633,128.313],[38.962,128.665]]]],"제주 앞바다":[[[[33.695,126.679],[33.695,126.807],[33.68,126.942],[33.65,127.063],[33.61,127.177],[33.584,127.224],[33.567,127.245],[33.543,127.261],[33.494,127.263],[33.426,127.24],[33.371,127.206],[33.328,127.17],[33.269,127.094],[33.218,126.978],[33.172,126.792],[33.147,126.639],[33.114,126.355],[33.101,126.213],[33.1,126.071],[33.106,126.008],[33.121,125.948],[33.147,125.896],[33.177,125.865],[33.209,125.847],[33.25,125.839],[33.335,125.854],[33.424,125.901],[33.464,125.938],[33.502,125.99],[33.57,126.127],[33.637,126.318],[33.683,126.535],[33.695,126.679]],[[33.317,126.168],[33.307,126.163],[33.299,126.167],[33.291,126.161],[33.275,126.169],[33.245,126.203],[33.235,126.234],[33.207,126.257],[33.209,126.263],[33.2,126.261],[33.194,126.271],[33.2,126.285],[33.197,126.295],[33.205,126.29],[33.223,126.298],[33.241,126.328],[33.235,126.335],[33.232,126.328],[33.237,126.362],[33.229,126.367],[33.245,126.409],[33.235,126.429],[33.242,126.452],[33.223,126.473],[33.233,126.492],[33.23,126.51],[33.241,126.521],[33.241,126.551],[33.235,126.562],[33.238,126.567],[33.233,126.567],[33.243,126.569],[33.245,126.578],[33.234,126.6],[33.257,126.64],[33.266,126.642],[33.269,126.661],[33.274,126.659],[33.267,126.678],[33.282,126.733],[33.278,126.743],[33.307,126.778],[33.302,126.808],[33.309,126.836],[33.32,126.848],[33.333,126.844],[33.338,126.857],[33.353,126.868],[33.372,126.873],[33.383,126.883],[33.392,126.906],[33.402,126.903],[33.427,126.918],[33.434,126.916],[33.434,126.924],[33.426,126.923],[33.423,126.929],[33.429,126.936],[33.44,126.922],[33.45,126.923],[33.461,126.933],[33.457,126.946],[33.464,126.936],[33.478,126.936],[33.456,126.924],[33.472,126.925],[33.469,126.92],[33.474,126.912],[33.479,126.914],[33.482,126.902],[33.502,126.913],[33.51,126.91],[33.51,126.899],[33.521,126.906],[33.53,126.881],[33.525,126.861],[33.534,126.841],[33.543,126.829],[33.559,126.828],[33.555,126.798],[33.565,126.784],[33.566,126.765],[33.557,126.758],[33.56,126.74],[33.555,126.738],[33.561,126.73],[33.548,126.689],[33.552,126.678],[33.543,126.667],[33.556,126.645],[33.536,126.635],[33.538,126.597],[33.526,126.585],[33.528,126.562],[33.521,126.551],[33.524,126.553],[33.53,126.542],[33.523,126.543],[33.517,126.532],[33.521,126.494],[33.511,126.483],[33.504,126.454],[33.497,126.452],[33.496,126.427],[33.483,126.4],[33.489,126.386],[33.467,126.338],[33.47,126.312],[33.447,126.3],[33.442,126.279],[33.435,126.273],[33.437,126.263],[33.424,126.264],[33.425,126.26],[33.417,126.252],[33.423,126.26],[33.417,126.263],[33.416,126.253],[33.401,126.25],[33.389,126.235],[33.39,126.223],[33.368,126.205],[33.358,126.183],[33.346,126.18],[33.345,126.169],[33.334,126.162],[33.317,126.168]]]]};
var LV={'예비주의보':'#F2C94C','주의보':'#FF9A4A','경보':'#FF6B70'},LVN={'예비주의보':1,'주의보':2,'경보':3};
var SPC={'노무라입깃해파리':'#FF7A45','보름달물해파리':'#5AB0FF','두빛보름달해파리':'#C17BFF','유령해파리류':'#3DD6D0','커튼원양해파리':'#F2C94C','야광원양해파리':'#FF6BB5','푸른우산관해파리':'#6E8BFF','기수식용해파리':'#A0D468','평면해파리':'#E0A96D','무희나선꼬리해파리':'#FFB4A2'},spc=function(n){return SPC[n]||'#B0B8C1'};
var SHORT={'노무라입깃해파리':'노무라','보름달물해파리':'보름달','두빛보름달해파리':'두빛','커튼원양해파리':'커튼','야광원양해파리':'야광','기수식용해파리':'기수','평면해파리':'평면','푸른우산관해파리':'우산','무희나선꼬리해파리':'무희'},short=function(n){return SHORT[n]||n.replace(/해파리(류)?$/,'')};
var FIX=['노무라입깃해파리','보름달물해파리','두빛보름달해파리','커튼원양해파리','야광원양해파리','기수식용해파리','평면해파리','푸른우산관해파리','무희나선꼬리해파리'];W.forEach(function(w){(w.species||[]).forEach(function(s){if(FIX.indexOf(s.name)<0)FIX.push(s.name)})});
var TOXK=function(t){return/강|맹/.test(t||'')};
var md=function(d){var p=d.split('-');return+p[1]+'.'+ +p[2]+'.'},dot=function(d){var p=d.split('-');return p[0]+'. '+ +p[1]+'. '+ +p[2]+'.'};
var period=function(w){var p=(w.period||'').replace(/\.$/,'').split('~');if(p.length<2)return md(w.date);var a=p[0].split('.');return+a[1]+'.'+ +a[2]+'.~'+p[1].replace(/^\d{4}\./,'').replace(/^0/,'').replace(/\.0/,'.')};
var wlab=function(w){return w.date.slice(0,4)+'년 '+(w.no?w.no+'회차':md(w.date)+' 보고')};
var map=L.map('jf-map',{zoomControl:false,preferCanvas:false,maxBounds:[[30.5,121],[41,135]],minZoom:6,maxZoom:14}).setView([35.6,127.8],7);
map.attributionControl.setPrefix('Leaflet').addAttribution('자료: 국립수산과학원 해파리 모니터링 주간보고·해파리 특보');
map.createPane('farm').style.zIndex=350;map.createPane('zone').style.zIndex=380;map.createPane('site').style.zIndex=420;map.createPane('zl').style.zIndex=640;map.getPane('zl').style.pointerEvents='none';
mkBase(V.jelly,map);
var fr=L.canvas({pane:'farm',padding:.3}),farms=null;
$('farm').onclick=function(){if(!farms)farms=mkFarms(map,'farm',fr);if(!farms)return;var on=!map.hasLayer(farms);if(on)farms.addTo(map);else map.removeLayer(farms);this.setAttribute('aria-pressed',on)};
var showZ=true;$('wrn').onclick=function(){showZ=!showZ;this.setAttribute('aria-pressed',showZ);draw()};
var siteL=L.layerGroup().addTo(map),zoneL=L.layerGroup().addTo(map);
var at=W.length-1,off={},playing=false,raf=0;
/* 그 주 보고일 기준 특보 상태 */
function stateAt(d){var s={},last=null;F.forEach(function(f){if(f.date>d)return;last=f;(f.ev||[]).forEach(function(e){if(e[0]=='해제')delete s[e[1]];else s[e[1]]={lv:e[0],sp:e[2],since:f.date,f:f}})});return{s:s,last:last}}
var aprov=function(a){return/부산|울산/.test(a)?['부산','울산']:/인천|경기/.test(a)?['인천','경기']:[a.split(' ')[0]]};
/* 그 해 이 해역의 특보 이력 (발표·상향·해제) */
function zhist(a,w){var y=w.date.slice(0,4),cur=null,rows=[];F.forEach(function(f){if(f.date.slice(0,4)!=y)return;(f.ev||[]).forEach(function(e){if(e[1]!=a)return;var lv=e[0],k;
 if(lv=='해제'){if(!cur)return;k='해제'}else if(!cur)k='발표';else k=LVN[lv]>LVN[cur]?'상향':LVN[lv]<LVN[cur]?'하향':'유지';
 rows.push({d:f.date,lv:lv,k:k,sp:e[2],fut:f.date>w.date});cur=lv=='해제'?null:lv})});
 if(!rows.length)return'<div class="r"><span><small>'+y+'년 특보 이력 없음</small></span></div>';
 return'<div class="zh"><small>'+y+'년 특보 이력</small>'+rows.map(function(r){return'<div class="r'+(r.fut?' fut':'')+'"><span>'+md(r.d)+' '+(r.lv=='해제'?'해제':esc(r.lv)+' '+r.k)+(r.sp&&r.lv!='해제'?'<small>'+esc(r.sp)+'</small>':'')+'</span>'+(r.lv=='해제'?'':'<span><i style="display:inline-block;width:9px;height:9px;border-radius:50%;background:'+LV[r.lv]+'"></i></span>')+'</div>'}).join('')+'</div>'}
function zlab(a,f){var o=[];aprov(a).forEach(function(pv){var l=((f&&f.sgg)||{})[pv];if(!l)return;if(l.indexOf('*')>=0)o.push(pv+' 전역');else l.forEach(function(n){o.push(n.split(' ')[1])})});return o.join(', ')}
function zsgg(a,f,ns){var o=[];aprov(a).forEach(function(pv){var l=((f&&f.sgg)||{})[pv];if(!l||ns&&l.indexOf('*')>=0)return;l.forEach(function(n){if(n=='*')Object.keys(SGG).forEach(function(k){if(k.indexOf(pv+' ')==0&&o.indexOf(k)<0)o.push(k)});else if(SGG[n]&&o.indexOf(n)<0)o.push(n)})});return o}
function spark(r){var v=r.slice().reverse().map(function(x){return x[1]==null?0:x[1]});if(v.length<2)return'';var mx=Math.max.apply(0,v)||1,w=64,h=24;var pts=v.map(function(y,i){return(i*(w-6)/(v.length-1)+3).toFixed(1)+','+(h-3-y/mx*(h-6)).toFixed(1)}).join(' ');return'<svg width="'+w+'" height="'+h+'" aria-hidden="true"><polyline points="'+pts+'" fill="none" stroke="#9e9e9e" stroke-width="1.6"/>'+pts.split(' ').map(function(p,i){var q=p.split(',');return'<circle cx="'+q[0]+'" cy="'+q[1]+'" r="'+(i==v.length-1?3:2)+'" fill="'+(i==v.length-1?'#fff':'#9e9e9e')+'"/>'}).join('')+'</svg>'}
function heat(v,c){if(v==null)return'<span style="color:#525252">-</span>';var a=Math.min(1,v/60);return'<span style="background:'+c+Math.round(26+a*150).toString(16).padStart(2,'0')+';color:#fff">'+(v<10?v.toFixed(1):Math.round(v))+'</span>'}
function sites(w){var o={};(w.species||[]).forEach(function(s){if(off[s.name])return;(s.sites||[]).forEach(function(g){(g.s||[]).forEach(function(n){(o[n]=o[n]||[]).push({n:s.name,d:g.d,tox:s.tox})})})});return o}
function draw(){var w=W[at];if(!playing)$('range').value=at;$('range').max=W.length-1;$('range').disabled=$('play').disabled=W.length<2;$('prev').disabled=at<=0;$('next').disabled=at>=W.length-1;
 $('day').innerHTML=esc(wlab(w))+' <small style="font-weight:400;color:#9e9e9e">'+esc(period(w))+'</small>';
 if(!$('wl').hidden)wlist();
 /* 종류 켜고 끄기: 늘 같은 자리, 이 주에 나온 종류만 누를 수 있음 (흰색=켬, 검정=끔) */
 var names=(w.species||[]).map(function(s){return s.name});
 $('sp').innerHTML=FIX.map(function(n){var on=names.indexOf(n)>=0,s=(w.species||[]).filter(function(x){return x.name==n})[0];return'<button type="button" data-s="'+esc(n)+'" class="'+(on?'':'na')+'" aria-pressed="'+(on&&!off[n])+'"'+(on?'':' disabled')+' title="'+esc(n)+(s&&s.tox?' ('+esc(s.tox)+')':'')+(on?'':' - 이 주 출현 없음')+'"><i style="background:'+spc(n)+'"></i>'+esc(short(n))+'</button>'}).join('');
 /* 지도: 출현 시군 */
 siteL.clearLayers();var S=sites(w),miss=[];
 Object.keys(S).forEach(function(n){var p=SGG[n];if(!p){miss.push(n);return}var L2=S[n];
  var hiAny=L2.some(function(x){return/고/.test(x.d)});
  L.marker(p,{pane:'site',icon:L.divIcon({className:'jfm',iconSize:null,html:'<span>'+L2.map(function(x){var hi=/고/.test(x.d);return'<i class="'+(hi?'h':'')+'" style="background:'+spc(x.n)+'"></i>'}).join('')+'</span>'}),title:n})
   .bindTooltip(esc(n),{direction:'top',offset:[0,-10]})
   .bindPopup('<div class="pp"><b>'+esc(n)+'</b>'+L2.map(function(y){return'<div class="r"><span><i style="display:inline-block;width:8px;height:8px;border-radius:50%;background:'+spc(y.n)+';margin-right:6px"></i>'+esc(y.n)+'<small>'+esc(y.tox||'')+'</small></span><span>'+esc(y.d||'출현')+'</span></div>'}).join('')+'<div class="r"><span><small>'+esc(wlab(w))+' ('+esc(period(w))+')</small></span></div></div>').addTo(siteL)});
 /* 지도: 특보 해역 */
 zoneL.clearLayers();var st=stateAt(w.date),act=Object.keys(st.s).sort(function(a,b){return LVN[st.s[b].lv]-LVN[st.s[a].lv]});
 var ring=0;if(showZ)Object.keys(ZPOLY).forEach(function(a){var x=st.s[a],c=x?LV[x.lv]:'#9e9e9e';L.polygon(ZPOLY[a],{pane:'zone',color:c,weight:x?1.6:1,opacity:x?.9:.35,dashArray:x?null:'3 4',fillColor:c,fillOpacity:x?.22:.03,smoothFactor:.5}).bindTooltip(esc(a)+(x?' · '+esc(x.lv):''),{sticky:true,direction:'top'}).bindPopup('<div class="pp"><b>'+esc(a)+'</b><div class="r"><span>'+(x?esc(x.sp||'')+'<small>'+md(x.since)+' 발표</small>':'<small>'+md(w.date)+' 기준 발효 중인 특보 없음</small>')+'</span><span>'+(x?esc(x.lv):'')+'</span></div>'+zhist(a,w)+'</div>').addTo(zoneL)});
 if(showZ)act.forEach(function(a){var p=ZONE[a];if(!p)return;var c=LV[st.s[a].lv];zsgg(a,st.s[a].f,1).forEach(function(n){ring++;L.circleMarker(SGG[n],{pane:'zone',radius:15,color:c,weight:2,dashArray:'4 3',fillColor:c,fillOpacity:.18,interactive:false}).addTo(zoneL)});
  L.marker(p,{pane:'zl',interactive:false,keyboard:false,icon:L.divIcon({className:'jf-zone',iconSize:[0,0],html:'<span style="background:'+c+'">'+esc(a.replace(' 앞바다',''))+' '+esc(st.s[a].lv)+'</span>'})}).addTo(zoneL)});
 /* 범례 */
 var used={};Object.keys(S).forEach(function(n){S[n].forEach(function(x){used[x.n]=1})});
 $('lg').innerHTML=FIX.filter(function(n){return used[n]}).map(function(n){return'<div><i style="background:'+spc(n)+'"></i>'+esc(n)+'</div>'}).join('')+(Object.keys(used).length?'<div><i class="h" style="background:#777"></i>흰 테두리: 고밀도 출현</div>':'')+(ring?'<div><i style="background:none;border:2px dashed #FF9A4A;width:7px;height:7px"></i>점선 원: 특보 발표 시군</div>':'');
 /* 왼쪽 */
 var h='<div class="wn"><small>'+md(w.date)+' 기준 해파리 특보</small>';
 if(act.length){h+='<strong>'+act.length+'개 해역 발효 중</strong>'+act.map(function(a){var x=st.s[a];var zs=zsgg(a,x.f);return'<div class="ar"><span>'+esc(a)+'<small>'+esc(x.sp||'')+(x.sp?', ':'')+md(x.since)+' 발표'+(zs.length?' · '+esc(zlab(a,x.f)):'')+'</small>'+(x.f&&x.f.pics&&x.f.pics.length?'<button type="button" class="pic" data-fp="'+esc(x.f.id)+'">발표문 그림 '+x.f.pics.length+'장</button>':'')+'</span><em class="jf-lv" style="background:'+LV[x.lv]+'">'+esc(x.lv)+'</em></div>'}).join('')}
 else h+='<strong>발효 중인 특보 없음</strong>'+(st.last?'<small>마지막 발표: '+dot(st.last.date)+' '+esc(st.last.title.replace(/\(.*?\)\s*$/,''))+'</small>':'');
 h+='</div>';
 var SP=(w.species||[]).filter(function(s){return!off[s.name]});
 h+='<h2>주간 동향 <em class="ha" style="color:#9e9e9e">'+esc(period(w))+'</em></h2>';
 if(!SP.length)h+='<p class="v-empty">'+((w.species||[]).length?'켜 둔 종류가 없어요':'이 주에는 출현 기록이 없어요')+'</p>';
 SP.forEach(function(s){var r=s.rate||[],v0=r[0]&&r[0][1],v1=r[1]&&r[1][1],d=v0!=null&&v1!=null?v0-v1:null;
  h+='<div class="spc"><div class="t"><i style="background:'+spc(s.name)+'"></i><b>'+esc(s.name)+'</b>'+(s.tox?'<span class="tx'+(/강|맹/.test(s.tox)?' k':'')+'">'+esc(s.tox)+'</span>':'')+'</div>'
  +'<div class="rt"><strong>'+(v0==null?'-':v0+'%')+'</strong><small>출현율'+(d!=null&&Math.abs(d)>=.05?'<br>전주보다 <span class="'+(d>0?'up':'dn')+'">'+(d>0?'▲':'▼')+Math.abs(d).toFixed(1)+'</span>':'')+'</small>'+spark(r)+'</div>'
  +(s.seas&&s.seas.length?'<div class="st"><em>출현</em>'+esc(s.seas.join(', '))+'</div>':'')
  +(s.sites||[]).map(function(g){return'<div class="st"><em>'+esc(g.d||'출현')+'</em>'+g.s.map(function(n){return SGG[n]?'<button type="button" data-go="'+esc(n)+'">'+esc(n)+'</button>':esc(n)}).join(', ')+'</div>'}).join('')+'</div>'});
 if(w.summary&&w.summary.length)h+='<h2>요약</h2><ul class="sm">'+w.summary.map(function(g){return g.t.map(function(t){return'<li><b>'+esc(g.h)+'</b> · '+esc(t.replace(/\s*\/\s*$/,''))+'</li>'}).join('')}).join('')+'</ul>';
 var R=w.region||{},RK=Object.keys(R).filter(function(k){return R[k].some(function(x){return x!=null})});
 if(RK.length)h+='<h2>지역별 출현율 (%)</h2><table class="rg"><tr><th>지역</th><th>노무라입깃</th><th>보름달물</th><th>기타</th></tr>'+RK.map(function(k){return'<tr><td>'+esc(k)+'</td><td>'+heat(R[k][0],'#FF7A45')+'</td><td>'+heat(R[k][1],'#5AB0FF')+'</td><td>'+heat(R[k][2],'#9AA6B5')+'</td></tr>'}).join('')+'</table><p class="cap" style="margin-top:6px">어업인 모니터링요원 중 해파리를 본 사람의 비율이라 대량출현 판단 근거는 아니에요.</p>';
 if(w.outlook)h+='<details open><summary><span>금후 전망</span></summary><p class="txt">'+esc(w.outlook)+'</p></details>';
 if(w.act)h+='<details><summary><span>조치사항</span></summary><p class="txt">'+esc(w.act)+'</p></details>';
 if(w.web)h+='<details><summary><span>해파리 웹 신고<em>'+w.web.n+'건</em></span></summary><p class="txt">'+esc(w.web.p)+' 동안 '+w.web.n+'건</p></details>';
 var fy=F.filter(function(f){return f.date.slice(0,4)==w.date.slice(0,4)});
 if(fy.length)h+='<details><summary><span>'+w.date.slice(0,4)+'년 특보 발표<em>'+fy.length+'건</em></span></summary>'+fy.slice().reverse().map(function(f){return'<div class="fl'+(st.last&&f.id==st.last.id?' cur':'')+'"><small>'+md(f.date)+'</small><span>'+(f.file?'<a target="_blank" rel="noopener" href="'+esc(f.file)+'">'+esc(f.title)+'</a>':esc(f.title))+(f.pics&&f.pics.length?'<button type="button" class="pic" data-fp="'+esc(f.id)+'">그림 '+f.pics.length+'장</button>':'')+'</span></div>'}).join('')+'</details>';
 if(miss.length)h+='<p class="cap" style="margin-top:12px">지도에 못 찍은 곳: '+esc(miss.join(', '))+'</p>';
 if(w.pdf)h+='<a class="lnk" target="_blank" rel="noopener" href="'+esc(w.pdf)+'">주간보고 원문(PDF) 열기</a>';
 $('body').innerHTML=h}
function wlist(){$('wl').innerHTML=W.slice().reverse().map(function(w){var i=W.indexOf(w);return'<button type="button" data-i="'+i+'" aria-pressed="'+(i==at)+'"><span>'+esc(wlab(w))+'<small>'+esc(period(w))+'</small></span><u>'+(w.species||[]).map(function(s){return'<i style="display:inline-block;width:7px;height:7px;border-radius:50%;margin-left:3px;background:'+spc(s.name)+'"></i>'}).join('')+'</u></button>'}).join('');var c=$('wl').querySelector('[aria-pressed="true"]');if(c)c.scrollIntoView({block:'nearest'})}
$('day').onclick=function(){var o=$('wl').hidden;$('wl').hidden=!o;this.setAttribute('aria-expanded',o);if(o){stop();wlist()}};
$('wl').onclick=function(e){var b=e.target.closest('[data-i]');if(!b)return;at=+b.getAttribute('data-i');$('wl').hidden=true;$('day').setAttribute('aria-expanded',false);draw();$('day').focus()};
$('sp').onclick=function(e){var b=e.target.closest('[data-s]');if(!b||b.disabled)return;var n=b.getAttribute('data-s');if(off[n])delete off[n];else off[n]=1;draw()};
$('body').addEventListener('click',function(e){var q=e.target.closest('[data-fp]');if(q){var f=F.filter(function(x){return x.id==q.getAttribute('data-fp')})[0];if(f)gallery(f,q);return}var b=e.target.closest('[data-go]');if(!b)return;var p=SGG[b.getAttribute('data-go')];if(!p)return;stop();
 if(mobile.matches&&!document.body.classList.contains('side-closed'))document.getElementById('side-btn').click();
 setTimeout(function(){map.setView(p,10)},mobile.matches?260:0)});
function stop(){if(!playing)return;playing=false;cancelAnimationFrame(raf);$('play').classList.remove('on');$('play').setAttribute('aria-label','재생')}
$('play').onclick=function(){if(playing){stop();draw();return}if(at>=W.length-1)at=0;playing=true;this.classList.add('on');this.setAttribute('aria-label','일시정지');draw();var p=at,t0=performance.now(),step=700;
 var go=function(t){if(!playing)return;p=Math.min(W.length-1,p+Math.max(0,Math.min(t-t0,step))/step);t0=t;$('range').value=p;var k=Math.floor(p+1e-6);if(k!=at){at=k;if(at>=W.length-1)stop();draw()}if(playing)raf=requestAnimationFrame(go)};raf=requestAnimationFrame(go)};
$('prev').onclick=function(){stop();at--;draw()};$('next').onclick=function(){stop();at++;draw()};
$('range').oninput=function(){var v=this.value;stop();var k=Math.round(+v);if(k!=at){at=k;draw();this.value=v}};$('range').onchange=function(){if(!playing){at=Math.round(+this.value);draw()}};
$('range').onkeydown=function(e){var d={ArrowLeft:-1,ArrowDown:-1,ArrowRight:1,ArrowUp:1}[e.key];if(!d)return;e.preventDefault();stop();at=Math.max(0,Math.min(W.length-1,at+d));draw()};
/* 원문 분포도 창 */
var picBack=null;function gallery(f,from){picBack=from;var box=$('pic').firstChild;box.innerHTML='<div class="top"><h2>'+esc(f.title)+'</h2><button type="button" class="x" aria-label="닫기">×</button></div>'+f.pics.map(function(p){return'<p class="cap">'+esc(p.cap.replace(/^[<\s]+|[>)\s]+$/g,''))+'</p><img loading="lazy" src="'+esc(p.f)+'" alt="'+esc(p.cap)+'">'}).join('')+'<p>국립수산과학원 해파리 특보 발표문 '+dot(f.date)+' (원문 그대로)'+(f.file?' · <a href="'+esc(f.file)+'" target="_blank" rel="noopener" style="color:#8fc4ff">PDF 열기</a>':'')+'</p>';$('pic').hidden=false;box.scrollTop=0;box.focus();box.querySelector('.x').onclick=closePic}
function closePic(){$('pic').hidden=true;var t=picBack;picBack=null;if(t&&document.body.contains(t))t.focus()}
$('pic').onclick=function(e){if(e.target==$('pic'))closePic()};
document.addEventListener('keydown',function(e){if(V.cur!=='jelly'||e.key!='Escape')return;if(!$('pic').hidden)closePic();else if(!$('wl').hidden){$('wl').hidden=true;$('day').setAttribute('aria-expanded',false)}});
$('up').textContent='자료 기준 '+J.up+' · 국립수산과학원 해파리 모니터링 주간보고';
draw();fitTo(map,[[33.1,125.6],[38.4,129.7]],{padding:[20,20]});
}

/* 주소 끝에 #redtide / #hypoxia / #jelly 를 붙여 열면 그 화면으로 시작 (주소창에는 남기지 않음) */
var h0=(location.hash||'').slice(1);if(h0==='redtide'||h0==='hypoxia'||h0==='jelly'){setView(h0,true);try{history.replaceState(null,'',location.pathname+location.search)}catch(e){}}
/* ── 빈산소 실시간 관측소 18곳 (hx_buoy.js, 매시간 갱신) ── */
function hxbCol(v){return v==null?null:v>10?'#9e9e9e':v>5?'#F2C94C':v>3?'#FF9A4A':'#FF5A5F'}
function hxBuoy(){var S=V.hypoxia;if(!S.map||S.hxb)return;S.hxb={on:true};var map=S.map,btn=document.getElementById('hx-obs'),lg=document.getElementById('hxb-lg');
 var src='hx_buoy.js?v='+Math.floor(Date.now()/600000);
 load(src,function(){return!!window.HX_BUOY},draw,function(){if(btn)btn.title='관측 자료를 못 불러왔어요'});
 function bottom(s){for(var i=s.L.length-1;i>=0;i--){if(s.L[i][2]!=null)return s.L[i]}return null}
 function fmt(t){if(!t)return'';var m=t.match(/\d{4}-(\d{2})-(\d{2}) (\d{2}:\d{2})/);return m?(+m[1])+'.'+(+m[2])+'. '+m[3]:t}
 function draw(){var D=window.HX_BUOY;if(!D)return;
  if(!map.getPane('hxb')){var p=map.createPane('hxb');p.style.zIndex=640}
  var g=S.hxb.g=L.layerGroup(),latest='';
  D.st.forEach(function(s){if(s.t&&s.t>latest)latest=s.t;
   var b=bottom(s),c=b?hxbCol(b[2]):null;
   var mk=L.circleMarker([s.a,s.b],{pane:'hxb',radius:4.2,weight:1.8,color:'#3182f6',fillColor:c||'#3a3a3a',fillOpacity:1,bubblingMouseEvents:false});   // 조사 정점(반지름 5)과 같은 크기, 파란 테두리로 구분
   mk.bindTooltip(s.n+(b?' · '+b[2].toFixed(1)+' mg/L':''),{direction:'top',offset:[0,-6],className:'hxb-tip'});
   var rows=(s.L||[]).map(function(l){var cc=hxbCol(l[2]);return '<tr><td>'+l[0]+'</td><td class="d">'+(l[1]&&!/^0(\.0)?m$/.test(l[1])?l[1]:'')+'</td><td class="v"'+(cc?' style="color:'+cc+'"':'')+'>'+(l[2]!=null?l[2].toFixed(1)+' <small>mg/L</small>':'<span class="x">'+(l[3]||'자료 없음')+'</span>')+'</td></tr>'}).join('');
   mk.bindPopup('<div class="hxb-pop"><div class="h">'+s.n+' <span>('+s.c+')</span></div><div class="t">'+(s.t?fmt(s.t)+' 기준':'')+(s.off?' · 미운영 기간':'')+(s.err?' · 자료를 못 읽음':'')+'</div><table>'+rows+'</table><div class="s">용존산소 · 국립수산과학원 수온정보서비스</div></div>',{className:'custom-popup',maxWidth:230});
   g.addLayer(mk)});
  var row=function(c,t){return '<div class="r"><i style="background:'+c+';box-shadow:0 0 0 1.8px #3182f6 inset"></i>'+t+'</div>'};
  lg.innerHTML='<div class="t">실시간 관측 <span>저층 mg/L</span></div>'+row('#9e9e9e','10 초과')+row('#F2C94C','5 ~ 10')+row('#FF9A4A','3 ~ 5')+row('#FF5A5F','3 이하')+
   '<div class="f">'+(D.off?'미운영 기간'+(latest?' · 마지막 '+fmt(latest):''):(latest?fmt(latest)+' 기준':''))+'</div>';
  set(S.hxb.on)}
 function set(on){S.hxb.on=on;if(btn)btn.setAttribute('aria-pressed',on);var g=S.hxb.g;if(lg)lg.hidden=!on||!g;if(!g)return;if(on&&!map.hasLayer(g))g.addTo(map);else if(!on&&map.hasLayer(g))map.removeLayer(g)}
 if(btn)btn.onclick=function(){set(!S.hxb.on)};
 if(lg&&L.DomEvent){L.DomEvent.disableClickPropagation(lg);L.DomEvent.disableScrollPropagation(lg)}
}

})();
</script>"""

# ── 고·저수온 지도 특보 해역 표시 (특보 버튼) ──
WRN_HTML = r"""
<style>
/* 고·저수온 지도 우측 상단 버튼: 다른 화면(적조·해파리)과 같은 글자 버튼 */
.map-action-controls{gap:6px;}
.map-action-controls .water-info-toggle,.map-action-controls .farm-toggle,.map-action-controls .contour-toggle,.map-action-controls .special-toggle{width:auto;height:36px;padding:0 14px;border:1px solid #ffffff1a;border-radius:12px;background:#262626;color:#d4d4d4;font-size:12.5px;font-weight:600;font-family:inherit;cursor:pointer;box-shadow:0 2px 8px #0003;white-space:nowrap;backdrop-filter:none;}
.map-action-controls .water-info-toggle:hover,.map-action-controls .farm-toggle:hover,.map-action-controls .contour-toggle:hover,.map-action-controls .special-toggle:hover{color:#fff;border-color:#777;}
.map-action-controls .water-info-toggle.active,.map-action-controls .farm-toggle.active,.map-action-controls .contour-toggle.active,.map-action-controls .special-toggle.active{background:#f1f1f1;border-color:#f1f1f1;color:#1b1b1b;box-shadow:0 2px 8px #0003;}
.map-action-controls .tg-ref{font-size:9px;font-weight:500;margin-left:2px;vertical-align:super;line-height:0;opacity:.75;}
@media (max-width:700px){ body .map-action-controls{align-items:flex-end;gap:6px;} .map-action-controls .water-info-toggle,.map-action-controls .farm-toggle,.map-action-controls .contour-toggle,.map-action-controls .special-toggle{width:auto;height:32px;padding:0 11px;font-size:11.5px;} }
/* 특보 범례 상자 */
.wrn-lg{position:absolute;bottom:22px;right:10px;z-index:1000;background:#262626;border:1px solid #ffffff1a;border-radius:10px;color:#fff;box-shadow:0 2px 8px #0003;padding:8px 10px 6px;font-size:11px;line-height:1.4;display:none;width:150px;box-sizing:border-box;}
.wrn-lg.show{display:block}
.wrn-lg .t{font-weight:700;font-size:11.5px;margin-bottom:4px;white-space:nowrap}
.wrn-lg .r{display:flex;align-items:center;gap:6px;white-space:nowrap;color:#d4d4d4;font-weight:600}
.wrn-lg .r b{margin-left:auto;font-weight:700}
.wrn-lg .sw{width:10px;height:10px;border-radius:2px;flex-shrink:0}
.wrn-lg .sw.none{background:rgba(158,158,158,.22);border:1px solid #cfcfcf;box-sizing:border-box}
.wrn-lg .nv{display:flex;align-items:center;justify-content:space-between;margin-top:5px;padding-top:5px;border-top:1px solid #ffffff14}
.wrn-lg .nv button{width:22px;height:20px;border:0;border-radius:6px;background:transparent;color:#d4d4d4;font-size:14px;line-height:1;cursor:pointer;padding:0;font-family:inherit}
.wrn-lg .nv button:hover:not(:disabled){background:#ffffff14;color:#fff}
.wrn-lg .nv button:disabled{opacity:.25;cursor:default}
.wrn-lg .nv span{font-weight:700;font-size:11px;color:#e6e6e6}
.wrn-lg .nv span.x{font-weight:500;color:#9e9e9e}
.wrn-pop .h{font-weight:700;font-size:13px;margin-bottom:4px}
.wrn-pop .s{display:inline-block;padding:1px 7px;border-radius:9px;font-size:11px;font-weight:700;margin-bottom:6px}
.wrn-pop .x{color:#9e9e9e;font-size:11px;line-height:1.45}
.wrn-pop .hh{margin-top:6px;padding-top:5px;border-top:1px solid #ffffff14;color:#9e9e9e;font-size:10.5px}
.wrn-pop .hr{font-size:11.5px;line-height:1.5}
.wrn-pop .hr b{font-weight:600;color:#e6e6e6;margin-right:4px}
.wrn-tip{background:#262626!important;border:1px solid #ffffff1a!important;color:#fff!important;font-size:11px!important;padding:2px 7px!important;box-shadow:none!important}
.wrn-tip::before{display:none!important}
#map0 path.wrn-z:focus,#map1 path.wrn-z:focus{outline:none}
.wrn-lg .nv .dn{display:flex;align-items:center;gap:1px}
.wrn-lg .nv .lv{font-style:normal;font-size:10.5px;font-weight:800;padding:1px 6px;border-radius:4px;border:1px solid;letter-spacing:.3px;line-height:1.4;white-space:nowrap;flex-shrink:0}
@media (max-width:760px){.wrn-lg{bottom:18px;right:7px;width:142px;padding:7px 9px 5px}}
</style>
<script>
(function(){
  // 고수온: 경보 빨강·주의보 주황·예비특보 녹색 / 저수온: 경보 보라·주의보 파랑·예비특보 하늘
  var PAL={high:{'경보':'#ff6b6b','주의보':'#ff9f43','예비특보':'#52b788'},low:{'경보':'#b07cff','주의보':'#4d8dff','예비특보':'#7ec8e3'}};
  // 위기경보 단계 색 (피해현황 표의 뱃지와 같음)
  var LVC={'관심':['#52b788','#2a9d8f','rgba(42,157,143,.22)'],'주의':['#ffd166','#e6b800','rgba(230,184,0,.22)'],'경계':['#f4a261','#e07020','rgba(224,112,32,.22)'],'심각':['#ff6b6b','#e63946','rgba(230,57,70,.25)'],'해제':['#c3ced8','#8b9baa','rgba(139,155,170,.22)']};
  function COLM(){return PAL[mode()];}
  var loading=null;
  // 날짜별 해역 단계: {high:{'07.27':{'해역명':'경보',...}}, low:{...}} (없으면 미발표로 칠함)
  function HIST(){return window.WRN_HIST||{high:{},low:{}};}
  function el(id){return document.getElementById(id);}
  function load(){
    if(window.HOT_ZONES&&window.WRN_HIST) return Promise.resolve();
    if(!loading) loading=new Promise(function(ok,no){
      var need=2,fail=false;function done(){if(--need===0){fail?(loading=null,no()):ok();}}
      var s=document.createElement('script');s.src='hot_zones3.js?v=2';s.onload=done;s.onerror=function(){fail=true;done();};document.head.appendChild(s);
      var h=document.createElement('script');h.src='wrn_hist.js?v='+Math.floor(Date.now()/600000);h.onload=done;h.onerror=done;document.head.appendChild(h);});
    return loading;
  }
  function mode(){return (typeof tempMode!=='undefined'&&tempMode==='low')?'low':'high';}
  // 피해현황 탭 '위기경보 추이' 표의 날짜별 행 (오래된 것 → 최근)
  function rows(m){
    var key=m==='low'?'저수온 위기경보 추이':'고수온 위기경보 추이', hs=document.querySelectorAll('h3'), out=[];
    for(var i=0;i<hs.length;i++){ if(hs[i].textContent.indexOf(key)<0) continue;
      var box=hs[i].closest('.damage-box')||hs[i].parentNode.parentNode;
      (box?box.querySelectorAll('tbody tr'):[]).forEach(function(r){
        var td=r.querySelectorAll('td'); if(td.length<6) return;
        var n=function(x){return parseInt(td[x].textContent,10)||0;}, d=td[1].textContent.trim();
        if(!/\d/.test(d)) return;
        var bd=td[0].querySelector('.alert-badge');
        out.push({date:d.replace(/\.$/,''),lv:bd?bd.textContent.trim():'',none:n(2),pre:n(3),adv:n(4),warn:n(5)});
      });
      break;
    }
    // 해역별 이력(wrn_hist.js)에만 있는 날짜는 해역 수를 세어서 행으로 추가
    var H=HIST()[m]||{}, tot=Object.keys(window.HOT_ZONES||{}).length||35, have={};
    out.forEach(function(r){have[r.date]=1;});
    Object.keys(H).forEach(function(d){ if(have[d]) return; var c={'예비특보':0,'주의보':0,'경보':0};
      Object.keys(H[d]).forEach(function(z){ if(c[H[d][z]]!=null) c[H[d][z]]++; });
      out.push({date:d,lv:'',none:tot-c['예비특보']-c['주의보']-c['경보'],pre:c['예비특보'],adv:c['주의보'],warn:c['경보']}); });
    out.sort(function(a,b){return a.date<b.date?-1:a.date>b.date?1:0;});
    return out;
  }
  // 해역 한 곳의 2026년 단계 변화 (날짜순)
  function zhist(name){
    var H=HIST()[mode()]||{}, ds=Object.keys(H).sort(), prev='', out=[];
    ds.forEach(function(d){ var lv=H[d][name]||''; if(lv!==prev){ out.push('<div class="hr"><b>'+d+'.</b> '+(lv?'<span style="color:'+COLM()[lv]+'">'+lv+'</span>'+(prev?' 변경':' 발표'):'해제')+'</div>'); prev=lv; } });
    return out.length?'<div class="hh">2026년 이력</div>'+out.join(''):'<div class="hh">2026년 발표 이력 없음</div>';
  }

  // 지도 한 장(k=0 금일수온, k=1 최근관측수온)마다 따로 켜고 끔
  function make(k){
    var TG=k?'wrn-toggle-1':'wrn-toggle', LG=k?'wrn-lg-1':'wrn-lg';
    var on=false, grp=null, idx={high:-1,low:-1};
    function cur(){var m=mode(),R=rows(m); if(!R.length) return null; if(idx[m]<0||idx[m]>=R.length) idx[m]=R.length-1; return {R:R,i:idx[m],r:R[idx[m]]};}
    function lvOf(name){var c=cur(); if(!c) return ''; var h=(HIST()[mode()]||{})[c.r.date]||{}; return h[name]||'';}
    function legend(){
      var c=cur(), tot=Object.keys(window.HOT_ZONES||{}).length||35;
      var v=c?{'경보':c.r.warn,'주의보':c.r.adv,'예비특보':c.r.pre,'미발표':c.r.none}:{'경보':0,'주의보':0,'예비특보':0,'미발표':tot};
      var row=function(sw,t,n){return '<div class="r"'+(sw?' style="color:'+sw+'"':'')+'><span class="sw'+(sw?'':' none')+'"'+(sw?' style="background:'+sw+'"':'')+'></span>'+t+'<b>'+n+'</b></div>';};
      var lv=c&&c.r.lv&&LVC[c.r.lv]?('<em class="lv" title="위기경보" style="color:'+LVC[c.r.lv][0]+';border-color:'+LVC[c.r.lv][1]+';background:'+LVC[c.r.lv][2]+'">'+c.r.lv+'</em>'):'';
      var nav=c?('<span class="dn"><button type="button" data-d="-1" aria-label="이전 특보"'+(c.i<=0?' disabled':'')+'>‹</button><span>'+c.r.date+'.</span><button type="button" data-d="1" aria-label="다음 특보"'+(c.i>=c.R.length-1?' disabled':'')+'>›</button></span>'+lv)
               :('<button type="button" disabled aria-label="이전 특보">‹</button><span class="x">이력 없음</span><button type="button" disabled aria-label="다음 특보">›</button>');
      el(LG).innerHTML=
        row(COLM()['경보'],'경보',v['경보'])+row(COLM()['주의보'],'주의보',v['주의보'])+row(COLM()['예비특보'],'예비특보',v['예비특보'])+row('','미발표',v['미발표'])+
        '<div class="nv">'+nav+'</div>';
    }
    function popup(name){
      var lv=lvOf(name), c=lv?COLM()[lv]:'#5a5a5a', q=cur();
      return '<div class="wrn-pop"><div class="h">'+name+'</div><span class="s" style="background:'+c+';color:'+(lv?'#1b1b1b':'#fff')+'">'+(lv||'미발표')+'</span>'+
        '<div class="x">'+(q?q.r.date+'. 기준':'')+'</div>'+zhist(name)+'</div>';
    }
    function draw(){
      var map=maps[k]; if(!map) return;
      if(!map.getPane('wrnPane')){var p=map.createPane('wrnPane');p.style.zIndex=380;}
      if(grp) map.removeLayer(grp);
      grp=L.layerGroup();
      var Z=window.HOT_ZONES, names=Object.keys(Z);
      names.sort(function(a,b){return Z[a].b-Z[b].b;}); // 만은 위에
      names.forEach(function(n){
        var z=Z[n], lv=lvOf(n), c=lv?COLM()[lv]:'#bdbdbd';
        var st=lv?{color:c,weight:z.b?1.3:0,opacity:.9,fillColor:c,fillOpacity:.38}:{color:'#cfcfcf',weight:z.b?1.3:0,opacity:.85,fillColor:'#9e9e9e',fillOpacity:0};
        st.pane='wrnPane'; st.className='wrn-z'; st.bubblingMouseEvents=false;
        var pg=L.polygon(z.p,st);
        pg.bindTooltip(n,{sticky:true,className:'wrn-tip',direction:'top',offset:[0,-6]});
        pg.bindPopup(function(){return popup(n);},{className:'custom-popup',maxWidth:240});
        pg.on('mouseover',function(){pg.setStyle(z.b?{weight:1.6,color:lv?c:'#ffffff',fillOpacity:lv?.5:.12}:{fillOpacity:lv?.5:.12});});
        pg.on('mouseout',function(){pg.setStyle({weight:st.weight,color:st.color,opacity:st.opacity,fillOpacity:st.fillOpacity});});
        grp.addLayer(pg);
      });
      (window.HOT_LINES||[]).forEach(function(ln){
        grp.addLayer(L.polyline(ln,{pane:'wrnPane',color:'#d4d4d4',weight:1.4,opacity:.85,interactive:false}));
      });
      grp.addTo(map);
    }
    function refresh(){ if(on&&window.HOT_ZONES){draw();legend();} }
    function set(v){
      var b=el(TG); if(!b) return;
      on=v; if(v) idx={high:-1,low:-1}; b.classList.toggle('active',v); b.setAttribute('aria-pressed',String(v));
      el(LG).classList.toggle('show',v);
      if(!v){ if(grp&&maps[k]) maps[k].removeLayer(grp); return; }
      if(!k&&typeof specialModeActive!=='undefined'&&specialModeActive&&typeof setSpecialMode==='function') setSpecialMode(false);
      el(LG).innerHTML='<div class="r" style="color:#9e9e9e">불러오는 중…</div>';
      load().then(refresh).catch(function(){ el(LG).innerHTML='<div class="r" style="color:#9e9e9e;white-space:normal">해역 자료를 못 불러왔어요</div>'; });
    }
    function bind(){
      var b=el(TG); if(!b||b.dataset.bound) return; b.dataset.bound='1';
      b.addEventListener('click',function(){set(!on);});
      el(LG).addEventListener('click',function(e){
        var t=e.target.closest('button[data-d]'); if(!t||t.disabled) return; e.stopPropagation();
        var m=mode(), R=rows(m); if(!R.length) return;
        if(idx[m]<0) idx[m]=R.length-1;
        idx[m]=Math.max(0,Math.min(R.length-1,idx[m]+parseInt(t.dataset.d,10))); refresh();
      });
      if(window.L&&L.DomEvent){ L.DomEvent.disableClickPropagation(el(LG)); L.DomEvent.disableScrollPropagation(el(LG)); }
      if(!k){ var sp=el('special-toggle'); if(sp) sp.addEventListener('click',function(){ if(on&&typeof specialModeActive!=='undefined'&&specialModeActive) set(false); }); }
    }
    // 기본은 켜짐: 지도가 만들어지면 바로 표시 (최근관측수온 지도는 탭을 처음 열 때 만들어짐)
    function start(){ bind(); var t=setInterval(function(){ if(typeof maps!=='undefined'&&maps[k]){ clearInterval(t); if(!on) set(true); } },200); }
    return {start:start,refresh:refresh};
  }

  // 최근관측수온 탭: 양식장 (금일수온 탭과 같은 자료·색, 검색·위치 버튼 없이 표시만)
  function farm1(){
    var b=el('farm-toggle-1'), on=false, lay=null, rnd=null; if(!b||b.dataset.bound) return; b.dataset.bound='1';
    function set(v){
      var map=maps[1]; if(!map) return;
      var pane=map.getPane('farm-pane')||map.createPane('farm-pane'); pane.style.zIndex='650';
      if(v){
        var f=window.AQUACULTURE_FARMS_GEOJSON;
        if(!f||!Array.isArray(f.features)){ window.alert('양식장 데이터를 불러오지 못했습니다.'); return; }
        var OFF=(typeof FARM_OFFSET!=='undefined')?FARM_OFFSET:{lat:0,lng:0}, META=(typeof FARM_CATEGORY_META!=='undefined')?FARM_CATEGORY_META:{mixed:{color:'#8e44ad'}};
        pane.style.pointerEvents='auto';
        rnd=L.canvas({pane:'farm-pane',padding:0.3});
        lay=L.geoJSON(f,{pane:'farm-pane',renderer:rnd,
          coordsToLatLng:function(c){return L.latLng(c[1]+OFF.lat,c[0]+OFF.lng);},
          style:function(ft){var m=META[(ft.properties||{}).cat]||META.mixed;return {color:m.color,weight:1.2,fillColor:m.color,fillOpacity:0.42,renderer:rnd};},
          onEachFeature:function(ft,ly){
            if(typeof farmPopupHtml==='function') ly.bindPopup(farmPopupHtml(ft.properties),{className:'farm-popup',maxWidth:290});
            ly.on('mouseover',function(){ly.setStyle({weight:3,fillOpacity:0.72});});
            ly.on('mouseout',function(){lay&&lay.resetStyle(ly);});
          }}).addTo(map);
      } else {
        if(lay) map.removeLayer(lay); if(rnd) map.removeLayer(rnd);
        pane.replaceChildren(); pane.style.pointerEvents='none'; lay=null; rnd=null;
      }
      on=v; b.classList.toggle('active',v); b.setAttribute('aria-pressed',String(v));
    }
    b.addEventListener('click',function(){set(!on);});
  }

  var W=[make(0),make(1)];
  function start(){
    W.forEach(function(w){w.start();}); farm1();
    if(typeof window.setTempMode==='function'){ var o=window.setTempMode; window.setTempMode=function(m){o(m); W.forEach(function(w){w.refresh();});}; }
  }
  if(document.readyState==='loading') document.addEventListener('DOMContentLoaded',start); else start();
})();
</script>
"""


DETAIL_POPUP_HTML = r"""<style>
.popup-head{display:flex;align-items:center;gap:10px;margin:0 18px 6px 0}
.popup-head .popup-name{margin:0}
.detail-btn{flex:none;padding:4px 10px;border-radius:8px;border:1px solid #ffffff1a;background:#303030;color:#fff;font-size:12px;font-weight:700;cursor:pointer;font-family:inherit}
.detail-btn:hover{background:#3a3a3a;border-color:#777}
.popup-chart{position:relative;width:270px;height:170px}
.popup-chart-msg{font-size:12px;color:#9e9e9e;padding:30px 0;text-align:center;width:270px}
.popup-chart-note{font-size:11px;color:#9e9e9e;margin-top:2px;width:270px;text-align:right}
.popup-chart-note b{font-weight:700}
</style>
<script>
(function(){
 let hist = null;
 const load = () => hist || (hist = fetch('history.json?t=' + Date.now()).then(r => { if (!r.ok) throw 0; return r.json(); }).catch(e => { hist = null; throw e; }));
 const fmt = t => t == null ? '-' : t.toFixed(1);
 const BLUE = '#3182f6';
 // 특보 기준선: 저수온 예비특보 7℃·주의보 4℃, 고수온 예비특보 25℃·주의보 28℃ (색은 특보 해역 색과 같음)
 const TH = { low: [{ n: '예비특보', v: 7, c: '#7ec8e3' }, { n: '주의보', v: 4, c: '#4d8dff' }],
              high: [{ n: '예비특보', v: 25, c: '#52b788' }, { n: '주의보', v: 28, c: '#ff9f43' }] };
 const thMode = () => (typeof tempMode !== 'undefined' && tempMode === 'low') ? 'low' : 'high';
 function draw(box, H, v, k) {
  const hourDate = i => { const d = new Date(H.h0 + ':00'); d.setHours(d.getHours() + i); return d; };
  let labels, data, raw = null;
  if (k === 'd') {
   labels = H.days.map((x, i) => i === H.days.length - 1 ? '오늘' : +x.slice(8) + '일');
   data = v.d;
  } else {
   labels = v.h.map((_, i) => { const d = hourDate(i); return (d.getMonth() + 1) + '/' + d.getDate(); });
   raw = v.h;
   data = v.h.map((x, i) => { if (x == null) return null; const w = v.h.slice(Math.max(0, i - 2), i + 3).filter(y => y != null); return w.reduce((a, b) => a + b) / w.length; });
  }
  const vals = (raw || data).map((x, i) => [x, i]).filter(p => p[0] != null);
  if (!vals.length) { box.outerHTML = '<div class="popup-chart-msg">최근 자료가 없습니다</div>'; return null; }
  const hi = vals.reduce((m, p) => p[0] > m[0] ? p : m), lo = vals.reduce((m, p) => p[0] < m[0] ? p : m), last = vals[vals.length - 1];
  const marks = { id: 'marks', afterDatasetsDraw(c) {
   const m = c.getDatasetMeta(0), g = c.ctx, area = c.chartArea;
   g.save(); g.font = '600 11px KakaoSmall, sans-serif'; g.textBaseline = 'middle';
   const tag = (i, text, up) => { const p = m.data[i]; if (!p) return; const w = g.measureText(text).width;
    g.fillStyle = '#9e9e9e'; g.fillText(text, Math.min(Math.max(p.x - w / 2, area.left), area.right - w), p.y + (up ? -16 : 15)); };
   tag(hi[1], '최고 ' + fmt(hi[0]), true);
   if (lo[1] !== hi[1]) tag(lo[1], '최저 ' + fmt(lo[0]), false);
   const p = m.data[last[1]];
   if (p) { g.beginPath(); g.arc(p.x, p.y, 5, 0, 7); g.fillStyle = BLUE; g.fill(); g.lineWidth = 2; g.strokeStyle = '#262626'; g.stroke(); }
   g.restore(); } };
  const ths = TH[thMode()];
  // 그래프 범위 안에 들어오는 기준만 점선으로 그림
  const base = { id: 'base', beforeDatasetsDraw(c) {
   const y = c.scales.y, a = c.chartArea, g = c.ctx; if (!y) return;
   g.save(); g.font = '600 10px KakaoSmall, sans-serif'; g.textBaseline = 'bottom';
   ths.forEach(t => { if (t.v < y.min || t.v > y.max) return; const py = y.getPixelForValue(t.v);
    g.strokeStyle = t.c; g.globalAlpha = .75; g.lineWidth = 1; g.setLineDash([4, 3]);
    g.beginPath(); g.moveTo(a.left, py); g.lineTo(a.right, py); g.stroke();
    g.globalAlpha = 1; g.setLineDash([]); g.fillStyle = t.c; g.fillText(t.n + ' ' + t.v + '℃', a.left + 2, py - 2); });
   g.restore(); } };
  const guide = { id: 'guide', afterDraw(c) {
   const a = c.tooltip && c.tooltip.getActiveElements && c.tooltip.getActiveElements(); if (!a || !a.length) return;
   const g = c.ctx, x = a[0].element.x; g.save(); g.strokeStyle = '#ffffff33'; g.lineWidth = 1; g.setLineDash([3, 3]);
   g.beginPath(); g.moveTo(x, c.chartArea.top); g.lineTo(x, c.chartArea.bottom); g.stroke(); g.restore(); } };
  const ch = new Chart(box.querySelector('canvas'), {
   type: 'line', plugins: [base, marks, guide],
   data: { labels, datasets: [{ data, borderColor: BLUE, borderWidth: 2.5, borderCapStyle: 'round', borderJoinStyle: 'round', fill: true,
    backgroundColor: c => { const ar = c.chart.chartArea; if (!ar) return 'transparent'; const gr = c.chart.ctx.createLinearGradient(0, ar.top, 0, ar.bottom);
     gr.addColorStop(0, 'rgba(49,130,246,.32)'); gr.addColorStop(1, 'rgba(49,130,246,0)'); return gr; },
    pointRadius: 0, pointHoverRadius: 5, pointHoverBackgroundColor: BLUE, pointHoverBorderColor: '#262626', pointHoverBorderWidth: 2,
    spanGaps: true, tension: .35, cubicInterpolationMode: 'monotone' }] },
   options: { responsive: true, maintainAspectRatio: false, animation: { duration: 500 },
    layout: { padding: { top: 18, bottom: 4, left: 2, right: 8 } }, interaction: { mode: 'index', intersect: false },
    plugins: { legend: { display: false }, tooltip: { backgroundColor: '#3a3a3a', titleColor: '#9e9e9e', bodyColor: '#fff',
     titleFont: { size: 11, weight: '400' }, bodyFont: { size: 14, weight: '700' }, padding: 10, cornerRadius: 10, displayColors: false, caretSize: 0,
     callbacks: {
      title: it => { const i = it[0].dataIndex; if (k === 'd') return i === H.days.length - 1 ? '오늘' : (+H.days[i].slice(5, 7)) + '월 ' + (+H.days[i].slice(8)) + '일';
       const d = hourDate(i); return (d.getMonth() + 1) + '월 ' + d.getDate() + '일 ' + d.getHours() + '시'; },
      label: it => { const x = (raw || data)[it.dataIndex]; return x == null ? '자료 없음' : x.toFixed(1) + '°C'; } } } },
    scales: { x: { border: { display: false }, grid: { display: false },
      ticks: { color: '#7e7e7e', font: { size: 10 }, maxRotation: 0, autoSkip: false,
       callback: (_, i) => k === 'd' ? (i === 0 || i === 5 || i === labels.length - 1 ? labels[i] : '') : (hourDate(i).getHours() === 0 ? labels[i] : '') } },
     y: { display: false, grace: '18%' } } } });
  // 기준선이 하나도 안 보이면, 가장 가까운 기준까지 남은 수온을 글자로
  const y = ch.scales.y;
  if (y && !ths.some(t => t.v >= y.min && t.v <= y.max)) {
   const t = ths.reduce((m, x) => Math.abs(x.v - last[0]) < Math.abs(m.v - last[0]) ? x : m), d = t.v - last[0];
   const note = document.createElement('div'); note.className = 'popup-chart-note';
   note.innerHTML = '<b style="color:' + t.c + '">' + t.n + '</b> 기준(' + t.v + '℃)까지 ' + (d > 0 ? '+' : '−') + Math.abs(d).toFixed(1) + '℃';
   box.after(note);
  }
  return ch;
 }
 document.addEventListener('click', e => {
  const btn = e.target.closest && e.target.closest('.detail-btn'); if (!btn) return;
  const inner = btn.closest('.popup-inner'); if (!inner) return;
  const k = inner.dataset.k || 'd', name = inner.querySelector('.popup-name').textContent;
  const map = (typeof maps !== 'undefined' ? maps : []).find(m => m && m._popup && m._popup._contentNode && m._popup._contentNode.contains(inner));
  const relayout = () => { if (map && map._popup) { map._popup.options.maxWidth = 320; map._popup._updateLayout(); map._popup._updatePosition(); const pc = map._popup._container.getBoundingClientRect(), mc = map.getContainer().getBoundingClientRect();
   const dy = pc.top - mc.top - 56, dx = Math.min(0, pc.left - mc.left - 10) || Math.max(0, pc.right - mc.right + 62);
   if (dy < 0 || dx) map.panBy([dx, Math.min(0, dy)]); } };
  btn.remove();
  const body = inner.querySelector('.popup-body'); if (body) body.remove();
  const box = document.createElement('div'); box.className = 'popup-chart'; box.innerHTML = '<canvas></canvas>';
  inner.appendChild(box); relayout();
  load().then(H => {
   const v = H.s[name];
   if (!v || typeof Chart === 'undefined') { box.outerHTML = '<div class="popup-chart-msg">최근 자료가 없습니다</div>'; relayout(); return; }
   draw(box, H, v, k);
  }).catch(() => { box.outerHTML = '<div class="popup-chart-msg">자료를 불러오지 못했습니다</div>'; relayout(); });
 });
})();
</script>
"""


def _haversine_km(lat1, lng1, lat2, lng2) -> float:
    """두 좌표 간 거리(km)."""
    R = 6371.0
    p1, p2 = math.radians(lat1), math.radians(lat2)
    dphi = math.radians(lat2 - lat1)
    dlambda = math.radians(lng2 - lng1)
    a = math.sin(dphi / 2) ** 2 + math.cos(p1) * math.cos(p2) * math.sin(dlambda / 2) ** 2
    return 2 * R * math.asin(math.sqrt(a))


def _build_special_points_js(results: list[dict], mode: str = "high") -> tuple[str, dict]:
    """
    1번 탭(금일수온) 우측 상단 '특이지점' 아이콘 클릭 시 표시할 마커를 생성.

    판정 기준:
      1) 금일·전일·2일전 수온이 모두 28.0°C 이상   → 빨강(#ff0000)
         (저수온 mode="low": 모두 4.0°C 이하       → 보라(#a63cff), 저수온 경보 기준)
      2) (1)이 아니면서, 반경상 가장 가까운 관측소 2곳 중
         어느 하나라도 금일수온이 5.0°C 이상 차이   → 파랑(#0019F4)
      3) 그 외                                      → 회색(#8a8a8a)
    """
    pts = []
    for r in results:
        nm = r["관측소명"]
        coords = STATION_COORDS.get(nm)
        t_today = r.get("금일수온")
        if coords is None or t_today is None:
            continue
        pts.append({"name": nm, "lat": coords[0], "lng": coords[1], "t": t_today, "r": r})

    marker_lines = []
    counts = {"red": 0, "blue": 0, "gray": 0}

    for p in pts:
        # 반경(거리) 상 가장 가까운 관측소 2곳 탐색
        dists = sorted(
            ((_haversine_km(p["lat"], p["lng"], q["lat"], q["lng"]), q) for q in pts if q is not p),
            key=lambda x: x[0],
        )
        nearest2 = dists[:2]

        r = p["r"]
        t_today, t_yest, t_2ago = r.get("금일수온"), r.get("전일수온"), r.get("2일전수온")
        three = t_today is not None and t_yest is not None and t_2ago is not None
        if mode == "low":
            hot3 = three and t_today <= 4.0 and t_yest <= 4.0 and t_2ago <= 4.0
        else:
            hot3 = three and t_today >= 28.0 and t_yest >= 28.0 and t_2ago >= 28.0
        # 냉수대 판정: 본인이 인접 관측소보다 5도 이상 '낮은' 경우만 해당 (높은 지점은 제외)
        cold_spot = any((q["t"] - p["t"]) >= 5.0 for _, q in nearest2)

        if hot3:
            color, reason = ("#a63cff", "3일 연속 4℃ 이하") if mode == "low" else ("#ff0000", "3일 연속 28℃ 이상")
            counts["red"] += 1
        elif cold_spot:
            color, reason = "#0019F4", "인접 관측소보다 5℃ 이상 낮음 (냉수대)"
            counts["blue"] += 1
        else:
            color, reason = "#8a8a8a", "특이사항 없음"
            counts["gray"] += 1

        neighbor_info = ", ".join(f"{q['name']} {q['t']:.1f}°C ({d:.1f}km)" for d, q in nearest2) or "—"
        popup_html = (
            f"<div class='popup-inner'><div class='popup-name'>{p['name']}</div>"
            f"<div class='popup-sea'>{r['해역']}</div>"
            f"<div class='popup-temp'>{t_today:.1f}<span class='unit'> °C</span></div>"
            f"<div class='popup-row'><span>판정</span><span style='color:{color};font-weight:700'>{reason}</span></div>"
            f"<div class='popup-row'><span>전일/2일전</span><span>"
            f"{(f'{t_yest:.1f}' if t_yest is not None else '—')}°C / "
            f"{(f'{t_2ago:.1f}' if t_2ago is not None else '—')}°C</span></div>"
            f"<div class='popup-row'><span>인접 2개소</span><span style='font-size:10.5px;text-align:right'>{neighbor_info}</span></div>"
            f"</div>"
        )
        icon_html = f"<div class='special-marker' style='background:{color};'></div>"
        marker_lines.append(
            f"  L.marker([{p['lat']},{p['lng']}],{{icon:L.divIcon({{className:'',html:{repr(icon_html)},iconSize:[15,15],iconAnchor:[7,7],popupAnchor:[0,-9]}})}})"
            f".addTo({'specialLayerGroupLow' if mode == 'low' else 'specialLayerGroup'}).bindPopup({repr(popup_html)},{{className:'custom-popup',maxWidth:230}});"
        )

    return "\n".join(marker_lines), counts

# ── 2. 해역도 이미지 자동 감지 및 Base64 변환 모듈 ────────
MAP_IMAGE_PATH = None          # 이번 실행에 쓴 해역도 그림
def get_map_image_base64() -> str:
    img_candidates = []
    for d in SEARCH_DIRS:
        if os.path.exists(d):
            for ext in ("*.jpg", "*.jpeg", "*.png", "*.webp"):
                img_candidates.extend(glob.glob(os.path.join(d, ext)))

    img_candidates = list(set(img_candidates))
    best_img = None
    for p in sorted(img_candidates, key=os.path.getmtime, reverse=True):
        fname = os.path.basename(p)
        if any(k in fname for k in ["본부", "해역도", "특보", "8."]):
            best_img = p
            break
            
    if not best_img and img_candidates:
        best_img = sorted(img_candidates, key=os.path.getmtime, reverse=True)[0]

    global MAP_IMAGE_PATH
    if best_img and os.path.exists(best_img):
        MAP_IMAGE_PATH = best_img
        try:
            with open(best_img, "rb") as f:
                b64_data = base64.b64encode(f.read()).decode("utf-8")
            ext = os.path.splitext(best_img)[1].lower().replace(".", "")
            if ext == "jpg": ext = "jpeg"
            return f"data:image/{ext};base64,{b64_data}"
        except Exception:
            pass

    return "8.14 본부.jpg"

# ── 3. HWPX 자동 파싱 및 정밀 일자 추출 모듈 ─────────────
# 파일 안에 여러 날짜의 보고서가 합본된 경우(제1호~제N호)를 지원.
# 반환: {"date": 최신날짜, "cum_damage_eok": ..., "cum_dead_fish_k": ...,
#         "breakdown": {지역: {품종: {damage,qty}}},
#         "all_dates": {날짜: {cum_damage_eok, cum_dead_fish_k, breakdown}} }

_SPECIES_KW  = ["강도다리", "광어", "넙치", "우럭", "숭어", "참돔", "전복", "멍게", "방어", "새우", "기타어류"]
_HWPX_REGIONS = ["경북", "전남", "제주", "충남", "경남", "전북", "강원", "부산"]
_DATE_RE = re.compile(
    r"호 \([\u2018\u2019\'']26[.](\d{1,2})[.]\s*(\d{1,2})[.(\u2018]"
)
_FNAME_DATE_RE = re.compile(r"^(\d{2})(\d{2})(\d{2})")   # 예: 260929_고수온_상황_및_전망_제76호_.hwpx
_AGA_RE = re.compile(r"^\d+\s*\(\s*\d+\s*\)$")              # 어가(보험) 셀: 611(264)

DAMAGE_START   = "07.29"      # 2026년 피해 집계 시작일
CACHE_SCHEMA   = 2            # 총계(어류+패류+멍게) 기준 캐시 형식. 이전(어류 전용) 캐시는 무시
SPECIES_ORDER  = ["광어", "우럭", "숭어", "강도다리", "기타어류", "전복", "멍게"]   # 범례 순서
SPECIES_UNIT   = {"멍게": "줄"}                                                    # 그 외는 천마리
REGION_ORDER   = ["경북", "전남", "제주", "충남", "경남", "전북", "강원", "부산"]


def _norm_species(sp: str) -> str:
    if sp in ("광어", "넙치"): return "광어"
    if sp in ("기타어류", "방어"): return "기타어류"
    return sp

def _num(s):
    """'1,234' / '3,695줄' / '4.75' -> float, 숫자가 아니면 None"""
    if s is None: return None
    t = re.sub(r"[,\s%줄]", "", str(s))
    try: return float(t)
    except ValueError: return None

def _first_num(s):
    """'25,750 / 3,776줄' -> 25750.0 (슬래시 앞 첫 숫자)"""
    m = re.search(r"\d[\d,]*\.?\d*", str(s))
    return float(m.group(0).replace(",", "")) if m else None

def _species_of_row(r: list):
    c0 = r[0].replace(" ", "") if r else ""
    cands = [c0]
    if "누계" in c0 and len(r) > 1:                 # '패류 등 누계 | 전복 | ...'
        cands.append(r[1].replace(" ", ""))
    for c in cands:
        for kw in _SPECIES_KW:
            if c.startswith(kw): return _norm_species(kw)
    return None

def _fname_date(file_path: str):
    """파일명 앞 6자리(YYMMDD) -> 'MM.DD' (2026년만 인정)"""
    m = _FNAME_DATE_RE.match(os.path.basename(file_path))
    if not m or m.group(1) != "26": return None
    mm, dd = int(m.group(2)), int(m.group(3))
    if not (1 <= mm <= 12 and 1 <= dd <= 31): return None
    return f"{mm:02d}.{dd:02d}"


def _parse_one_damage_table(rows: list) -> dict:
    """피해 테이블 1개 -> {"total_dmg": 총계 피해액(천원), "total_qty_k": 총계 피해량(천마리),
                          "breakdown": {지역: {품종: {damage(천원), qty}}}}
    - '어류 누계' / '패류 등 누계' 이후의 지역 행만 누계로 합산 (금일 행은 제외)
    - 어가(보험) 셀(예: 99(72))의 위치를 기준으로 지역/피해액/피해량을 읽어 병합셀로 열 수가 달라져도 대응
    - 멍게는 피해량 단위가 '줄'이라 qty에 줄 수로 저장 (천마리 합계에서는 제외됨)"""
    bd = defaultdict(lambda: defaultdict(lambda: {"damage": 0.0, "qty": 0.0}))
    total_dmg = total_qty_k = None
    section = None
    cur_sp = None
    for r in rows:
        if not r or not any(c.strip() for c in r): continue
        c0 = r[0].replace(" ", "")
        ai = next((i for i, c in enumerate(r) if _AGA_RE.match(c.strip())), None)

        if c0.startswith("총계") or c0.startswith("합계"):
            if ai is not None and ai + 2 < len(r):
                total_dmg = _num(r[ai + 1])
                total_qty_k = _first_num(r[ai + 2])
            section, cur_sp = None, None
            continue

        is_cum_head = "누계" in c0             # 어류 누계 / 패류 등 누계 행
        if is_cum_head:
            section = "shell" if c0.startswith("패류") else "fish"
            cur_sp = _species_of_row(r)
        elif section is None:
            continue                           # '금일' 구간은 무시
        else:
            sp = _species_of_row(r)
            if sp: cur_sp = sp
        if ai is None or ai < 1: continue

        # 누계 행이라도 '소계/-' 지역이면 소계 행이므로 건너뜀(지역 행에서 합산), 지역이 있으면 데이터 행으로 취급
        reg = r[ai - 1].strip()
        if not reg or reg in ("-", "소계") or _num(reg) is not None: continue
        qty_raw = r[ai + 2] if ai + 2 < len(r) else ""
        row_sp = "멍게" if "줄" in qty_raw else cur_sp     # 멍게는 피해량이 '줄' 단위 → 행 순서와 무관하게 구분
        if row_sp is None: continue
        dmg = _num(r[ai + 1]) if ai + 1 < len(r) else None
        qty = _num(qty_raw)
        if dmg and 0 < dmg < 100000000:
            bd[reg][row_sp]["damage"] += dmg
            if qty and qty > 0: bd[reg][row_sp]["qty"] += qty
    return {"total_dmg": total_dmg, "total_qty_k": total_qty_k,
            "breakdown": {rg: dict(spd) for rg, spd in bd.items()}}


def _build_damage_entry(rows: list, label: str = "") -> dict | None:
    p = _parse_one_damage_table(rows)
    bd = p["breakdown"]
    sum_dmg = sum(v["damage"] for sp in bd.values() for v in sp.values())
    sum_qty = sum(v["qty"] for sp in bd.values() for s, v in sp.items() if s not in SPECIES_UNIT)
    cum_dmg = p["total_dmg"] if p["total_dmg"] and p["total_dmg"] > 0 else sum_dmg
    cum_fish = p["total_qty_k"] if p["total_qty_k"] else sum_qty
    if cum_dmg <= 0 and not bd:
        return None
    if p["total_dmg"] and abs(sum_dmg - p["total_dmg"]) / p["total_dmg"] > 0.005:
        print(f"  ⚠ {label} 총계({p['total_dmg']:,.0f}천원)와 지역·품종 합({sum_dmg:,.0f}천원)이 다릅니다. 표 구조를 확인하세요.")
    return {
        "cum_damage_eok": round(cum_dmg / 100000, 2),
        "cum_dead_fish_k": round(cum_fish, 1),
        "breakdown": bd,
    }


def parse_hwpx_file(file_path: str) -> dict | None:
    name = os.path.basename(file_path)
    try:
        with zipfile.ZipFile(file_path, "r") as zf:
            sec_files = sorted(n for n in zf.namelist() if n.startswith("Contents/section") and n.endswith(".xml"))
            if not sec_files: return None
            xml_bytes = zf.read(sec_files[0])

        root = ET.fromstring(xml_bytes)
        for elem in root.iter():
            if "}" in elem.tag: elem.tag = elem.tag.split("}", 1)[1]

        # XML DFS: 텍스트 노드와 피해 테이블을 출현 순서대로 수집
        items = []  # ('text', str) | ('damage_table', rows)
        def _walk(elem):
            if elem.tag == "t" and elem.text:
                items.append(("text", elem.text.strip()))
            elif elem.tag == "tbl":
                rows = []
                for tr in elem.findall(".//tr"):
                    row = ["".join(t.text for t in tc.findall(".//t") if t.text).strip() for tc in tr.findall(".//tc")]
                    rows.append(row)
                flat = " ".join(" ".join(r) for r in rows)
                if "피해액" in flat and ("누계" in flat or "어류합계" in flat or "어가" in flat):
                    items.append(("damage_table", rows))
                    return
            for child in elem:
                _walk(child)
        _walk(root)

        # 날짜 → 피해 테이블 매핑 (합본 파일 대응)
        text_buf = ""
        last_date = None
        all_dates: dict = {}
        for kind, content in items:
            if kind == "text":
                text_buf += content + " "
                m = _DATE_RE.search(text_buf)
                if m:
                    last_date = f"{int(m.group(1)):02d}.{int(m.group(2)):02d}"
                    text_buf = ""
            elif kind == "damage_table":
                if last_date:
                    entry = _build_damage_entry(content, f"{name}({last_date})")
                    if entry: all_dates[last_date] = entry
                    last_date = None
                text_buf = ""

        fn_date = _fname_date(file_path)

        # 날짜-테이블 매핑 실패 시 폴백: 파일명 날짜 → 본문 날짜 → 파일명 숫자 순
        if not all_dates:
            full_text = " ".join(t.text for t in root.iter("t") if t.text)
            date_hits = list(_DATE_RE.finditer(full_text))
            fallback_date = fn_date
            if not fallback_date and date_hits:
                h = date_hits[-1]
                fallback_date = f"{int(h.group(1)):02d}.{int(h.group(2)):02d}"
            if not fallback_date:
                m_fn = re.search(r"(\d{1,2})[.\-_](\d{1,2})", name)
                if m_fn: fallback_date = f"{int(m_fn.group(1)):02d}.{int(m_fn.group(2)):02d}"
            if not fallback_date: return None
            last_rows = [c for k, c in items if k == "damage_table"]
            if not last_rows: return None
            entry = _build_damage_entry(last_rows[-1], f"{name}({fallback_date})")
            if not entry: return None
            all_dates[fallback_date] = entry

        # 1개 호 파일인데 본문 기준일이 파일명 날짜와 다르면(본문 날짜 오기 등) 파일명 날짜를 사용
        if fn_date and len(all_dates) == 1:
            hd = next(iter(all_dates))
            if hd != fn_date:
                print(f"  ⚠ {name}: 본문 기준일({hd})과 파일명 날짜({fn_date})가 달라 파일명 날짜를 사용합니다.")
                all_dates = {fn_date: all_dates[hd]}

        latest_date = sorted(all_dates.keys())[-1]
        latest = all_dates[latest_date]
        return {
            "date": latest_date,
            "cum_damage_eok": latest["cum_damage_eok"],
            "cum_dead_fish_k": latest["cum_dead_fish_k"],
            "breakdown": latest["breakdown"],
            "all_dates": all_dates,
        }
    except Exception as e:
        print(f"  [!] HWPX 파싱 건너뜀 ({name}): {e}")
        return None


def _ordered_regions(regs) -> list:
    regs = list(regs)
    return [r for r in REGION_ORDER if r in regs] + [r for r in regs if r not in REGION_ORDER]


def _make_history_entry(bd: dict) -> dict:
    """breakdown(천원) -> 히스토리 항목(억원). 데이터가 있는 품종·지역만 저장"""
    species: dict = {}
    for reg, spd in bd.items():
        for sp, v in spd.items():
            species.setdefault(sp, {})[reg] = {"damage": round(v["damage"] / 100000, 4), "qty": round(v["qty"], 2)}
    return {"regions": _ordered_regions(bd.keys()), "species": species}


def load_all_hwpx_reports() -> tuple[list, list, list, dict, dict]:
    timeline_dict: dict = {}
    history: dict = {}   # 날짜 -> {"regions": [...], "species": {품종: {지역: {damage(억), qty}}}}

    # 캐시(총계 기준 형식)만 이어받는다. 어류 전용이던 이전 캐시는 값이 달라 사용하지 않음.
    if os.path.exists(CACHE_FILE_PATH):
        try:
            with open(CACHE_FILE_PATH, "r", encoding="utf-8") as f:
                cdata = json.load(f)
            if cdata.get("schema_version") == CACHE_SCHEMA:
                for k, v in (cdata.get("timeline") or {}).items():
                    if k >= DAMAGE_START and v.get("cum_damage_eok", 0) > 0:
                        timeline_dict[k] = v
                history = cdata.get("region_species_history") or {}
            else:
                print("  ℹ 이전 형식(어류 전용) 캐시는 사용하지 않고 HWPX 보고서로 다시 만듭니다.")
        except Exception:
            pass

    all_hwpx_files = []
    for d in SEARCH_DIRS:
        if os.path.exists(d):
            all_hwpx_files.extend(glob.glob(os.path.join(d, "*.hwpx")))
    all_hwpx_files = sorted(set(all_hwpx_files), key=lambda p: os.path.basename(p))

    seen_files: dict = {}
    if all_hwpx_files:
        print(f"  📂 HWPX 보고서 {len(all_hwpx_files)}개 자동 탐색 및 파싱 중...")
        for fpath in all_hwpx_files:
            res = parse_hwpx_file(fpath)
            if not res:
                print(f"  [!] 피해 표를 읽지 못해 제외: {os.path.basename(fpath)}")
                continue
            for date_key, dv in res.get("all_dates", {}).items():
                if date_key < DAMAGE_START or dv.get("cum_damage_eok", 0) <= 0:
                    continue
                if date_key in seen_files and seen_files[date_key] != os.path.basename(fpath):
                    print(f"  ⚠ {date_key} 보고서가 중복됩니다: {seen_files[date_key]} → {os.path.basename(fpath)} 값으로 덮어씀")
                seen_files[date_key] = os.path.basename(fpath)
                timeline_dict[date_key] = {"cum_damage_eok": dv["cum_damage_eok"], "cum_dead_fish_k": dv["cum_dead_fish_k"]}
                history[date_key] = _make_history_entry(dv.get("breakdown", {}))

    history = {k: v for k, v in history.items() if k >= DAMAGE_START}
    sorted_dates = sorted(timeline_dict.keys())
    labels = sorted_dates
    damage = [timeline_dict[d]["cum_damage_eok"] for d in sorted_dates]
    fish   = [timeline_dict[d]["cum_dead_fish_k"] for d in sorted_dates]

    # 보고서가 빠진 날짜 알림 (그래프에는 있는 날짜만 표시)
    if sorted_dates:
        try:
            d0 = datetime.strptime("2026." + sorted_dates[0], "%Y.%m.%d")
            d1 = datetime.strptime("2026." + sorted_dates[-1], "%Y.%m.%d")
            missing = [(d0 + timedelta(days=i)).strftime("%m.%d") for i in range((d1 - d0).days + 1)
                       if (d0 + timedelta(days=i)).strftime("%m.%d") not in timeline_dict]
            if missing:
                print(f"  ⚠ 보고서가 없는 날짜: {', '.join(missing)}")
        except Exception:
            pass

    # ── 품종 목록: 범례 고정 순서 + (표에 새로 나타난) 기타 품종 ──
    extra_sp = []
    for e in history.values():
        for sp in e.get("species", {}):
            if sp not in SPECIES_ORDER and sp not in extra_sp: extra_sp.append(sp)
    species_list = list(SPECIES_ORDER) + extra_sp

    # ── 지역별·품종별 막대 (가장 최근 날짜 기준) ──
    region_species = {"regions": [], "species": {sp: [] for sp in species_list}, "qty": {sp: [] for sp in species_list}}
    if history:
        snap_date = sorted_dates[-1] if sorted_dates and sorted_dates[-1] in history else sorted(history.keys())[-1]
        snap = history[snap_date]
        regs = _ordered_regions(snap.get("regions", []))
        region_species["regions"] = regs
        for sp in species_list:
            for reg in regs:
                v = snap.get("species", {}).get(sp, {}).get(reg, {})
                region_species["species"][sp].append(round(v.get("damage", 0.0), 2))
                region_species["qty"][sp].append(round(v.get("qty", 0.0), 1))

    # ── 지역 클릭 시 일자별 추이 (품종별 누계 피해액 + 총 피해량) ──
    hist_dates = sorted(history.keys())
    all_regions_seen: list = []
    for d in hist_dates:
        for r in history[d].get("regions", []):
            if r not in all_regions_seen: all_regions_seen.append(r)

    region_trend: dict = {}
    for reg in _ordered_regions(all_regions_seen):
        dmg_series = {sp: [] for sp in species_list}
        qty_series = {sp: [] for sp in species_list}
        total_dmg, total_qty_k = [], []
        for d in hist_dates:
            sp_map = history[d].get("species", {})
            day_dmg, day_qty = 0.0, 0.0
            for sp in species_list:
                v = sp_map.get(sp, {}).get(reg, {})
                dm, qt = v.get("damage", 0.0), v.get("qty", 0.0)
                dmg_series[sp].append(round(dm, 4))
                qty_series[sp].append(round(qt, 2))
                day_dmg += dm
                if sp not in SPECIES_UNIT: day_qty += qt
            total_dmg.append(round(day_dmg, 2))
            total_qty_k.append(round(day_qty, 1))
        present = [sp for sp in species_list if any(x > 0 for x in dmg_series[sp])]
        region_trend[reg] = {
            "labels": hist_dates,
            "damage": {sp: dmg_series[sp] for sp in present},
            "qty": {sp: qty_series[sp] for sp in present},
            "damageTotal": total_dmg,
            "qtyTotalK": total_qty_k,
        }

    try:
        with open(CACHE_FILE_PATH, "w", encoding="utf-8") as f:
            json.dump({
                "schema_version": CACHE_SCHEMA,
                "last_updated": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "basis": "총계(어류+패류+멍게)",
                "timeline": timeline_dict,
                "region_species": region_species,
                "region_species_history": history
            }, f, ensure_ascii=False, indent=2)
        print(f"  💾 캐시 저장 완료: {CACHE_FILE_PATH}")
    except Exception as e:
        print(f"  [!] 캐시 저장 실패: {e}")

    return labels, damage, fish, region_species, region_trend


def save_html_map(results: list[dict], filename: str, generated_at: str):
    def fmt_diff(v):
        if v is None: return "—"
        return f"+{v:.1f}" if v >= 0 else f"{v:.1f}"

    # 1번 탭에서는 23.9°C 이하를 포함한 모든 유효 평균 수온을 표시한다.
    hot_avg = [r for r in results if r["금일수온"] is not None]
    hot_avg.sort(key=lambda r: r["금일수온"], reverse=True)
    valid_temps = [r["금일수온"] for r in results if r["금일수온"] is not None]
    national_avg = f"{sum(valid_temps)/len(valid_temps):.1f}" if valid_temps else "—"
    global_max = f"{max(valid_temps):.1f}" if valid_temps else "—"
    recv_cnt = len(valid_temps)
    total_cnt = len(results)

    def _high_bins(vals):
        return (sum(1 for t in vals if t >= 28.0),
                sum(1 for t in vals if 27.0 <= t < 28.0),
                sum(1 for t in vals if 25.0 <= t < 27.0),
                sum(1 for t in vals if 24.0 <= t < 25.0),
                sum(1 for t in vals if t < 24.0))
    hb28, hb27, hb25, hb24, hb23 = _high_bins(valid_temps)
    over28_cnt = sum(1 for r in hot_avg if r["금일수온"] >= 28.0)
    over27_cnt = sum(1 for r in hot_avg if r["금일수온"] >= 27.0)
    over25_cnt = sum(1 for r in hot_avg if r["금일수온"] >= 25.0)
    over24_cnt = sum(1 for r in hot_avg if r["금일수온"] >= 24.0)
    markers_avg_js, no_coord_avg = _build_markers_js(hot_avg, "금일수온", fmt_diff)
    special_js, special_counts = _build_special_points_js(results)
    special_low_js, _ = _build_special_points_js(results, "low")

    hot_last = [r for r in results if r["최근관측온도"] is not None]
    hot_last.sort(key=lambda r: r["최근관측온도"], reverse=True)
    valid_last = [r["최근관측온도"] for r in results if r["최근관측온도"] is not None]
    last_avg = f"{sum(valid_last)/len(valid_last):.1f}" if valid_last else "—"
    last_max = f"{max(valid_last):.1f}" if valid_last else "—"
    recv_last = len(valid_last)

    last_over28 = sum(1 for r in hot_last if r["최근관측온도"] >= 28.0)
    last_over27 = sum(1 for r in hot_last if r["최근관측온도"] >= 27.0)
    last_over25 = sum(1 for r in hot_last if r["최근관측온도"] >= 25.0)
    last_over24 = len(hot_last)
    lhb28, lhb27, lhb25, lhb24, lhb23 = _high_bins(valid_last)
    lhb_low = lhb24 + lhb23   # 최근관측 탭은 25℃ 미만을 한 구간으로 표시

    valid_times = [r["최근관측"] for r in results if r["최근관측"] and r["최근관측"] != "—" and ":" in r["최근관측"]]
    latest_obs_time = max(valid_times) if valid_times else generated_at[:5]
    markers_last_js, no_coord_last = _build_markers_js(hot_last, "최근관측온도", fmt_diff)

    # ── 저수온 모드: 낮은 수온 순 정렬 + 구간별 개소 수 ──
    low_avg  = sorted(hot_avg,  key=lambda r: r["금일수온"])
    low_last = sorted(hot_last, key=lambda r: r["최근관측온도"])
    markers_avg_low_js,  _ = _build_markers_js(low_avg,  "금일수온",     fmt_diff, mode="low", group_var="layerGroupLow")
    markers_last_low_js, _ = _build_markers_js(low_last, "최근관측온도", fmt_diff, mode="low", group_var="layerGroupLow")
    min_temp  = f"{min(valid_temps):.1f}" if valid_temps else "—"
    def _low_bins(vals):
        return (sum(1 for t in vals if t <= 4.0),
                sum(1 for t in vals if 4.0 < t <= 7.0),
                sum(1 for t in vals if 7.0 < t <= 8.0),
                sum(1 for t in vals if t > 8.0))
    lb5_cnt, lb7_cnt, lb10_cnt, lbover_cnt = _low_bins(valid_temps)
    last_min   = f"{min(valid_last):.1f}" if valid_last else "—"
    llb5_cnt, llb7_cnt, llb10_cnt, llbover_cnt = _low_bins(valid_last)

    # ── 저수온: 최저수온 20개 지점 목록 (좌표가 있는 관측소만 — 누르면 그 지점으로 이동) ──
    def _low_rank(rows, field, n=20):
        out = []
        for rank, r in enumerate(rows, 1):   # rank = 지도 팝업의 #순위와 같은 번호
            c = STATION_COORDS.get(r["관측소명"])
            if c is None or r[field] is None:
                continue
            out.append({"r": rank, "n": r["관측소명"], "sea": r["해역"], "t": round(r[field], 1), "lat": c[0], "lng": c[1]})
            if len(out) >= n:
                break
        return out
    json_low_rank = json.dumps([_low_rank(low_avg, "금일수온"), _low_rank(low_last, "최근관측온도")], ensure_ascii=False)

    def no_coord_box(nc_list, field):
        if not nc_list: return ""
        items = "".join(f"<span class='nc-item'>{r['관측소명']} ({r[field]:.1f}°C)</span>" for r in nc_list)
        return f"<div class='no-coord-box' id='nc-{field}'><span class='nc-label'>⚠ 좌표 미등록:</span> {items}</div>"

    nc_avg_html = no_coord_box(no_coord_avg, "금일수온")
    nc_last_html = no_coord_box(no_coord_last, "최근관측온도")

    hwpx_labels, hwpx_damage, hwpx_fish, hwpx_region_species, hwpx_region_trend = load_all_hwpx_reports()
    img_src = get_map_image_base64()

    json_daily_labels = json.dumps(hwpx_labels, ensure_ascii=False)
    json_daily_damage = json.dumps(hwpx_damage)
    json_daily_fish = json.dumps(hwpx_fish)
    json_regs = json.dumps(hwpx_region_species["regions"], ensure_ascii=False)

    species_colors = {"광어": "#f4a261", "우럭": "#2a9d8f", "숭어": "#457b9d", "강도다리": "#e63946", "기타어류": "#a8dadc", "전복": "#b388eb", "멍게": "#f9c74f"}
    FALLBACK_SPECIES_COLORS = ["#9d4edd", "#ffb703", "#06d6a0", "#118ab2", "#ef476f", "#8ecae6"]

    # 어종별 고정 색상표: 현재 스냅샷 차트와 지역별 추이 차트가 항상 같은 색을 쓰도록
    # 먼저 등장 가능한 모든 어종을 모아 한 번에 색을 배정한다.
    all_species_for_color = list(hwpx_region_species["species"].keys())
    for reg_data in hwpx_region_trend.values():
        for sp in reg_data.get("species", {}):
            if sp not in all_species_for_color:
                all_species_for_color.append(sp)

    species_color_map = {}
    fallback_idx = 0
    for sp in all_species_for_color:
        if sp in species_colors:
            species_color_map[sp] = species_colors[sp]
        else:
            species_color_map[sp] = FALLBACK_SPECIES_COLORS[fallback_idx % len(FALLBACK_SPECIES_COLORS)]
            fallback_idx += 1

    stacked_datasets = []
    for sp_name, vals in hwpx_region_species["species"].items():
        stacked_datasets.append({"label": sp_name, "data": vals, "backgroundColor": species_color_map.get(sp_name, "#999999")})
    json_stacked_datasets = json.dumps(stacked_datasets, ensure_ascii=False)

    json_species_colors = json.dumps(species_color_map, ensure_ascii=False)
    json_region_qty = json.dumps(hwpx_region_species.get("qty", {}), ensure_ascii=False)
    json_species_units = json.dumps(SPECIES_UNIT, ensure_ascii=False)
    json_region_trend = json.dumps(hwpx_region_trend, ensure_ascii=False)

    latest_date_str = hwpx_labels[-1] if hwpx_labels else TODAY[5:].replace("-", ".")
    latest_total_eok = hwpx_damage[-1] if hwpx_damage else 0.0

    html = f"""<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>수산재해현황</title>
<link rel="stylesheet" href="https://cdnjs.cloudflare.com/ajax/libs/leaflet/1.9.4/leaflet.min.css"/>
<script src="https://cdnjs.cloudflare.com/ajax/libs/leaflet/1.9.4/leaflet.min.js"></script>
<script src="aquaculture_farms.js"></script>
<script src="https://cdn.jsdelivr.net/npm/chart.js@4/dist/chart.umd.min.js"></script>
<script>if(window.Chart){{Chart.defaults.font.family="'KakaoSmall','Malgun Gothic',sans-serif";Chart.defaults.animation=false;}}</script>
<link rel="stylesheet" href="https://cdn.jsdelivr.net/npm/@astryxdesign/core@0.7.18/src/reset.css">
<link rel="stylesheet" href="https://cdn.jsdelivr.net/npm/@astryxdesign/core@0.7.18/dist/astryx.css">
<link rel="stylesheet" href="https://cdn.jsdelivr.net/npm/@astryxdesign/theme-neutral@0.7.18/dist/theme.css">
<script type="importmap">
{{"imports":{{"react":"https://esm.sh/react@19.2.0","react/jsx-runtime":"https://esm.sh/react@19.2.0/jsx-runtime","react-dom":"https://esm.sh/react-dom@19.2.0","react-dom/client":"https://esm.sh/react-dom@19.2.0/client","@astryxdesign/core":"https://esm.sh/@astryxdesign/core@0.7.18?external=react,react-dom","@astryxdesign/theme-neutral":"https://esm.sh/@astryxdesign/theme-neutral@0.7.18?external=react,react-dom"}}}}
</script>
<style>
  *{{box-sizing:border-box;margin:0;padding:0;}}
  body{{font-family:'Apple SD Gothic Neo','Malgun Gothic',sans-serif;background:#0a1628;color:#e8f4f8;height:100vh;display:flex;flex-direction:column;overflow:hidden;}}
  header{{padding:0 18px;background:#0d1e36;border-bottom:2px solid #1e3a5f;display:flex;align-items:center;justify-content:space-between;flex-shrink:0;min-height:48px;}}
  .tab-bar-inline{{display:flex;}}
  .meta{{font-size:11px;color:#6b8fa8;text-align:right;white-space:nowrap;}}
  .meta b{{color:#f4a261;}}
  .tab-btn{{padding:9px 24px;font-size:13px;font-weight:600;color:#6b8fa8;cursor:pointer;border:none;background:transparent;border-bottom:3px solid transparent;margin-bottom:-2px;transition:color .2s,border-color .2s;white-space:nowrap;}}
  .tab-btn:hover{{color:#b8d8e8;}}
  .tab-btn.active{{color:#f4a261;border-bottom-color:#f4a261;}}
  .tab-sub{{font-size:10px;font-weight:400;color:#6b8fa8;margin-left:5px;white-space:nowrap;}}
  .tab-btn.active .tab-sub{{color:#7ec8e3;}}
  @media (max-width: 600px) {{
    header{{flex-wrap:wrap;row-gap:4px;padding:6px 12px;}}
    .tab-bar-inline{{order:1;width:100%;}}
    .tab-btn{{flex:1;padding:6px 2px;font-size:11px;text-align:center;}}
    .tab-sub{{display:block;margin-left:0;font-size:8.5px;}}
    .meta{{order:2;width:100%;text-align:left;font-size:10px;}}
  }}
  .map-panel{{flex:1;position:relative;display:none;height:calc(100vh - 48px);}}
  .map-panel.active{{display:block;}}
  .map-panel > div[id^="map"]{{width:100%;height:100%;}}
  .custom-popup .leaflet-popup-content-wrapper{{background:#0d1e36;border:1px solid #1e3a5f;border-radius:8px;box-shadow:0 4px 20px rgba(0,0,0,.5);color:#e8f4f8;}}
  .custom-popup .leaflet-popup-tip{{background:#1e3a5f;}}
  .popup-inner{{padding:4px 2px;min-width:155px;}}
  .popup-rank{{font-size:11px;color:#f4a261;margin-bottom:2px;}}
  .popup-name{{font-size:15px;font-weight:700;color:#fff;margin-bottom:5px;}}
  .popup-sea{{display:inline-block;font-size:11px;background:#1e3a5f;border-radius:4px;padding:2px 7px;margin-bottom:7px;color:#7ec8e3;}}
  .popup-temp{{font-size:26px;font-weight:800;line-height:1;margin-bottom:6px;}}
  .popup-temp .unit{{font-size:13px;font-weight:500;opacity:.8;}}
  .popup-row{{font-size:12px;color:#7ec8e3;display:flex;justify-content:space-between;gap:14px;margin-top:3px;}}
  .temp-marker{{border-radius:50%;border:2.5px solid;display:flex;align-items:center;justify-content:center;font-size:10.5px;font-weight:800;cursor:pointer;transition:transform .15s;line-height:1;}}
  .temp-marker:hover{{transform:scale(1.15);}}
  .legend{{position:absolute;top:10px;right:10px;bottom:auto;z-index:1000;background:rgba(13,30,54,.92);border:1px solid #1e3a5f;border-radius:8px;padding:11px 15px;font-size:12px;color:#b8d8e8;backdrop-filter:blur(4px);min-width:160px;}}
  #panel-0 .legend{{top:60px;right:10px;}}
  .legend h4{{font-size:11px;color:#6b8fa8;text-transform:uppercase;letter-spacing:1px;margin-bottom:8px;}}
  .legend-row{{display:flex;align-items:center;gap:8px;margin-bottom:5px;white-space:nowrap;}}
  .legend-dot{{width:16px;height:16px;border-radius:50%;border:2px solid rgba(255,255,255,.4);flex-shrink:0;}}
  .stat-bar{{position:absolute;top:54px;left:10px;z-index:1000;background:rgba(13,30,54,.92);border:1px solid #1e3a5f;border-radius:8px;padding:10px 13px;font-size:12px;color:#b8d8e8;backdrop-filter:blur(4px);line-height:1.85;white-space:nowrap;}}
  #panel-0 .stat-bar{{top:102px;}}

  /* ── 좌측 상단: 야간/백색/영상 지도 선택 버튼 ── */
  .basemap-btn-group{{position:absolute;top:10px;left:10px;z-index:1300;display:flex;align-items:center;gap:4px;background:rgba(13,30,54,.92);border:1px solid #1e3a5f;border-radius:20px;padding:4px;backdrop-filter:blur(4px);box-shadow:0 3px 12px rgba(0,0,0,.35);}}
  .basemap-btn{{appearance:none;border:none;outline:none;cursor:pointer;font-size:11px;color:#b8d8e8;background:transparent;border-radius:16px;padding:6px 11px;white-space:nowrap;transition:background .2s,color .2s;font-family:inherit;}}
  .basemap-btn:hover{{color:#e8f4f8;}}
  .basemap-btn.active{{background:#2f6fed;color:#fff;font-weight:600;}}
  .stat-bar .val{{color:#f4a261;font-weight:700;}}
  .stat-bar .grn{{color:#4caf50;font-weight:700;}}
  .stat-bar .org{{color:#e07020;font-weight:700;}}
  .stat-bar .red{{color:#e63946;font-weight:700;}}
  .stat-bar .lbl{{color:#6b8fa8;font-size:11px;}}
  .no-coord-box{{position:absolute;bottom:22px;left:10px;z-index:1000;background:rgba(13,30,54,.9);border:1px solid #2a4a6f;border-radius:7px;padding:8px 12px;font-size:11px;color:#6b8fa8;max-width:360px;backdrop-filter:blur(4px);}}
  .nc-label{{color:#f4a261;font-weight:600;margin-right:4px;}}
  .nc-item{{display:inline-block;margin:2px 4px 2px 0;background:#1e3a5f;border-radius:3px;padding:1px 5px;color:#b8d8e8;}}

  /* ── 금일 수온 탭: 우측 상단 지도 제어 및 양식장 전환 UI ── */
  .map-action-controls{{position:absolute;top:10px;right:10px;z-index:1200;display:flex;align-items:center;gap:7px;}}
  .water-info-toggle,.farm-toggle,.contour-toggle,.special-toggle{{position:static;width:42px;height:42px;border:1px solid #2a4a70;border-radius:8px;background:rgba(13,30,54,.96);color:#7ec8e3;display:flex;align-items:center;justify-content:center;cursor:pointer;box-shadow:0 3px 12px rgba(0,0,0,.35);backdrop-filter:blur(4px);}}
  .water-info-toggle:hover,.farm-toggle:hover,.contour-toggle:hover,.special-toggle:hover{{border-color:#f4a261;color:#f4a261;}}
  .water-info-toggle.active{{background:#1e4b68;border-color:#7ec8e3;color:#e8f4f8;box-shadow:0 0 0 3px rgba(126,200,227,.18);}}
  .farm-toggle.active{{background:#f4a261;border-color:#ffd166;color:#0a1628;box-shadow:0 0 0 3px rgba(244,162,97,.22);}}
  .contour-toggle.active{{background:#2e86de;border-color:#7ec8e3;color:#fff;box-shadow:0 0 0 3px rgba(46,134,222,.25);}}
  .special-toggle.active{{background:#7a2f2f;border-color:#ff8f8f;color:#ffe3e3;box-shadow:0 0 0 3px rgba(255,0,0,.2);}}
  .water-info-toggle svg,.farm-toggle svg,.contour-toggle svg,.special-toggle svg{{width:23px;height:23px;stroke:currentColor;fill:none;stroke-width:1.8;stroke-linecap:round;stroke-linejoin:round;}}
  .special-marker{{width:15px;height:15px;border-radius:50%;cursor:pointer;transition:transform .15s;}}
  .special-marker:hover{{transform:scale(1.2);}}
  .special-legend-hint{{position:absolute;bottom:22px;right:10px;z-index:1000;background:rgba(13,30,54,.92);border:1px solid #1e3a5f;border-radius:8px;padding:9px 12px;font-size:11px;color:#b8d8e8;backdrop-filter:blur(4px);display:none;}}
  .special-legend-hint.show{{display:block;}}
  .special-legend-hint .legend-row{{display:flex;align-items:center;gap:8px;margin-bottom:4px;white-space:nowrap;}}
  .special-legend-hint .legend-row:last-child{{margin-bottom:0;}}
  .special-legend-hint .legend-dot{{width:13px;height:13px;border-radius:50%;border:2px solid rgba(255,255,255,.4);flex-shrink:0;}}
  .contour-msg{{position:absolute;top:60px;right:10px;z-index:1300;background:rgba(13,30,54,.95);border:1px solid #2a4a70;border-radius:8px;padding:9px 13px;font-size:12px;color:#e8f4f8;max-width:230px;line-height:1.4;box-shadow:0 3px 12px rgba(0,0,0,.35);display:none;}}
  .contour-traffic-badge{{position:absolute;bottom:10px;left:10px;z-index:1300;background:rgba(13,30,54,.85);border:1px solid #2a4a70;border-radius:6px;padding:5px 10px;font-size:11px;color:#9fb8cc;box-shadow:0 2px 8px rgba(0,0,0,.3);display:none;}}
  .contour-tip{{background:#0d1e36!important;border:1px solid #2a4a70!important;color:#e8f4f8!important;font-size:11px!important;padding:2px 6px!important;box-shadow:none!important;}}
  .contour-tip::before{{display:none!important;}}
  .depth-sounding-icon{{background:transparent;border:none;}}
  .depth-sounding-label{{font-size:10px;font-weight:700;text-shadow:-1px 0 #06131f,0 1px #06131f,1px 0 #06131f,0 -1px #06131f,0 0 4px #06131f;white-space:nowrap;pointer-events:auto;cursor:default;user-select:none;}}
  .farm-search{{position:absolute;top:56px;left:10px;z-index:1200;display:none;width:min(360px,calc(100vw - 82px));padding:7px 8px;background:rgba(13,30,54,.96);border:1px solid #1e3a5f;border-radius:8px;color:#b8d8e8;box-shadow:0 3px 12px rgba(0,0,0,.35);backdrop-filter:blur(4px);}}
  .farm-search.visible{{display:block;}}
  .farm-search-row{{display:flex;gap:5px;}}
  .farm-search-row input{{flex:1;min-width:0;height:30px;padding:0 8px;border:1px solid #2a4a70;border-radius:5px;background:#091729;color:#e8f4f8;font-size:11px;outline:none;}}
  .farm-search-row input:focus{{border-color:#7ec8e3;}}
  .farm-search-row input::placeholder{{color:#6b8fa8;}}
  .farm-search-row button{{height:30px;padding:0 10px;border:1px solid #f4a261;border-radius:5px;background:#f4a261;color:#0a1628;font-size:11px;font-weight:700;cursor:pointer;}}
  .farm-search-results{{display:none;margin-top:7px;max-height:300px;overflow-y:auto;border-top:1px solid #1e3a5f;padding-top:6px;}}
  .farm-search-results.show{{display:block;}}
  .farm-search-count{{font-size:10px;color:#7ec8e3;margin-bottom:5px;}}
  .farm-search-item{{display:block;width:100%;text-align:left;padding:7px 8px;margin-bottom:4px;border:1px solid #1e3a5f;border-radius:6px;background:#0d1e36;color:#b8d8e8;cursor:pointer;}}
  .farm-search-item:hover{{background:#17304f;border-color:#7ec8e3;}}
  .farm-search-item strong{{display:block;color:#fff;font-size:12px;margin-bottom:2px;}}
  .farm-search-item span{{display:block;font-size:10px;color:#7ec8e3;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;}}
  .farm-search-empty{{font-size:11px;color:#f4a261;padding:5px 2px;}}
  .farm-gps{{position:absolute;top:108px;left:10px;z-index:1200;display:none;width:40px;height:40px;border:1px solid #2a4a70;border-radius:50%;background:rgba(13,30,54,.96);color:#4a9fd8;align-items:center;justify-content:center;cursor:pointer;box-shadow:0 3px 12px rgba(0,0,0,.35);backdrop-filter:blur(4px);}}
  .farm-gps.visible{{display:flex;}}
  .farm-gps.active{{background:#123259;border-color:#8fd6ff;color:#8fd6ff;box-shadow:0 0 0 4px rgba(74,159,216,.25),0 3px 12px rgba(0,0,0,.35);}}
  .farm-gps svg{{width:21px;height:21px;stroke:currentColor;fill:none;stroke-width:2;stroke-linecap:round;stroke-linejoin:round;}}
  .farm-hidden{{display:none !important;}}
  .water-info-hidden{{display:none !important;}}
  .farm-popup .leaflet-popup-content-wrapper{{background:#0d1e36;border:1px solid #1e3a5f;border-radius:8px;box-shadow:0 4px 20px rgba(0,0,0,.5);color:#e8f4f8;}}
  .farm-popup .leaflet-popup-tip{{background:#1e3a5f;}}
  .farm-popup-card{{padding:3px 1px;min-width:210px;}}
  .farm-popup-tag{{display:inline-block;padding:2px 7px;border-radius:4px;font-size:10px;font-weight:700;color:#fff;margin-bottom:6px;}}
  .farm-popup-title{{font-size:14px;font-weight:700;color:#fff;margin-bottom:6px;}}
  .farm-popup-row{{font-size:11px;color:#b8d8e8;line-height:1.45;margin-top:3px;}}
  .farm-popup-row b{{color:#7ec8e3;}}
  @media (max-width:600px) {{
    .map-action-controls{{top:7px;right:7px;gap:6px;}}
    .water-info-toggle,.farm-toggle,.contour-toggle,.special-toggle{{width:39px;height:39px;}}
    .water-info-toggle svg,.farm-toggle svg,.contour-toggle svg,.special-toggle svg{{width:21px;height:21px;}}
    .special-legend-hint{{bottom:18px;right:7px;font-size:10.5px;padding:8px 10px;}}
    .contour-msg{{top:56px;right:7px;max-width:190px;font-size:11px;padding:7px 10px;}}
    .stat-bar{{top:50px;left:7px;}}
    #panel-0 .stat-bar{{top:96px;left:7px;font-size:11px;padding:8px 10px;line-height:1.7;}}
    #panel-0 .legend{{top:56px;right:7px;min-width:145px;padding:9px 11px;font-size:11px;}}
    #panel-0 .legend h4{{margin-bottom:6px;}}
    #panel-0 .legend-row{{gap:6px;margin-bottom:4px;}}
    #panel-0 .legend-dot{{width:14px;height:14px;}}
    .farm-search{{top:53px;left:7px;}}
    .farm-gps{{top:103px;left:7px;}}
    .basemap-btn-group{{top:7px;left:7px;gap:3px;padding:3px;}}
    .basemap-btn{{font-size:10px;padding:5px 8px;}}
  }}

  /* ── 3번 탭 (피해현황 및 특보 대시보드) 스타일 ── */
  .damage-panel{{
    flex:1;
    position:relative;
    display:none;
    overflow-y:auto;
    overflow-x:hidden;
    padding:18px 20px;
    gap:18px;
    min-height:calc(100vh - 48px);
    grid-template-columns:1fr;
  }}
  .damage-panel.active{{display:grid;}}
  @media (min-width: 980px) {{
    .damage-panel{{grid-template-columns: 1fr 1fr;}}
  }}

  /* 모든 박스의 공통 카드 규격 */
  .damage-box{{
    background:#0d1e36;
    border:1px solid #1e3a5f;
    border-radius:10px;
    padding:16px 20px;
    display:flex;
    flex-direction:column;
    min-height:340px;
    box-shadow:0 4px 15px rgba(0,0,0,0.25);
  }}
  .card-header{{
    display:flex;
    align-items:center;
    justify-content:space-between;
    border-bottom:1px solid #1a3353;
    padding-bottom:10px;
    margin-bottom:12px;
    min-height:28px;
  }}
  .card-header h3{{font-size:14px;font-weight:700;color:#e8f4f8;display:flex;align-items:center;gap:8px;}}
  .card-header h3::before{{content:'';display:inline-block;width:4px;height:14px;background:#f4a261;border-radius:2px;}}
  .badge-tag{{font-size:11px;padding:3px 9px;background:#162e4a;border:1px solid #23476f;color:#7ec8e3;border-radius:4px;font-weight:500;}}

  /* 1행 전용 카드 높이 */
  .top-card{{
    min-height:540px;
    height:560px;
  }}

  /* [1행 좌측] 해역도 사진 박스 */
  .map-box-inner{{
    flex:1;
    background:#071220;
    border:1px solid #162e4a;
    border-radius:6px;
    padding:4px;
    display:flex;
    align-items:center;
    justify-content:center;
    overflow:hidden;
  }}
  .map-box-inner img{{
    width:100%;
    height:100%;
    object-fit:contain;
    border-radius:4px;
    display:block;
  }}

  /* [1행 우측] 위기경보 테이블 박스 */
  .table-box-inner{{
    flex:1;
    background:#071220;
    border:1px solid #162e4a;
    border-radius:6px;
    padding:8px 12px;
    display:flex;
    flex-direction:column;
    overflow:hidden;
  }}
  .table-scroll{{
    flex:1;
    display:flex;
    flex-direction:column;
    justify-content:flex-start;
    overflow-y:auto;
  }}
  .table-scroll::-webkit-scrollbar{{width:6px;}}
  .table-scroll::-webkit-scrollbar-thumb{{background:#1e3a5f;border-radius:3px;}}

  .custom-table{{
    width:100%;
    height:100%;
    border-collapse:collapse;
    font-size:13px;
    text-align:center;
  }}
  .custom-table th{{
    background:#0d1e36;
    color:#7ec8e3;
    padding:10px 6px;
    font-weight:700;
    font-size:12.5px;
    border-bottom:2px solid #1e3a5f;
    position:sticky;
    top:-1px;
    z-index:2;
    white-space:nowrap;
    box-shadow:0 -3px 0 0 #262626;
  }}
  .custom-table td{{
    padding:9.5px 6px;
    border-bottom:1px solid #14253b;
    color:#d8e8f2;
    vertical-align:middle;
  }}
  .custom-table tr:hover{{background:rgba(30,58,95,0.3);}}

  /* 위기경보 뱃지 스타일 */
  .alert-badge{{display:inline-block;padding:3px 10px;border-radius:4px;font-size:11px;font-weight:800;letter-spacing:0.5px;}}
  .alert-관심{{background:rgba(42,157,143,0.22);color:#52b788;border:1px solid #2a9d8f;}}
  .alert-주의{{background:rgba(230,184,0,0.22);color:#ffd166;border:1px solid #e6b800;}}
  .alert-경계{{background:rgba(224,112,32,0.22);color:#f4a261;border:1px solid #e07020;}}
  .alert-심각1{{background:rgba(230,57,70,0.25);color:#ff6b6b;border:1px solid #e63946;}}
  .alert-해제{{background:rgba(139,155,170,0.22);color:#c3ced8;border:1px solid #8b9baa;}}
  .alert-badge{{white-space:nowrap;}}
  @media (max-width:600px){{ .alert-badge{{padding:3px 6px;letter-spacing:-0.3px;}} }}

  /* 숫자 데이터 강조 색상 */
  .val-none{{color:#6b8fa8;font-weight:500;}}
  .val-pre{{color:#52b788;font-weight:700;}}
  .val-adv{{color:#7ec8e3;font-weight:700;}}
  .val-warn{{color:#ff6b6b;font-weight:800;font-size:14px;}}

  /* 현재 위기경보 상태 행 하이라이트 */
  .row-current{{
    background:rgba(230,57,70,0.2) !important;
  }}
  .row-current td{{
    border-top:1px solid rgba(230,57,70,0.5);
    border-bottom:1px solid rgba(230,57,70,0.5);
    font-weight:800;
  }}
  /* 해제 상태의 현재 행: 붉은색 대신 회색 */
  .row-current.row-lifted{{background:rgba(139,155,170,0.2) !important;}}
  .row-current.row-lifted td{{border-top:1px solid rgba(139,155,170,0.5);border-bottom:1px solid rgba(139,155,170,0.5);}}
  .row-current.row-lifted .tag-now{{background:#8b9baa;color:#ffffff;}}
  /* 관심 단계의 현재 행: 관심 색(녹색) */
  .row-current.row-attn{{background:rgba(42,157,143,0.16) !important;}}
  .row-current.row-attn td{{border-top:1px solid rgba(42,157,143,0.5);border-bottom:1px solid rgba(42,157,143,0.5);}}
  .row-current.row-attn .tag-now{{background:#2a9d8f;color:#ffffff;}}
  .val-lpre{{color:#7ec8e3;font-weight:700;}}
  /* 주의 단계의 현재 행: 주의 색(노랑) */
  .row-current.row-caution{{background:rgba(230,184,0,0.14) !important;}}
  .row-current.row-caution td{{border-top:1px solid rgba(230,184,0,0.5);border-bottom:1px solid rgba(230,184,0,0.5);}}
  .row-current.row-caution .tag-now{{background:#e6b800;color:#1b1b1b;}}
  .tag-now{{
    display:inline-block;
    font-size:9.5px;
    padding:1px 5px;
    border-radius:3px;
    background:#e63946;
    color:#ffffff;
    font-weight:800;
    margin-left:4px;
    vertical-align:middle;
  }}

  /* 2~3행 차트 래퍼 */
  .damage-box .chart-wrap{{position:relative;flex:1;min-height:260px;width:100%;}}

  /* 지역별 피해 추이 팝업 패널 */
  .region-trend-overlay{{
    display:none;
    position:fixed;
    inset:0;
    background:rgba(4,10,20,0.6);
    z-index:500;
    align-items:center;
    justify-content:center;
    padding:20px;
  }}
  .region-trend-overlay.active{{display:flex;}}
  .region-trend-modal{{
    background:#0d1e36;
    border:1px solid #23476f;
    border-radius:12px;
    width:100%;
    max-width:820px;
    max-height:86vh;
    display:flex;
    flex-direction:column;
    box-shadow:0 12px 40px rgba(0,0,0,0.45);
  }}
  .region-trend-head{{
    display:flex;
    align-items:center;
    justify-content:space-between;
    padding:14px 20px;
    border-bottom:1px solid #1a3353;
  }}
  .region-trend-head h3{{font-size:15px;font-weight:700;color:#e8f4f8;display:flex;align-items:center;gap:8px;margin:0;}}
  .region-trend-head h3::before{{content:'';display:inline-block;width:4px;height:14px;background:#f4a261;border-radius:2px;}}
  .region-trend-close{{
    background:#162e4a;
    border:1px solid #23476f;
    color:#b8d8e8;
    width:28px;height:28px;
    border-radius:6px;
    cursor:pointer;
    font-size:14px;
    line-height:1;
  }}
  .region-trend-close:hover{{background:#1e3a5f;color:#fff;}}
  .region-trend-body{{padding:16px 20px 20px;flex:1;min-height:0;display:flex;flex-direction:column;}}
  .region-trend-body .chart-wrap{{position:relative;flex:1;min-height:320px;width:100%;}}
  .region-trend-hint{{font-size:11.5px;color:#6b8fa8;margin-top:8px;text-align:center;}}
  .region-trend-empty{{color:#6b8fa8;font-size:13px;text-align:center;padding:40px 0;}}
  #chartRegionSpecies2026{{cursor:pointer;}}

  /* 지도 타일 이음새(격자선) 제거: 타일 가장자리 반투명 픽셀이 겹칠 때 밝기를 합산해 틈을 메움 (Chrome/Edge/Safari) */
  img.leaflet-tile{{mix-blend-mode:plus-lighter;}}
  .leaflet-container{{background:#0a1628;}}

  /* ── 저수온/고수온 모드 전환 ── */
  .hdr-right{{display:flex;align-items:center;gap:14px;}}
  .temp-mode-toggle{{display:flex;gap:3px;background:#071220;border:1px solid #1e3a5f;border-radius:16px;padding:3px;}}
  .temp-mode-btn{{appearance:none;border:none;outline:none;cursor:pointer;font-size:11.5px;font-weight:600;color:#6b8fa8;background:transparent;border-radius:13px;padding:5px 13px;white-space:nowrap;transition:background .15s,color .15s;}}
  .temp-mode-btn:hover{{color:#e8f4f8;}}
  .temp-mode-btn[data-mode="low"].active{{background:#1f5fd0;color:#fff;}}
  .temp-mode-btn[data-mode="high"].active{{background:#e0562a;color:#fff;}}
  body.mode-low .hi-only{{display:none !important;}}
  body.mode-high .lo-only{{display:none !important;}}
  .stat-bar .lb1{{color:#3fd0e6;font-weight:700;}}
  .stat-bar .lb2{{color:#2f6bff;font-weight:700;}}
  .stat-bar .lb3{{color:#a63cff;font-weight:700;}}
  .stat-bar .lcnt{{margin-left:auto;padding-left:14px;}}
  .stat-bar .legend-row{{margin-bottom:2px;}}
  .empty-note{{color:#6b8fa8;font-size:13px;text-align:center;}}
  @media (max-width:700px) {{
    header{{flex-wrap:wrap;}}
    .hdr-right{{width:100%;justify-content:space-between;padding:4px 0;}}
  }}
  /* ── 모바일 최적화: 범례 박스 압축 + 탭하면 접기 ── */
  .sb-head{{display:none;}}
  @supports (height:100dvh) {{ body{{height:100dvh;}} }}
  @media (max-width:600px) {{
    .stat-bar .sb-head{{display:flex;align-items:center;justify-content:space-between;gap:8px;font-size:10.5px;color:#6b8fa8;cursor:pointer;line-height:1.4;margin-bottom:3px;}}
    #panel-0 .stat-bar,#panel-1 .stat-bar{{font-size:10.5px;padding:5px 8px;line-height:1.4;top:50px;}}
    #panel-0 .stat-bar{{top:96px;}}
    #panel-0 .stat-bar .legend-row,#panel-1 .stat-bar .legend-row{{gap:5px;margin-bottom:1px;}}
    #panel-0 .stat-bar .legend-dot,#panel-1 .stat-bar .legend-dot{{width:9px;height:9px;border-width:1.5px;}}
    .stat-bar .lcnt{{padding-left:6px;}}
    .stat-bar .lbl{{font-size:10px;}}
    .stat-bar.collapsed{{padding:4px 8px;}}
    .stat-bar.collapsed .legend-row,.stat-bar.collapsed .sb-info{{display:none;}}
    .stat-bar.collapsed .sb-head{{margin-bottom:0;}}
  }}
  /* ── Astryx neutral(다크) 느낌 덮어쓰기: 이 블록을 지우면 원래 디자인 ── */
  body,.leaflet-container{{background:#1b1b1b;color:#fff;}}
  header{{background:#262626;border-bottom:1px solid #ffffff1a;}}
  .tab-btn,.tab-sub,.meta,.temp-mode-btn,.stat-bar .lbl,.legend h4{{color:#9e9e9e;}}
  .tab-btn{{margin-bottom:-1px;border-bottom-width:2px;}}
  .tab-btn:hover,.tab-btn.active{{color:#fff;}}
  .tab-btn.active{{border-bottom-color:#f1f1f1;}}
  .tab-btn.active .tab-sub{{color:#d4d4d4;}}
  .meta b,.stat-bar .val{{color:#fff;}}
  .temp-mode-toggle,.basemap-btn-group{{background:#1b1b1b;border:1px solid #ffffff1a;border-radius:12px;}}
  .temp-mode-btn,.basemap-btn{{border-radius:8px;}}
  .basemap-btn{{color:#d4d4d4;}}
  .basemap-btn.active{{background:#f1f1f1;color:#1b1b1b;}}
  .stat-bar,.legend,.farm-search,.contour-msg,.special-legend-hint,.no-coord-box,.contour-traffic-badge,.damage-box,.region-trend-modal{{background:#262626;border:1px solid #ffffff1a;border-radius:12px;color:#fff;box-shadow:0 2px 8px #0003;}}
  .water-info-toggle,.farm-toggle,.contour-toggle,.special-toggle,.farm-gps{{background:#262626;border-color:#ffffff1a;color:#d4d4d4;}}
  .water-info-toggle:hover,.farm-toggle:hover,.contour-toggle:hover,.special-toggle:hover{{border-color:#777;color:#fff;}}
  .water-info-toggle.active,.farm-toggle.active,.contour-toggle.active{{background:#f1f1f1;border-color:#f1f1f1;color:#1b1b1b;box-shadow:none;}}
  .custom-popup .leaflet-popup-content-wrapper,.farm-popup .leaflet-popup-content-wrapper{{background:#262626;border-color:#ffffff1a;border-radius:12px;}}
  .custom-popup .leaflet-popup-tip,.farm-popup .leaflet-popup-tip{{background:#262626;}}
  .popup-sea,.nc-item,.badge-tag{{background:#303030;border-color:#ffffff1a;color:#d4d4d4;border-radius:8px;}}
  .popup-row,.popup-rank,.farm-popup-row b,.farm-search-count,.farm-search-item span,.nc-label{{color:#d4d4d4;}}
  .farm-search-row input{{background:#1b1b1b;border-color:#777;border-radius:8px;color:#fff;}}
  .farm-search-row button{{background:#f1f1f1;border-color:#f1f1f1;border-radius:8px;color:#1b1b1b;}}
  .farm-search-item,.region-trend-close{{background:#303030;border-color:#ffffff1a;border-radius:8px;}}
  .farm-search-item:hover,.region-trend-close:hover{{background:#3a3a3a;border-color:#777;}}
  .map-box-inner,.table-box-inner{{background:#1b1b1b;border-color:#ffffff1a;border-radius:8px;}}
  .card-header,.region-trend-head,.custom-table td{{border-color:#ffffff1a;}}
  .card-header h3::before,.region-trend-head h3::before{{display:none;}}
  .custom-table th{{background:#262626;color:#9e9e9e;border-bottom-color:#525252;}}
  .custom-table td{{color:#fff;}}
  .custom-table tr:hover{{background:#ffffff0d;}}
  .table-scroll::-webkit-scrollbar-thumb{{background:#525252;}}
</style>
<style>
/* 좌측 메뉴 */
@media all{{
 body{{flex-direction:row;}}
 header{{width:256px;min-height:0;height:100vh;flex-direction:column;flex-wrap:nowrap;align-items:stretch;justify-content:flex-start;gap:16px;padding:20px 12px;border-bottom:0;border-right:1px solid #ffffff1a;background:#141414;overflow-y:auto;}}
 .side-only{{display:block;}}
 .side-title{{font-size:16px;font-weight:700;padding:0 10px 4px;}}
 .side-label{{font-size:11px;color:#777;padding:0 10px;margin-bottom:-10px;}}
 .tab-bar-inline{{flex-direction:column;gap:4px;}}
 header .tab-btn{{flex:none;text-align:left;padding:11px 12px;margin:0;border:1px solid transparent;border-radius:10px;display:flex;justify-content:space-between;align-items:center;font-size:13.5px;}}
 header .tab-btn.active{{background:#262626;border-color:#ffffff1a;}}
 header .tab-sub{{display:inline;font-size:11px;}}
 .hdr-right{{display:contents;}}
 .temp-mode-toggle{{order:-1;}}
 .temp-mode-btn{{flex:1;padding:8px;}}
 header .side-title{{order:-2;}}
 .meta{{order:9;margin-top:auto;white-space:normal;text-align:left;padding:12px 10px 0;border-top:1px solid #ffffff1a;line-height:1.7;}}
 #side-legend .stat-bar{{position:static!important;background:transparent;border:0;box-shadow:none;padding:4px 10px;font-size:12.5px;line-height:2;}}
 .map-panel{{height:100vh;min-width:0;}}
 .damage-panel{{height:100vh;min-height:0;min-width:0;padding:24px;}}
}}
</style>
<style>
/* 메뉴 접기 버튼 */
#side-btn{{position:fixed;top:10px;left:266px;z-index:1600;width:40px;height:40px;display:flex;align-items:center;justify-content:center;background:#262626;border:1px solid #ffffff1a;border-radius:10px;color:#d4d4d4;cursor:pointer;box-shadow:0 2px 8px #0005;transition:left .2s;}}
#side-btn:hover{{color:#fff;border-color:#777;}}
#side-btn svg{{width:20px;height:20px;fill:none;stroke:currentColor;stroke-width:1.8;}}
body header{{transition:margin-left .2s,transform .2s,visibility .2s;flex-shrink:0;}}
body.side-closed header{{margin-left:-256px;visibility:hidden;}}
body.side-closed #side-btn{{left:10px;}}
body .map-panel .basemap-btn-group{{left:60px;}}
body:not(.side-closed) .map-panel .basemap-btn-group{{left:60px;}}
body .damage-panel{{padding-top:60px;}}
#side-dim{{display:none;}}
#side-legend .stat-bar .sb-head{{display:none;}}
#side-legend .stat-bar.collapsed .legend-row{{display:flex;}}
#side-legend .stat-bar.collapsed .sb-info{{display:block;}}
@media (max-width:700px){{
 body header{{position:fixed;left:0;top:0;bottom:0;height:auto;width:256px;z-index:1550;padding:16px 12px;row-gap:14px;}}
 body.side-closed header{{margin-left:0;transform:translateX(-100%);}}
 body header .tab-bar-inline{{order:0;width:100%;}}
 body header .tab-btn{{flex:none;text-align:left;font-size:13.5px;padding:11px 12px;}}
 body header .tab-sub{{display:inline;font-size:11px;margin:0;}}
 body header .meta{{order:9;width:auto;font-size:11px;}}
 #side-btn{{left:8px;top:7px;}}
 body:not(.side-closed) #side-btn{{left:264px;}}
 body:not(.side-closed) #side-dim{{display:block;position:fixed;inset:0;background:#0008;z-index:1500;}}
 body .map-panel,body .damage-panel{{width:100%;height:100vh;height:100dvh;}}
 body .map-panel .basemap-btn-group{{left:54px;top:7px;}}
 body .map-action-controls{{flex-direction:column;top:56px;right:8px;}}
 body .damage-panel{{padding:56px 10px 10px;}}
 body .damage-box{{min-width:0;padding:12px;}}
}}
</style>
<style>
/* 손잡이형 메뉴 버튼 + 지도 위에 겹쳐 열리는 메뉴 */
body header{{position:fixed;left:0;top:0;bottom:0;height:auto;z-index:1550;}}
body.side-closed header{{margin-left:0;transform:translateX(-100%);}}
body .map-panel,body .damage-panel{{width:100%;}}
body #side-btn,body:not(.side-closed) #side-btn,body.side-closed #side-btn{{top:50%;transform:translateY(-50%);width:20px;height:64px;padding:0;border-radius:0 12px 12px 0;border-left:0;background:#3a3a3a;}}
body #side-btn,body:not(.side-closed) #side-btn{{left:256px;}}
body.side-closed #side-btn{{left:0;}}
body #side-btn svg{{width:16px;height:16px;transition:transform .2s;}}
body.side-closed #side-btn svg{{transform:rotate(180deg);}}
body .map-panel .basemap-btn-group,body:not(.side-closed) .map-panel .basemap-btn-group{{left:10px;top:10px;}}
body .map-panel .basemap-btn-group,body .farm-search,body .farm-gps,body .no-coord-box,body .contour-traffic-badge{{transition:margin-left .2s;}}
@media (min-width:701px){{
 body:not(.side-closed) .map-panel .basemap-btn-group,body:not(.side-closed) .farm-search,body:not(.side-closed) .farm-gps,body:not(.side-closed) .no-coord-box,body:not(.side-closed) .contour-traffic-badge{{margin-left:256px;}}
 body .damage-panel{{padding:24px 24px 24px 32px;}}
 body:not(.side-closed) .damage-panel{{padding-left:280px;}}
}}
@media (max-width:700px){{
 body .damage-panel{{padding:10px 10px 10px 24px;}}
}}
</style>
<style>
@font-face{{font-family:'KakaoSmall';src:url('https://cdn.jsdelivr.net/gh/kakao/kakao-font@a1786bb0b7b21a8273e42fdd94d94eed09b34fce/Kakao-Small-Sans/fonts/KakaoSmallSans-Light.ttf') format('truetype');font-weight:100 300;font-display:swap;}}
@font-face{{font-family:'KakaoSmall';src:url('https://cdn.jsdelivr.net/gh/kakao/kakao-font@a1786bb0b7b21a8273e42fdd94d94eed09b34fce/Kakao-Small-Sans/fonts/KakaoSmallSans-Regular.ttf') format('truetype');font-weight:400 500;font-display:swap;}}
@font-face{{font-family:'KakaoSmall';src:url('https://cdn.jsdelivr.net/gh/kakao/kakao-font@a1786bb0b7b21a8273e42fdd94d94eed09b34fce/Kakao-Small-Sans/fonts/KakaoSmallSans-Bold.ttf') format('truetype');font-weight:600 900;font-display:swap;}}
@font-face{{font-family:'KakaoBig';src:url('https://cdn.jsdelivr.net/gh/kakao/kakao-font@a1786bb0b7b21a8273e42fdd94d94eed09b34fce/Kakao-Big-Sans/fonts/KakaoBigSans-Bold.ttf') format('truetype');font-weight:600 700;font-display:swap;}}
@font-face{{font-family:'KakaoBig';src:url('https://cdn.jsdelivr.net/gh/kakao/kakao-font@a1786bb0b7b21a8273e42fdd94d94eed09b34fce/Kakao-Big-Sans/fonts/KakaoBigSans-ExtraBold.ttf') format('truetype');font-weight:800 900;font-display:swap;}}
body,body *{{font-family:'KakaoSmall','Malgun Gothic',sans-serif!important;}}
.side-title,.card-header h3,.card-header h3 *{{font-family:'KakaoBig','Malgun Gothic',sans-serif!important;}}
</style>
<style>
/* ── 저수온 범례: '최저 수온' 아래 최저수온 20개 지점 목록 ── */
.low-rank{{margin-top:6px;border-top:1px solid #ffffff1a;padding-top:6px;}}
.lr-head{{font-size:11px;color:#9e9e9e;line-height:1.6;margin-bottom:2px;}}
.lr-list{{display:flex;flex-direction:column;gap:1px;margin:0 -6px;max-height:330px;overflow-y:auto;scrollbar-width:thin;scrollbar-color:#525252 transparent;}}
.lr-item{{display:flex;align-items:center;gap:7px;width:100%;box-sizing:border-box;padding:4px 6px;margin:0;border:0;border-radius:6px;background:transparent;color:#fff;font-size:12px;line-height:1.5;text-align:left;cursor:pointer;}}
.lr-item:hover{{background:#ffffff12;}}
.lr-item.active{{background:#f1f1f1;color:#1b1b1b;}}
.lr-item.active .lr-no{{color:#525252;}}
.lr-no{{color:#9e9e9e;font-size:11px;min-width:16px;text-align:right;flex-shrink:0;}}
.lr-dot{{width:9px;height:9px;border-radius:50%;flex-shrink:0;}}
.lr-name{{flex:1;min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;}}
.lr-t{{font-weight:700;flex-shrink:0;}}
#side-legend .stat-bar{{white-space:normal;}}
/* ── 수산재해현황: 타이틀 전환 버튼 + 위젯 다운로드 ── */
.fd-title{{position:relative;order:-2;}}
.fd-title-btn{{display:flex;align-items:center;gap:4px;width:100%;padding:6px 10px!important;margin:0;border:0;border-radius:10px;background:transparent;color:#fff;cursor:pointer;text-align:left;}}
.fd-title-btn:hover,.fd-title-btn[aria-expanded="true"]{{background:#262626;}}
.fd-title-btn svg{{width:18px;height:18px;flex:none;fill:none;stroke:#9e9e9e;stroke-width:2;stroke-linecap:round;stroke-linejoin:round;transition:transform .15s;}}
.fd-title-btn[aria-expanded="true"] svg{{transform:rotate(180deg);}}
.fd-menu{{position:absolute;left:0;right:0;top:calc(100% + 4px);z-index:20;background:#262626;border:1px solid #ffffff1a;border-radius:12px;padding:4px;box-shadow:0 8px 24px #0008;}}
.fd-menu[hidden]{{display:none;}}
.fd-menu button{{display:block;width:100%;padding:10px 12px;border:0;border-radius:8px;background:transparent;color:#d4d4d4;font-size:13.5px;text-align:left;cursor:pointer;}}
.fd-menu button:hover{{background:#303030;color:#fff;}}
.fd-menu button[aria-current="page"]{{background:#f1f1f1;color:#1b1b1b;font-weight:700;}}
.dl-btn{{display:flex!important;justify-content:space-between;align-items:center;margin-top:6px;padding:11px 12px;border:1px solid #ffffff1a;border-radius:10px;color:#d4d4d4;font-size:13.5px;text-decoration:none;}}
.dl-btn:hover{{background:#262626;color:#fff;}}
.dl-btn span:first-child{{display:flex;align-items:center;gap:6px;}}
.dl-btn svg{{width:16px;height:16px;fill:none;stroke:currentColor;stroke-width:2;stroke-linecap:round;stroke-linejoin:round;}}
.dl-btn .tab-sub{{font-size:11px;color:#9e9e9e;}}
</style>
</head>
<body class="mode-{DEFAULT_MODE}">
<header>
  <div class="tab-bar-inline">
    <button class="tab-btn active" onclick="switchTab(0)">금일수온 <span class="tab-sub">00~13시 평균</span></button>
    <button class="tab-btn" onclick="switchTab(1)">최근관측수온 <span class="tab-sub">{latest_obs_time} 기준</span></button>
    <button class="tab-btn" onclick="switchTab(2)">피해현황</button>
    <a class="dl-btn side-only" href="download/suon.apk" download="suon.apk" title="모바일용·전자칠판용 위젯이 함께 들어 있어요"><span><svg viewBox="0 0 24 24" aria-hidden="true"><path d="M12 4v11m0 0l-4.5-4.5M12 15l4.5-4.5M5 19h14"/></svg>위젯 다운로드</span><span class="tab-sub">안드로이드 전용</span></a>
  </div>
  <div class="hdr-right">
    <div class="meta" id="hdr-meta">{TODAY} · {generated_at[:5]} &nbsp;|&nbsp; 수신 <b>{recv_cnt}</b>/{total_cnt}</div>
    <div class="temp-mode-toggle" role="group" aria-label="수온 구분">
      <button type="button" class="temp-mode-btn{' active' if DEFAULT_MODE == 'low' else ''}" data-mode="low" onclick="setTempMode('low')">저수온</button>
      <button type="button" class="temp-mode-btn{' active' if DEFAULT_MODE == 'high' else ''}" data-mode="high" onclick="setTempMode('high')">고수온</button>
    </div>
  </div>
</header>

<div class="map-panel active" id="panel-0">
  <div id="map0" style="width:100%;height:100%;"></div>
  <div class="basemap-btn-group" id="basemap-btns-0" aria-label="배경지도 선택">
    <button type="button" class="basemap-btn" data-mode="night" onclick="setBasemap(0,'night')">흑색지도</button>
    <button type="button" class="basemap-btn" data-mode="white" onclick="setBasemap(0,'white')">백색지도</button>
    <button type="button" class="basemap-btn" data-mode="satellite" onclick="setBasemap(0,'satellite')">영상지도</button>
  </div>
  <div class="stat-bar hi-only" id="sb0">
    <div class="sb-head" onclick="toggleSb(this)">범례 <span class="sb-caret">▾</span></div>
    <div class="legend-row"><div class="legend-dot" style="background:#e63946;border-color:#ff8fa3"></div> 28.0°C 이상&nbsp;<span class="val lcnt">{hb28}개소</span></div>
    <div class="legend-row"><div class="legend-dot" style="background:#e07020;border-color:#ffb74d"></div> 27.0 ~ 27.9°C&nbsp;<span class="val lcnt">{hb27}개소</span></div>
    <div class="legend-row"><div class="legend-dot" style="background:#e6b800;border-color:#ffd166"></div> 25.0 ~ 26.9°C&nbsp;<span class="val lcnt">{hb25}개소</span></div>
    <div class="legend-row"><div class="legend-dot" style="background:#2d9e2d;border-color:#7ed87e"></div> 24.0 ~ 24.9°C&nbsp;<span class="val lcnt">{hb24}개소</span></div>
    <div class="legend-row"><div class="legend-dot" style="background:#7a8a9a;border-color:#aab4be"></div> 23.9°C 이하&nbsp;<span class="val lcnt">{hb23}개소</span></div>
    <div class="sb-info"><span class="lbl">최고 수온</span>&nbsp;<span class="val">{global_max}°C</span></div>
  </div>
  <div class="stat-bar lo-only" id="sb0-low">
    <div class="sb-head" onclick="toggleSb(this)">범례 <span class="sb-caret">▾</span></div>
    <div class="legend-row"><div class="legend-dot" style="background:#a63cff;border-color:#d9a6ff"></div> 4.0°C 이하&nbsp;<span class="val lcnt">{lb5_cnt}개소</span></div>
    <div class="legend-row"><div class="legend-dot" style="background:#2f6bff;border-color:#8ec0ff"></div> 4.1 ~ 7.0°C&nbsp;<span class="val lcnt">{lb7_cnt}개소</span></div>
    <div class="legend-row"><div class="legend-dot" style="background:#3fd0e6;border-color:#a8f0fa"></div> 7.1 ~ 8.0°C&nbsp;<span class="val lcnt">{lb10_cnt}개소</span></div>
    <div class="legend-row"><div class="legend-dot" style="background:#7a8a9a;border-color:#aab4be"></div> 8.1°C 이상&nbsp;<span class="val lcnt">{lbover_cnt}개소</span></div>
    <div class="sb-info"><span class="lbl">최저 수온</span>&nbsp;<span class="val">{min_temp}°C</span><div class="low-rank" id="low-rank-0"></div></div>
  </div>
  {nc_avg_html}
  <div class="map-action-controls" aria-label="지도 제어">
    <button class="water-info-toggle" id="water-info-toggle" type="button" aria-label="수온 마커 표시 온오프" title="수온 표시 온/오프">수온</button>
    <button class="farm-toggle" id="farm-toggle" type="button" aria-label="양식장 표시" title="양식장 표시">양식장</button>
    <button class="contour-toggle wrn-toggle" id="wrn-toggle" type="button" aria-label="특보 해역 표시" title="특보 해역 표시" aria-pressed="false">특보<sup class="tg-ref">참고</sup></button>
    <button class="special-toggle" id="special-toggle" type="button" aria-label="특이지점 표시" title="특이지점 표시 (고수온 3일 연속 28℃ 이상 · 저수온 3일 연속 4℃ 이하 / 인접 관측소와 5℃ 이상 차이)">특이지점</button>
  </div>
  <div class="wrn-lg" id="wrn-lg" aria-live="polite"></div>
  <div class="special-legend-hint" id="special-legend-hint">
    <div class="legend-row hi-only"><div class="legend-dot" style="background:#ff0000"></div> 3일 연속 28℃ 이상</div>
    <div class="legend-row lo-only"><div class="legend-dot" style="background:#a63cff"></div> 3일 연속 4℃ 이하</div>
    <div class="legend-row"><div class="legend-dot" style="background:#0019F4"></div> 인접 관측소와 5℃↑ 차이</div>
    <div class="legend-row"><div class="legend-dot" style="background:#8a8a8a"></div> 특이사항 없음</div>
  </div>
  <div class="farm-search" id="farm-search" role="search">
    <div class="farm-search-row">
      <input id="farm-search-input" type="text" placeholder="양식번호 입력" autocomplete="off" aria-label="양식번호 입력">
      <button id="farm-search-button" type="button">검색</button>
    </div>
    <div class="farm-search-results" id="farm-search-results"></div>
  </div>
  <button class="farm-gps" id="farm-gps" type="button" aria-label="내 위치 표시" title="내 위치 표시">
    <svg viewBox="0 0 24 24" aria-hidden="true"><circle cx="12" cy="12" r="3.5"></circle><path d="M12 2v4M12 18v4M2 12h4M18 12h4"></path></svg>
  </button>
</div>

<div class="map-panel" id="panel-1">
  <div id="map1" style="width:100%;height:100%;"></div>
  <div class="basemap-btn-group" id="basemap-btns-1" aria-label="배경지도 선택">
    <button type="button" class="basemap-btn" data-mode="night" onclick="setBasemap(1,'night')">흑색지도</button>
    <button type="button" class="basemap-btn" data-mode="white" onclick="setBasemap(1,'white')">백색지도</button>
    <button type="button" class="basemap-btn" data-mode="satellite" onclick="setBasemap(1,'satellite')">영상지도</button>
  </div>
  <div class="map-action-controls" aria-label="지도 제어">
    <button class="farm-toggle" id="farm-toggle-1" type="button" aria-label="양식장 표시" title="양식장 표시" aria-pressed="false">양식장</button>
    <button class="contour-toggle wrn-toggle" id="wrn-toggle-1" type="button" aria-label="특보 해역도 표시" title="특보 해역도 표시" aria-pressed="false">해역도</button>
  </div>
  <div class="wrn-lg" id="wrn-lg-1" aria-live="polite"></div>
  <div class="stat-bar hi-only" id="sb1">
    <div class="sb-head" onclick="toggleSb(this)">범례 <span class="sb-caret">▾</span></div>
    <div class="legend-row"><div class="legend-dot" style="background:#e63946;border-color:#ff8fa3"></div> 28.0°C 이상&nbsp;<span class="val lcnt">{lhb28}개소</span></div>
    <div class="legend-row"><div class="legend-dot" style="background:#e07020;border-color:#ffb74d"></div> 27.0 ~ 27.9°C&nbsp;<span class="val lcnt">{lhb27}개소</span></div>
    <div class="legend-row"><div class="legend-dot" style="background:#e6b800;border-color:#ffd166"></div> 25.0 ~ 26.9°C&nbsp;<span class="val lcnt">{lhb25}개소</span></div>
    <div class="legend-row"><div class="legend-dot" style="background:#7a8a9a;border-color:#aab4be"></div> 24.9°C 이하&nbsp;<span class="val lcnt">{lhb_low}개소</span></div>
    <div class="sb-info"><span class="lbl">최고 수온</span>&nbsp;<span class="val">{last_max}°C</span></div>
  </div>
  <div class="stat-bar lo-only" id="sb1-low">
    <div class="sb-head" onclick="toggleSb(this)">범례 <span class="sb-caret">▾</span></div>
    <div class="legend-row"><div class="legend-dot" style="background:#a63cff;border-color:#d9a6ff"></div> 4.0°C 이하&nbsp;<span class="val lcnt">{llb5_cnt}개소</span></div>
    <div class="legend-row"><div class="legend-dot" style="background:#2f6bff;border-color:#8ec0ff"></div> 4.1 ~ 7.0°C&nbsp;<span class="val lcnt">{llb7_cnt}개소</span></div>
    <div class="legend-row"><div class="legend-dot" style="background:#3fd0e6;border-color:#a8f0fa"></div> 7.1 ~ 8.0°C&nbsp;<span class="val lcnt">{llb10_cnt}개소</span></div>
    <div class="legend-row"><div class="legend-dot" style="background:#7a8a9a;border-color:#aab4be"></div> 8.1°C 이상&nbsp;<span class="val lcnt">{llbover_cnt}개소</span></div>
    <div class="sb-info"><span class="lbl">최저 수온</span>&nbsp;<span class="val">{last_min}°C</span><div class="low-rank" id="low-rank-1"></div></div>
  </div>
  {nc_last_html}
</div>

<div class="damage-panel" id="panel-2">
  <!-- 1행 좌측: 특보 발표 현황 (해역도) -->
  <div class="damage-box top-card hi-only">
    <div class="card-header">
      <h3>2026년 고수온 특보 발표 현황</h3>
    </div>
    <div class="map-box-inner">
      <img src="{img_src}" alt="고수온 특보 해역도">
    </div>
  </div>

  <!-- 1행 우측: 위기경보 추이 -->
  <div class="damage-box top-card hi-only">
    <div class="card-header">
      <h3>2026년 고수온 위기경보 추이</h3>
    </div>
    <div class="table-box-inner">
      <div class="table-scroll">
        <table class="custom-table">
          <thead>
            <tr>
              <th style="width:18%;">위기경보</th>
              <th style="width:14%;">날짜</th>
              <th style="width:17%;">미발표</th>
              <th style="width:17%;">예비특보</th>
              <th style="width:17%;">주의보</th>
              <th style="width:17%;">경보</th>
            </tr>
          </thead>
          <tbody>
            <tr>
              <td><span class="alert-badge alert-관심">관심</span></td>
              <td><b>05.15</b></td>
              <td><span class="val-none">35</span></td>
              <td><span class="val-none">0</span></td>
              <td><span class="val-none">0</span></td>
              <td><span class="val-none">0</span></td>
            </tr>
            <tr>
              <td><span class="alert-badge alert-주의">주의</span></td>
              <td><b>07.14</b></td>
              <td><span class="val-none">14</span></td>
              <td><span class="val-pre">21</span></td>
              <td><span class="val-none">0</span></td>
              <td><span class="val-none">0</span></td>
            </tr>
            <tr>
              <td><span class="alert-badge alert-주의">주의</span></td>
              <td><b>07.16</b></td>
              <td><span class="val-none">10</span></td>
              <td><span class="val-pre">22</span></td>
              <td><span class="val-adv">3</span></td>
              <td><span class="val-none">0</span></td>
            </tr>
            <tr>
              <td><span class="alert-badge alert-경계">경계</span></td>
              <td><b>07.21</b></td>
              <td><span class="val-none">10</span></td>
              <td><span class="val-pre">17</span></td>
              <td><span class="val-adv">8</span></td>
              <td><span class="val-none">0</span></td>
            </tr>
            <tr>
              <td><span class="alert-badge alert-경계">경계</span></td>
              <td><b>07.27</b></td>
              <td><span class="val-none">10</span></td>
              <td><span class="val-pre">11</span></td>
              <td><span class="val-adv">8</span></td>
              <td><span class="val-warn">6</span></td>
            </tr>
            <tr>
              <td><span class="alert-badge alert-심각1">심각1</span></td>
              <td><b>07.30</b></td>
              <td><span class="val-none">4</span></td>
              <td><span class="val-pre">7</span></td>
              <td><span class="val-adv">18</span></td>
              <td><span class="val-warn">6</span></td>
            </tr>
           <tr>
              <td><span class="alert-badge alert-심각1">심각1</span></td>
              <td><b>08.03</b></td>
              <td><span class="val-none">4</span></td>
              <td><span class="val-pre">4</span></td>
              <td><span class="val-adv">10</span></td>
              <td><span class="val-warn">17</span></td>
            </tr>
            <!-- 08.10 일반 행으로 변경 -->
            <tr>
              <td><span class="alert-badge alert-심각1">심각1</span></td>
              <td><b>08.10</b></td>
              <td><span class="val-none">1</span></td>
              <td><span class="val-pre">3</span></td>
              <td><span class="val-adv">11</span></td>
              <td><span class="val-warn">20</span></td>
            </tr>
            <tr>
              <td><span class="alert-badge alert-심각1">심각1</span></td>
              <td><b>08.24</b></td>
              <td><span class="val-none">1</span></td>
              <td><span class="val-pre">3</span></td>
              <td><span class="val-adv">4</span></td>
              <td><span class="val-warn">27</span></td>
            </tr>
            <tr>
              <td><span class="alert-badge alert-심각1">심각1</span></td>
              <td><b>09.08</b></td>
              <td><span class="val-none">1</span></td>
              <td><span class="val-pre">4</span></td>
              <td><span class="val-adv">5</span></td>
              <td><span class="val-warn">25</span></td>
            </tr>
            <tr>
              <td><span class="alert-badge alert-심각1">심각1</span></td>
              <td><b>09.11</b></td>
              <td><span class="val-none">1</span></td>
              <td><span class="val-pre">4</span></td>
              <td><span class="val-adv">30</span></td>
              <td><span class="val-warn">0</span></td>
            </tr>
            <tr>
              <td><span class="alert-badge alert-경계">경계</span></td>
              <td><b>09.17</b></td>
              <td><span class="val-none">1</span></td>
              <td><span class="val-pre">25</span></td>
              <td><span class="val-adv">9</span></td>
              <td><span class="val-none">0</span></td>
            </tr>
            <tr>
              <td><span class="alert-badge alert-경계">경계</span></td>
              <td><b>09.22</b></td>
              <td><span class="val-none">25</span></td>
              <td><span class="val-none">0</span></td>
              <td><span class="val-adv">10</span></td>
              <td><span class="val-none">0</span></td>
            </tr>
            <tr class="row-current row-lifted">
              <td><span class="alert-badge alert-해제">해제</span><span class="tag-now">현재</span></td>
              <td><b style="color:#c3ced8;">09.30</b></td>
              <td><span class="val-none">35</span></td>
              <td><span class="val-none">0</span></td>
              <td><span class="val-none">0</span></td>
              <td><span class="val-none">0</span></td>
            </tr>
          </tbody>
        </table>
      </div>
    </div>
  </div>

  <!-- 2행 좌측: 일자별 누계 피해 추이 -->
  <div class="damage-box hi-only">
    <div class="card-header">
      <h3>2026년 일자별 고수온 누계 피해 추이</h3>
      <span class="badge-tag">{hwpx_labels[0] if hwpx_labels else '07.29'} ~ {latest_date_str}</span>
    </div>
    <div class="chart-wrap"><canvas id="chartDaily2026"></canvas></div>
  </div>

  <!-- 2행 우측: 지역별·품종별 누계 피해액 -->
  <div class="damage-box hi-only">
    <div class="card-header">
      <h3>2026년 지역별·품종별 누계 피해액</h3>
      <span class="badge-tag">{latest_date_str} 기준 (총 {latest_total_eok:.2f}억)</span>
    </div>
    <div class="chart-wrap"><canvas id="chartRegionSpecies2026"></canvas></div>
    <div class="region-trend-hint">막대를 클릭하면 해당 지역의 일자별 피해 추이를 볼 수 있습니다</div>
  </div>

  <!-- ══ [저수온] 1~2행: 특보 해역도 · 위기경보 추이 ══ -->
  <div class="damage-box top-card lo-only">
    <div class="card-header">
      <h3>2026년 저수온 특보 발표 현황</h3>
    </div>
    <div class="map-box-inner"><img src="wrn_low_1224.png?v=1" alt="저수온 특보 해역도 (2026. 12. 24.)"></div>
  </div>

  <div class="damage-box top-card lo-only">
    <div class="card-header">
      <h3>2026년 저수온 위기경보 추이</h3>
    </div>
    <div class="table-box-inner">
      <div class="table-scroll">
        <table class="custom-table">
          <thead>
            <tr>
              <th style="width:18%;">위기경보</th>
              <th style="width:14%;">날짜</th>
              <th style="width:17%;">미발표</th>
              <th style="width:17%;">예비특보</th>
              <th style="width:17%;">주의보</th>
              <th style="width:17%;">경보</th>
            </tr>
          </thead>
          <tbody>
            <tr>
              <td><span class="alert-badge alert-관심">관심</span></td>
              <td><b>11.15</b></td>
              <td><span class="val-none">35</span></td>
              <td><span class="val-none">0</span></td>
              <td><span class="val-none">0</span></td>
              <td><span class="val-none">0</span></td>
            </tr>
            <tr class="row-current row-caution">
              <td><span class="alert-badge alert-주의">주의</span><span class="tag-now">현재</span></td>
              <td><b>12.24</b></td>
              <td><span class="val-none">21</span></td>
              <td><span class="val-lpre">14</span></td>
              <td><span class="val-none">0</span></td>
              <td><span class="val-none">0</span></td>
            </tr>
          </tbody>
        </table>
      </div>
    </div>
  </div>

  <div class="damage-box lo-only">
    <div class="card-header">
      <h3>2026년 일자별 저수온 누계 피해 추이</h3>
    </div>
    <div class="chart-wrap" style="display:flex;align-items:center;justify-content:center;"><span class="empty-note">저수온 피해 데이터 없음</span></div>
  </div>

  <div class="damage-box lo-only">
    <div class="card-header">
      <h3>2026년 지역별·품종별 저수온 누계 피해액</h3>
    </div>
    <div class="chart-wrap" style="display:flex;align-items:center;justify-content:center;"><span class="empty-note">저수온 피해 데이터 없음</span></div>
  </div>

  <!-- 3행 좌측: 연도별 고수온 피해 추이 -->
  <div class="damage-box">
    <div class="card-header">
      <h3>연도별 고수온 피해 추이 (2017~2025)</h3>
      <span class="badge-tag">역대 피해 통계</span>
    </div>
    <div class="chart-wrap"><canvas id="chartHigh"></canvas></div>
  </div>

  <!-- 3행 우측: 연도별 저수온 피해 추이 -->
  <div class="damage-box">
    <div class="card-header">
      <h3>연도별 저수온 피해 추이 (2018~2026)</h3>
      <span class="badge-tag">역대 피해 통계</span>
    </div>
    <div class="chart-wrap"><canvas id="chartLow"></canvas></div>
  </div>
</div>

<!-- 지역 클릭 시 뜨는 일자별 피해 추이 팝업 -->
<div class="region-trend-overlay" id="regionTrendOverlay" onclick="if(event.target===this) closeRegionTrend()">
  <div class="region-trend-modal">
    <div class="region-trend-head">
      <h3 id="regionTrendTitle">지역 피해 추이</h3>
      <button class="region-trend-close" onclick="closeRegionTrend()">✕</button>
    </div>
    <div class="region-trend-body">
      <div class="chart-wrap"><canvas id="chartRegionTrend"></canvas></div>
      <div id="regionTrendEmpty" class="region-trend-empty" style="display:none;">아직 이 지역의 일자별 세부 내역이 쌓이지 않았습니다. 매일 대시보드를 갱신하면 추이가 누적됩니다.</div>
    </div>
  </div>
</div>

<script>
const metaText = [
  `{TODAY} · {generated_at[:5]} &nbsp;|&nbsp; 수신 <b>{recv_cnt}</b>/{total_cnt}`,
  `{TODAY} · {generated_at[:5]} &nbsp;|&nbsp; 수신 <b>{recv_last}</b>/{total_cnt}`,
  `피해현황 대시보드 &nbsp;|&nbsp; 기준: <b>{latest_date_str}</b>`
];
const panels = document.querySelectorAll('.map-panel, .damage-panel');
const tabBtns = document.querySelectorAll('.tab-btn');
const hdrMeta = document.getElementById('hdr-meta');
let mapsInited = [false, false];
let chartsInited = false;

function switchTab(idx) {{
  panels.forEach((p,i) => p.classList.toggle('active', i===idx));
  tabBtns.forEach((b,i) => b.classList.toggle('active', i===idx));
  hdrMeta.innerHTML = metaText[idx] || metaText[0];
  document.body.style.overflow = (idx === 2) ? 'auto' : 'hidden';
  if (idx === 2) {{
    if (!chartsInited) {{ initDamageCharts(); chartsInited = true; }}
    // 현재 행(row-current)이 보이도록 테이블 스크롤 이동
    setTimeout(function() {{
      const currentRow = [...document.querySelectorAll('.row-current')].find(r => r.offsetParent);
      if (currentRow) {{
        currentRow.scrollIntoView({{ block: 'nearest', behavior: 'smooth' }});
      }}
    }}, 80);
    return;
  }}
  if (!mapsInited[idx]) {{ initMap(idx); mapsInited[idx] = true; }}
  else if (maps[idx]) {{ maps[idx].invalidateSize(); }}
}}

const maps = [null, null];

// ── 금일 수온 탭: 특이지점 레이어 ──
let specialLayerGroup = null;
let specialLayerGroupLow = null;   // 저수온 특이지점 (3일 연속 4℃ 이하)
let specialModeActive = false;
let baseLayerGroup0 = null;

function setSpecialMode(active) {{
  const map = maps[0];
  if (!map || !specialLayerGroup) return;
  specialModeActive = active;
  document.getElementById('special-toggle')?.classList.toggle('active', active);
  document.getElementById('special-toggle')?.setAttribute('aria-pressed', String(active));
  document.getElementById('special-legend-hint')?.classList.toggle('show', active);
  const sg = (tempMode === 'low' && specialLayerGroupLow) ? specialLayerGroupLow : specialLayerGroup;
  [specialLayerGroup, specialLayerGroupLow].forEach(g => {{ if (g && g !== sg && map.hasLayer(g)) map.removeLayer(g); }});
  if (active) {{
    if (baseLayerGroup0 && map.hasLayer(baseLayerGroup0)) map.removeLayer(baseLayerGroup0);
    if (!map.hasLayer(sg)) sg.addTo(map);
    if (farmLegendControl && farmLegendControl.getContainer) {{
      const c = farmLegendControl.getContainer();
      if (c) c.style.display = 'none';
    }}
  }} else {{
    if (map.hasLayer(sg)) map.removeLayer(sg);
    if (baseLayerGroup0 && waterInfoVisible && !map.hasLayer(baseLayerGroup0)) baseLayerGroup0.addTo(map);
    if (farmLegendControl && farmLegendControl.getContainer) {{
      const c = farmLegendControl.getContainer();
      if (c) c.style.display = '';
    }}
  }}
}}

// ── 금일 수온 탭: 양식장 레이어 및 검색/GPS ──
const FARM_OFFSET = {{lat:-0.0023963963963963965, lng:0.002600511929058334}};
const FARM_CATEGORY_META = {{
  fish: {{label:'어류', color:'#2e86de'}},
  shellfish: {{label:'패류', color:'#e67e22'}},
  seaweed: {{label:'해조류', color:'#27ae60'}},
  mixed: {{label:'복합/기타', color:'#8e44ad'}}
}};
let farmModeActive = false;
let farmLayer = null;
let farmRenderer = null;
let farmLegendControl = null;
let farmGpsWatchId = null;
let farmGpsState = null;
let waterInfoVisible = true;

function farmEscape(value) {{
  return String(value ?? '').replace(/[&<>"']/g, ch => ({{'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}}[ch]));
}}

function farmFormatDate(ymd) {{
  if (!ymd || String(ymd).length !== 8) return ymd || '-';
  const s = String(ymd);
  return `${{s.slice(0,4)}}.${{s.slice(4,6)}}.${{s.slice(6,8)}}`;
}}

function farmPopupHtml(properties) {{
  const p = properties || {{}};
  const meta = FARM_CATEGORY_META[p.cat] || FARM_CATEGORY_META.mixed;
  return `<div class="farm-popup-card">
    <div class="farm-popup-tag" style="background:${{meta.color}}">${{meta.label}}</div>
    <div class="farm-popup-title">${{farmEscape(p.lcns_no || '(면허번호 미상)')}}</div>
    <div class="farm-popup-row"><b>양식물:</b> ${{farmEscape(p.farm_knd || '-')}}</div>
    <div class="farm-popup-row"><b>어업종류:</b> ${{farmEscape(p.fids_knd || '-')}}${{p.fids_mthd ? ' / ' + farmEscape(p.fids_mthd) : ''}}</div>
    <div class="farm-popup-row"><b>면적:</b> ${{farmEscape(p.area ?? '-')}} ha</div>
    <div class="farm-popup-row"><b>주소:</b> ${{farmEscape(p.addr || '-')}} (${{farmEscape(p.sgg_nm || '-')}})</div>
    <div class="farm-popup-row"><b>면허기간:</b> ${{farmFormatDate(p.lcns_bgng)}} ~ ${{farmFormatDate(p.lcns_end)}}</div>
  </div>`;
}}

function ensureFarmLayer() {{
  const map = maps[0];
  const farms = window.AQUACULTURE_FARMS_GEOJSON;
  if (!map || !farms || !Array.isArray(farms.features)) {{
    window.alert('양식장 데이터를 불러오지 못했습니다. aquaculture_farms.js 파일이 수온 HTML과 같은 폴더에 있는지 확인해주세요.');
    return false;
  }}
  if (farmLayer) return true;

  const pane = map.getPane('farm-pane') || map.createPane('farm-pane');
  pane.style.zIndex = '650';
  pane.style.pointerEvents = 'auto';
  const renderer = L.canvas({{pane:'farm-pane', padding:0.3}});
  farmRenderer = renderer;
  farmLayer = L.geoJSON(farms, {{
    pane: 'farm-pane',
    renderer: renderer,
    coordsToLatLng: c => L.latLng(c[1] + FARM_OFFSET.lat, c[0] + FARM_OFFSET.lng),
    style: feature => {{
      const meta = FARM_CATEGORY_META[(feature.properties || {{}}).cat] || FARM_CATEGORY_META.mixed;
      return {{color:meta.color, weight:1.2, fillColor:meta.color, fillOpacity:0.42, renderer:renderer}};
    }},
    onEachFeature: (feature, layer) => {{
      layer.bindPopup(farmPopupHtml(feature.properties), {{className:'farm-popup', maxWidth:290}});
      layer.on('mouseover', () => layer.setStyle({{weight:3, fillOpacity:0.72}}));
      layer.on('mouseout', () => farmLayer && farmLayer.resetStyle(layer));
    }}
  }}).addTo(map);
  return true;
}}

function clearFarmLayer() {{
  const map = maps[0];
  if (farmLayer && map) map.removeLayer(farmLayer);
  if (farmRenderer && map) map.removeLayer(farmRenderer);
  const pane = map?.getPane('farm-pane');
  if (pane) {{
    pane.replaceChildren();
    pane.style.pointerEvents = 'none';
  }}
  farmLayer = null;
  farmRenderer = null;
}}

function closeFarmSearch() {{
  const results = document.getElementById('farm-search-results');
  if (results) {{ results.innerHTML = ''; results.classList.remove('show'); }}
}}

function selectFarmFeature(feature) {{
  if (!farmLayer || !maps[0]) return;
  let targetLayer = null;
  farmLayer.eachLayer(layer => {{ if (layer.feature === feature) targetLayer = layer; }});
  if (!targetLayer) return;
  const bounds = targetLayer.getBounds();
  if (bounds.isValid()) maps[0].fitBounds(bounds, {{maxZoom:14, padding:[28,28]}});
  targetLayer.bringToFront();
  window.setTimeout(() => targetLayer.openPopup(), 250);
}}

function searchFarms() {{
  const input = document.getElementById('farm-search-input');
  const results = document.getElementById('farm-search-results');
  const farms = window.AQUACULTURE_FARMS_GEOJSON;
  if (!input || !results || !farms) return;
  const query = input.value.trim().toLowerCase().replace(/\\s+/g, '');
  closeFarmSearch();
  if (!query) return;
  const matches = farms.features.filter(feature => {{
    const no = String((feature.properties || {{}}).lcns_no || '').trim().toLowerCase().replace(/\\s+/g, '');
    return no.includes(query);
  }});
  results.classList.add('show');
  if (!matches.length) {{
    results.innerHTML = '<div class="farm-search-empty">해당 양식번호를 찾을 수 없습니다.</div>';
    return;
  }}
  const shown = matches.slice(0, 50);
  const note = matches.length > shown.length ? ` · 처음 ${{shown.length}}건 표시` : '';
  results.innerHTML = `<div class="farm-search-count">검색결과 ${{matches.length}}건${{note}}</div>` + shown.map((feature, index) => {{
    const p = feature.properties || {{}};
    return `<button class="farm-search-item" type="button" data-farm-index="${{index}}"><strong>${{farmEscape(p.lcns_no || '(면허번호 미상)')}}</strong><span>${{farmEscape(p.farm_knd || '-')}} · ${{farmEscape(p.addr || p.sgg_nm || '-')}}</span></button>`;
  }}).join('');
  results.querySelectorAll('.farm-search-item').forEach(item => {{
    item.addEventListener('click', () => {{ selectFarmFeature(shown[Number(item.dataset.farmIndex)]); closeFarmSearch(); }});
  }});
}}

function stopFarmGps() {{
  if (farmGpsWatchId !== null) navigator.geolocation.clearWatch(farmGpsWatchId);
  farmGpsWatchId = null;
  if (farmGpsState && maps[0]) {{
    maps[0].removeLayer(farmGpsState.marker);
    maps[0].removeLayer(farmGpsState.circle);
  }}
  farmGpsState = null;
  document.getElementById('farm-gps')?.classList.remove('active');
}}

function toggleFarmGps() {{
  const map = maps[0];
  const button = document.getElementById('farm-gps');
  if (!map || !button) return;
  if (farmGpsWatchId !== null) {{ stopFarmGps(); return; }}
  if (!navigator.geolocation) {{ window.alert('이 브라우저에서는 위치 정보 기능을 지원하지 않습니다.'); return; }}
  if (location.protocol !== 'https:' && location.hostname !== 'localhost') {{ window.alert('위치 정보는 보안 연결(https)에서만 사용할 수 있습니다.'); return; }}
  const pane = map.getPane('farm-gps-pane') || map.createPane('farm-gps-pane');
  pane.style.zIndex = '675';
  button.classList.add('active');
  farmGpsWatchId = navigator.geolocation.watchPosition(
    position => {{
      const {{latitude, longitude, accuracy}} = position.coords;
      if (!farmGpsState) {{
        const marker = L.circleMarker([latitude, longitude], {{radius:8, weight:3, color:'#fff', fillColor:'#4a9fd8', fillOpacity:1, pane:'farm-gps-pane'}}).addTo(map);
        const circle = L.circle([latitude, longitude], {{radius:accuracy, color:'#4a9fd8', weight:1, fillColor:'#4a9fd8', fillOpacity:0.14, pane:'farm-gps-pane'}}).addTo(map);
        farmGpsState = {{marker, circle}};
        map.setView([latitude, longitude], Math.max(map.getZoom(), 14));
      }} else {{
        farmGpsState.marker.setLatLng([latitude, longitude]);
        farmGpsState.circle.setLatLng([latitude, longitude]).setRadius(accuracy);
      }}
    }},
    () => {{ window.alert('현재 위치를 가져올 수 없습니다. 브라우저의 위치 권한을 확인해주세요.'); stopFarmGps(); }},
    {{enableHighAccuracy:true, timeout:12000, maximumAge:5000}}
  );
}}

function setWaterInfo(visible) {{
  const map = maps[0];
  waterInfoVisible = visible;
  document.getElementById('water-info-toggle')?.classList.toggle('active', visible);
  document.getElementById('water-info-toggle')?.setAttribute('aria-pressed', String(visible));
  if (map && !specialModeActive && baseLayerGroup0) {{
    if (visible) {{
      if (!map.hasLayer(baseLayerGroup0)) baseLayerGroup0.addTo(map);
    }} else {{
      if (map.hasLayer(baseLayerGroup0)) map.removeLayer(baseLayerGroup0);
    }}
  }}
}}

function setFarmMode(active) {{
  const map = maps[0];
  if (!map) return;
  if (active && !ensureFarmLayer()) return;
  farmModeActive = active;
  document.getElementById('farm-toggle')?.classList.toggle('active', active);
  document.getElementById('farm-toggle')?.setAttribute('aria-pressed', String(active));
  document.querySelector('#panel-0 .no-coord-box')?.classList.toggle('farm-hidden', active);
  document.getElementById('farm-search')?.classList.toggle('visible', active);
  document.getElementById('farm-gps')?.classList.toggle('visible', active);
  if (!active) {{ clearFarmLayer(); closeFarmSearch(); stopFarmGps(); }}
  window.requestAnimationFrame(() => map.invalidateSize());
}}

// ── 등심선(수심 컨투어) 레이어 ──
// 공공데이터포털: 해양수산부 국립해양조사원_자연과학용 수심정보 조회
// 참고: 이 API는 브라우저(클라이언트)에서 직접 호출합니다. CORS를 허용하지 않는 API라면
//       "수심 API 호출에 실패했습니다" 메시지가 뜨며, 이 경우 서버 프록시가 필요합니다.
const CONTOUR_CFG = {{
  endpoint: 'https://apis.data.go.kr/1192136/waterDepth/GetWaterDepthApiService',
  serviceKey: 'cWn1z1ggbFkIDR7Qv9J%2BPWO%2BX1Te5bavHH36QbpzU%2B0Min5AW8EAWMCmKa79wyzoMeaiSYUqloa7zDPqq7aTLQ%3D%3D',
  numOfRows: 300,
  tilesPerSide: 5,  // 화면을 5x5 타일로 나눠 각 타일에서 병렬 수집 (전역 위도 정렬 데이터의 편향 방지)
  maxPoints: 6000,  // 서버에서 받아올 최대 지점 수
  maxLabels: 550,   // 실제로 화면에 숫자로 표시할 최대 개수 (가독성을 위한 상한)
  labelMinPx: 30,    // 숫자 라벨 간 최소 픽셀 간격 (겹침 방지)
  minZoom: 10,       // 이 줌 미만이면 지도를 더 확대하라고 안내
  moveDebounceMs: 700,    // 지도 이동 후 갱신까지 대기 시간
  minRefreshGapMs: 0,     // 직전 갱신 후 최소 대기 시간 (0 = 제한 없음, 기존 방식)
  dailyQuota: 10000       // 참고용: 공공데이터포털에 명시된 일일 트래픽 한도 (자동 조회 불가, 수동 입력값)
}};
// 응답 필드명이 문서와 다를 경우 이 배열에 실제 필드명을 추가하면 됩니다.
// (브라우저 콘솔에 "[등심선] 원본 응답 샘플" 로그로 실제 필드명을 확인할 수 있습니다)
const CONTOUR_FIELD_CANDIDATES = {{
  lat: ['lat', 'la', 'y', 'ycrd', 'LAT', 'Y'],
  lon: ['lot', 'lon', 'lo', 'x', 'xcrd', 'LOT', 'LON', 'X'],
  depth: ['dpwt', 'depth', 'dpth', 'val', 'value', 'waterDepth', 'DEPTH', 'VAL', 'DPWT']
}};
let contourActive = false;
let contourLayerGroup = null;
let contourFetchToken = 0;
let contourMoveTimer = null;

function contourPick(obj, candidates) {{
  for (const key of candidates) {{
    if (obj[key] !== undefined && obj[key] !== null && obj[key] !== '') return obj[key];
  }}
  return undefined;
}}

// ── 로컬 API 호출량 카운터 ──
// 공공데이터포털은 API 응답으로 잔여 트래픽을 알려주지 않습니다(마이페이지에서만 확인 가능).
// 대신 이 브라우저에서 이 페이지로 호출한 횟수를 매일 자정 기준으로 직접 세어 "추정치"로 보여줍니다.
// 다른 브라우저/기기/계정에서 같은 키를 함께 쓰면 실제 값과 어긋날 수 있습니다.
function contourTrafficDateKey() {{
  const d = new Date();
  return 'contourApiCalls_' + d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0');
}}
function contourTrafficGet() {{
  try {{
    return parseInt(localStorage.getItem(contourTrafficDateKey()), 10) || 0;
  }} catch (e) {{ return 0; }}
}}
function contourTrafficAdd(n) {{
  try {{
    const key = contourTrafficDateKey();
    const next = contourTrafficGet() + n;
    localStorage.setItem(key, String(next));
    return next;
  }} catch (e) {{ return null; }}
}}
function contourUpdateTrafficBadge() {{
  let badge = document.getElementById('contour-traffic-badge');
  if (!badge) {{
    badge = document.createElement('div');
    badge.id = 'contour-traffic-badge';
    badge.className = 'contour-traffic-badge';
    document.getElementById('panel-0').appendChild(badge);
  }}
  const used = contourTrafficGet();
  const quota = CONTOUR_CFG.dailyQuota;
  const remain = Math.max(0, quota - used);
  badge.textContent = `오늘 수심 API 사용(추정): ${{used.toLocaleString()}} / ${{quota.toLocaleString()}} · 남음 ${{remain.toLocaleString()}}`;
  badge.style.display = contourActive ? 'block' : 'none';
}}

function contourShowMessage(msg, isError) {{
  let box = document.getElementById('contour-msg');
  if (!box) {{
    box = document.createElement('div');
    box.id = 'contour-msg';
    box.className = 'contour-msg';
    document.getElementById('panel-0').appendChild(box);
  }}
  box.style.borderColor = isError ? '#e63946' : '#2a4a70';
  box.style.color = isError ? '#ffb3ba' : '#e8f4f8';
  box.textContent = msg;
  box.style.display = 'block';
  clearTimeout(box._t);
  box._t = setTimeout(() => {{ box.style.display = 'none'; }}, isError ? 6000 : 2600);
}}

async function contourFetchTile(t, tileIdx) {{
  const url = `${{CONTOUR_CFG.endpoint}}?serviceKey=${{CONTOUR_CFG.serviceKey}}&type=json&ymin=${{t.ymin}}&ymax=${{t.ymax}}&xmin=${{t.xmin}}&xmax=${{t.xmax}}&pageNo=1&numOfRows=${{CONTOUR_CFG.numOfRows}}`;
  let res;
  try {{
    res = await fetch(url);
  }} catch (e) {{
    throw new Error('NETWORK');
  }}
  if (!res.ok) throw new Error('HTTP_' + res.status);
  const data = await res.json();
  if (tileIdx === 0) console.log('[등심선] 원본 응답 샘플(필드명 확인용):', data);
  const body = (data && data.response && data.response.body) || data.body || data;
  let items = (body && body.items && (body.items.item || body.items)) || (body && body.item) || [];
  if (!Array.isArray(items)) items = items ? [items] : [];
  return items;
}}

async function contourFetchPoints(bounds) {{
  // 데이터가 위도순 정렬이라 단순 페이지네이션은 화면 남쪽 끝의 얇은 띠만 반환합니다.
  // 화면을 여러 타일로 나눠 각 타일에서 병렬로 1페이지씩 가져와 고르게 분포된 샘플을 확보합니다.
  const n = CONTOUR_CFG.tilesPerSide;
  const south = bounds.getSouth(), north = bounds.getNorth();
  const west = bounds.getWest(), east = bounds.getEast();
  const dLat = (north - south) / n;
  const dLon = (east - west) / n;
  const tiles = [];
  for (let ty = 0; ty < n; ty++) {{
    for (let tx = 0; tx < n; tx++) {{
      tiles.push({{
        ymin: (south + ty * dLat).toFixed(4),
        ymax: (south + (ty + 1) * dLat).toFixed(4),
        xmin: (west + tx * dLon).toFixed(4),
        xmax: (west + (tx + 1) * dLon).toFixed(4)
      }});
    }}
  }}
  contourTrafficAdd(tiles.length);
  const results = await Promise.allSettled(tiles.map((t, idx) => contourFetchTile(t, idx)));
  const points = [];
  let httpAuthErr = false, networkErr = false, otherErrMsg = '';
  for (const r of results) {{
    if (r.status === 'fulfilled') {{
      for (const it of r.value) {{
        const lat = parseFloat(contourPick(it, CONTOUR_FIELD_CANDIDATES.lat));
        const lon = parseFloat(contourPick(it, CONTOUR_FIELD_CANDIDATES.lon));
        const depth = parseFloat(contourPick(it, CONTOUR_FIELD_CANDIDATES.depth));
        if (Number.isFinite(lat) && Number.isFinite(lon) && Number.isFinite(depth)) {{
          points.push({{ lat, lon, depth }});
        }}
      }}
    }} else {{
      const msg = String(r.reason && r.reason.message || '');
      if (msg === 'HTTP_401' || msg === 'HTTP_403') httpAuthErr = true;
      else if (msg === 'NETWORK') networkErr = true;
      else otherErrMsg = msg;
    }}
  }}
  if (!points.length) {{
    if (httpAuthErr) throw new Error('HTTP_401');
    if (networkErr) throw new Error('NETWORK');
    if (otherErrMsg) throw new Error(otherErrMsg);
  }}
  return points;
}}

function contourSubsample(points, maxN) {{
  if (points.length <= maxN) return points;
  const step = points.length / maxN;
  const out = [];
  for (let i = 0; i < maxN; i++) out.push(points[Math.floor(i * step)]);
  return out;
}}

function contourDeclutter(map, points, minPx, maxN) {{
  const kept = [];
  const keptPx = [];
  for (let i = 0; i < points.length && kept.length < maxN; i++) {{
    const p = points[i];
    const px = map.latLngToContainerPoint([p.lat, p.lon]);
    let ok = true;
    for (let k = 0; k < keptPx.length; k++) {{
      const dx = keptPx[k].x - px.x, dy = keptPx[k].y - px.y;
      if (dx * dx + dy * dy < minPx * minPx) {{ ok = false; break; }}
    }}
    if (ok) {{ kept.push(p); keptPx.push(px); }}
  }}
  return kept;
}}

function contourColorForDepth(depth, min, max) {{
  const palette = ['#bfe6ff', '#8fd0f2', '#5fb3e0', '#3d93cc', '#2a72ad', '#1c5488', '#123c66'];
  if (!(max > min)) return palette[0];
  const t = Math.min(1, Math.max(0, (depth - min) / (max - min)));
  return palette[Math.round(t * (palette.length - 1))];
}}

function contourClearLayer() {{
  const map = maps[0];
  if (contourLayerGroup && map) map.removeLayer(contourLayerGroup);
  contourLayerGroup = null;
  if (map) map.off('moveend', contourOnMoveEnd);
  const box = document.getElementById('contour-msg');
  if (box) box.style.display = 'none';
  const badge = document.getElementById('contour-traffic-badge');
  if (badge) badge.style.display = 'none';
}}

function contourOnMoveEnd() {{
  if (!contourActive) return;
  clearTimeout(contourMoveTimer);
  contourMoveTimer = setTimeout(() => {{ contourRefresh(); }}, CONTOUR_CFG.moveDebounceMs);
}}

async function contourRefresh() {{
  const map = maps[0];
  if (!map) return;
  if (map.getZoom() < CONTOUR_CFG.minZoom) {{
    contourShowMessage('수심 숫자를 표시하려면 지도를 더 확대해주세요 (줌 ' + CONTOUR_CFG.minZoom + ' 이상).', true);
    contourClearLayer();
    return;
  }}
  const myToken = ++contourFetchToken;
  contourShowMessage('수심 데이터를 불러오는 중...', false);
  let points;
  try {{
    points = await contourFetchPoints(map.getBounds());
  }} catch (e) {{
    if (myToken !== contourFetchToken) return;
    contourUpdateTrafficBadge();
    const msg = String(e && e.message || '');
    if (msg === 'HTTP_401' || msg === 'HTTP_403') {{
      contourShowMessage('API 인증키 오류입니다 (' + msg + '). 공공데이터포털 활용신청 상태를 확인해주세요.', true);
    }} else if (msg === 'NETWORK') {{
      contourShowMessage('수심 API 호출에 실패했습니다. 브라우저가 apis.data.go.kr 요청을 CORS로 차단했을 수 있습니다. (콘솔 확인)', true);
    }} else {{
      contourShowMessage('수심 데이터를 불러오지 못했습니다 (' + msg + ').', true);
    }}
    console.error('[수심] fetch 오류:', e);
    return;
  }}
  if (myToken !== contourFetchToken || !contourActive) return;
  if (!points.length) {{
    contourShowMessage('현재 영역에 수심 데이터가 없습니다.', true);
    contourClearLayer();
    return;
  }}
  points = contourSubsample(points, CONTOUR_CFG.maxPoints);
  const shown = contourDeclutter(map, points, CONTOUR_CFG.labelMinPx, CONTOUR_CFG.maxLabels);
  if (myToken !== contourFetchToken || !contourActive) return;
  if (contourLayerGroup) map.removeLayer(contourLayerGroup);
  if (!shown.length) {{
    contourShowMessage('표시할 수심 지점이 없습니다.', true);
    contourLayerGroup = null;
    return;
  }}
  let min = Infinity, max = -Infinity;
  for (const p of shown) {{ if (p.depth < min) min = p.depth; if (p.depth > max) max = p.depth; }}
  contourLayerGroup = L.layerGroup();
  shown.forEach(p => {{
    const color = contourColorForDepth(p.depth, min, max);
    const labelText = p.depth >= 100 ? Math.round(p.depth).toString() : p.depth.toFixed(1);
    const icon = L.divIcon({{
      className: 'depth-sounding-icon',
      html: `<span class="depth-sounding-label" style="color:${{color}}">${{labelText}}</span>`,
      iconSize: [0, 0],
      iconAnchor: [0, 0]
    }});
    const marker = L.marker([p.lat, p.lon], {{ icon, interactive: true, keyboard: false }});
    marker.bindTooltip(`수심 ${{p.depth.toFixed(2)}}m<br>${{p.lat.toFixed(5)}}, ${{p.lon.toFixed(5)}}`, {{ sticky: true, className: 'contour-tip' }});
    marker.addTo(contourLayerGroup);
  }});
  contourLayerGroup.addTo(map);
  contourUpdateTrafficBadge();
  contourShowMessage(`수심 숫자 표시 완료 (${{shown.length}}개 지점, ${{Math.round(min)}}~${{Math.round(max)}}m)`, false);
}}

async function setContourMode(active) {{
  const map = maps[0];
  if (!map) return;
  contourActive = active;
  document.getElementById('contour-toggle')?.classList.toggle('active', active);
  document.getElementById('contour-toggle')?.setAttribute('aria-pressed', String(active));
  if (!active) {{
    contourClearLayer();
    return;
  }}
  map.off('moveend', contourOnMoveEnd);
  map.on('moveend', contourOnMoveEnd);
  contourUpdateTrafficBadge();
  await contourRefresh();
}}

function initFarmTools(map, legendControl) {{
  farmLegendControl = legendControl;
  const waterToggle = document.getElementById('water-info-toggle');
  const toggle = document.getElementById('farm-toggle');
  const input = document.getElementById('farm-search-input');
  const searchButton = document.getElementById('farm-search-button');
  const gpsButton = document.getElementById('farm-gps');
  if (waterToggle && !waterToggle.dataset.bound) {{
    waterToggle.dataset.bound = 'true';
    waterToggle.setAttribute('aria-pressed', 'false');
    waterToggle.addEventListener('click', () => setWaterInfo(!waterInfoVisible));
  }}
  if (toggle && !toggle.dataset.bound) {{
    toggle.dataset.bound = 'true';
    toggle.setAttribute('aria-pressed', 'false');
    toggle.addEventListener('click', () => setFarmMode(!farmModeActive));
  }}
  const contourToggle = document.getElementById('contour-toggle');
  if (contourToggle && !contourToggle.dataset.bound) {{
    contourToggle.dataset.bound = 'true';
    contourToggle.setAttribute('aria-pressed', 'false');
    contourToggle.addEventListener('click', () => setContourMode(!contourActive));
  }}
  const specialToggle = document.getElementById('special-toggle');
  if (specialToggle && !specialToggle.dataset.bound) {{
    specialToggle.dataset.bound = 'true';
    specialToggle.setAttribute('aria-pressed', 'false');
    specialToggle.addEventListener('click', () => setSpecialMode(!specialModeActive));
  }}
  if (searchButton && !searchButton.dataset.bound) {{
    searchButton.dataset.bound = 'true';
    searchButton.addEventListener('click', searchFarms);
  }}
  if (input && !input.dataset.bound) {{
    input.dataset.bound = 'true';
    input.addEventListener('keydown', event => {{ if (event.key === 'Enter') {{ event.preventDefault(); searchFarms(); }} }});
  }}
  if (gpsButton && !gpsButton.dataset.bound) {{
    gpsButton.dataset.bound = 'true';
    gpsButton.addEventListener('click', toggleFarmGps);
  }}
  map.on('popupopen', event => {{
    const pane = map.getPane('popupPane');
    if (pane) pane.style.zIndex = '700';
  }});
  setWaterInfo(true);
}}

// ── 배경지도(야간/백색/영상) 선택 ──
// 야간지도: 브이월드(V-World) 야간지도(midnight)
// 백색지도: 브이월드(V-World) 백지도 — 한글 지명/지형 표기
// 영상지도: 브이월드(V-World) 위성영상
const VWORLD_API_KEY = '{VWORLD_API_KEY}';
const BASEMAP_MODES = ['night', 'white', 'satellite'];
const baseTileLayers = [null, null];   // [{{night, white, satellite}}, {{night, white, satellite}}]
const basemapMode = ['night', 'night'];

function buildBaseLayers() {{
  const night = L.tileLayer('https://server.arcgisonline.com/ArcGIS/rest/services/Canvas/World_Dark_Gray_Base/MapServer/tile/{{z}}/{{y}}/{{x}}', {{attribution:'Tiles &copy; Esri &mdash; Esri, DeLorme, NAVTEQ | ', maxZoom:16}});
  const white = L.tileLayer(`https://api.vworld.kr/req/wmts/1.0.0/${{VWORLD_API_KEY}}/white/{{z}}/{{y}}/{{x}}.png`, {{attribution:'&copy; VWorld (국토교통부 국토정보플랫폼)', maxZoom:19, minZoom:6}});
  const satellite = L.tileLayer(`https://api.vworld.kr/req/wmts/1.0.0/${{VWORLD_API_KEY}}/Satellite/{{z}}/{{y}}/{{x}}.jpeg`, {{attribution:'&copy; VWorld (국토교통부 국토정보플랫폼) 위성영상', maxZoom:19, minZoom:6}});
  return {{night, white, satellite}};
}}

function updateBasemapButtons(idx) {{
  const wrap = document.getElementById('basemap-btns-' + idx);
  if (!wrap) return;
  wrap.querySelectorAll('.basemap-btn').forEach(btn => {{
    btn.classList.toggle('active', btn.dataset.mode === basemapMode[idx]);
  }});
}}

function setBasemap(idx, mode) {{
  const map = maps[idx];
  const layers = baseTileLayers[idx];
  if (!map || !layers || !BASEMAP_MODES.includes(mode)) return;
  if (VWORLD_API_KEY.includes('여기에')) {{
    window.alert('배경지도를 사용하려면 스크립트 상단의 VWORLD_API_KEY 값을 브이월드(vworld.kr)에서 발급받은 키로 교체해주세요.');
    return;
  }}
  if (basemapMode[idx] === mode) return;
  BASEMAP_MODES.forEach(m => {{
    if (m !== mode && map.hasLayer(layers[m])) map.removeLayer(layers[m]);
  }});
  if (!map.hasLayer(layers[mode])) layers[mode].addTo(map);
  basemapMode[idx] = mode;
  updateBasemapButtons(idx);
}}

// ── 저수온/고수온 모드 (기본: 5~10월 고수온, 11~4월 저수온) ──
let tempMode = '{DEFAULT_MODE}';
const tempGroups = [null, null];   // [{{high, low}}, {{high, low}}] 탭별 마커 레이어

function toggleSb(head) {{
  const box = head.parentElement;
  const collapsed = box.classList.toggle('collapsed');
  const caret = head.querySelector('.sb-caret');
  if (caret) caret.textContent = collapsed ? '▸' : '▾';
}}

function setTempMode(mode) {{
  if (mode !== 'low' && mode !== 'high') return;
  tempMode = mode;
  document.body.classList.toggle('mode-low', mode === 'low');
  document.body.classList.toggle('mode-high', mode === 'high');
  document.querySelectorAll('.temp-mode-btn').forEach(b => b.classList.toggle('active', b.dataset.mode === mode));
  if (specialModeActive) {{ setSpecialMode(false); setSpecialMode(true); }}   // 고·저수온 특이지점 바꿔 끼우기
  for (let i = 0; i < 2; i++) {{
    const m = maps[i], g = tempGroups[i];
    if (!m || !g) continue;
    ['high', 'low'].forEach(k => {{ if (m.hasLayer(g[k])) m.removeLayer(g[k]); }});
    if (i === 1 || (waterInfoVisible && !specialModeActive)) g[mode].addTo(m);
  }}
  if (tempGroups[0]) baseLayerGroup0 = tempGroups[0][mode];
  // 숨겨져 있던 차트가 다시 보일 때 크기 재계산
  setTimeout(() => {{ try {{ Object.values(Chart.instances).forEach(c => c.resize()); }} catch (e) {{}} }}, 60);
}}

function initMap(idx) {{
  const m = L.map('map'+idx, {{center:[34.9,127.5], zoom:8, zoomControl:false}});
  const baseLayers = buildBaseLayers();
  baseTileLayers[idx] = baseLayers;
  baseLayers[basemapMode[idx]].addTo(m);
  updateBasemapButtons(idx);
  maps[idx] = m;
  const layerGroup = L.layerGroup();      // 고수온 마커
  const layerGroupLow = L.layerGroup();   // 저수온 마커
  tempGroups[idx] = {{high: layerGroup, low: layerGroupLow}};
  (tempMode === 'low' ? layerGroupLow : layerGroup).addTo(m);
  if (idx === 0) {{
    {markers_avg_js}
    {markers_avg_low_js}
  }} else {{
    {markers_last_js}
    {markers_last_low_js}
  }}
  if (idx === 0) {{
    baseLayerGroup0 = tempGroups[0][tempMode];
    specialLayerGroup = L.layerGroup();
    specialLayerGroupLow = L.layerGroup();
    {special_js}
    {special_low_js}
    initFarmTools(m);
  }}
}}

initMap(0);
mapsInited[0] = true;

// ── 저수온: 하단 최저수온 20개 지점 목록 (누르면 그 지점으로 이동하고 팝업 열기) ──
const lowRankData = {json_low_rank};
function lowRankColor(t) {{ return t <= 4.0 ? '#a63cff' : t <= 7.0 ? '#2f6bff' : t <= 8.0 ? '#3fd0e6' : '#7a8a9a'; }}
function renderLowRank(idx) {{
  const box = document.getElementById('low-rank-' + idx);
  const list = lowRankData[idx] || [];
  if (!box) return;
  if (!list.length) {{ box.remove(); return; }}
  box.innerHTML = `<div class="lr-list">` +
    list.map((p, i) => `<button type="button" class="lr-item" data-i="${{i}}" title="${{farmEscape(p.sea)}}"><span class="lr-dot" style="background:${{lowRankColor(p.t)}}"></span><span class="lr-name">${{farmEscape(p.n)}}</span><span class="lr-t">${{p.t.toFixed(1)}}°C</span></button>`).join('') + '</div>';
  box.querySelectorAll('.lr-item').forEach(btn => btn.addEventListener('click', () => {{
    box.querySelectorAll('.lr-item').forEach(b => b.classList.toggle('active', b === btn));
    goLowRank(idx, list[Number(btn.dataset.i)]);
  }}));
}}
function goLowRank(idx, p) {{
  const map = maps[idx];
  if (!map || !p) return;
  if (idx === 0 && specialModeActive) setSpecialMode(false);
  if (idx === 0 && !waterInfoVisible) setWaterInfo(true);
  map.closePopup();
  // 휴대폰에서는 메뉴가 지도를 덮으므로 메뉴를 닫고 이동
  if (matchMedia('(max-width:700px)').matches && !document.body.classList.contains('side-closed')) document.getElementById('side-btn')?.click();
  map.flyTo([p.lat, p.lng], Math.max(map.getZoom(), 11), {{ duration: 0.8 }});
  const group = tempGroups[idx] && tempGroups[idx].low;
  setTimeout(() => {{
    if (!group) return;
    group.eachLayer(layer => {{
      const ll = layer.getLatLng && layer.getLatLng();
      if (ll && Math.abs(ll.lat - p.lat) < 1e-6 && Math.abs(ll.lng - p.lng) < 1e-6) layer.openPopup();
    }});
  }}, 900);
}}
renderLowRank(0);
renderLowRank(1);

const dailyData2026 = {{ labels: {json_daily_labels}, damageEok: {json_daily_damage}, deadFishK: {json_daily_fish} }};
const regionSpeciesData2026 = {{ regions: {json_regs}, datasets: {json_stacked_datasets}, qty: {json_region_qty} }};
const speciesUnits2026 = {json_species_units};
const regionTrendData2026 = {json_region_trend};
const speciesColors2026 = {json_species_colors};
const histDamageData = {{
  "고수온": {{"years": [2017, 2018, 2019, 2020, 2021, 2022, 2023, 2024, 2025], "damage": [78.8, 604.6, 9.7, 2.0, 292.3, 9.6, 438.3, 1430.2, 177.0], "duration": [32, 43, 22, 22, 43, 64, 57, 71, 85], "period": ["17.07.31~17.08.31", "18.07.24~18.09.04", "19.08.08~19.08.29", "20.08.14~20.09.04", "21.07.15~21.08.26", "22.07.06~22.09.07", "23.07.28~23.09.22", "24.07.24~24.10.02", "25.07.09~25.10.01"]}},
  "저수온": {{"years": [2018, 2019, 2020, 2021, 2022, 2023, 2024, 2025, 2026], "damage": [103.4, 0.0, 0.0, 0.0, 0.0, 48.1, 0.0, 110.0, 0.0], "duration": [84, 62, 19, 65, 74, 79, 62, 65, 57], "period": ["17.12.14~18.03.07", "18.12.28~19.02.27", "20.02.06~20.02.24", "20.12.31~21.03.05", "21.12.28~22.03.11", "22.12.18~23.03.06", "23.12.22~24.01.16, 24.01.23~24.02.27", "25.01.09~25.03.14", "26.01.14~26.03.11"]}}
}};

function buildDaily2026Chart() {{
  const ctx = document.getElementById('chartDaily2026').getContext('2d');
  return new Chart(ctx, {{
    data: {{
      labels: dailyData2026.labels,
      datasets: [
        {{ type: 'bar', label: '누계 피해액(억원, 어류+패류+멍게)', data: dailyData2026.damageEok, backgroundColor: 'rgba(244, 162, 97, 0.85)', hoverBackgroundColor: '#f4a261', borderRadius: 4, yAxisID: 'y', order: 2, maxBarThickness: 32 }},
        {{ type: 'line', label: '누계 폐사량(천마리, 멍게 제외)', data: dailyData2026.deadFishK, borderColor: '#e63946', backgroundColor: '#e63946', borderWidth: 2.5, pointRadius: 3.5, pointHoverRadius: 5.5, tension: 0.35, fill: false, yAxisID: 'y1', order: 1 }}
      ]
    }},
    options: {{
      responsive: true, maintainAspectRatio: false, interaction: {{ mode: 'index', intersect: false }},
      plugins: {{ legend: {{ labels: {{ color: '#b8d8e8', font: {{ size: 11 }}, usePointStyle: true }} }}, tooltip: {{ backgroundColor: 'rgba(13,30,54,.95)', borderColor: '#1e3a5f', borderWidth: 1, titleColor: '#f4a261', bodyColor: '#e8f4f8', padding: 9 }} }},
      scales: {{
        x: {{ ticks: {{ color: '#7ec8e3', font: {{ size: 10.5 }} }}, grid: {{ color: 'rgba(30,58,95,.4)' }} }},
        y: {{ position: 'left', title: {{ display: true, text: '피해액(억원)', color: '#f4a261', font: {{ size: 11 }} }}, ticks: {{ color: '#f4a261', font: {{ size: 10 }} }}, grid: {{ color: 'rgba(30,58,95,.4)' }}, beginAtZero: true }},
        y1: {{ position: 'right', title: {{ display: true, text: '폐사량(천마리)', color: '#e63946', font: {{ size: 11 }} }}, ticks: {{ color: '#e63946', font: {{ size: 10 }} }}, grid: {{ display: false }}, beginAtZero: true }}
      }}
    }}
  }});
}}

function buildRegionSpecies2026Chart() {{
  const ctx = document.getElementById('chartRegionSpecies2026').getContext('2d');
  return new Chart(ctx, {{
    type: 'bar',
    data: {{ labels: regionSpeciesData2026.regions, datasets: regionSpeciesData2026.datasets.map(ds => ({{ ...ds, borderRadius: 2, stack: 'damageStack', maxBarThickness: 45 }})) }},
    options: {{
      responsive: true, maintainAspectRatio: false, interaction: {{ mode: 'index', intersect: false }},
      onHover: (evt, elements) => {{ evt.native.target.style.cursor = elements.length ? 'pointer' : 'default'; }},
      onClick: (evt, elements) => {{
        if (!elements.length) return;
        const idx = elements[0].index;
        const region = regionSpeciesData2026.regions[idx];
        openRegionTrend(region);
      }},
      plugins: {{ legend: {{ position: 'top', labels: {{ color: '#b8d8e8', font: {{ size: 10.5 }}, usePointStyle: true }} }}, tooltip: {{ backgroundColor: 'rgba(13,30,54,.95)', borderColor: '#1e3a5f', borderWidth: 1, titleColor: '#f4a261', bodyColor: '#e8f4f8', padding: 9,
        filter: function(item) {{ return item.parsed.y > 0; }},
        callbacks: {{
          label: function(ctx) {{
            const sp = ctx.dataset.label;
            const q = (regionSpeciesData2026.qty[sp] || [])[ctx.dataIndex] || 0;
            const unit = speciesUnits2026[sp] || '천마리';
            return sp + ': ' + ctx.parsed.y.toFixed(2) + '억원 (피해량 ' + Math.round(q).toLocaleString() + unit + ')';
          }},
          footer: function(items) {{ return '합계: ' + items.reduce((sum, item) => sum + item.parsed.y, 0).toFixed(2) + ' 억원 (클릭 시 추이 보기)'; }}
        }} }} }},
      scales: {{
        x: {{ stacked: true, ticks: {{ color: '#7ec8e3', font: {{ size: 11 }} }}, grid: {{ color: 'rgba(30,58,95,.4)' }} }},
        y: {{ stacked: true, title: {{ display: true, text: '피해액(억원)', color: '#7ec8e3', font: {{ size: 11 }} }}, ticks: {{ color: '#7ec8e3', font: {{ size: 10 }} }}, grid: {{ color: 'rgba(30,58,95,.4)' }}, beginAtZero: true }}
      }}
    }}
  }});
}}

let regionTrendChartInstance = null;

function openRegionTrend(region) {{
  const overlay = document.getElementById('regionTrendOverlay');
  const titleEl = document.getElementById('regionTrendTitle');
  const emptyEl = document.getElementById('regionTrendEmpty');
  const canvas = document.getElementById('chartRegionTrend');
  titleEl.textContent = region + ' 일자별 피해 추이';
  overlay.classList.add('active');

  const trend = regionTrendData2026[region];
  if (regionTrendChartInstance) {{ regionTrendChartInstance.destroy(); regionTrendChartInstance = null; }}

  if (!trend || !trend.labels || trend.labels.length === 0) {{
    canvas.style.display = 'none';
    emptyEl.style.display = 'block';
    return;
  }}
  canvas.style.display = 'block';
  emptyEl.style.display = 'none';

  const speciesNames = Object.keys(trend.damage);
  const barDatasets = speciesNames.map(sp => ({{
    type: 'bar', label: sp, data: trend.damage[sp],
    backgroundColor: speciesColors2026[sp] || '#999999',
    stack: 'dmgStack', borderRadius: 2, yAxisID: 'y', maxBarThickness: 34, order: 2
  }}));
  const lineDataset = {{
    type: 'line', label: '누계 피해량(천마리, 멍게 제외)', data: trend.qtyTotalK,
    borderColor: '#e63946', backgroundColor: '#e63946', borderWidth: 2.5,
    pointRadius: 3.5, pointHoverRadius: 5.5, tension: 0.35, fill: false, yAxisID: 'y1', order: 1
  }};

  const ctx = canvas.getContext('2d');
  regionTrendChartInstance = new Chart(ctx, {{
    data: {{ labels: trend.labels, datasets: [...barDatasets, lineDataset] }},
    options: {{
      responsive: true, maintainAspectRatio: false, interaction: {{ mode: 'index', intersect: false }},
      plugins: {{
        legend: {{ position: 'top', labels: {{ color: '#b8d8e8', font: {{ size: 10.5 }}, usePointStyle: true }} }},
        tooltip: {{ backgroundColor: 'rgba(13,30,54,.95)', borderColor: '#1e3a5f', borderWidth: 1, titleColor: '#f4a261', bodyColor: '#e8f4f8', padding: 9,
          callbacks: {{
            label: function(ctx) {{
              if (ctx.dataset.type === 'line') return ctx.dataset.label + ': ' + Math.round(ctx.parsed.y).toLocaleString();
              const sp = ctx.dataset.label;
              const q = ((trend.qty[sp] || [])[ctx.dataIndex]) || 0;
              const unit = speciesUnits2026[sp] || '천마리';
              return sp + ': ' + ctx.parsed.y.toFixed(2) + '억원 (피해량 ' + Math.round(q).toLocaleString() + unit + ')';
            }},
            footer: function(items) {{
              const bars = items.filter(i => i.dataset.type !== 'line');
              return '지역 합계: ' + bars.reduce((sum, i) => sum + i.parsed.y, 0).toFixed(2) + ' 억원';
            }}
          }} }}
      }},
      scales: {{
        x: {{ stacked: true, ticks: {{ color: '#7ec8e3', font: {{ size: 10.5 }} }}, grid: {{ color: 'rgba(30,58,95,.4)' }} }},
        y: {{ position: 'left', stacked: true, title: {{ display: true, text: '누계 피해액(억원)', color: '#7ec8e3', font: {{ size: 11 }} }}, ticks: {{ color: '#7ec8e3', font: {{ size: 10 }} }}, grid: {{ color: 'rgba(30,58,95,.4)' }}, beginAtZero: true }},
        y1: {{ position: 'right', title: {{ display: true, text: '피해량(천마리)', color: '#e63946', font: {{ size: 11 }} }}, ticks: {{ color: '#e63946', font: {{ size: 10 }} }}, grid: {{ display: false }}, beginAtZero: true }}
      }}
    }}
  }});
}}

function closeRegionTrend() {{
  document.getElementById('regionTrendOverlay').classList.remove('active');
}}

function buildHistDamageChart(canvasId, key, barColor, lineColor) {{
  const d = histDamageData[key];
  const ctx = document.getElementById(canvasId).getContext('2d');
  return new Chart(ctx, {{
    data: {{
      labels: d.years,
      datasets: [
        {{ type: 'bar', label: '피해액(억원)', data: d.damage, backgroundColor: barColor, borderRadius: 4, yAxisID: 'y', order: 2, maxBarThickness: 36 }},
        {{ type: 'line', label: '지속일(일)', data: d.duration, borderColor: lineColor, backgroundColor: lineColor, borderWidth: 2.5, pointRadius: 3.5, pointHoverRadius: 5.5, tension: 0.35, fill: false, yAxisID: 'y1', order: 1 }}
      ]
    }},
    options: {{
      responsive: true, maintainAspectRatio: false, interaction: {{ mode: 'index', intersect: false }},
      plugins: {{
        legend: {{ labels: {{ color: '#b8d8e8', font: {{ size: 11 }}, usePointStyle: true }} }},
        tooltip: {{ backgroundColor: 'rgba(13,30,54,.95)', borderColor: '#1e3a5f', borderWidth: 1, titleColor: '#f4a261', bodyColor: '#e8f4f8', padding: 9, callbacks: {{ afterBody: function(items) {{ return '기간: ' + d.period[items[0].dataIndex]; }} }} }}
      }},
      scales: {{
        x: {{ ticks: {{ color: '#7ec8e3', font: {{ size: 10.5 }} }}, grid: {{ color: 'rgba(30,58,95,.4)' }} }},
        y: {{ position: 'left', title: {{ display: true, text: '피해액(억원)', color: barColor, font: {{ size: 11 }} }}, ticks: {{ color: barColor, font: {{ size: 10 }} }}, grid: {{ color: 'rgba(30,58,95,.4)' }}, beginAtZero: true }},
        y1: {{ position: 'right', title: {{ display: true, text: '지속일(일)', color: lineColor, font: {{ size: 11 }} }}, ticks: {{ color: lineColor, font: {{ size: 10 }} }}, grid: {{ display: false }}, beginAtZero: true }}
      }}
    }}
  }});
}}

function initDamageCharts() {{
  if (typeof Chart === 'undefined') return;
  buildDaily2026Chart();
  buildRegionSpecies2026Chart();
  buildHistDamageChart('chartHigh', '고수온', '#e07020', '#7ec8e3');
  buildHistDamageChart('chartLow',  '저수온', '#2d7fd9', '#f4a261');
}}
</script>
<script>
// Astryx 시험: '검색' 버튼. 페이지가 다 뜬 뒤에 따로 불러와서, CDN이 느리거나 막혀도 화면이 멈추지 않습니다.
addEventListener('load', () => setTimeout(() => {{
 Promise.all([import('react'), import('react-dom/client'), import('react-dom'), import('@astryxdesign/core'), import('@astryxdesign/theme-neutral')])
 .then(([React, {{createRoot}}, {{flushSync}}, {{Theme, Button}}, {{neutralTheme}}]) => {{
  const old = document.getElementById('farm-search-button'); if (!old) return;
  const host = document.createElement('span'); old.after(host);
  flushSync(() => createRoot(host).render(
   React.createElement(Theme, {{theme: neutralTheme, mode: 'dark'}},
    React.createElement(Button, {{variant: 'primary', size: 'sm', label: '검색', onClick: () => old.click()}}))));
  if (host.querySelector('button')) old.style.display = 'none'; else host.remove();
 }}).catch(() => {{}});
}}, 300));
</script>
<script>
(function(){{
 const header=document.querySelector('header'), right=header.querySelector('.hdr-right');
 const el=(c,t,id)=>{{const d=document.createElement('div');d.className='side-only '+c;d.textContent=t;if(id)d.id=id;return d;}};
 const tw=document.createElement('div');tw.className='side-only fd-title';
 tw.innerHTML='<button type="button" class="side-title fd-title-btn" aria-haspopup="true" aria-expanded="false">고·저수온 현황<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M7 10l5 5 5-5"/></svg></button>'
  +'<div class="fd-menu" hidden><button type="button" data-view="suon" aria-current="page">고·저수온 현황</button><button type="button" data-view="redtide">적조 현황</button><button type="button" data-view="hypoxia">산소부족 물덩어리 현황</button><button type="button" data-view="jelly">해파리 현황</button></div>';
 header.prepend(tw, el('side-label','메뉴'));
 const tb=tw.querySelector('button'), tm=tw.querySelector('.fd-menu');
 const tset=o=>{{tm.hidden=!o;tb.setAttribute('aria-expanded',String(o));}};
 tb.addEventListener('click',e=>{{e.stopPropagation();tset(tm.hidden);}});
 document.addEventListener('click',e=>{{if(!tw.contains(e.target))tset(false);}});
 document.addEventListener('keydown',e=>{{if(e.key==='Escape')tset(false);}});
 tm.addEventListener('click',e=>{{if(e.target.closest('[data-view]'))tset(false);}});
 const label=el('side-label','수온 범례'), box=el('','','side-legend');
 header.insertBefore(label,right); header.insertBefore(box,right);
 const wide=matchMedia('(min-width:701px)');
 const homes=[...document.querySelectorAll('.map-panel .stat-bar')].map(n=>({{n,panel:n.closest('.map-panel'),mark:n.parentNode.insertBefore(document.createComment('legend'),n)}}));
 function sync(){{
  homes.forEach(h=>{{ if(h.panel.classList.contains('active')) box.appendChild(h.n); else h.mark.after(h.n); }});
  label.style.display=box.children.length?'':'none';
 }}
 document.querySelectorAll('.map-panel').forEach(p=>new MutationObserver(sync).observe(p,{{attributes:true,attributeFilter:['class']}}));
 wide.addEventListener('change',sync); sync();
 setTimeout(()=>dispatchEvent(new Event('resize')),100);
}})();
</script>
{VIEWS_HTML}
{DETAIL_POPUP_HTML}<button id="side-btn" type="button" aria-label="메뉴 접기/펼치기" title="메뉴 접기/펼치기"><svg viewBox="0 0 24 24"><path d="M15 6l-6 6 6 6"/></svg></button>
<div id="side-dim"></div>
<script>
(function(){{
 const btn=document.getElementById('side-btn'), mobile=matchMedia('(max-width:700px)');
 function set(closed){{
  document.body.classList.toggle('side-closed',closed);
  btn.setAttribute('aria-expanded',String(!closed));
  setTimeout(()=>dispatchEvent(new Event('resize')),250);
 }}
 btn.addEventListener('click',()=>set(!document.body.classList.contains('side-closed')));
 document.getElementById('side-dim').addEventListener('click',()=>set(true));
 document.querySelectorAll('header .tab-btn').forEach(t=>t.addEventListener('click',()=>{{ if(mobile.matches) set(true); }}));
 mobile.addEventListener('change',()=>set(mobile.matches));
 set(false);   // 처음 열면 휴대폰에서도 메뉴를 펼쳐 둠 (지도 쪽을 누르거나 메뉴를 고르면 닫힘)
}})();
</script>
{WRN_HTML}
</body>
</html>"""

    with open(filename, "w", encoding="utf-8") as f:
        f.write(html)

def main():
    if IN_CI:
        restore_from_live_dashboard()
        restore_obs_cache_from_live()
    results = collect()
    if not results:
        print("\n[오류] 수집된 데이터가 없습니다.")
        return

    if IN_CI:
        # 지난 날짜 자료를 저장소에 보관 — 내용이 바뀐 날(하루 한 번)만 올라갑니다
        try:
            packed = build_obs_cache_json()
            if packed:
                upload_bytes_if_changed(OBS_CACHE_REMOTE, packed, f"지난 관측 자료 저장 ({TODAY})")
        except Exception as e:
            print(f"[!!] 지난 관측 자료 저장 오류: {e}")

    valid = [r for r in results if r["금일수온"] is not None]
    over24 = [r for r in valid if r["금일수온"] >= 24.0]
    over25 = [r for r in valid if r["금일수온"] >= 25.0]
    over27 = [r for r in valid if r["금일수온"] >= 27.0]
    over28 = [r for r in valid if r["금일수온"] >= 28.0]

    print(f"\n  {'─'*60}\n    📊 수집 결과 요약\n  {'─'*60}")
    print(f"    전체 관측소 : {len(results)}개 / 데이터 수신 : {len(valid)}개소")

    if valid:
        sorted_v = sorted(valid, key=lambda r: r["금일수온"], reverse=True)
        max_r = sorted_v[0]
        avg   = sum(r["금일수온"] for r in valid) / len(valid)
        print(f"    전국 최고   : {max_r['금일수온']:.1f}°C ({max_r['관측소명']}) | 전국 평균 : {avg:.1f}°C")
        print(f"    24°C 이상 : {len(over24)}개소 🟢 | 25°C 이상 : {len(over25)}개소 🟡 | 27°C 이상 : {len(over27)}개소 🟠 | 28°C 이상 : {len(over28)}개소 🔴")

    time_suffix = datetime.now().strftime("%H%M%S")
    generated_at = datetime.now().strftime("%H:%M:%S")
    filename_only = f"수온데이터_{TODAY}_{time_suffix}"

    def resolve_path(fname):
        for base in [SCRIPT_DIR, ".", os.path.expanduser("~")]:
            p = os.path.join(base, fname)
            try:
                with open(p, "a"): pass
                os.remove(p)
                return os.path.abspath(p)
            except PermissionError: continue
        return None

    excel_path = resolve_path(filename_only + ".xlsx")
    html_path  = resolve_path(filename_only + ".html")

    excel_saved = None
    if HAS_EXCEL and excel_path:
        try:
            save_excel(results, excel_path)
            excel_saved = excel_path
        except Exception as e: print(f"[!!] 엑셀 저장 오류: {e}")

    html_saved = None
    if html_path:
        try:
            save_html_map(results, html_path, generated_at)
            html_saved = html_path
        except Exception as e: print(f"[!!] HTML 저장 오류: {e}")

    print()
    if excel_saved: print(f"  ✅ 엑셀 저장: {excel_saved}")
    if html_saved: print(f"  🗺️  지도/대시보드 저장: {html_saved}")

    if html_saved:
        print(f"  🧺 양식장 정적 데이터 확인 중...")
        asset_ok = upload_farms_asset_if_missing()
        print(f"  {'✅' if asset_ok else '❌'} 양식장 정적 데이터 {'준비 완료' if asset_ok else '준비 실패'}")
        print(f"  📡 GitHub 업로드 중...")
        ok = upload_to_github(html_saved)
        if ok:
            print(f"  ✅ GitHub 업로드 완료! -> https://{GITHUB_USER}.github.io/{GITHUB_REPO}/")
        else:
            print(f"  ❌ GitHub 업로드 실패")
        # 아이폰 위젯용 요약 파일(stations.json): 대시보드와 같은 실행에서 함께 만들고 같은 저장소에 올립니다
        try:
            stations_text = build_stations_json(results, generated_at)
            with open(os.path.join(SCRIPT_DIR, "stations.json"), "w", encoding="utf-8") as f:
                f.write(stations_text)
            ok_w = upload_text_to_github("stations.json", stations_text)
            print(f"  {'✅' if ok_w else '❌'} 위젯용 stations.json {'업로드 완료' if ok_w else '업로드 실패'}")
        except Exception as e:
            print(f"[!!] stations.json 오류: {e}")
        # 관측소 상세 그래프용 자료(history.json)
        try:
            hist_text = build_history_json()
            with open(os.path.join(SCRIPT_DIR, "history.json"), "w", encoding="utf-8") as f:
                f.write(hist_text)
            ok_h = upload_text_to_github("history.json", hist_text)
            print(f"  {'✅' if ok_h else '❌'} 상세 그래프용 history.json {'업로드 완료' if ok_h else '업로드 실패'}")
        except Exception as e:
            print(f"[!!] history.json 오류: {e}")
    print()

if __name__ == "__main__":
    try:
        main()
    except Exception as error_msg:
        print(f"\n{'!'*58}\n  [오류 발생]: {error_msg}\n{'!'*58}\n")
    if not IN_CI and sys.stdin and sys.stdin.isatty():
        input("\n프로그램이 완료되었습니다. 종료하려면 Enter 키를 누르세요...")