#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
원/달러 환율 3년 평균 + 미국채 10년물 + 한국·미국 M2 대시보드 (조회 기간 10년)

실행:  python usdkrw_avg.py                  (조회 10년, 환율 평균 3년)
       python usdkrw_avg.py --span 15        (조회 기간 변경)
       python usdkrw_avg.py --avg-years 2    (환율 평균 기간 변경)
       python usdkrw_avg.py --no-open  (대시보드 파일만 만들고 열지 않음)

결과: 같은 폴더에 '환율대시보드.html'을 만들고 기본 브라우저로 엽니다.
데이터:
  - 원/달러 환율: Frankfurter API (유럽중앙은행 ECB 고시환율)  https://api.frankfurter.dev
  - 미국채 10년물: 미 재무부 / FRED DGS10
  - 미국 M2: FRED M2SL (월별, 계절조정)
  - 한국 M2: 한국은행 ECOS 161Y005 (월별 평잔, 계절조정) → api_keys.txt 에 ECOS 인증키 필요
추가 패키지 설치 필요 없음 (파이썬 기본 기능만 사용)
"""
import argparse
import csv
import io
import json
import os
import shutil
import subprocess
import sys
import urllib.error
import urllib.request
import webbrowser
from concurrent.futures import ThreadPoolExecutor
from datetime import date, datetime, timedelta, timezone

FX_API = "https://api.frankfurter.dev/v1/{start}..{end}?base=USD&symbols=KRW"
FRED_CSV = "https://fred.stlouisfed.org/graph/fredgraph.csv?id=DGS10&cosd={start}&coed={end}"
TREASURY_CSV = ("https://home.treasury.gov/resource-center/data-chart-center/interest-rates/"
                "daily-treasury-rates.csv/{year}/all?type=daily_treasury_yield_curve"
                "&field_tdr_date_value={year}&page&_format=csv")
CHUNK_DAYS = 80
UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/131.0 Safari/537.36")
HERE = os.path.dirname(os.path.abspath(__file__))
OUT_HTML = os.path.join(HERE, "환율대시보드.html")
KEY_FILE = os.path.join(HERE, "api_keys.txt")
FRED_M2_CSV = "https://fred.stlouisfed.org/graph/fredgraph.csv?id=M2SL&cosd={start}&coed={end}"
FRED_API = ("https://api.stlouisfed.org/fred/series/observations?series_id={sid}"
            "&api_key={key}&file_type=json&observation_start={start}")
ECOS_API = ("https://ecos.bok.or.kr/api/StatisticSearch/{key}/json/kr/1/200/"
            "161Y005/M/{start}/{end}/BBHS00")  # M2 평잔, 계절조정 (단위: 십억원)


def load_keys() -> dict:
    """api_keys.txt 의 ECOS=..., FRED=..., DATAGO=... 줄을 읽음"""
    keys = {}
    try:
        with open(KEY_FILE, encoding="utf-8-sig") as f:
            for line in f:
                line = line.strip()
                if "=" in line and not line.startswith("#"):
                    k, v = line.split("=", 1)
                    if v.strip():
                        keys[k.strip().upper()] = v.strip()
    except FileNotFoundError:
        pass
    # GitHub 자동 실행용: 환경변수(저장소 Secrets)에서도 읽음
    for name in ("ECOS", "FRED", "DATAGO"):
        if not keys.get(name) and os.environ.get(f"{name}_KEY"):
            keys[name] = os.environ[f"{name}_KEY"]
    # 복사·붙여넣기 때 섞여 들어간 공백·줄바꿈·따옴표 제거 (인증키에는 공백이 없음)
    clean = {}
    for k, v in keys.items():
        v = "".join(v.split()).strip("\"'")
        for prefix in (f"{k}=", f"{k}_KEY="):  # 'ECOS=키' 처럼 이름까지 붙여 넣은 경우
            if v.upper().startswith(prefix):
                v = v[len(prefix):].strip("\"'")
        clean[k] = v
    if clean.get("ECOS"):
        v = clean["ECOS"]
        kinds = [n for n, ok in (("영문대문자", any(c.isupper() for c in v)), ("영문소문자", any(c.islower() for c in v)),
                                 ("숫자", any(c.isdigit() for c in v)), ("기타문자", any(not c.isalnum() for c in v))) if ok]
        print(f"ECOS 키 확인: {len(v)}자, {'·'.join(kinds)}")   # 키 값은 출력하지 않음
    return clean


KST = timezone(timedelta(hours=9))


# ───────────────────────── 데이터 수집 ─────────────────────────
def years_ago(d: date, years: int) -> date:
    try:
        return d.replace(year=d.year - years)
    except ValueError:  # 2월 29일
        return d.replace(year=d.year - years, day=28)


def http_get(url: str, timeout: int = 25) -> bytes:
    req = urllib.request.Request(url, headers={
        "User-Agent": UA, "Accept": "text/csv,application/json,text/plain,*/*",
        "Accept-Language": "en-US,en;q=0.9"})
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        return resp.read()


PLAIN_UA = "usdkrw-dashboard/3.0 (Python urllib)"


def http_get_robust(url: str, timeout: int = 40) -> bytes:
    """FRED 처럼 파이썬 요청을 끊어 버리는 서버용.
    1) 파이썬(기본 UA) → 2) 윈도우 내장 curl.exe → 3) 윈도우 PowerShell 순으로 시도"""
    errors = []
    for ua in (PLAIN_UA, UA):
        try:
            req = urllib.request.Request(url, headers={"User-Agent": ua, "Accept": "*/*"})
            with urllib.request.urlopen(req, timeout=min(timeout, 20)) as resp:
                return resp.read()
        except Exception as e:
            errors.append(f"python: {e}")
    flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    curl = shutil.which("curl.exe") or shutil.which("curl")
    if curl:
        try:
            r = subprocess.run([curl, "-sSL", "--fail", "--max-time", str(timeout), url],
                               capture_output=True, timeout=timeout + 10, creationflags=flags)
            if r.returncode == 0 and r.stdout:
                return r.stdout
            errors.append(f"curl: {r.stderr.decode(errors='ignore').strip() or r.returncode}")
        except Exception as e:
            errors.append(f"curl: {e}")
    if sys.platform.startswith("win"):
        ps = ("[Net.ServicePointManager]::SecurityProtocol='Tls12';"
              f"(Invoke-WebRequest -UseBasicParsing -TimeoutSec {timeout} -Uri '{url}').Content")
        try:
            r = subprocess.run(["powershell", "-NoProfile", "-Command", ps], capture_output=True,
                               timeout=timeout + 15, creationflags=flags)
            if r.returncode == 0 and r.stdout.strip():
                return r.stdout
            errors.append(f"powershell: {r.stderr.decode('cp949', errors='ignore').strip()[:120]}")
        except Exception as e:
            errors.append(f"powershell: {e}")
    raise RuntimeError(" | ".join(errors[-2:]))


def fetch_fx(start: date, end: date) -> dict:
    """일별 USD/KRW 환율 {date: rate}"""
    chunks = []
    cur = start
    while cur <= end:
        chunk_end = min(cur + timedelta(days=CHUNK_DAYS - 1), end)
        chunks.append((cur, chunk_end))
        cur = chunk_end + timedelta(days=1)
    with ThreadPoolExecutor(max_workers=6) as ex:   # 구간별 요청을 동시에
        results = list(ex.map(lambda c: json.loads(http_get(FX_API.format(start=c[0], end=c[1]))), chunks))
    rates = {}
    for data in results:
        for day, row in data.get("rates", {}).items():
            d = date.fromisoformat(day)
            if start <= d <= end and "KRW" in row:
                rates[d] = float(row["KRW"])
    return dict(sorted(rates.items()))


def fetch_ust10_treasury(start: date, end: date) -> dict:
    """미 재무부 공식 CSV(연도별)에서 10년물 금리(%) {date: yield}"""
    out = {}
    years = list(range(start.year, end.year + 1))
    with ThreadPoolExecutor(max_workers=6) as ex:   # 연도별 파일을 동시에
        texts = list(ex.map(lambda y: http_get(TREASURY_CSV.format(year=y)).decode("utf-8-sig"), years))
    for text in texts:
        for row in csv.DictReader(io.StringIO(text)):
            row = {k.strip(): v for k, v in row.items() if k}
            try:
                d = datetime.strptime(row["Date"].strip(), "%m/%d/%Y").date()
                v = float(row["10 Yr"])
            except (KeyError, ValueError):
                continue
            if start <= d <= end:
                out[d] = v
    return dict(sorted(out.items()))


def fetch_ust10(start: date, end: date):
    """재무부 → FRED 순으로 시도. (데이터, 출처이름) 반환"""
    errors = []
    for name, fn in (("미 재무부", fetch_ust10_treasury), ("FRED", fetch_ust10_fred)):
        try:
            data = fn(start, end)
            if len(data) >= 2:
                return data, name
            raise RuntimeError("데이터 없음")
        except Exception as e:
            errors.append(f"{name}: {e}")
        print(f"  {name} 실패 → 다음 출처 시도")
    raise RuntimeError(" / ".join(errors))


def fetch_ust10_fred(start: date, end: date) -> dict:
    """FRED DGS10 일별 미국채 10년물 금리(%) {date: yield}"""
    text = http_get_robust(FRED_CSV.format(start=start, end=end)).decode("utf-8-sig")
    out = {}
    for row in csv.reader(io.StringIO(text)):
        if len(row) < 2:
            continue
        try:
            d = date.fromisoformat(row[0].strip())
            v = float(row[1])          # 휴장일은 '.' 이라 여기서 걸러짐
        except ValueError:
            continue                   # 헤더 줄 등
        if start <= d <= end:
            out[d] = v
    return dict(sorted(out.items()))


def month_start(d: date, back: int = 0) -> date:
    y, m = d.year, d.month - back
    while m <= 0:
        y, m = y - 1, m + 12
    return date(y, m, 1)


def fetch_us_m2(start: date, end: date, keys: dict) -> dict:
    """미국 M2 (십억 달러) {월첫날: 값}"""
    errors = []
    if keys.get("FRED"):
        try:
            data = json.loads(http_get_robust(FRED_API.format(sid="M2SL", key=keys["FRED"], start=start)))
            out = {}
            for o in data.get("observations", []):
                try:
                    out[date.fromisoformat(o["date"])] = float(o["value"])
                except ValueError:
                    pass
            if len(out) >= 13:
                return dict(sorted(out.items()))
            errors.append("FRED API: 데이터 부족")
        except Exception as e:
            errors.append(f"FRED API: {e}")
    try:
        text = http_get_robust(FRED_M2_CSV.format(start=start, end=end)).decode("utf-8-sig")
        out = {}
        for row in csv.reader(io.StringIO(text)):
            try:
                out[date.fromisoformat(row[0].strip())] = float(row[1])
            except (ValueError, IndexError):
                continue
        if len(out) >= 13:
            return dict(sorted(out.items()))
        errors.append("FRED: 데이터 부족")
    except Exception as e:
        errors.append(f"FRED: {e}")
    raise RuntimeError(" / ".join(errors))


def fetch_kr_m2(start: date, end: date, keys: dict) -> dict:
    """한국 M2 평잔 계절조정 (십억 원) {월첫날: 값}"""
    key = keys.get("ECOS")
    if not key:
        raise LookupError("NO_KEY")
    url = ECOS_API.format(key=key, start=start.strftime("%Y%m"), end=end.strftime("%Y%m"))
    data = json.loads(http_get(url))
    if "StatisticSearch" not in data:
        res = data.get("RESULT", {})
        raise RuntimeError(f"{res.get('CODE', '')} {res.get('MESSAGE', '응답 오류')}".strip())
    out = {}
    for r in data["StatisticSearch"].get("row", []):
        try:
            t = r["TIME"]
            out[date(int(t[:4]), int(t[4:6]), 1)] = float(r["DATA_VALUE"])
        except (KeyError, ValueError):
            continue
    if len(out) < 13:
        raise RuntimeError("데이터 부족")
    return dict(sorted(out.items()))


YAHOO_CHART = ("https://{host}/v8/finance/chart/GC%3DF?period1={p1}&period2={p2}"
               "&interval=1d&includePrePost=false")
TROY_OZ_G = 31.1034768   # 1트로이온스 = 31.1034768 g
DON_G = 3.75             # 1돈 = 3.75 g


def fetch_gold(start: date, end: date) -> dict:
    """국제 금 선물(COMEX, GC=F) 일별 종가 (달러/온스) {date: price}"""
    p1 = int(datetime(start.year, start.month, start.day, tzinfo=timezone.utc).timestamp())
    p2 = int(datetime.now(timezone.utc).timestamp())
    errors = []
    for host in ("query1.finance.yahoo.com", "query2.finance.yahoo.com"):
        try:
            data = json.loads(http_get_robust(YAHOO_CHART.format(host=host, p1=p1, p2=p2), timeout=30))
            res = data["chart"]["result"][0]
            off = res.get("meta", {}).get("gmtoffset", 0)
            closes = res["indicators"]["quote"][0]["close"]
            out = {}
            for ts, c in zip(res.get("timestamp", []), closes):
                if c is not None:
                    out[datetime.fromtimestamp(ts + off, timezone.utc).date()] = float(c)
            if len(out) >= 2:
                return dict(sorted(out.items()))
            errors.append(f"{host}: 데이터 없음")
        except Exception as e:
            errors.append(f"{host}: {e}")
    raise RuntimeError(" / ".join(errors))


def gold_block(gold: dict, fx: dict) -> dict:
    """달러/온스 + 원화 환산(원/1돈, 원/g)"""
    fx_days = sorted(fx)
    usd, krw = [], []
    i = 0
    for d, v in gold.items():
        while i + 1 < len(fx_days) and fx_days[i + 1] <= d:
            i += 1
        if fx_days[i] > d:
            continue                       # 그날 이전 환율이 없음
        rate = fx[fx_days[i]]
        usd.append([d.isoformat(), round(v, 2)])
        krw.append([d.isoformat(), round(v * rate / TROY_OZ_G * DON_G)])
    if len(usd) < 2:
        raise RuntimeError("환산할 데이터 부족")
    last_usd, prev_usd = usd[-1][1], usd[-2][1]
    last_don = krw[-1][1]
    return {"usd": usd, "krw": krw, "sum": {
        "date": usd[-1][0], "usd": last_usd, "usd_chg": (last_usd / prev_usd - 1) * 100,
        "don": last_don, "gram": last_don / DON_G, "don_chg": (last_don / krw[-2][1] - 1) * 100,
    }}


KRX_GOLD_API = ("https://apis.data.go.kr/1160100/{svc}?serviceKey={key}"
                "&resultType=json&numOfRows=1000&pageNo={page}&beginBasDt={start}&likeSrtnCd=4020000")
KRX_GOLD_CODE = "04020000"   # KRX 금시장 '금 99.99_1Kg' (종가 단위: 원/g)


def fetch_krx_gold(start: date, keys: dict) -> dict:
    """KRX 금시장 일별 종가 (원/g) {date: price} — 공공데이터포털 인증키 필요"""
    key = keys.get("DATAGO")
    if not key:
        raise LookupError("NO_KEY")
    from urllib.parse import quote
    qkey = key if "%" in key else quote(key, safe="")   # 일반 인증키(Decoding)·Encoding 키 모두 허용
    errors = []
    for svc in ("GetGeneralProductInfoService_V2/getGoldPriceInfo_V2",
                "service/GetGeneralProductInfoService/getGoldPriceInfo"):
        try:
            out, page = {}, 1
            while True:
                try:
                    raw = http_get(KRX_GOLD_API.format(svc=svc, key=qkey, page=page,
                                                       start=start.strftime("%Y%m%d")), timeout=30)
                except urllib.error.HTTPError as he:      # 서버가 보낸 오류 내용까지 기록
                    body = he.read().decode("utf-8", errors="ignore")
                    body = " ".join(body.replace("<", " <").split())[:200]
                    raise RuntimeError(f"HTTP {he.code} {body}")
                try:
                    data = json.loads(raw)
                except ValueError:
                    txt = raw.decode("utf-8", errors="ignore")
                    for code in ("SERVICE_KEY_IS_NOT_REGISTERED_ERROR", "SERVICE_ACCESS_DENIED_ERROR",
                                 "LIMITED_NUMBER_OF_SERVICE_REQUESTS_EXCEEDS_ERROR", "Unauthorized"):
                        if code in txt:
                            raise RuntimeError(code)
                    raise RuntimeError(txt.strip()[:120] or "응답 오류")
                resp = data.get("response", {})
                head = resp.get("header", {})
                if head.get("resultCode") not in ("00", "0", None):
                    raise RuntimeError(f"{head.get('resultCode')} {head.get('resultMsg', '')}")
                body = resp.get("body", {})
                items = (body.get("items") or {}).get("item") or []
                if isinstance(items, dict):
                    items = [items]
                for it in items:
                    if str(it.get("srtnCd", "")).strip() != KRX_GOLD_CODE:
                        continue
                    try:
                        d = datetime.strptime(str(it["basDt"]), "%Y%m%d").date()
                        out[d] = float(it["clpr"])
                    except (KeyError, ValueError):
                        continue
                total = int(body.get("totalCount") or 0)
                if page * 1000 >= total or not items or page >= 10:
                    break
                page += 1
            if len(out) >= 2:
                return dict(sorted(out.items()))
            errors.append(f"{svc}: 데이터 없음")
        except Exception as e:
            errors.append(f"{svc}: {e}")
    raise RuntimeError(" / ".join(errors))


def krx_block(krx: dict, intl_krw_don: list) -> dict:
    """KRX 금 (원/g, 원/돈) + 국제 금 원화 환산 대비 프리미엄"""
    days = list(krx)
    don = [[d.isoformat(), round(v * DON_G)] for d, v in krx.items()]
    last, prev = krx[days[-1]], krx[days[-2]]
    intl = {d: v for d, v in intl_krw_don} if intl_krw_don else {}
    prem = None
    for d in reversed(days):               # KRX 와 국제 금 날짜가 모두 있는 가장 최근 날
        iv = intl.get(d.isoformat())
        if iv:
            prem = {"date": d.isoformat(), "pct": (krx[d] * DON_G / iv - 1) * 100}
            break
    return {"don": don, "sum": {"date": days[-1].isoformat(), "gram": last, "don": last * DON_G,
                                "chg": (last / prev - 1) * 100, "prem": prem}}


def m2_summary(levels: dict, start: date) -> tuple:
    """전년동월대비 증가율 시계열과 요약"""
    yoy = {}
    for d, v in levels.items():
        prev = levels.get(date(d.year - 1, d.month, 1))
        if prev and d >= month_start(start):
            yoy[d] = (v / prev - 1) * 100
    if len(yoy) < 2:
        raise RuntimeError("증가율 계산에 필요한 데이터 부족")
    days = list(yoy)
    vals = list(yoy.values())
    last = days[-1]
    return yoy, {
        "level": levels[last], "yoy": vals[-1], "prev_yoy": vals[-2],
        "mom": (levels[last] / levels[days[-2]] - 1) * 100,
        "avg": sum(vals) / len(vals), "month": last.strftime("%Y-%m"),
    }


# ───────────────────────── 계산 ─────────────────────────
def summarize(series: dict) -> dict:
    days = list(series.keys())
    vals = list(series.values())
    avg = sum(vals) / len(vals)
    hi, lo = max(vals), min(vals)
    return {
        "avg": avg,
        "current": vals[-1],
        "current_date": days[-1].isoformat(),
        "prev": vals[-2] if len(vals) > 1 else vals[-1],
        "gap_pct": (vals[-1] - avg) / avg * 100,
        "high": hi, "high_date": days[vals.index(hi)].isoformat(),
        "low": lo, "low_date": days[vals.index(lo)].isoformat(),
        "count": len(vals),
        "start": days[0].isoformat(), "end": days[-1].isoformat(),
    }


def print_report(fx: dict, ust: dict, years: int) -> None:
    print()
    print("=" * 50)
    print(f"  원/달러 환율 {years}년 평균")
    print("=" * 50)
    print(f"  {years}년 평균   : {fx['avg']:>10,.2f} 원")
    print(f"  현재 환율   : {fx['current']:>10,.2f} 원  ({fx['current_date']})")
    print(f"  괴리율      : {fx['gap_pct']:>+10.2f} %")
    if ust:
        print("-" * 50)
        print(f"  미국채 10년 : {ust['current']:>10.2f} %   ({ust['current_date']})")
    print("=" * 50)


# ───────────────────────── 대시보드 HTML ─────────────────────────
def build_html(fx_series, fx_sum, ust_series, ust_sum, years, ust_error, ust_src=None, m2=None,
               span=10, avg_start=None, gold=None, krx=None):
    payload = {
        "years": years,
        "span": span,
        "avgStart": avg_start.isoformat() if avg_start else None,
        "generated": datetime.now(KST).strftime("%Y-%m-%d %H:%M"),
        "fx": [[d.isoformat(), round(v, 2)] for d, v in fx_series.items()],
        "fxSum": fx_sum,
        "ust": [[d.isoformat(), v] for d, v in ust_series.items()] if ust_series else [],
        "ustSum": ust_sum,
        "ustError": ust_error,
        "ustSrc": ust_src,
        "m2": m2 or {},
        "gold": gold or {},
        "krx": krx or {},
    }
    data = json.dumps(payload, ensure_ascii=False).replace("</", "<\\/")
    return HTML_TEMPLATE.replace("__DATA__", data)


def build_error_html(msg: str) -> str:
    return ERROR_TEMPLATE.replace("__MSG__", msg.replace("<", "&lt;"))


def open_file(path: str) -> None:
    try:
        if sys.platform.startswith("win"):
            os.startfile(path)
        else:
            webbrowser.open("file://" + path)
    except Exception:
        print(f"브라우저로 직접 여세요: {path}")


def main() -> int:
    p = argparse.ArgumentParser(description="원/달러 환율 평균 + 미국채 10년물 + M2 대시보드")
    p.add_argument("--span", type=int, default=10, help="모든 데이터 조회 기간(년), 기본 10")
    p.add_argument("--avg-years", dest="years", type=int, default=3, help="환율 평균 기간(년), 기본 3")
    p.add_argument("--no-open", action="store_true", help="대시보드를 자동으로 열지 않음")
    p.add_argument("--out", help="저장할 HTML 경로 (기본: 같은 폴더의 환율대시보드.html)")
    args = p.parse_args()

    today = datetime.now(KST).date()
    out_html = os.path.abspath(args.out) if args.out else OUT_HTML
    os.makedirs(os.path.dirname(out_html), exist_ok=True)
    span = max(args.span, args.years)
    start = years_ago(today, span)            # 조회 시작일 (10년 전)
    avg_start = years_ago(today, args.years)  # 환율 평균 시작일 (3년 전)

    keys = load_keys()
    m2_from = month_start(start, 13)
    print(f"데이터 받는 중... ({start} ~ {today})  환율 · 미국채 · M2 동시 요청")
    pool = ThreadPoolExecutor(max_workers=4)
    f_fx = pool.submit(fetch_fx, start, today)
    f_ust = pool.submit(fetch_ust10, start, today)
    f_us_m2 = pool.submit(fetch_us_m2, m2_from, today, keys)
    f_kr_m2 = pool.submit(fetch_kr_m2, m2_from, today, keys)
    f_gold = pool.submit(fetch_gold, start, today)
    f_krx = pool.submit(fetch_krx_gold, start, keys)
    try:
        fx_series = f_fx.result()
        if len(fx_series) < 2:
            raise RuntimeError("받아온 환율 데이터가 없습니다.")
    except Exception as e:
        msg = f"환율 데이터를 받아오지 못했습니다. 인터넷 연결을 확인하세요. ({e})"
        print(msg)
        with open(out_html, "w", encoding="utf-8") as f:
            f.write(build_error_html(msg))
        if not args.no_open:
            open_file(out_html)
        return 1

    ust_series, ust_sum, ust_error, ust_src = {}, None, None, None
    try:
        ust_series, ust_src = f_ust.result()
        ust_sum = summarize(ust_series)
    except Exception as e:
        ust_series = {}
        ust_error = f"미국채 금리를 받아오지 못했습니다 ({e})"
        print(ust_error)

    m2 = {}
    for name, fut in (("kr", f_kr_m2), ("us", f_us_m2)):
        try:
            yoy, summ = m2_summary(fut.result(), start)
            m2[name] = {"yoy": [[d.isoformat(), round(v, 3)] for d, v in yoy.items()], "sum": summ}
        except LookupError:
            m2[name] = {"error": "NO_KEY"}
        except Exception as e:
            m2[name] = {"error": str(e)}
            print(f"{'한국' if name == 'kr' else '미국'} M2를 받아오지 못했습니다 ({e})")
    try:
        gold = gold_block(f_gold.result(), fx_series)
        g = gold["sum"]
        print(f"  국제 금     : {g['usd']:>10,.1f} $/oz  ({g['date']})  · 원화 환산 1돈 {g['don']:,.0f}원")
    except Exception as e:
        gold = {"error": str(e)}
        print(f"금 시세를 받아오지 못했습니다 ({e})")
    try:
        krx = krx_block(f_krx.result(), gold.get("krw"))
        k = krx["sum"]
        prem = f" · 국제 대비 {k['prem']['pct']:+.1f}%" if k["prem"] else ""
        print(f"  KRX 금      : {k['gram']:>10,.0f} 원/g   ({k['date']})  · 1돈 {k['don']:,.0f}원{prem}")
    except LookupError:
        krx = {"error": "NO_KEY"}
    except Exception as e:
        krx = {"error": str(e)}
        print(f"KRX 금 시세를 받아오지 못했습니다 ({e})")
    pool.shutdown(wait=False)

    fx_sum = summarize({d: v for d, v in fx_series.items() if d >= avg_start})
    print_report(fx_sum, ust_sum, args.years)

    with open(out_html, "w", encoding="utf-8") as f:
        f.write(build_html(fx_series, fx_sum, ust_series, ust_sum, args.years, ust_error, ust_src, m2,
                           span, avg_start, gold, krx))
    print(f"대시보드 저장: {out_html}")
    if not args.no_open:
        open_file(out_html)
    return 0


ERROR_TEMPLATE = """<!DOCTYPE html><html lang="ko"><head><meta charset="utf-8">
<title>환율 대시보드 - 오류</title>
<style>body{margin:0;min-height:100vh;display:grid;place-items:center;background:#f4f6fa;color:#191c22;
font-family:"Pretendard","Malgun Gothic",sans-serif}.box{max-width:520px;padding:32px;border-radius:16px;
background:#fff;border:1px solid #e3e7ee}h1{font-size:18px;margin:0 0 12px}p{color:#5f6672;line-height:1.6;margin:0}</style>
</head><body><div class="box"><h1>⚠ 데이터를 불러오지 못했습니다</h1><p>__MSG__</p></div></body></html>"""


HTML_TEMPLATE = r"""<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<meta name="theme-color" content="#f4f6fa">
<meta name="apple-mobile-web-app-capable" content="yes">
<meta name="apple-mobile-web-app-title" content="환율 대시보드">
<link rel="apple-touch-icon" href="icon-180.png">
<link rel="icon" type="image/png" href="icon-192.png">
<link rel="manifest" href="manifest.webmanifest">
<title>USD/KRW 대시보드</title>
<link rel="stylesheet" href="https://cdn.jsdelivr.net/gh/orioncactus/pretendard@v1.3.9/dist/web/static/pretendard.min.css">
<style>
:root{
  --bg:#f4f6fa; --surface-1:#ffffff; --surface-2:#eef1f6; --border:#e3e7ee;
  --text-primary:#191c22; --text-secondary:#5f6672; --text-tertiary:#8a919c;
  --grid:#edf0f4; --series-1:#257de0; --series-2:#6a4ce2; --series-3:#00b894; --series-4:#f47230; --series-gold:#d99a00; --series-gold-kr:#b8641a;
  --up:#e03b3c; --down:#1f6fd1; --accent:#257de0;
}
*{box-sizing:border-box}
html,body{margin:0;background:var(--bg);color:var(--text-primary);
  font-family:"Pretendard","Malgun Gothic","Apple SD Gothic Neo",sans-serif;
  -webkit-font-smoothing:antialiased}
.num{font-variant-numeric:tabular-nums}
.wrap{max-width:1180px;margin:0 auto;padding:32px 28px 48px}
header{display:flex;align-items:flex-end;justify-content:space-between;gap:16px;margin-bottom:24px;flex-wrap:wrap}
.brand{display:flex;align-items:center;gap:14px}
.logo{width:44px;height:44px;border-radius:12px;background:linear-gradient(135deg,#2563eb,#7c3aed);
  display:grid;place-items:center;box-shadow:0 6px 18px rgba(59,130,246,.30)}
h1{font-size:22px;font-weight:700;margin:0;letter-spacing:-.02em}
.sub{color:var(--text-secondary);font-size:13px;margin-top:4px}
.seg{display:inline-flex;background:var(--surface-1);border:1px solid var(--border);border-radius:10px;padding:3px}
.seg button{all:unset;cursor:pointer;padding:7px 14px;border-radius:7px;font-size:13px;color:var(--text-secondary);font-weight:600}
.seg button[aria-pressed="true"]{background:var(--accent);color:#fff}
.seg button:focus-visible{outline:2px solid var(--accent)}
.tools{display:flex;align-items:center;gap:16px;flex-wrap:wrap;justify-content:flex-end}
.seg.sm{padding:2px;border-radius:9px}
.seg.sm button{padding:5px 10px;font-size:12px;border-radius:6px}
.kpis{display:grid;grid-template-columns:1.25fr 1fr 1fr 1fr;gap:14px;margin-bottom:14px}
@media(max-width:960px){.kpis{grid-template-columns:1fr 1fr}}
@media(max-width:560px){
  .kpis{grid-template-columns:1fr 1fr;gap:10px}
  .kpis .card:first-child{grid-column:1 / -1}
  .kpis .card:last-child{grid-column:1 / -1}
  .wrap{padding:18px 14px 36px}
  h1{font-size:19px}
  .card{padding:16px;border-radius:14px}
  .value{font-size:24px}
  .value.hero{font-size:38px}
  .chart{height:240px}
  .chart.short{height:200px}
  .panel-head{flex-direction:column;align-items:flex-start}
  .tools{justify-content:flex-start;gap:10px;width:100%}
  .seg.sm button{padding:5px 9px}
  .meta{font-size:12px}
}
.card{background:var(--surface-1);border:1px solid var(--border);border-radius:16px;padding:20px 22px;box-shadow:0 1px 2px rgba(16,24,40,.04),0 4px 16px rgba(16,24,40,.04)}
.label{font-size:12.5px;color:var(--text-secondary);font-weight:600;display:flex;align-items:center;gap:6px}
.label .dot{width:8px;height:8px;border-radius:50%}
.value{font-size:30px;font-weight:700;letter-spacing:-.02em;margin-top:10px;line-height:1.1}
.value.hero{font-size:44px}
.value small{font-size:15px;color:var(--text-secondary);font-weight:600;margin-left:3px}
.meta{font-size:12.5px;color:var(--text-secondary);margin-top:10px;line-height:1.55}
.chip{display:inline-flex;align-items:center;gap:4px;font-weight:700;font-size:13px;padding:3px 8px;border-radius:999px}
.chip.up{color:#d12f30;background:rgba(236,70,71,.10)}
.chip.down{color:#1a63c4;background:rgba(37,125,224,.10)}
.chip.flat{color:var(--text-secondary);background:var(--surface-2)}
.range{margin-top:16px}
.range .bar{position:relative;height:6px;border-radius:999px;background:linear-gradient(90deg,#cfe1f8,#e6e9ef 50%,#f8d4d4)}
.range .avg{position:absolute;top:-5px;width:2px;height:16px;background:var(--text-secondary);border-radius:1px}
.range .cur{position:absolute;top:50%;width:14px;height:14px;border-radius:50%;background:var(--text-primary);
  border:3px solid var(--surface-1);transform:translate(-50%,-50%);box-shadow:0 0 0 1px var(--text-primary),0 2px 6px rgba(0,0,0,.15)}
.range .ends{display:flex;justify-content:space-between;font-size:11.5px;color:var(--text-tertiary);margin-top:8px}
.panel{margin-top:14px}
.panel-head{display:flex;justify-content:space-between;align-items:baseline;margin-bottom:6px;gap:12px;flex-wrap:wrap}
.panel-title{font-size:15px;font-weight:700}
.legend{display:flex;gap:16px;font-size:12px;color:var(--text-secondary)}
.legend span{display:inline-flex;align-items:center;gap:6px}
.sw-line{width:16px;height:2px;border-radius:2px}
.sw-dash{width:16px;height:0;border-top:2px dashed var(--text-secondary)}
.chart{position:relative;width:100%;height:300px}
.chart svg{display:block;width:100%;height:100%;overflow:visible}
.tip{position:absolute;pointer-events:none;background:#ffffffF2;border:1px solid var(--border);border-radius:10px;
  padding:8px 11px;font-size:12.5px;white-space:nowrap;opacity:0;transition:opacity .08s;z-index:2;box-shadow:0 8px 24px rgba(16,24,40,.12)}
.tip b{font-size:14px}
.tip .d{color:var(--text-secondary);font-size:11.5px;margin-bottom:2px}
.notice{color:var(--text-secondary);font-size:13px;padding:40px 0;text-align:center}
details{margin-top:14px}
summary{cursor:pointer;color:var(--text-secondary);font-size:13px;padding:8px 2px}
table{width:100%;border-collapse:collapse;font-size:13px;margin-top:6px}
th,td{text-align:right;padding:7px 10px;border-bottom:1px solid var(--grid)}
th:first-child,td:first-child{text-align:left}
th{color:var(--text-secondary);font-weight:600}
.grid2{display:grid;grid-template-columns:1fr 1fr;gap:14px;margin-top:14px}
.grid2 .panel{margin-top:0}
@media(max-width:900px){.grid2{grid-template-columns:1fr}}
.section-title{font-size:13px;font-weight:700;color:var(--text-secondary);margin:26px 2px 0;letter-spacing:.02em}
.muted{font-size:12px;color:var(--text-tertiary);font-weight:500;margin-left:6px}
.m2-kpi{display:flex;align-items:baseline;gap:12px;flex-wrap:wrap;margin:4px 0 6px}
.m2-kpi .value{margin-top:0;font-size:28px}
.m2-kpi .meta{margin-top:0}
.chart.short{height:230px}
.keybox{border:1px dashed var(--border);border-radius:12px;padding:22px;margin-top:8px;color:var(--text-secondary);font-size:13px;line-height:1.7;background:var(--surface-2)}
.keybox b{color:var(--text-primary)}
.keybox code{background:#fff;border:1px solid var(--border);border-radius:6px;padding:1px 6px;font-size:12.5px}
footer{margin-top:22px;color:var(--text-tertiary);font-size:12px;line-height:1.7}
footer a{color:var(--text-secondary)}
</style>
</head>
<body>
<div class="wrap">
  <header>
    <div class="brand">
      <div class="logo"><svg width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="#fff" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><polyline points="3 16 9 10 13 14 21 6"/><polyline points="15 6 21 6 21 12"/></svg></div>
      <div>
        <h1>USD/KRW 환율 대시보드</h1>
        <div class="sub" id="sub"></div>
      </div>
    </div>
  </header>

  <section class="kpis">
    <div class="card">
      <div class="label"><span class="dot" style="background:var(--series-1)"></span>현재 환율</div>
      <div class="value hero num" id="kCur"></div>
      <div class="meta" id="kCurMeta"></div>
    </div>
    <div class="card">
      <div class="label" id="kAvgLabel"></div>
      <div class="value num" id="kAvg"></div>
      <div class="meta num" id="kAvgMeta"></div>
    </div>
    <div class="card">
      <div class="label">평균 대비 괴리율</div>
      <div class="value num" id="kGap"></div>
      <div class="range">
        <div class="bar" id="rangeBar"><div class="avg" id="rAvg"></div><div class="cur" id="rCur"></div></div>
        <div class="ends num"><span id="rLo"></span><span id="rHi"></span></div>
      </div>
    </div>
    <div class="card">
      <div class="label"><span class="dot" style="background:var(--series-2)"></span>미국채 10년물</div>
      <div class="value num" id="kUst"></div>
      <div class="meta num" id="kUstMeta"></div>
    </div>
  </section>

  <section class="card panel">
    <div class="panel-head">
      <div class="panel-title">원/달러 환율</div>
      <div class="legend"><span><i class="sw-line" style="background:var(--series-1)"></i>USD/KRW</span><span><i class="sw-dash"></i><span id="lgFx"></span></span></div>
    </div>
    <div class="chart" id="cFx"></div>
  </section>

  <section class="card panel">
    <div class="panel-head">
      <div class="panel-title">미국채 10년물 금리</div>
      <div class="legend"><span><i class="sw-line" style="background:var(--series-2)"></i>US 10Y</span></div>
    </div>
    <div class="chart" id="cUst"></div>
  </section>

  <div class="section-title">금 시세 · 국제 금 선물 (COMEX)</div>
  <div class="grid2">
    <section class="card panel">
      <div class="panel-head">
        <div class="panel-title">국제 금<span class="muted">달러 / 트로이온스</span></div>
        <div class="legend" id="lgGoldUsd"><span><i class="sw-line" style="background:var(--series-gold)"></i>달러/온스</span></div>
      </div>
      <div class="m2-kpi" id="kGoldUsd"></div>
      <div class="chart short" id="cGoldUsd"></div>
    </section>
    <section class="card panel">
      <div class="panel-head">
        <div class="panel-title">원화 환산<span class="muted">원 / 1돈 (3.75g)</span></div>
        <div class="legend" id="lgGoldKrw"><span><i class="sw-line" style="background:var(--series-gold)"></i>원/돈</span></div>
      </div>
      <div class="m2-kpi" id="kGoldKrw"></div>
      <div class="chart short" id="cGoldKrw"></div>
    </section>
  </div>

  <section class="card panel">
    <div class="panel-head">
      <div class="panel-title">KRX 금시장<span class="muted">금 99.99 · 원 / 1돈 (3.75g)</span></div>
      <div class="legend" id="lgKrx"><span><i class="sw-line" style="background:var(--series-gold-kr)"></i>KRX 종가 (원/돈)</span></div>
    </div>
    <div class="m2-kpi" id="kKrx"></div>
    <div class="chart short" id="cKrx"></div>
  </section>

  <div class="section-title">통화량 · 광의통화 M2 (전년 동월 대비 증가율)</div>
  <div class="grid2">
    <section class="card panel">
      <div class="panel-head">
        <div class="panel-title">한국 M2<span class="muted">평잔 · 계절조정</span></div>
        <div class="legend" id="lgKrWrap"><span><i class="sw-line" style="background:var(--series-3)"></i>전년 동월 대비 증가율</span></div>
      </div>
      <div class="m2-kpi" id="kKr"></div>
      <div class="chart short" id="cKr"></div>
    </section>
    <section class="card panel">
      <div class="panel-head">
        <div class="panel-title">미국 M2<span class="muted">계절조정</span></div>
        <div class="legend" id="lgUsWrap"><span><i class="sw-line" style="background:var(--series-4)"></i>전년 동월 대비 증가율</span></div>
      </div>
      <div class="m2-kpi" id="kUs"></div>
      <div class="chart short" id="cUs"></div>
    </section>
  </div>

  <details>
    <summary>최근 30영업일 데이터 표 보기</summary>
    <table class="num"><thead><tr><th>날짜</th><th>USD/KRW (원)</th><th>미국채 10년물 (%)</th></tr></thead><tbody id="tbl"></tbody></table>
  </details>

  <footer>
    환율: 유럽중앙은행(ECB) 고시환율 · <a href="https://frankfurter.dev" target="_blank">Frankfurter API</a> — 국내 매매기준율과 몇 원 차이가 날 수 있습니다.<br>
    <span id="ustFoot">금리: 미국채 10년물 (Constant Maturity) · <a href="https://home.treasury.gov/resource-center/data-chart-center/interest-rates/TextView?type=daily_treasury_yield_curve" target="_blank">미 재무부</a> / <a href="https://fred.stlouisfed.org/series/DGS10" target="_blank">FRED DGS10</a> — 미국 날짜 기준이라 하루 늦게 반영됩니다.</span><br>
    금: COMEX 금 선물 최근월물(GC=F) 종가 · Yahoo Finance — 원화 환산 = 달러/온스 × 그날 환율 ÷ 31.1035g × 3.75g. 세금·수수료가 붙는 국내 금 거래소(KRX)·금은방 가격과는 차이가 있습니다.<br>
    KRX 금: 한국거래소 금시장 '금 99.99_1Kg' 종가(원/g) · 금융위원회 일반상품시세정보(공공데이터포털) — 영업일 다음 날 오후에 반영됩니다. 프리미엄 = KRX 가격 ÷ 국제 금 원화 환산 − 1.<br>
    M2: 한국은행 <a href="https://ecos.bok.or.kr" target="_blank">ECOS</a> (161Y005, 평잔·계절조정) · 미국 연준 H.6 · <a href="https://fred.stlouisfed.org/series/M2SL" target="_blank">FRED M2SL</a> — 월별 통계라 한국은 약 2개월, 미국은 약 1개월 늦게 발표됩니다.
  </footer>
</div>

<script>
const D = __DATA__;
const $ = id => document.getElementById(id);
const fmt = (v, d=2) => v.toLocaleString('ko-KR',{minimumFractionDigits:d,maximumFractionDigits:d});
const Y = D.years, SPAN = D.span || 5;
const fx = D.fx.map(([d,v]) => ({t:new Date(d+'T00:00:00'), d, v}));
const ust = D.ust.map(([d,v]) => ({t:new Date(d+'T00:00:00'), d, v}));
const S = D.fxSum, U = D.ustSum;

function chip(diff, unit, dec){
  const cls = Math.abs(diff) < 1e-9 ? 'flat' : diff > 0 ? 'up' : 'down';
  const arrow = cls==='up' ? '▲' : cls==='down' ? '▼' : '–';
  return `<span class="chip ${cls}">${arrow} ${fmt(Math.abs(diff),dec)}${unit}</span>`;
}

// ── header & KPI ──
$('sub').textContent = `기준일 ${S.current_date} · 조회 ${SPAN}년 · 환율 평균 ${Y}년(${S.count}영업일) · 업데이트 ${D.generated}`;
$('kCur').innerHTML = `${fmt(S.current)}<small>원</small>`;
$('kCurMeta').innerHTML = `${chip(S.current - S.prev,'원',2)} &nbsp;전일 대비`;
$('kAvgLabel').innerHTML = `<span class="sw-dash" style="width:12px"></span>${Y}년 평균 환율`;
$('kAvg').innerHTML = `${fmt(S.avg)}<small>원</small>`;
$('kAvgMeta').innerHTML = `현재와 차이 <b>${S.current-S.avg>0?'+':''}${fmt(S.current-S.avg)}원</b><br>${S.start} ~ ${S.end}`;
const gapUp = S.gap_pct > 0;
$('kGap').innerHTML = `${gapUp?'+':''}${fmt(S.gap_pct)}<small>%</small>`;
$('kGap').insertAdjacentHTML('afterend',
  `<div class="meta">${gapUp ? '▲ 평균보다 높음 · 달러 비쌈' : '▼ 평균보다 낮음 · 달러 쌈'}</div>`);
const pos = v => ((v - S.low) / (S.high - S.low) * 100).toFixed(2) + '%';
$('rAvg').style.left = pos(S.avg); $('rCur').style.left = pos(S.current);
$('rLo').textContent = `${Y}년 최저 ${fmt(S.low,0)}`; $('rHi').textContent = `${Y}년 최고 ${fmt(S.high,0)}`;
$('rangeBar').title = `${Y}년 최저 ${fmt(S.low)} · 평균 ${fmt(S.avg)} · 최고 ${fmt(S.high)}`;
$('lgFx').textContent = `${Y}년 평균 ${fmt(S.avg,1)}원`;

if (U) {
  $('kUst').innerHTML = `${fmt(U.current)}<small>%</small>`;
  $('kUstMeta').innerHTML = `${chip((U.current-U.prev)*100,'bp',0)} &nbsp;전일 대비<br>${U.current_date} 기준`;
  if (D.ustSrc) $('ustFoot').insertAdjacentText('beforeend', ` (이번 출처: ${D.ustSrc})`);
} else {
  $('kUst').innerHTML = `<span style="font-size:18px;color:var(--text-secondary)">불러오기 실패</span>`;
  $('kUstMeta').textContent = D.ustError || '';
}

// ── table ──
(() => {
  const um = new Map(ust.map(p => [p.d, p.v]));
  $('tbl').innerHTML = fx.slice(-30).reverse().map(p =>
    `<tr><td>${p.d}</td><td>${fmt(p.v)}</td><td>${um.has(p.d) ? fmt(um.get(p.d)) : '–'}</td></tr>`).join('');
})();

// ── charts ──
const NS = 'http://www.w3.org/2000/svg';
function el(tag, attrs, parent){ const e = document.createElementNS(NS, tag);
  for (const k in attrs) e.setAttribute(k, attrs[k]); if (parent) parent.appendChild(e); return e; }
function niceTicks(min, max, n=5){
  const span = max - min, step0 = span / n, mag = Math.pow(10, Math.floor(Math.log10(step0)));
  const step = [1,2,2.5,5,10].map(m=>m*mag).find(s => s >= step0);
  const out = []; for (let v = Math.ceil(min/step)*step; v <= max + 1e-9; v += step) out.push(+v.toFixed(6)); return out;
}

const charts = [];
const RANGES = [[6,'6개월'],[12,'1년'],[36,'3년'],[60,'5년'],[120,'10년']];
const DEFAULT_RANGE = 60;

function makeChart(host, data, avg, color, opt){
  const chart = {host, data, avg, color, opt, view:[], range: opt.range || DEFAULT_RANGE};
  const tip = document.createElement('div'); tip.className = 'tip'; host.appendChild(tip); chart.tip = tip;

  // 차트별 기간 버튼 (6개월 · 1년 · 3년 · 5년 · 10년)
  const head = host.closest('.panel')?.querySelector('.panel-head');
  if (head && data.length) {
    const tools = document.createElement('div'); tools.className = 'tools';
    const lg = head.querySelector('.legend'); if (lg) tools.appendChild(lg);
    const seg = document.createElement('div'); seg.className = 'seg sm'; seg.setAttribute('role', 'group');
    seg.setAttribute('aria-label', `${opt.name} 기간`);
    RANGES.forEach(([mo, label]) => {
      const b = document.createElement('button'); b.textContent = label;
      b.setAttribute('aria-pressed', mo === chart.range);
      b.addEventListener('click', () => {
        chart.range = mo; seg.querySelectorAll('button').forEach(o => o.setAttribute('aria-pressed', o === b));
        chart.render();
      });
      seg.appendChild(b);
    });
    tools.appendChild(seg); head.appendChild(tools);
  }

  chart.render = () => {
    host.querySelector('svg')?.remove();
    if (!data.length) { if (!host.querySelector('.notice')) host.insertAdjacentHTML('afterbegin','<div class="notice">데이터를 불러오지 못했습니다</div>'); return; }
    const W = host.clientWidth, H = host.clientHeight, narrow = W < 500,
          m = {l: narrow ? 44 : 56, r: narrow ? 74 : 96, t:14, b:28};
    const last = data[data.length-1].t;
    let from = data[0].t;
    { const f = new Date(last); f.setMonth(f.getMonth() - chart.range); if (f > from) from = f; }
    const v = data.filter(p => p.t >= from); chart.view = v;
    const hasAvg = avg != null;
    const ext = hasAvg ? [avg] : [];
    let lo = Math.min(...v.map(p=>p.v), ...ext), hi = Math.max(...v.map(p=>p.v), ...ext);
    const pad = (hi - lo) * 0.08 || 1; lo -= pad; hi += pad;
    const t0 = v[0].t.getTime(), t1 = v[v.length-1].t.getTime();
    const x = t => m.l + (t - t0) / (t1 - t0 || 1) * (W - m.l - m.r);
    const y = val => m.t + (hi - val) / (hi - lo) * (H - m.t - m.b);
    chart.x = x; chart.y = y; chart.m = m; chart.W = W; chart.H = H;

    const svg = el('svg', {viewBox:`0 0 ${W} ${H}`, role:'img', 'aria-label':opt.name}, null);
    host.prepend(svg);
    const defs = el('defs', {}, svg);
    const gid = 'g' + Math.random().toString(36).slice(2);
    const g = el('linearGradient', {id:gid, x1:0, y1:0, x2:0, y2:1}, defs);
    el('stop', {offset:'0%', 'stop-color':color, 'stop-opacity':.16}, g);
    el('stop', {offset:'100%', 'stop-color':color, 'stop-opacity':0}, g);

    // grid + y labels
    niceTicks(lo, hi).forEach(tv => {
      el('line', {x1:m.l, x2:W-m.r, y1:y(tv), y2:y(tv), stroke:'var(--grid)', 'stroke-width':1}, svg);
      const tx = el('text', {x:m.l-10, y:y(tv)+4, 'text-anchor':'end', fill:'var(--text-tertiary)', 'font-size':11.5, class:'num'}, svg);
      tx.textContent = opt.yFmt ? opt.yFmt(tv) : fmt(tv, opt.yDec);
    });
    // x labels (month starts)
    const spanMonths = (t1 - t0) / (30.4*864e5);
    const maxLabels = Math.max(2, (W - m.l - m.r) / 70);
    const every = [1, 3, 6, 12, 24, 36].find(e => spanMonths / e <= maxLabels) || 36;
    const seen = new Set();
    v.forEach(p => { const k = p.t.getFullYear()*12 + p.t.getMonth();
      if (seen.has(k)) return; seen.add(k);
      if (k % every) return;
      const px = x(p.t.getTime()); if (px < m.l + 16 || px > W - m.r - 16) return;
      const tx = el('text', {x:px, y:H-8, 'text-anchor':'middle', fill:'var(--text-tertiary)', 'font-size':11.5}, svg);
      tx.textContent = p.t.getMonth()===0 ? `${p.t.getFullYear()}년` : `${p.t.getMonth()+1}월`;
    });

    // area + line
    const pts = v.map(p => `${x(p.t.getTime()).toFixed(1)},${y(p.v).toFixed(1)}`);
    el('path', {d:`M${pts[0]} L${pts.join(' L')} L${x(t1)},${H-m.b} L${x(t0)},${H-m.b} Z`, fill:`url(#${gid})`}, svg);
    el('path', {d:`M${pts.join(' L')}`, fill:'none', stroke:color, 'stroke-width':2, 'stroke-linejoin':'round', 'stroke-linecap':'round'}, svg);

    // average line + label
    if (hasAvg) {
      // 평균선은 평균 계산 구간(최근 N년)에만 그림
      const ax = opt.avgFrom ? x(Math.max(opt.avgFrom.getTime(), t0)) : m.l;
      el('line', {x1:ax, x2:W-m.r, y1:y(avg), y2:y(avg), stroke:'var(--text-secondary)', 'stroke-width':1.5, 'stroke-dasharray':'5 5'}, svg);
      if (ax > m.l + 1) el('line', {x1:ax, x2:ax, y1:y(avg)-6, y2:y(avg)+6, stroke:'var(--text-secondary)', 'stroke-width':1.5}, svg);
      const al = el('text', {x:W-m.r+8, y:y(avg)+4, fill:'var(--text-secondary)', 'font-size':11.5, 'font-weight':600, class:'num'}, svg);
      al.textContent = `평균 ${fmt(avg, opt.dec)}${opt.avgUnit || ''}`;
    }

    // last point marker + label
    const lp = v[v.length-1], lx = x(t1), ly = y(lp.v);
    el('circle', {cx:lx, cy:ly, r:5, fill:color, stroke:'var(--surface-1)', 'stroke-width':2}, svg);
    let lyLabel = ly + 4; if (hasAvg && Math.abs(lyLabel - (y(avg)+4)) < 16) lyLabel = ly < y(avg) ? y(avg) - 14 : y(avg) + 20;
    const ll = el('text', {x:W-m.r+8, y:lyLabel, fill:'var(--text-primary)', 'font-size':12.5, 'font-weight':700, class:'num'}, svg);
    ll.textContent = `${fmt(lp.v, opt.dec)}${opt.unit}`;

    // crosshair
    chart.cross = el('line', {y1:m.t, y2:H-m.b, stroke:'var(--text-tertiary)', 'stroke-width':1, opacity:0}, svg);
    chart.hdot = el('circle', {r:5, fill:color, stroke:'var(--surface-1)', 'stroke-width':2, opacity:0}, svg);
    const hit = el('rect', {x:m.l, y:0, width:W-m.l-m.r, height:H, fill:'transparent', style:'touch-action:pan-y'}, svg);
    const onPoint = e => {
      const r = svg.getBoundingClientRect();
      const t = t0 + (e.clientX - r.left - m.l) / (W - m.l - m.r) * (t1 - t0);
      charts.forEach(c => c.show(t));
    };
    hit.addEventListener('pointermove', onPoint);
    hit.addEventListener('pointerdown', onPoint);   // 폰: 손가락으로 누른 곳 표시
    hit.addEventListener('pointerleave', () => charts.forEach(c => c.hide()));
  };

  chart.show = t => {
    const v = chart.view; if (!v.length || !chart.cross) return;
    const slack = 20 * 864e5;   // 다른 차트에서 가리킨 날짜가 이 차트 기간 밖이면 표시 안 함
    if (t < v[0].t - slack || t > v[v.length-1].t + slack) { chart.hide(); return; }
    let best = v[0]; for (const p of v) if (Math.abs(p.t - t) < Math.abs(best.t - t)) best = p;
    const px = chart.x(best.t.getTime()), py = chart.y(best.v);
    chart.cross.setAttribute('x1', px); chart.cross.setAttribute('x2', px); chart.cross.setAttribute('opacity', 1);
    chart.hdot.setAttribute('cx', px); chart.hdot.setAttribute('cy', py); chart.hdot.setAttribute('opacity', 1);
    let extra = '';
    if (chart.avg != null) { const diff = (best.v - chart.avg) / chart.avg * 100;
      extra = `<span class="num" style="color:var(--text-secondary);margin-left:6px">${Y}년 평균 대비 ${diff>0?'+':''}${fmt(diff)}%</span>`; }
    if (chart.opt.tip) chart.tip.innerHTML = chart.opt.tip(best);
    else chart.tip.innerHTML = `<div class="d">${best.d}</div><b class="num">${fmt(best.v, chart.opt.dec)}${chart.opt.unit}</b>${extra}`;
    const tw = chart.tip.offsetWidth;
    chart.tip.style.left = Math.min(Math.max(px + 12, 0), chart.W - tw - 4) + 'px';
    if (px + 12 + tw > chart.W - 4) chart.tip.style.left = (px - tw - 12) + 'px';
    chart.tip.style.top = Math.max(py - 54, 0) + 'px';
    chart.tip.style.opacity = 1;
  };
  chart.hide = () => { if (!chart.cross) return; chart.cross.setAttribute('opacity',0); chart.hdot.setAttribute('opacity',0); chart.tip.style.opacity = 0; };
  charts.push(chart);
  return chart;
}

makeChart($('cFx'), fx, S.avg, 'var(--series-1)', {name:'원/달러 환율', unit:'원', dec:1, yDec:0,
  avgFrom: D.avgStart ? new Date(D.avgStart+'T00:00:00') : null});
makeChart($('cUst'), ust, null, 'var(--series-2)', {name:'미국채 10년물 금리', unit:'%', dec:2, yDec:2});
// ── M2 ──
const M2 = D.m2 || {};
function m2Block(code, kpiId, chartId, lgId, color, name, levelFmt){
  const m = M2[code];
  if (!m || m.error) {
    $(lgId).style.display = 'none';
    $(chartId).style.display = 'none';
    if (m && m.error === 'NO_KEY') {
      $(kpiId).outerHTML = `<div class="keybox"><b>한국은행 ECOS 인증키가 필요합니다.</b><br>
        ① <a href="https://ecos.bok.or.kr/api/#/" target="_blank">ecos.bok.or.kr/api/#/</a> 에서 무료 회원가입 후 인증키 신청<br>
        ② 환율 폴더의 <code>api_keys.txt</code> 를 메모장으로 열어 <code>ECOS=</code> 뒤에 키를 붙여넣고 저장<br>
        ③ 대시보드를 다시 실행</div>`;
    } else {
      $(kpiId).outerHTML = `<div class="keybox"><b>${name} 데이터를 불러오지 못했습니다.</b><br>${(m && m.error) || ''}</div>`;
    }
    return;
  }
  const s = m.sum, pts = m.yoy.map(([d,v]) => ({t:new Date(d+'T00:00:00'), d, v}));
  const [yy, mm] = s.month.split('-');
  $(kpiId).innerHTML = `<div class="value num">${levelFmt(s.level)}</div>
    <div class="meta num">${chip(s.yoy, '%', 1)} 전년 동월 대비<br>${yy}년 ${+mm}월 기준 · 전월 대비 ${s.mom>0?'+':''}${fmt(s.mom,1)}%</div>`;
  makeChart($(chartId), pts, null, color, {name, unit:'%', dec:1, yDec:1,
    tip: p => `<div class="d">${p.d.slice(0,7)}</div><b class="num">${p.v>0?'+':''}${fmt(p.v,1)}%</b>
      <span style="color:var(--text-secondary);margin-left:6px">전년 동월 대비</span>`});
}
m2Block('kr', 'kKr', 'cKr', 'lgKrWrap', 'var(--series-3)', '한국 M2', v => `${fmt(v/1000,1)}<small>조원</small>`);
m2Block('us', 'kUs', 'cUs', 'lgUsWrap', 'var(--series-4)', '미국 M2', v => `$${fmt(v/1000,2)}<small>조</small>`);

// ── KRX 금 ──
(() => {
  const K = D.krx || {};
  if (!K.don) {
    $('lgKrx').style.display = 'none'; $('cKrx').style.display = 'none';
    $('kKrx').outerHTML = K.error === 'NO_KEY'
      ? `<div class="keybox"><b>공공데이터포털 인증키가 필요합니다.</b><br>
        ① <a href="https://www.data.go.kr/data/15094805/openapi.do" target="_blank">공공데이터포털 '금융위원회_일반상품시세정보'</a> 에서 로그인 후 <b>활용신청</b><br>
        ② 마이페이지 → 개발계정에서 <b>일반 인증키(Decoding)</b> 복사<br>
        ③ PC: <code>api_keys.txt</code> 에 <code>DATAGO=키</code> · 폰: GitHub 비밀 <code>DATAGO_KEY</code> 에 등록</div>`
      : `<div class="keybox"><b>KRX 금 시세를 불러오지 못했습니다.</b><br>${K.error || ''}</div>`;
    return;
  }
  const s = K.sum;
  const prem = s.prem ? `<br>국제 금 원화 환산보다 <b>${s.prem.pct>0?'+':''}${fmt(s.prem.pct,1)}%</b> ${s.prem.pct>=0?'비쌈':'쌈'} (${s.prem.date})` : '';
  $('kKrx').innerHTML = `<div class="value num">${fmt(s.don,0)}<small>원/돈</small></div>
    <div class="meta num">${chip(s.chg,'%',2)} 전일 대비 · 1g ${fmt(s.gram,0)}원 · ${s.date} 기준${prem}</div>`;
  makeChart($('cKrx'), K.don.map(([d,v]) => ({t:new Date(d+'T00:00:00'), d, v})), null, 'var(--series-gold-kr)',
    {name:'KRX 금 (원/돈)', unit:'원', dec:0, yDec:0, yFmt: v => `${fmt(v/10000,0)}만`,
     tip: p => `<div class="d">${p.d}</div><b class="num">${fmt(p.v,0)}원</b><span style="color:var(--text-secondary);margin-left:6px">/1돈 · 1g ${fmt(p.v/3.75,0)}원</span>`});
})();

// ── 금 시세 ──
(() => {
  const G = D.gold || {};
  const parts = [['usd','kGoldUsd','cGoldUsd','lgGoldUsd'], ['krw','kGoldKrw','cGoldKrw','lgGoldKrw']];
  if (!G.usd) {
    parts.forEach(([, k, c, lg]) => { $(lg).style.display = 'none'; $(c).style.display = 'none';
      $(k).outerHTML = `<div class="keybox"><b>금 시세를 불러오지 못했습니다.</b><br>${G.error || ''}</div>`; });
    return;
  }
  const s = G.sum, toPts = a => a.map(([d,v]) => ({t:new Date(d+'T00:00:00'), d, v}));
  $('kGoldUsd').innerHTML = `<div class="value num">$${fmt(s.usd,1)}<small>/oz</small></div>
    <div class="meta num">${chip(s.usd_chg,'%',2)} 전일 대비<br>${s.date} 기준</div>`;
  $('kGoldKrw').innerHTML = `<div class="value num">${fmt(s.don,0)}<small>원/돈</small></div>
    <div class="meta num">${chip(s.don_chg,'%',2)} 전일 대비 (환율 포함)<br>1g ${fmt(s.gram,0)}원</div>`;
  makeChart($('cGoldUsd'), toPts(G.usd), null, 'var(--series-gold)', {name:'국제 금 (달러/온스)', unit:'', dec:1, yDec:0,
    tip: p => `<div class="d">${p.d}</div><b class="num">$${fmt(p.v,1)}</b><span style="color:var(--text-secondary);margin-left:6px">/온스</span>`});
  makeChart($('cGoldKrw'), toPts(G.krw), null, 'var(--series-gold)', {name:'금 원화 환산 (원/돈)', unit:'원', dec:0, yDec:0, yFmt: v => `${fmt(v/10000,0)}만`,
    tip: p => `<div class="d">${p.d}</div><b class="num">${fmt(p.v,0)}원</b><span style="color:var(--text-secondary);margin-left:6px">/1돈 · 1g ${fmt(p.v/3.75,0)}원</span>`});
})();

const renderAll = () => charts.forEach(c => c.render());
renderAll();
let rz; addEventListener('resize', () => { clearTimeout(rz); rz = setTimeout(renderAll, 120); });
</script>
</body>
</html>
"""


if __name__ == "__main__":
    sys.exit(main())
