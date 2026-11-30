"""QQQI 배당 트래커 데이터 자동 갱신.

GitHub Actions가 매일 실행한다. 새 데이터가 있을 때만 data/*.json 을 고치고,
결과를 .run/ 폴더에 남겨 워크플로가 커밋·이슈 생성 여부를 판단하게 한다.

  .run/changed         데이터가 바뀌었으면 생성 (엑셀 재생성·커밋 트리거)
  .run/new_dividend.md 새 QQQI 분배가 추가됐으면 생성 (알림 이슈 본문)
  .run/errors.md       수집 실패·검증 실패가 있으면 생성 (경고 이슈 본문)

출처 (2026-11-28 실측 — 막힌 곳은 README '출처와 접속 방법' 표)
  분배   NEOS 공식 페이지의 분배 이력 표(선공시 일정 포함) + Nasdaq.com 분배 이력 → 서로 대조, 예비는 stockanalysis
  주가   Yahoo(종가·수정주가) → Nasdaq.com 종가 + 분배 재투자 수정주가 직접 계산
  보유   NEOS 공식 보유종목 CSV(매 영업일 갱신, 주식 + NDX 콜옵션 매도 + 현금)
  수익률 NEOS 공식 페이지(분배율·12개월 분배율·30일 SEC 수익률 = 매월 말 기준, NAV·순자산 = 전 영업일 기준)
  일정   NEOS 분배 이력 표에 금액 없이 올라온 예정 행
  섹터   NEOS CSV에 섹터가 없어 data/sector_map.json → 위키백과 S&P 500 표로 보충

로컬 실행:  python scripts/update.py          (전체)
            python scripts/update.py --only dividends
            python scripts/update.py --selftest   (네트워크 없이 파서 점검)
"""
import argparse
import datetime as dt
import html
import json
import re
import sys
import time
from pathlib import Path

import requests

sys.path.insert(0, str(Path(__file__).resolve().parent))
import holdings_lib as HL  # noqa: E402
import tr_compare as TRC  # noqa: E402

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "data"
RUN = ROOT / ".run"
KST = dt.timezone(dt.timedelta(hours=9))
TODAY = dt.datetime.now(KST).date()

UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/128.0.0.0 Safari/537.36")
ISIN = "US78433H6751"
NEOS_PAGE = "https://neosfunds.com/qqqi/"
NEOS_HOLD = "https://neosfunds.com/wp-admin/admin-ajax.php?action=download_holdings_csv&ticker=QQQI"
NASDAQ_DIV = "https://api.nasdaq.com/api/quote/QQQI/dividends?assetclass=etf"
NASDAQ_PX = ("https://api.nasdaq.com/api/quote/QQQI/historical?assetclass=etf"
             "&fromdate=2024-01-01&limit=9999&todate={d}")
SA_DIV = "https://stockanalysis.com/etf/qqqi/dividend/"

# 새 분배가 직전 분배 대비 이 범위를 벗어나면 반영하지 않고 경고만 남긴다.
# 2024-02 ~ 2026-11 월간 변화(33회): 표준편차 4.8%p, 최대 절댓값 20%(분배금 0.5838~0.7xx 사이를 오감).
# 최대 변동의 약 1.75배인 ±35% — 소수점 밀림·종목 혼동 같은 자료 오류만 걸러낸다.
MAX_CHANGE = 0.35
# NEOS 표(소수 4자리)와 Nasdaq.com(소수 4~7자리)이 같은 분배인지 보는 허용 차. 4자리 반올림 오차(5e-5)보다 조금 크게.
AMT_TOL = 6e-5

_cache: dict = {}

errors: list[str] = []
notes: list[str] = []  # 매일 이슈를 만들 정도는 아닌 참고사항 (새 분배 알림에만 덧붙임)
changed: list[str] = []


def load(name):
    return json.loads((DATA / f"{name}.json").read_text(encoding="utf-8"))


def save(name, obj):
    (DATA / f"{name}.json").write_text(json.dumps(obj, ensure_ascii=False, indent=1) + "\n", encoding="utf-8")


def get(url, *, referer=None, timeout=30, tries=3, accept="text/html,application/json,*/*"):
    """NEOS·Nasdaq·다음·네이버 증권은 일반 요청으로 열린다(2026-11-28 실측, curl_cffi 불필요). FunETF는 이 PC에서만 열리고 GitHub 러너 IP에는 403(2026-11-30).
    막히면 curl_cffi(크롬 흉내)로 한 번 더 시도한다."""
    h = {"User-Agent": UA, "Accept": accept, "Accept-Language": "en-US,en;q=0.9,ko;q=0.8"}
    if referer:
        h["Referer"] = referer
    last = None
    for i in range(tries):
        try:
            r = requests.get(url, headers=h, timeout=timeout)
            if r.status_code == 200 and r.content:
                return r
            last = f"HTTP {r.status_code}"
            if r.status_code in (401, 403) and i == tries - 1:
                from curl_cffi import requests as cr
                r = cr.get(url, impersonate="chrome", headers={"Referer": referer} if referer else None,
                           timeout=timeout)
                if r.status_code == 200 and r.content:
                    return r
                last = f"HTTP {r.status_code} (curl_cffi)"
        except Exception as e:  # noqa: BLE001  네트워크 오류는 재시도
            last = str(e)
        time.sleep(2 * (i + 1))
    raise RuntimeError(f"{url} → {last}")


def mdy(s):
    return dt.datetime.strptime(s.strip(), "%m/%d/%Y").date().isoformat()


# ---------------------------------------------------------------- NEOS 공식 페이지
D = r"(\d\d/\d\d/\d{4})"
DIST_ROW = re.compile(rf"^{D}\n{D}\n{D}\n{D}(?:\n\$([\d.]+))?$", re.M)


def neos_text(html_text):
    """페이지 HTML → 태그를 줄바꿈으로 바꾼 글자(스크립트·스타일 제외). ISIN 이 안 보이면 다른 페이지."""
    t = re.sub(r"(?is)<(script|style)\b.*?</\1>", "\n", html_text)
    t = html.unescape(re.sub(r"<[^>]+>", "\n", t)).replace("\xa0", " ")
    t = "\n".join(x.strip() for x in t.split("\n") if x.strip())
    if ISIN not in t:
        raise RuntimeError("NEOS 페이지에서 QQQI의 ISIN을 찾지 못함 (주소·페이지 개편 확인 필요)")
    return t


def parse_neos_page(t):
    """NEOS QQQI 페이지 글자 → 분배 이력·수익률·NAV·순자산. 형식이 바뀌어 못 읽으면 RuntimeError.
    분배 이력: (declared, ex, record, pay, amount|None). 2024-05 이전(T+2 결제)에는 NEOS 표의 'Ex-Div'·'Record' 칸이
    바뀌어 적혀 있어(배당락이 기준일보다 하루 앞서야 함) 이른 날짜를 배당락일로 쓴다 — Nasdaq.com 34건과 모두 같음."""
    def one(pat, text=t, flags=re.M):
        m = re.search(pat, text, flags)
        if not m:
            raise RuntimeError(f"NEOS 페이지에서 '{pat[:40]}' 를 찾지 못함 (형식 개편 확인 필요)")
        return m

    hist = t.split("Distribution History", 1)
    if len(hist) < 2:
        raise RuntimeError("NEOS 페이지에서 분배 이력 표를 찾지 못함")
    body = hist[1].split("Any return of capital", 1)[0]
    rows = []
    for m in DIST_ROW.finditer(body):
        decl, a, b, pay, amt = m.groups()
        a, b = mdy(a), mdy(b)
        rows.append(dict(declared=mdy(decl), ex=min(a, b), record=max(a, b), pay=mdy(pay),
                         amount=float(amt) if amt else None))
    if len(rows) < 30:
        raise RuntimeError(f"NEOS 분배 이력 표에서 {len(rows)}행만 읽음")

    nav = one(rf"^Data as of:? {D}\nClosing NAV Price\nSpacer column\nNet Asset Value\n\$([\d,.]+)$")
    det = t[t.index("Fund Details"):]
    dist = t[one(r"^Distribution Information\n\(as of " + D[1:-1] + r"\)$").start():]
    dist_asof = one(r"^\(as of " + D + r"\)$", dist).group(1)
    pct = lambda label, text=dist: round(float(one(rf"^{label}\n(-?[\d.]+)%$", text).group(1)) / 100, 6)
    out = dict(
        dist=rows,
        nav=dict(value=float(nav.group(2).replace(",", "")), asOf=mdy(nav.group(1))),
        aum=dict(value=int(one(r"^Net Assets\n\$([\d,]+)$", det).group(1).replace(",", "")),
                 asOf=mdy(one(rf"^As of: {D}$", det).group(1))),
        expense=pct(r"Total Annual Fund Operating Expenses", det),
        dist_yield=dict(value=pct("Distribution Rate"), asOf=mdy(dist_asof)),
        rolling_12m=dict(value=pct(r"12-Month Trailing Distribution Rate"), asOf=mdy(dist_asof)),
        sec_yield=dict(value=pct(r"30-Day SEC Yield"), asOf=mdy(dist_asof)),
    )
    for k in ("dist_yield", "rolling_12m", "sec_yield"):  # 분배율 14% 안팎, SEC 수익률은 음수도 나온다(옵션 비용)
        if not -0.2 < out[k]["value"] < 0.4:
            raise RuntimeError(f"NEOS {k} 값이 이상함: {out[k]}")
    if not 5 < out["nav"]["value"] < 500:
        raise RuntimeError(f"NEOS NAV 값이 이상함: {out['nav']}")
    return out


def neos():
    """NEOS 페이지 파싱 결과(한 번만 받는다)."""
    if "neos" not in _cache:
        _cache["neos"] = parse_neos_page(neos_text(get(NEOS_PAGE).text))
    return _cache["neos"]


# ---------------------------------------------------------------- QQQI 분배
def fetch_neos_distributions():
    """NEOS 공식 표 → 금액이 있는 행(공식) / 금액 없이 올라온 예정 행."""
    rows = neos()["dist"]
    done = [dict(ex=r["ex"], record=r["record"], pay=r["pay"], amount=r["amount"], source="NEOS 공식")
            for r in rows if r["amount"] is not None]
    return done, [r for r in rows if r["amount"] is None]


def fetch_nasdaq_distributions():
    """Nasdaq.com 분배 이력 전체(배당락일·기준일·지급일·금액)."""
    j = get(NASDAQ_DIV, accept="application/json").json()
    rows = []
    for x in ((j.get("data") or {}).get("dividends") or {}).get("rows") or []:
        if (x.get("type") or "").lower() != "cash":
            continue
        rows.append(dict(ex=mdy(x["exOrEffDate"]), record=mdy(x["recordDate"]), pay=mdy(x["paymentDate"]),
                         amount=round(float(x["amount"].replace("$", "").replace(",", "")), 7),
                         source="Nasdaq.com(예비)"))
    if not rows:
        raise RuntimeError("Nasdaq.com 분배 표가 비어 있음")
    return rows


def fetch_stockanalysis_distributions():
    """Nasdaq.com도 막혔을 때의 예비 출처(무료 화면은 최근 20건)."""
    r = get(SA_DIV)
    rows = []
    pat = re.compile(r"(\w{3} \d{1,2}, \d{4})\s*\|\s*\$([\d.]+)\s*\|\s*(\w{3} \d{1,2}, \d{4})\s*\|\s*(\w{3} \d{1,2}, \d{4})")
    plain = re.sub(r"<[^>]+>", "|", r.text)
    plain = re.sub(r"(\|\s*)+", "| ", plain)
    f = lambda s: dt.datetime.strptime(s, "%b %d, %Y").date().isoformat()
    for m in pat.finditer(plain):
        rows.append(dict(ex=f(m.group(1)), record=f(m.group(3)), pay=f(m.group(4)),
                         amount=float(m.group(2)), source="stockanalysis(예비)"))
    if not rows:
        raise RuntimeError("stockanalysis 분배 표를 읽지 못함")
    return rows


def update_dividends():
    divs = load("dividends")
    known = {d["ex"] for d in divs}
    src: dict[str, dict] = {}
    try:
        backup = fetch_nasdaq_distributions()
    except Exception as e:  # noqa: BLE001
        notes.append(f"Nasdaq.com 분배 이력 접근 실패({e}) → stockanalysis로 대신 확인")
        try:
            backup = fetch_stockanalysis_distributions()
        except Exception as e2:  # noqa: BLE001
            backup = []
            notes.append(f"stockanalysis 분배 표도 실패: {e2}")
    for r in backup:
        src[r["ex"]] = r
    try:
        official, _ = fetch_neos_distributions()
    except Exception as e:  # noqa: BLE001
        official = []
        notes.append(f"NEOS 공식 분배 이력 접근 실패: {e}")
    for o in official:
        b = src.get(o["ex"])
        if b and abs(b["amount"] - o["amount"]) > AMT_TOL:
            errors.append(f"분배 금액이 출처마다 다름: NEOS {o['amount']} / {b['source']} {b['amount']} "
                          f"({o['ex']}) — NEOS 값으로 반영")
        if b and (b["pay"] != o["pay"] or b["record"] != o["record"]):
            errors.append(f"분배 날짜가 출처마다 다름({o['ex']}): NEOS 기준 {o['record']}·지급 {o['pay']} / "
                          f"{b['source']} 기준 {b['record']}·지급 {b['pay']} — NEOS 값으로 반영")
        if b and abs(b["amount"] - o["amount"]) <= AMT_TOL:
            o = {**o, "amount": b["amount"], "source": "NEOS 공식 (Nasdaq.com 대조)"}  # 소수 자릿수가 더 긴 Nasdaq 값을 쓴다
        src[o["ex"]] = o
    if not src:
        errors.append("분배 출처(NEOS·Nasdaq.com·stockanalysis)를 모두 읽지 못함")

    added = []
    boot = not divs  # 빈 파일 첫 채우기: 과거 이력은 NEOS·Nasdaq.com 대조로 확인했으므로 변화율 보류를 쓰지 않는다
    for r in sorted(src.values(), key=lambda x: x["ex"]):
        if r["ex"] in known:
            continue
        if r["pay"] < r["ex"] or (divs and r["ex"] <= divs[-1]["ex"]):
            errors.append(f"날짜 이상으로 보류: {r}")
            continue
        chg = None
        if divs:
            prev = divs[-1]
            chg = r["amount"] / prev["amount"] - 1
            if abs(chg) > MAX_CHANGE and not boot:
                errors.append(f"직전 대비 {chg:+.1%} 변화로 보류 (특별분배 또는 자료 오류 여부 확인 필요): {r}")
                continue
            # '분배월'은 지급일의 달로 센다
            if r["pay"][:7] == prev["pay"][:7]:
                errors.append(f"같은 달(지급월) 두 번째 분배라 보류 (특별분배 여부 확인 필요): {r}")
                continue
        r = {**r, "close": None, "fx": None}
        if not boot:  # 처음 채울 때(빈 파일)는 added 표시를 남기지 않는다
            r["added"] = TODAY.isoformat()
        divs.append(r)
        known.add(r["ex"])
        added.append((r, chg))

    # 기존 행 금액·날짜 정정 감지 — 자동 반영하지 않고 알림만
    for d in divs:
        s = src.get(d["ex"])
        if not s:
            continue
        if abs(s["amount"] - d["amount"]) > AMT_TOL:
            errors.append(f"{s['source']} 금액이 기존 기록과 다름: {d['ex']} 기존 {d['amount']} / 출처 {s['amount']}")
        if s["pay"] != d["pay"]:
            errors.append(f"{s['source']} 지급일이 기존 기록과 다름: {d['ex']} 기존 {d['pay']} / 출처 {s['pay']}")
        # 예비 출처로 넣은 행을 NEOS 공식 값으로 확인하면 출처 표기를 올린다
        if s["source"].startswith("NEOS") and d["source"] != s["source"] and abs(s["amount"] - d["amount"]) <= AMT_TOL:
            d["source"] = s["source"]
            changed.append("dividends")

    save("dividends", divs)
    if added:
        changed.append("dividends")
        if not boot:  # 첫 채우기는 알림 이슈를 만들지 않는다
            lines = ["| 배당락일 | 지급일 | 분배금 | 직전 대비 | 출처 |", "|---|---|---|---|---|"]
            for r, chg in added:
                lines.append(f"| {r['ex']} | {r['pay']} | ${r['amount']:.4f} | "
                             f"{'' if chg is None else f'{chg:+.2%}'} | {r['source']} |")
            (RUN / "new_dividend.md").write_text(
                "QQQI 새 분배가 트래커에 반영됐습니다.\n\n" + "\n".join(lines) +
                "\n\n배당락일 종가는 배당락일 장 마감 뒤, 지급일 환율은 지급일이 지난 뒤 자동으로 채워집니다.\n" +
                ("".join(f"\n> {n}" for n in notes)), encoding="utf-8")
    return [r for r, _ in added]


def fill_close(divs, prices):
    """배당락일 종가(분배 미반영 실제 종가)를 주가 이력에서 채운다."""
    px = {r[0]: r[1] for r in prices["rows"]}
    for d in divs:
        if d.get("close") is None and d["ex"] in px:
            d["close"] = px[d["ex"]]
            changed.append("close")


def fill_fx(divs):
    need = [d for d in divs if d.get("fx") is None and d["pay"] <= TODAY.isoformat()]
    if not need:
        return
    try:
        rates = {}
        for page in range(1, 20):
            r = get("https://finance.daum.net/api/exchanges/FRX.KRWUSD/days?symbolCode=FRX.KRWUSD"
                    f"&page={page}&perPage=100&pagination=true",
                    referer="https://finance.daum.net/exchanges/FRX.KRWUSD")
            data = r.json().get("data") or []
            for x in data:
                rates[x["date"][:10]] = x["basePrice"]
            if not data or min(rates) <= min(d["pay"] for d in need):
                break
            time.sleep(0.5)
        for d in need:
            day = dt.date.fromisoformat(d["pay"])
            for back in range(7):  # 지급일이 국내 휴일이면 직전 영업일
                k = (day - dt.timedelta(days=back)).isoformat()
                if k in rates:
                    d["fx"] = rates[k]
                    changed.append("fx")
                    break
    except Exception as e:  # noqa: BLE001
        errors.append(f"지급일 환율(다음금융, 하나은행 고시) 수집 실패: {e}")


# ---------------------------------------------------------------- 주가 흐름
def adj_from_dividends(rows, divs):
    """종가 + 분배금으로 배당 재투자 수정주가 계산 (Yahoo Adj Close와 같은 방식).
    배당락일마다 그 전날까지의 값에 (1 - 분배금 ÷ 전날 종가)를 곱한다."""
    amt = {d["ex"]: d["amount"] for d in divs}
    out = [list(r) for r in rows]
    f = 1.0
    for i in range(len(out) - 1, -1, -1):
        out[i][2] = round(out[i][1] * f, 4)
        a = amt.get(out[i][0])
        if a and i > 0:
            f *= 1 - a / out[i - 1][1]
    return out


def fetch_prices_yahoo():
    import yfinance as yf
    px = yf.download("QQQI", period="max", progress=False, auto_adjust=False)
    c, a = px["Close"], px["Adj Close"]
    if hasattr(c, "columns"):
        c, a = c.iloc[:, 0], a.iloc[:, 0]
    rows = [[i.strftime("%Y-%m-%d"), round(float(cv), 4), round(float(av), 4)]
            for i, cv, av in zip(px.index, c, a) if cv == cv and av == av]
    if len(rows) < 100:
        raise RuntimeError(f"Yahoo 주가가 {len(rows)}행뿐")
    return rows, "Yahoo Finance (종가·Adj Close)"


def fetch_prices_nasdaq(divs):
    j = get(NASDAQ_PX.format(d=TODAY.isoformat()), accept="application/json").json()
    rows = []
    for x in ((j.get("data") or {}).get("tradesTable") or {}).get("rows") or []:
        rows.append([mdy(x["date"]), round(float(x["close"].replace("$", "").replace(",", "")), 4), None])
    rows.sort()
    if len(rows) < 100:
        raise RuntimeError(f"Nasdaq.com 주가가 {len(rows)}행뿐")
    return adj_from_dividends(rows, divs), "Nasdaq.com 종가 + 분배 재투자 수정주가(직접 계산)"


def update_prices(divs, force=False):
    """일별 종가·배당재투자 수정주가 전체 이력. 7일마다(또는 새 분배 반영 시) 통째로 다시 받는다."""
    p = load("prices")
    if p.get("rows") and not force and (TODAY - dt.date.fromisoformat(p["asOf"])).days < 7:
        return p
    rows = src = None
    fails = []
    for fn in (fetch_prices_yahoo, lambda: fetch_prices_nasdaq(divs)):
        try:
            rows, src = fn()
            if p.get("rows") and (len(rows) < len(p["rows"]) - 5 or rows[0][0] != p["rows"][0][0]):
                raise RuntimeError(f"주가 이력이 기존보다 짧거나 시작일이 다름 ({len(rows)}행, 시작 {rows[0][0]})")
            break
        except Exception as e:  # noqa: BLE001
            fails.append(str(e)[:200])
            rows = None
    if not rows:
        notes.append("주가 갱신 실패: " + " / ".join(fails))
        return p
    if fails:
        notes.append("Yahoo 주가 실패 → Nasdaq.com 종가로 대신 갱신: " + fails[0])
    if rows[-1][0] != p.get("asOf") or force or src != p.get("source"):
        p = dict(asOf=rows[-1][0], source=src, rows=rows)
        save("prices", p)
        changed.append("prices")
    return p


# ---------------------------------------------------------------- 구성종목
OFFICIAL_STALE_DAYS = 10  # 공식 파일(매 영업일 갱신)을 이만큼 못 받으면 '확인 필요' 이슈


def update_holdings(force=False):
    """NEOS 공식 보유종목 CSV. 파일 날짜(Date 열)는 실제 자료일보다 하루 이상 뒤일 수 있다
    (2026-11-28: 파일 11/30·내용 11/27) → 기준일 = min(파일 날짜, NEOS 페이지 NAV 기준일), 파일 날짜는 fileDate 로 따로 남긴다."""
    h = HL.load("holdings")
    try:
        file_date, rows = HL.parse_neos_csv(get(NEOS_HOLD, referer=NEOS_PAGE, accept="text/csv,*/*").content.decode("utf-8-sig"))
        as_of = min(file_date, neos()["nav"]["asOf"])
        new = HL.official_holdings(as_of, rows, file_date=file_date)
        miss = HL.fill_item_sectors(new)  # NEOS CSV에는 섹터가 없다 → sector_map.json·위키백과로 보충
        if miss:
            notes.append(f"섹터를 못 찾은 종목('섹터 미확인'으로 표시): {', '.join(miss.values())}")
        if new["summary"]["stockCount"] < 50:
            raise RuntimeError(f"보유 주식이 {new['summary']['stockCount']}종목뿐 — 파일 형식 확인 필요")
        if force or as_of > h.get("asOf", ""):
            h = new
            HL.save("holdings", h)
            changed.append("holdings")
    except Exception as e:  # noqa: BLE001
        age = (TODAY - dt.date.fromisoformat(h["asOf"])).days if h.get("asOf") else 999
        msg = f"구성종목 공식 파일 수집 실패: {e} (기준일 {h.get('asOf')}, {age}일 경과)"
        (errors if age >= OFFICIAL_STALE_DAYS else notes).append(msg)
    if h.get("items"):
        monthly = HL.load("holdings_monthly")
        if HL.add_month(monthly, h) or force:
            HL.fill_sectors(monthly)  # 옛 달 names 의 빈 섹터 보충(못 찾은 종목 안내는 위에서 한다)
            HL.save_monthly(monthly)
            changed.append("holdings_monthly")


# ---------------------------------------------------------------- 공식 수익률·분배 일정
def update_official(meta, force=False):
    """NEOS 페이지의 분배율·12개월 분배율·30일 SEC 수익률(매월 말 기준)·NAV·순자산을 기준일과 함께 저장한다.
    NAV·순자산은 매일 바뀌므로 기준일이 7일 이상 새로워졌을 때(또는 월말 수치가 바뀔 때, 새 분배 반영 시)만 갱신해 매일 커밋을 막는다."""
    o = meta.setdefault("official", {})
    try:
        got = neos()
        old_nav = (o.get("nav") or {}).get("asOf")
        month_new = (o.get("sec_yield") or {}).get("asOf") != got["sec_yield"]["asOf"]
        nav_stale = (not old_nav or (dt.date.fromisoformat(got["nav"]["asOf"]) - dt.date.fromisoformat(old_nav)).days >= 7)
        if force or month_new or nav_stale:
            o.update({k: got[k] for k in ("sec_yield", "rolling_12m", "dist_yield", "nav", "aum", "expense")},
                     source="NEOS Funds QQQI 공식 페이지", url=NEOS_PAGE, checked=TODAY.isoformat())
            changed.append("official")
    except Exception as e:  # noqa: BLE001
        notes.append(f"NEOS 공식 수익률 갱신 실패: {e} (현재 SEC 기준일 {(o.get('sec_yield') or {}).get('asOf')})")


def update_schedule(meta, divs):
    """NEOS 분배 이력 표에 금액 없이 올라온 예정 행(선공시: 선언일·배당락일·기준일·지급일)을 meta.schedule.rows 에 둔다."""
    sch = meta.setdefault("schedule", dict(rows=[]))
    try:
        _, up = fetch_neos_distributions()
    except Exception as e:  # noqa: BLE001
        notes.append(f"NEOS 분배 예정 일정 읽기 실패: {e}")
        return
    last_ex = divs[-1]["ex"] if divs else ""
    rows = sorted([dict(ex=r["ex"], record=r["record"], pay=r["pay"], kind="income") for r in up if r["ex"] > last_ex],
                  key=lambda x: x["ex"])
    if rows != sch.get("rows"):
        sch.update(rows=rows, source="NEOS Funds QQQI 분배 이력 표(선공시 예정 행)", url=NEOS_PAGE, checked=TODAY.isoformat())
        changed.append("schedule")


def check_schedule(meta, divs):
    sch = meta.get("schedule") or {}
    last_ex = divs[-1]["ex"] if divs else ""
    if not any(r["ex"] > last_ex and r.get("kind") != "capgain" for r in sch.get("rows", [])):
        notes.append("다음 분배 예정일이 data/meta.json 의 schedule에 없습니다. "
                     "NEOS 페이지 분배 이력 표에 다음 달 예정 행이 올라왔는지 확인해 주세요.")


# ---------------------------------------------------------------- 국내 QQQI형 ETF
NAVER_ETF_DIV = ("https://m.stock.naver.com/front-api/stock/domestic/etf/dividendHistory/list"
                 "?code={c}&page=1&pageSize=50&firstPageSize=50")
NAVER_PRICE = "https://m.stock.naver.com/api/stock/{c}/price?pageSize=60&page={p}"


def kr_hist_funetf(e):
    """FunETF 분배 이력(1차). GitHub 러너(ubuntu) IP는 Cloudflare 403으로 막혀(2026-11-30 실측) 재시도하지 않는다."""
    r = get(f"https://www.funetf.co.kr/api/public/product/view/etfdividend?itemId={e['isin']}",
            referer="https://www.funetf.co.kr/", tries=1)
    hist = {x[0]: x for x in e["history"]}
    for x in r.json():
        d = x.get("gijunYmd")
        if d and x.get("divAmt") is not None:
            hist[d] = [d, float(x["divAmt"]), float(x.get("divRt") or 0)]
    return hist


def kr_hist_add_new(hist, divs, closes):
    """hist 에 없는 분배일만 더한다. 분배율 = 분배금 ÷ 직전 거래일 종가 (FunETF divRt 와 같은 계산:
    2026-11-30 실측, 이 폴더 국내 3종 + QQQI 국내 3종의 최근 12회씩 전부 소수 4자리까지 일치). 직전 종가가 없으면 지어내지 않고 실패."""
    hist = dict(hist)
    for d in sorted(set(divs) - set(hist)):
        if max(closes, default="") < d:  # 아직 그 날(또는 그 뒤) 시세가 없다 = 예정 분배일 → 직전 종가가 확정될 때까지 다음 실행으로 미룬다
            continue
        prev = [c for c in closes if c < d]
        if not prev:
            raise RuntimeError(f"{d} 직전 거래일 종가 없음")
        hist[d] = [d, divs[d], round(divs[d] / closes[max(prev)] * 100, 4)]
    return hist


def kr_hist_naver(code, e):
    """네이버 증권(2차, 러너에서 열림 2026-11-30 실측). 분배일·금액은 FunETF와 6종 전 이력 일치, 새 분배일만 더한다."""
    r = get(NAVER_ETF_DIV.format(c=code), tries=2, accept="application/json")
    divs = {x["exDividendAt"].replace(".", ""): float(x["dividendAmount"])
            for x in r.json()["result"]["result"] if x.get("exDividendAt") and x.get("dividendAmount") is not None}
    hist = {x[0]: x for x in e["history"]}
    new = sorted(set(divs) - set(hist))
    if not new:
        return hist
    closes, page = {}, 1
    while page <= 10:  # 최신순 일별 종가를 가장 이른 새 분배일 이전 거래일까지
        rows = get(NAVER_PRICE.format(c=code, p=page), tries=2, accept="application/json").json()
        if not rows:
            break
        closes.update({x["localTradedAt"].replace("-", ""): int(x["closePrice"].replace(",", "")) for x in rows})
        if min(closes) < new[0]:
            break
        page += 1
    return kr_hist_add_new(hist, divs, closes)


def update_kr_etf():
    k = load("kr_etf")
    before = json.dumps(k, ensure_ascii=False)
    for code in k["order"]:
        e = k["etfs"][code]
        hist = None
        try:
            hist = kr_hist_funetf(e)
        except Exception as ex_f:  # noqa: BLE001
            try:
                hist = kr_hist_naver(code, e)
                notes.append(f"{e['name']} 분배금: FunETF 실패({ex_f}) → 네이버 증권으로 수집")
            except Exception as ex_n:  # noqa: BLE001
                errors.append(f"{e['name']} 분배금 수집 실패 — FunETF: {ex_f} / 네이버 증권: {ex_n}")
        if hist:
            e["history"] = [hist[d] for d in sorted(hist)]
        time.sleep(1)
    if json.dumps(k, ensure_ascii=False) != before:
        save("kr_etf", k)
        changed.append("kr_etf")


# ---------------------------------------------------------------- 국내 QQQI형 실부담비용 (KOFIA)
KOFIA_URL = "https://dis.kofia.or.kr/proframeWeb/XMLSERVICES/"


def fetch_kofia_costs(basis):
    """금융투자협회 전자공시 '펀드별 보수비용비교' (상장지수 펀드 전체). 단위 %. 미공개 기준일은 빈 목록."""
    import xml.etree.ElementTree as ET
    payload = ('<?xml version="1.0" encoding="utf-8"?><message><proframeHeader>'
               '<pfmAppName>FS-DIS2</pfmAppName><pfmSvcName>DISFundFeeCmsSO</pfmSvcName>'
               '<pfmFnName>select</pfmFnName></proframeHeader><systemHeader></systemHeader>'
               f'<DISCondFuncDTO><tmpV30>{basis}</tmpV30><tmpV11></tmpV11><tmpV12>상장지수</tmpV12>'
               '<tmpV3></tmpV3><tmpV5></tmpV5><tmpV4></tmpV4></DISCondFuncDTO></message>')
    last = None
    for i in range(4):  # 응답이 1.6MB라 중간에 끊기는 일이 잦다 → 재시도
        try:
            r = requests.post(KOFIA_URL, data=payload.encode("utf-8"), timeout=120,
                              headers={"Content-Type": "application/xml; charset=UTF-8", "User-Agent": UA})
            root = ET.fromstring(r.content.decode("utf-8"))
            break
        except Exception as e:  # noqa: BLE001
            last = e
            time.sleep(3 * (i + 1))
    else:
        raise RuntimeError(f"KOFIA 조회 실패: {last}")
    num = lambda x: float(x) if x not in (None, "") else 0.0
    out = {}
    for m in root.findall(".//selectMeta"):
        g = lambda t: ((m.find(t).text or "").strip() if m.find(t) is not None else "")
        if not g("tmpV2"):
            continue
        ter, sales, trade = num(g("tmpV12")), num(g("tmpV13")) + num(g("tmpV14")), num(g("tmpV16"))
        out[g("tmpV15")] = dict(total_fee=num(g("tmpV9")), other=num(g("tmpV11")), ter=ter, trading=trade,
                                sales=sales, real=round(ter + sales + trade, 4))
    return out


def update_real_cost():
    """월말 기준·약 한 달 뒤 공개. 저장된 기준일보다 새 달(지난달 말)이 공개됐으면 실부담비용을 바꾼다."""
    k = load("kr_etf")
    have = min((k["etfs"][c].get("cost") or {}).get("basis", "0000-00-00") for c in k["order"])
    first = TODAY.replace(day=1)
    month_end = first - dt.timedelta(days=1)          # 지난달 말일
    prev_end = month_end.replace(day=1) - dt.timedelta(days=1)  # 지지난달 말일 (지난달 말 기준이 아직 미공개일 때)
    cands = []
    for me in (month_end, prev_end):
        if me.isoformat() <= have:
            break
        d, n = me, 0
        while n < 4:
            if d.weekday() < 5:
                cands.append(d)
                n += 1
            d -= dt.timedelta(days=1)
    if not cands:
        return
    try:
        for b in cands:
            rows = fetch_kofia_costs(b.strftime("%Y%m%d"))
            if len(rows) < 500:  # 미공개(0건) 또는 휴일
                continue
            missing = []
            for c in k["order"]:
                e = k["etfs"][c]
                code = (e.get("cost") or {}).get("kofia_code")
                if code in rows:
                    e["cost"] = dict(basis=b.isoformat(), **rows[code], kofia_code=code)
                    e["fee"] = round(rows[code]["total_fee"] / 100, 6)
                else:
                    missing.append(e["name"])
            if missing:
                errors.append(f"KOFIA {b} 실부담비용에서 못 찾은 종목: {', '.join(missing)} (kofia_code 확인 필요)")
            k["fee_source"] = f"KOFIA 금융투자협회 전자공시 {b.isoformat()}"
            save("kr_etf", k)
            changed.append("kr_etf")
            notes.append(f"국내 QQQI형 실부담비용을 KOFIA {b} 기준으로 갱신")
            return
    except Exception as e:  # noqa: BLE001
        notes.append(f"KOFIA 실부담비용 조회 실패: {e}")


# ---------------------------------------------------------------- TR 비교
def update_tr_compare():
    """QQQI·JEPQ·QQQ·SCHD·SPY 배당 재투자 비교 지수(data/tr_compare.json). scripts/tr_compare.py 참고.
    7일마다 통째로 다시 받는다. 실패하면 기존 값을 두고, 14일 넘게 못 받으면 '확인 필요' 이슈."""
    old = load("tr_compare") if (DATA / "tr_compare.json").exists() else None
    age = (TODAY - dt.date.fromisoformat(old["asOf"])).days if old else 999
    if age < TRC.REFRESH_DAYS:
        return
    try:
        new = TRC.fetch(old)
    except Exception as e:  # noqa: BLE001
        (errors if age >= TRC.STALE_DAYS else notes).append(f"TR 비교(Yahoo {len(TRC.TICKERS)}종) 갱신 실패, 기존 값 유지 ({old and old['asOf']}): {str(e)[:200]}")
        return
    if new != old:
        save("tr_compare", new)
        changed.append("tr_compare")


# ---------------------------------------------------------------- 파서 점검 (네트워크 없음)
def selftest():
    row = lambda d, e, r, p, a: f"{d}\n{e}\n{r}\n{p}" + (f"\n${a}" if a else "")
    hist = "\n".join([row("01/20/2026", "01/21/2026", "01/21/2026", "01/23/2026", "0.6359")] * 29
                     + [row("02/20/2024", "02/22/2024", "02/21/2024", "02/26/2024", "0.4400"),  # T+2 시기: 칸이 바뀐 행
                        row("12/15/2026", "12/16/2026", "12/16/2026", "12/18/2026", None)])
    t = ("Fund Details\nAs of: 11/27/2026\nISIN\nUS78433H6751\nTotal Annual Fund Operating Expenses\n0.68%\n"
         "Net Assets\n$14,506,283,466\nPricing Information\nData as of 11/27/2026\nClosing NAV Price\nSpacer column\n"
         "Net Asset Value\n$48.58\nDaily Change ($)\n$1.22\nDistribution Information\n(as of 10/31/2026)\n"
         "Distribution Rate\n14.09%\n12-Month Trailing Distribution Rate\n14.13%\nDistribution Amount / Share ($)\n$0.6343\n"
         "30-Day SEC Yield\n-0.05%\nDistribution History\n2026\nDeclaration Date\nAmount ($)\n" + hist +
         "\nAny return of capital amount shown is a preliminary estimate")
    p = parse_neos_page(neos_text("<p>" + t.replace("\n", "</p><p>") + "</p><script>x</script>"))
    assert len(p["dist"]) == 31 and p["dist"][-1] == dict(declared="2026-12-15", ex="2026-12-16", record="2026-12-16",
                                                          pay="2026-12-18", amount=None), p["dist"][-1]
    assert p["dist"][-2] == dict(declared="2024-02-20", ex="2024-02-21", record="2024-02-22", pay="2024-02-26", amount=0.44)
    assert p["nav"] == dict(value=48.58, asOf="2026-11-27") and p["aum"] == dict(value=14506283466, asOf="2026-11-27")
    assert p["sec_yield"] == dict(value=-0.0005, asOf="2026-10-31") and p["dist_yield"]["value"] == 0.1409
    assert p["rolling_12m"]["value"] == 0.1413 and p["expense"] == 0.0068
    try:
        parse_neos_page(t.replace("Closing NAV Price", "Closing"))
    except RuntimeError:
        pass
    else:
        raise AssertionError("형식이 바뀌면 RuntimeError 여야 함")
    a = adj_from_dividends([["2026-01-02", 100.0, None], ["2026-01-05", 99.0, None], ["2026-01-06", 100.0, None]],
                           [dict(ex="2026-01-06", amount=1.0)])
    assert a[-1][2] == 100.0 and a[1][2] == 98.0 and a[0][2] == 98.9899, a  # 배당락일 전 값은 (1-1/99)배로 낮아진다
    # 국내 분배 이력 보강(네이버 출처): 새 분배일만 더하고, 분배율 = 분배금 ÷ 직전 거래일 종가(소수 4자리)
    h0 = {"20261014": ["20261014", 115.0, 0.9961]}
    h1 = kr_hist_add_new(h0, {"20261014": 115.0, "20261112": 110.0}, {"20261110": 11040, "20261111": 11015, "20261112": 10900})
    assert h1["20261112"] == ["20261112", 110.0, 0.9986] and h1["20261014"] == h0["20261014"], h1
    assert kr_hist_add_new(h0, {"20261201": 110.0}, {"20261112": 10900}) == h0  # 시세가 아직 없는 예정 분배일은 더하지 않는다
    try:
        kr_hist_add_new(h0, {"20261112": 110.0}, {"20261112": 10900})
    except RuntimeError:
        pass
    else:
        raise AssertionError("직전 종가가 없으면 실패해야 함")
    print("parse_neos_page · adj_from_dividends ok")


# ---------------------------------------------------------------- main
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--only", choices=["dividends", "prices", "holdings", "kr_etf"])
    ap.add_argument("--force-holdings", action="store_true")
    ap.add_argument("--selftest", action="store_true")
    a = ap.parse_args()
    if a.selftest:
        selftest()
        return 0
    RUN.mkdir(exist_ok=True)
    for f in RUN.glob("*"):
        f.unlink()

    meta = load("meta")
    divs = load("dividends")
    if a.only in (None, "dividends"):
        added = update_dividends()
        divs = load("dividends")
        update_official(meta, force=bool(added))
        update_schedule(meta, divs)
        check_schedule(meta, divs)
    if a.only in (None, "dividends", "prices"):
        prices = update_prices(divs, force="dividends" in changed)
        update_tr_compare()
        n0 = len(changed)
        fill_close(divs, prices)
        fill_fx(divs)
        if len(changed) > n0:
            save("dividends", divs)
    if a.only in (None, "holdings"):
        update_holdings(force=a.force_holdings)
    if a.only in (None, "kr_etf"):
        update_kr_etf()
        update_real_cost()

    if changed:
        meta["updated"] = TODAY.isoformat()
        save("meta", meta)
        (RUN / "changed").write_text(",".join(sorted(set(changed))), encoding="utf-8")
    if errors:
        (RUN / "errors.md").write_text("자동 갱신 중 확인이 필요한 항목이 있습니다.\n\n" +
                                       "\n".join(f"- {e}" for e in errors) + "\n", encoding="utf-8")
    print("changed:", sorted(set(changed)) or "없음")
    if notes:
        print("notes:", *notes, sep="\n  ")
    print("errors:", *errors, sep="\n  ") if errors else print("errors: 없음")
    return 0


if __name__ == "__main__":
    sys.exit(main())
