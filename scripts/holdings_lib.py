"""QQQI 구성종목 공통 함수 (표준 라이브러리).

NEOS 보유종목 CSV(admin-ajax download_holdings_csv) 한 장을 읽어 holdings.json 형태로 바꾸고,
매월 첫 기록을 holdings_monthly.json 에 남긴다.

종목 구분(type)
  stock  : 나스닥100 주식
  option : 나스닥100 지수(NDX) 콜옵션 매도 포지션. 수량·시장가치·비중이 음수(합계에서 빼는 줄)
  cash   : 현금·기타(MoneyMarketFlag=Y)
비중(weight)은 '그 줄 시장가치 ÷ 전체 시장가치(옵션 음수 포함) × 100'(합계 100). NEOS 가 적은 Weightings 는 officialWeight 로 함께 둔다.
CSV 에는 섹터 열이 없어 data/sector_map.json(GICS 섹터)으로 보충한다.
"""
import csv
import datetime as dt
import io
import json
import re
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "data"
SOURCE = "NEOS Funds QQQI 보유종목 (CSV)"


def is_stock(item):
    return item.get("type") == "stock"


def is_opt(item):
    return item.get("type") == "option"


def is_cash(item):
    return item.get("type") == "cash"


def _num(v):
    if v in (None, ""):
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    return float(str(v).replace(",", "").replace("%", "").strip() or 0)


def parse_neos_csv(text):
    """NEOS 보유종목 CSV 글자 → (파일 날짜 YYYY-MM-DD, 행 목록). 형식이 바뀌었으면 RuntimeError.
    구분: 종목 코드가 'NDX   YYMMDDC행사가' 모양이면 option(매도한 콜옵션, 수량·시장가치가 음수),
          MoneyMarketFlag 가 Y 인 줄 → cash, 나머지 → stock. 숫자는 '3,646,996'·'$358.54'·'9.01%' 같은 글자라 _num 으로 읽는다.
    officialWeight 는 NEOS 가 적은 Weightings(%)."""
    rows = list(csv.DictReader(io.StringIO(text.lstrip(chr(0xFEFF)))))
    need = {"Date", "StockTicker", "SecurityName", "Shares", "MarketValue", "Weightings", "MoneyMarketFlag"}
    if not rows or need - set(rows[0]):
        raise RuntimeError(f"NEOS 보유종목 CSV 머리글이 바뀜: {sorted(need - set(rows[0] if rows else []))} 없음")
    m = re.fullmatch(r"(\d{1,2})/(\d{1,2})/(\d{4})", rows[0]["Date"].strip())
    if not m:
        raise RuntimeError(f"NEOS 보유종목 CSV 날짜 형식이 이상함: {rows[0]['Date']}")
    file_date = dt.date(int(m.group(3)), int(m.group(1)), int(m.group(2))).isoformat()
    out = []
    for r in rows:
        tick = re.sub(r"\s+", " ", r["StockTicker"]).strip()
        om = re.fullmatch(r"NDX (\d{6})([CP])(\d{8})", tick)
        if om:
            typ, sec = "option", "OPTION"
        elif r["MoneyMarketFlag"].strip().upper() == "Y":
            typ, sec = "cash", "CASH"
        else:
            typ, sec = "stock", "EQUITY"
        out.append(dict(symbol=tick, name=r["SecurityName"].strip(), type=typ, secType=sec, sector="", industry="",
                        shares=_num(r["Shares"].replace("$", "")), mv=round(_num(r["MarketValue"].replace("$", "")), 2),
                        officialWeight=_num(r["Weightings"])))
    if sum(1 for x in out if x["type"] == "stock") < 80 or not any(x["type"] == "option" for x in out):
        raise RuntimeError(f"NEOS 보유종목 CSV 주식·옵션 줄이 너무 적음({len(out)}줄) — 형식 확인 필요")
    return file_date, out


def option_label(symbol):
    """'NDX 261218C29000000' → 'NDX 콜옵션 매도 · 2026-12-18 · 행사가 29,000' (화면·엑셀 표시용)."""
    m = re.fullmatch(r"NDX (\d{2})(\d{2})(\d{2})([CP])(\d{8})", symbol)
    if not m:
        return symbol
    return f"NDX {'콜' if m.group(4) == 'C' else '풋'}옵션 매도 · 20{m.group(1)}-{m.group(2)}-{m.group(3)} · 행사가 {int(m.group(5)) / 1000:,.0f}"


def official_holdings(as_of, rows, basis="official", source=SOURCE, file_date=None):
    """비중 weight = 그 줄 시장가치 ÷ 전체 시장가치(옵션 음수 포함) × 100 → 합계 100. 옵션은 음수 비중이다."""
    total = sum(r["mv"] for r in rows)
    items = [{**r, "weight": round(r["mv"] / total * 100, 6)} for r in rows]
    items.sort(key=lambda x: -x["weight"])
    opt = [i for i in items if is_opt(i)]
    summary = dict(
        stock=round(sum(i["weight"] for i in items if is_stock(i)), 4),
        opt=round(sum(i["weight"] for i in opt), 4),
        cash=round(sum(i["weight"] for i in items if is_cash(i)), 4),
        other=round(sum(i["weight"] for i in items if i["type"] == "other"), 4),
        stockCount=sum(1 for i in items if is_stock(i)), optCount=len(opt),
        totalMV=round(total, 2))
    return dict(asOf=as_of, basis=basis, source=source, **({"fileDate": file_date} if file_date else {}),
                official=dict(asOf=as_of, source=source), summary=summary, items=items)


def load(name):
    return json.loads((DATA / f"{name}.json").read_text(encoding="utf-8"))


def save(name, obj):
    (DATA / f"{name}.json").write_text(json.dumps(obj, ensure_ascii=False, indent=1) + "\n", encoding="utf-8")


def save_monthly(monthly):
    """한 달 = 한 줄로 저장 (파일 크기·커밋 차이를 작게)."""
    c = lambda o: json.dumps(o, ensure_ascii=False, separators=(",", ":"))
    head = {k: v for k, v in monthly.items() if k not in ("names", "months")}
    parts = ["{"] + [f"{c(k)}:{c(v)}," for k, v in head.items()]
    parts.append('"names":{')
    names = sorted(monthly["names"].items())
    parts += [f"{c(k)}:{c(v)}" + ("," if n < len(names) - 1 else "") for n, (k, v) in enumerate(names)]
    parts.append('},"months":[')
    ms = monthly["months"]
    parts += [c(m) + ("," if n < len(ms) - 1 else "") for n, m in enumerate(ms)]
    parts.append("]}")
    (DATA / "holdings_monthly.json").write_text("\n".join(parts) + "\n", encoding="utf-8")


def add_month(monthly, h):
    """그 달 기록이 없을 때만 추가(매월 처음 받은 공식 파일). 추가했으면 True.
    items 는 주식만 [기호, 비중%, 보유 주식 수]. 옵션·현금은 합계 비중만 남긴다.
    names 는 [이름, 섹터] — NEOS CSV 에 섹터가 없으므로 이미 채운 섹터는 지우지 않는다."""
    month = h["asOf"][:7]
    if any(m["month"] == month for m in monthly["months"]):
        return False
    items = h["items"]
    s = h["summary"]
    rec = dict(month=month, asOf=h["asOf"], basis=h["basis"], opt=s["opt"], optCount=s["optCount"], cash=s["cash"],
               items=[[i["symbol"], round(i["weight"], 4), i["shares"]]
                      for i in sorted(items, key=lambda x: -x["weight"]) if is_stock(i)])
    for i in items:
        if is_stock(i):
            monthly["names"][i["symbol"]] = [i["name"], i["sector"] or (monthly["names"].get(i["symbol"]) or ["", ""])[1]]
    monthly["months"].append(rec)
    monthly["months"].sort(key=lambda m: m["month"])
    return True


# ---------------------------------------------------------------- 섹터 보충 (NEOS CSV 에는 섹터가 없다)
# 순서: ① holdings_monthly names 에 이미 있는 섹터 ② data/sector_map.json ③ 위키백과 S&P 500 표의 GICS 섹터
#       ④ 못 찾으면 빈 값('섹터 미확인') — sector_map.json 에 손으로 적어 넣으면 다음부터 쓴다
# 섹터 이름은 GICS 11개 이름 그대로.
WIKI_SP500 = "https://en.wikipedia.org/w/api.php?action=query&prop=revisions&rvprop=content&rvslots=main&format=json&formatversion=2&titles=List_of_S%26P_500_companies"
WIKI_UA = "qqqi-tracker-research/1.0 (personal ETF dividend tracker)"  # 위키미디어는 자동 요청에 설명 있는 UA 를 요구한다(브라우저 흉내 UA 는 429)
GICS = {"Information Technology", "Health Care", "Financials", "Consumer Discretionary", "Communication Services",
        "Industrials", "Consumer Staples", "Energy", "Utilities", "Real Estate", "Materials"}


def load_sector_map():
    p = DATA / "sector_map.json"
    return json.loads(p.read_text(encoding="utf-8")) if p.exists() else {"note": "", "map": {}}


def save_sector_map(sm):
    """종목 하나 = 한 줄 (커밋 차이를 작게)."""
    sm["note"] = "종목 섹터 보충표(NEOS CSV 에는 섹터가 없음). map = 기호 → [GICS 섹터, 출처]. 출처: jpm-jepq(JEPQ 트래커가 쓰는 JPMorgan 공식 섹터) · wikipedia-sp500 · manual(손으로 확인)"
    c = lambda o: json.dumps(o, ensure_ascii=False, separators=(",", ":"))
    rows = ",\n".join(f"{c(k)}:{c(v)}" for k, v in sorted(sm["map"].items()))
    (DATA / "sector_map.json").write_text(f'{{"note":{c(sm["note"])},\n"map":{{\n{rows}\n}}}}\n', encoding="utf-8")


def fill_item_sectors(h):
    """h["items"] 주식에 GICS 섹터를 붙인다(sector_map → 없는 종목만 위키백과 조회 후 sector_map 에 저장).
    → 못 찾은 {기호: 이름}. 공식 CSV 를 받을 때마다 호출해야 holdings.json 에 섹터가 남는다."""
    sm = load_sector_map()
    stocks = [i for i in h["items"] if is_stock(i)]
    miss = {i["symbol"]: i["name"] for i in stocks if i["symbol"] not in sm["map"]}
    got = resolve_sectors(miss) if miss else {}
    if got:
        sm["map"].update(got)
        save_sector_map(sm)
    for i in stocks:
        i["sector"] = (sm["map"].get(i["symbol"]) or [""])[0]
    return {k: v for k, v in miss.items() if k not in got}


def apply_sectors(monthly, sm):
    """섹터가 빈 names 항목에만 sector_map 값을 넣는다. 채운 종목 수를 돌려준다."""
    n = 0
    for sym, v in monthly["names"].items():
        if not v[1] and sm["map"].get(sym):
            v[1] = sm["map"][sym][0]
            n += 1
    return n


def parse_wiki_sp500(text):
    """위키백과 S&P 500 구성종목 표(wikitext) → {티커: GICS 섹터}. 표 모양이 바뀌었으면 RuntimeError."""
    out = {}
    for row in text.split("\n|-"):
        m = re.search(r"Symbol\|([^}|]+)\}\}", row)
        c = re.split(r"\n\|\|?", "\n" + row.strip())
        if m and len(c) > 3 and c[3].strip() in GICS:
            out[m.group(1).strip()] = c[3].strip()
    if len(out) < 400:
        raise RuntimeError(f"위키백과 S&P 500 표에서 {len(out)}종목만 읽음 — 형식 확인 필요")
    return out


def resolve_sectors(missing):
    """missing {기호: 이름} → {기호: [섹터, 출처]}. 위키백과 표를 못 읽으면 빈 결과(다음 실행에서 다시 시도)."""
    import requests
    try:
        r = requests.get(WIKI_SP500, headers={"User-Agent": WIKI_UA}, timeout=30)
        wiki = parse_wiki_sp500(r.json()["query"]["pages"][0]["revisions"][0]["slots"]["main"]["content"])
    except Exception:  # noqa: BLE001
        return {}
    return {k: [wiki[k], "wikipedia-sp500"] for k in missing if k in wiki}


def fill_sectors(monthly):
    """sector_map 을 먼저 보고, 없는 종목만 resolve_sectors 로 새로 조회해 sector_map 에 저장한 뒤 names 에 적용한다.
    (monthly 는 호출한 쪽이 저장.) → (새로 붙인 종목 수, 못 찾은 {기호: 이름})"""
    sm = load_sector_map()
    apply_sectors(monthly, sm)
    miss = {k: v[0] for k, v in monthly["names"].items() if not v[1]}
    got = resolve_sectors(miss) if miss else {}
    if got:
        sm["map"].update(got)
        save_sector_map(sm)
        apply_sectors(monthly, sm)
    return len(got), {k: v for k, v in miss.items() if k not in got}


if __name__ == "__main__":  # 자체 점검: python scripts/holdings_lib.py
    hd = "Date,Account,StockTicker,Cusip,SecurityName,Shares,Price,MarketValue,Weightings,NetAssets,SharesOutstanding,CreationUnits,MoneyMarketFlag\n"
    line = lambda t, v, w, f="": f'11/30/2026,Q,"{t}","{t}","N {t}","1,000",$1.00,"${v}",{w}%,"$1,000","1","1",{f}\n'
    csvt = (hd + "".join(line(f"S{i}", "10.00", "1.00") for i in range(100))
            + line("NDX   261218C29000000", "-5.00", "-0.05") + line("Cash&Other", "5.00", "0.05", "Y"))
    d, rows = parse_neos_csv(csvt)
    h = official_holdings("2026-11-27", rows, file_date=d)
    sm_ = h["summary"]
    assert (d, len(rows), sm_["stockCount"], sm_["optCount"], sm_["totalMV"]) == ("2026-11-30", 102, 100, 1, 1000.0), sm_
    assert (sm_["stock"], sm_["opt"], sm_["cash"]) == (100.0, -0.5, 0.5) and h["asOf"] == "2026-11-27", sm_
    assert [i for i in h["items"] if i["type"] == "option"][0]["symbol"] == "NDX 261218C29000000"
    assert option_label("NDX 261218C29000000") == "NDX 콜옵션 매도 · 2026-12-18 · 행사가 29,000"
    mo = {"names": {}, "months": []}
    assert add_month(mo, h) and not add_month(mo, h) and mo["months"][0]["opt"] == -0.5 and mo["names"]["S1"] == ["N S1", ""]
    print("parse_neos_csv ok")
    wk = "{| id=constituents\n|-\n! h" + "".join(f"\n|-\n|| {{{{NyseSymbol|T{i}}}}}\n|| [[Co {i} Inc.|Co {i}]]\n|| Energy \n|| x" for i in range(400))
    assert parse_wiki_sp500(wk)["T7"] == "Energy"
    mo = {"names": {"A": ["a", "Financials"], "B": ["b", ""], "C": ["c", ""]}}
    assert apply_sectors(mo, {"map": {"A": ["Energy", "x"], "B": ["Materials", "x"]}}) == 1 and mo["names"] == {
        "A": ["a", "Financials"], "B": ["b", "Materials"], "C": ["c", ""]}
    print("sector helpers ok")
