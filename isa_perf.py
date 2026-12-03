"""ISA 성과표(2026년 이후 연도 줄 + 전체 연평균) 자동 계산.
- 과거(2010-10-18 ~ 2025-12-30)는 isa_base.json 에 고정(누적 자산·고점·최대낙폭·보유 상태).
- 이후는 TIGER 1배(133690)·2배(418660) 일별 시세 + V20 상태로 이어서 계산한다.
- 시세: yfinance(분배금 반영). 실패하면 isa_prices_fallback.csv(2026-11-27까지)로 계산하고 asof 를 그대로 둔다.
엔진·설정은 건드리지 않는다. 실패해도 정식 신호에는 영향이 없다."""
import json
from pathlib import Path
import numpy as np
import pandas as pd

HERE = Path(__file__).resolve().parent
COST = 0.0008
MAPS = {"B": lambda s: {0: 0, 1: 1, 2: 1, 3: 2}[s], "x1": lambda s: 1, "x2": lambda s: 2}


def fetch_prices(start="2025-12-01"):
    import yfinance as yf
    out = {}
    for tag, tk in (("x1", "133690.KS"), ("x2", "418660.KS")):
        h = yf.Ticker(tk).history(start=start, auto_adjust=True)
        if h is None or len(h) == 0:
            raise RuntimeError(f"{tk} 시세 없음")
        h.index = pd.DatetimeIndex(h.index).tz_localize(None).normalize()
        out[tag] = h[["Open", "Close"]].astype(float).rename(columns={"Open": tag + "_Open", "Close": tag + "_Close"})
    j = pd.concat([out["x1"], out["x2"]], axis=1).dropna()
    j = j[(j > 0).all(axis=1)]
    if len(j) < 5:
        raise RuntimeError("시세 행이 너무 적음")
    return j


def load_prices():
    try:
        return fetch_prices(), "yfinance"
    except Exception as e:
        print(f"[ISA성과] 시세 수집 실패 → 보관본 사용: {e}", flush=True)
        return pd.read_csv(HERE / "isa_prices_fallback.csv", index_col=0, parse_dates=True), "fallback"


def compute(px, us_dates, ex, base):
    us = pd.DatetimeIndex(us_dates)
    ex = list(ex)

    def state_for(k):
        p = int(us.searchsorted(k))
        return int(ex[min(p, len(ex) - 1)])

    cp = pd.Timestamp(base["cp"])
    days = [k for k in px.index if k > cp]
    # 기준일 종가가 보관본에 없으면 계산 불가 → 첫 행의 전일 종가를 알 수 없다.
    if cp not in px.index:
        raise RuntimeError("기준일 시세가 없음")
    res = {}
    for name, mp in MAPS.items():
        b = base[name]
        eq, pos, peak, mdd = b["eq"], int(b["pos"]), b["peak"], b["mdd"]
        yr, ys, yp, ym = None, eq, eq, 0.0
        rows = {}
        prev_i = px.index.get_loc(cp)
        for k in days:
            i = px.index.get_loc(k)
            if k.year != yr:
                if yr is not None:
                    rows[yr] = (eq / ys - 1, ym)
                yr, ys, yp, ym = k.year, eq, eq, 0.0
            r = px.iloc[i]; p = px.iloc[i - 1]
            A = {1: (r.x1_Open / p.x1_Close, r.x1_Close / r.x1_Open), 2: (r.x2_Open / p.x2_Close, r.x2_Close / r.x2_Open)}
            s = mp(state_for(k))
            if s == pos:
                if s:
                    eq *= A[s][0] * A[s][1]
            else:
                if pos:
                    eq *= A[pos][0] * (1 - COST)
                if s:
                    eq *= (1 - COST)
                    if not pos:
                        eq *= A[s][1]
            pos = s
            peak = max(peak, eq); mdd = min(mdd, eq / peak - 1)
            yp = max(yp, eq); ym = min(ym, eq / yp - 1)
        rows[yr] = (eq / ys - 1, ym)
        res[name] = {"rows": rows, "eq": eq, "mdd": mdd}
    last = days[-1]
    years = (last - pd.Timestamp(base["start"])).days / 365.25
    ys_ = sorted(res["B"]["rows"])
    table = []
    for y in ys_:
        t = [y]
        for n in ("B", "x1", "x2"):
            r, m = res[n]["rows"][y]
            t += [round(r * 100, 1), round(m * 100, 1)]
        table.append(t)
    summ = []
    for n in ("B", "x1", "x2"):
        summ += [round((res[n]["eq"] ** (1 / years) - 1) * 100, 1), round(res[n]["mdd"] * 100, 1)]
    return {"asof": str(last.date()), "rows": table, "summary": summ}


def update(out_path, us_dates, ex):
    base = json.loads((HERE / "isa_base.json").read_text(encoding="utf-8"))
    px, src = load_prices()
    res = compute(px, us_dates, ex, base)
    res["source"] = src
    Path(out_path).write_text(json.dumps(res, ensure_ascii=False, separators=(",", ":")), encoding="utf-8")
    return res
