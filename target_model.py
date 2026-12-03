"""
target_model.py
===============
Data-driven target price + timeline for the scout (replaces the fixed "EMA50 x 1.15 ..." formula).

HOW IT WORKS
  1. PATTERN MATCHING (per stock, ~3 years of daily candles)
     Every past trading day is described by 10 features: 5/20/60-day momentum, RSI, distance
     from EMA50 and EMA200, volatility (ATR%), Bollinger position, volume ratio and position in
     the 52-week range.  The K=40 past days (spaced >= 5 days apart) that look MOST like today are
     the "analogs".
  2. WHAT HAPPENED NEXT
     For each analog we know the next 40 trading days (~8 weeks): how high the price went and on
     which day each level (+2% ... +40%) was first touched.  So for every level we get
        probability that it is reached within 40 trading days  (shrunk toward the stock's
        unconditional rate so 40 samples do not overstate it)
        how many trading days it took (median and 25-75% range).
  3. TARGET = the HIGHEST level whose probability is >= q (default 60%).
     TIMELINE = median days the analogs needed to reach that level.
  4. LEARNING FROM ITS OWN RECORD (get_calibration)
     Every pick is logged with the model's stated hit probability and estimated days.  Once >= 10
     picks have matured (target hit, or 40 trading days passed) the model compares what it
     promised with what happened:
        hit rate lower than promised  -> q goes UP  (targets get lower / more conservative)
        hit rate higher than promised -> q goes DOWN (targets get higher)
        actual days vs estimated days -> timelines are scaled up or down
     q is kept between 50% and 85%.

HONEST LIMITS
  A target is a probability, not a promise: at q=60% roughly 4 of 10 targets will still be missed.
  Past similar setups do not guarantee the future.  With fewer than 10 matured picks the model runs
  on its own analog statistics only (no feedback yet).  Run `python target_model.py TICKER` to see
  a walk-forward back-test (promised vs achieved hit rate) on real data before trusting it.
"""

import numpy as np
import pandas as pd

HORIZON      = 40      # trading days a target has to be reached in (~8 weeks)
BASE_Q       = 0.60    # aim: the target level should have been reached by ~60% of similar setups
MIN_Q, MAX_Q = 0.50, 0.85
MIN_CAL_N    = 10      # matured picks needed before feedback kicks in
K            = 40      # analogs
MIN_ANALOGS  = 15
SPACING      = 5       # analogs must be >= 5 trading days apart (consecutive days are near-duplicates)
MIN_ROWS     = 320     # history needed (rows)
SHRINK_M     = 10      # prior weight toward the stock's unconditional hit rate
LEVELS       = np.round(np.arange(0.02, 0.4001, 0.005), 4)
FEATURES     = ['r5', 'r20', 'r60', 'rsi', 'd50', 'd200', 'atrp', 'bbp', 'volr', 'pos']

_CAL = None


# ── data helpers ──────────────────────────────────────────────────────────────

def _clean(frame):
    """OHLCV frame with plain columns and a tz-naive sorted index, or None."""
    if frame is None or len(frame) == 0:
        return None
    df = frame
    if getattr(df.columns, 'nlevels', 1) > 1:
        df = df.copy()
        df.columns = df.columns.get_level_values(0)
    if df.columns.duplicated().any():
        df = df.loc[:, ~df.columns.duplicated()]
    need = ['High', 'Low', 'Close']
    if not all(c in df.columns for c in need):
        return None
    df = df.copy()
    if 'Volume' not in df.columns:
        df['Volume'] = 1.0
    df = df[['High', 'Low', 'Close', 'Volume']].astype(float).dropna(subset=['High', 'Low', 'Close'])
    idx = pd.to_datetime(df.index)
    if getattr(idx, 'tz', None) is not None:
        idx = idx.tz_localize(None)
    df.index = idx
    return df.sort_index()


def _features(df):
    c, h, l, v = df['Close'], df['High'], df['Low'], df['Volume']
    f = pd.DataFrame(index=df.index)
    f['r5'], f['r20'], f['r60'] = c.pct_change(5), c.pct_change(20), c.pct_change(60)
    d  = c.diff()
    up = d.clip(lower=0).ewm(alpha=1/14, adjust=False).mean()
    dn = (-d.clip(upper=0)).ewm(alpha=1/14, adjust=False).mean()
    f['rsi'] = (100 - 100 / (1 + up / dn.replace(0, np.nan))).fillna(50)
    f['d50']  = c / c.ewm(span=50, adjust=False).mean() - 1
    f['d200'] = c / c.ewm(span=200, adjust=False).mean() - 1
    tr = pd.concat([h - l, (h - c.shift()).abs(), (l - c.shift()).abs()], axis=1).max(axis=1)
    f['atrp'] = tr.ewm(alpha=1/14, adjust=False).mean() / c
    sd = c.rolling(20).std().replace(0, np.nan)
    f['bbp'] = (c - c.rolling(20).mean()) / (2 * sd)
    vr = v / v.rolling(20).mean().replace(0, np.nan)
    f['volr'] = np.log(vr.clip(0.2, 5)).fillna(0)
    lo, hi = c.rolling(252, min_periods=120).min(), c.rolling(252, min_periods=120).max()
    f['pos'] = (c - lo) / (hi - lo).replace(0, np.nan)
    return f[FEATURES]


def _gains(highs, closes, positions):
    """Row i = running maximum gain over the next HORIZON days (High vs the close of day i)."""
    G = np.empty((len(positions), HORIZON))
    for r, i in enumerate(positions):
        G[r] = np.maximum.accumulate(highs[i + 1:i + 1 + HORIZON] / closes[i] - 1.0)
    return G


# ── the pattern-matching core ─────────────────────────────────────────────────

def analog_stats(df):
    """Probability / timing table for every level, from the K most similar past days. None if too little data."""
    n = len(df)
    if n < MIN_ROWS:
        return None
    f = _features(df)
    valid = f.notna().all(axis=1).values
    if not valid[n - 1]:
        return None
    cand = np.where(valid[:n - HORIZON])[0]           # days with a full 40-day future
    if len(cand) < 150:
        return None

    hist = f.iloc[cand]
    mu, sd = hist.mean(), hist.std().replace(0, 1.0)
    z = (f - mu) / sd
    dist = np.sqrt(((z.iloc[cand].values - z.iloc[n - 1].values) ** 2).sum(axis=1))

    chosen = []
    for j in np.argsort(dist):
        i = int(cand[j])
        if all(abs(i - a) >= SPACING for a in chosen):
            chosen.append(i)
            if len(chosen) == K:
                break
    if len(chosen) < MIN_ANALOGS:
        return None

    highs, closes = df['High'].values, df['Close'].values
    G_all = _gains(highs, closes, cand)
    row_of = {int(i): r for r, i in enumerate(cand)}
    G_an = G_all[[row_of[i] for i in chosen]]
    k = len(chosen)

    p_adj, hits = [], []
    for L in LEVELS:
        h_an = int((G_an >= L).any(axis=1).sum())
        p0 = float((G_all >= L).any(axis=1).mean())
        hits.append(h_an)
        p_adj.append((h_an + SHRINK_M * p0) / (k + SHRINK_M))
    return {'levels': LEVELS, 'p_adj': np.array(p_adj), 'hits': hits, 'G_an': G_an, 'G_all': G_all, 'k': k}


def _days_to_hit(G, L):
    mask = G >= L
    hit = mask.any(axis=1)
    return (mask.argmax(axis=1) + 1)[hit]


def predict_from_frame(df, price, calib=None):
    """Target / probability / timeline from an OHLCV frame. None if not enough history."""
    df = _clean(df)
    if df is None:
        return None
    st = analog_stats(df)
    if st is None:
        return None
    calib = calib or default_calibration()
    q = float(calib.get('q', BASE_Q))
    scale = float(calib.get('time_scale', 1.0))

    ok = np.where(st['p_adj'] >= q)[0]
    li = int(ok.max()) if len(ok) else 0
    L, prob = float(st['levels'][li]), float(st['p_adj'][li])

    days = _days_to_hit(st['G_an'], L)
    if len(days) < 3:                                  # too few analog hits to time -> use all similar-history days
        days = _days_to_hit(st['G_all'], L)
    if len(days) == 0:
        days = np.array([HORIZON / 2])
    med, p25, p75 = (float(np.percentile(days, p)) * scale for p in (50, 25, 75))
    med, p25, p75 = (max(1.0, x) for x in (med, p25, p75))

    cal_med, cal_lo, cal_hi = (round(x * 7 / 5) for x in (med, p25, p75))
    return {
        'target':       round(float(price) * (1 + L), 2),
        'upside_pct':   round(L * 100, 1),
        'prob_pct':     round(prob * 100, 1),
        'n_analogs':    st['k'],
        'days_median':  round(med, 1), 'days_p25': round(p25, 1), 'days_p75': round(p75, 1),
        'cal_days':     max(1, cal_med),
        'est_label':    _label(cal_med, cal_lo, cal_hi),
        'horizon':      _horizon_name(cal_med),
        'q_used':       round(q, 3),
        'basis': (f"{prob*100:.0f}% of the {st['k']} most similar past setups in this stock's own history "
                  f"reached +{L*100:.1f}% within {HORIZON} trading days (median {med:.0f} trading days). "
                  f"{calib.get('note', '')}").strip(),
    }


def _label(cal_med, cal_lo, cal_hi):
    if cal_med <= 10:
        return f"~{max(1, cal_med)} days"
    w = lambda d: max(1, round(d / 7))
    return f"~{w(cal_med)} weeks (range {w(cal_lo)}-{w(cal_hi)} weeks)"


def _horizon_name(cal_days):
    if cal_days <= 7:   return "Very Short Term"
    if cal_days <= 21:  return "Short Term"
    if cal_days <= 60:  return "Short-Medium Term"
    if cal_days <= 120: return "Medium Term"
    return "Long Term"


# ── learning from the scout's own track record ────────────────────────────────

def default_calibration(note="No feedback yet (needs 10 matured picks)."):
    return {'q': BASE_Q, 'time_scale': 1.0, 'n': 0, 'hit_rate': None, 'mean_pred': None, 'note': note}


def calibration_from_outcomes(outcomes):
    """
    outcomes: matured picks, each {'hit': bool, 'days': trading days to hit (if hit),
                                   'est_days': model's median estimate, 'prob': promised probability 0-1}
    """
    n = len(outcomes)
    if n < MIN_CAL_N:
        cal = default_calibration(f"Learning from past targets: {n}/{MIN_CAL_N} matured so far.")
        cal['n'] = n
        return cal
    hit_rate  = sum(1 for o in outcomes if o['hit']) / n
    mean_pred = sum(o.get('prob') or BASE_Q for o in outcomes) / n
    q = min(MAX_Q, max(MIN_Q, BASE_Q + (mean_pred - hit_rate)))

    ratios = [o['days'] / o['est_days'] for o in outcomes
              if o['hit'] and o.get('est_days') and o['est_days'] > 0 and o.get('days')]
    scale = float(np.median(ratios)) if len(ratios) >= 5 else 1.0
    scale = min(2.5, max(0.7, scale))
    note = (f"Calibrated on {n} past targets: {hit_rate*100:.0f}% reached vs {mean_pred*100:.0f}% promised"
            + (f"; timelines x{scale:.2f}" if len(ratios) >= 5 else "") + ".")
    return {'q': round(q, 3), 'time_scale': round(scale, 3), 'n': n,
            'hit_rate': round(hit_rate, 3), 'mean_pred': round(mean_pred, 3), 'note': note}


def evaluate_logged_pick(pick_date, target, df, today):
    """('hit', trading_days) | ('miss', 40) once 40 trading days passed | ('open', days so far)."""
    days = 0
    for ts, h in zip(df.index, df['High'].values):
        d = ts.date()
        if d <= pick_date:
            continue
        if d > today:
            break
        days += 1
        if h >= target:
            return 'hit', days
        if days >= HORIZON:
            return 'miss', days
    return 'open', days


def get_calibration(force=False):
    """Calibration from the RecommendationsLog rows written by this model (Model == 'v2'). Cached per run."""
    global _CAL
    if _CAL is not None and not force:
        return _CAL
    cal = default_calibration()
    try:
        from datetime import date, timedelta
        import accuracy_tracker as at
        from sheets_handler import get_recommendations_log
        today, since = date.today(), date.today() - timedelta(days=150)
        rows = []
        for r in get_recommendations_log():
            if str(r.get('Model', '')).strip().lower() != 'v2':
                continue
            d = at._parse_date(r.get('Date'))
            tgt = at._f(r.get('Target Price'))
            if d and tgt and since <= d < today:
                rows.append((d, str(r.get('Ticker', '')).upper(), tgt,
                             at._f(r.get('Hit Prob')), at._f(r.get('Est Days'))))
        outcomes, frames = [], {}
        for d, t, tgt, prob, est in rows[-150:]:
            if t not in frames:
                try:
                    frames[t] = at._normalise(at._download(t + at._suffix(), d - timedelta(days=5),
                                                            today + timedelta(days=1)))
                except Exception:
                    frames[t] = None
            df = frames[t]
            if df is None:
                continue
            status, days = evaluate_logged_pick(d, tgt, df, today)
            if status == 'open':
                continue
            outcomes.append({'hit': status == 'hit', 'days': days, 'est_days': est,
                             'prob': (prob / 100.0) if prob else None})
        cal = calibration_from_outcomes(outcomes)
        print(f"[target_model] {cal['note']} -> q={cal['q']}, time x{cal['time_scale']}")
    except Exception as e:
        print(f"[target_model] Calibration unavailable ({e}) - using defaults")
    _CAL = cal
    return cal


def predict_target(ticker_yf, current_price, calib=None):
    """Download ~3y of candles and predict. Returns dict or None (caller falls back to the old formula)."""
    import yfinance as yf
    df = yf.download(ticker_yf, period='3y', interval='1d', progress=False, auto_adjust=True)
    return predict_from_frame(df, current_price, calib or get_calibration())


# ── walk-forward back-test (promised vs achieved) ─────────────────────────────

def backtest(df, step=10, calib=None):
    """Re-run the model at past dates using ONLY data up to that date and check what happened next."""
    df = _clean(df)
    calib = calib or default_calibration()
    rows = []
    for t in range(MIN_ROWS + 20, len(df) - HORIZON - 1, step):
        res = predict_from_frame(df.iloc[:t + 1], df['Close'].iloc[t], calib)
        if not res:
            continue
        fut = df['High'].values[t + 1:t + 1 + HORIZON]
        hit = bool((fut >= res['target']).any())
        rows.append((res['prob_pct'] / 100, hit, res['upside_pct']))
    if not rows:
        return None
    probs, hits, ups = zip(*rows)
    return {'n': len(rows), 'promised_pct': round(100 * float(np.mean(probs)), 1),
            'achieved_pct': round(100 * float(np.mean(hits)), 1),
            'avg_upside_pct': round(float(np.mean(ups)), 1)}


if __name__ == "__main__":
    import sys
    import yfinance as yf
    tk = (sys.argv[1] if len(sys.argv) > 1 else 'RELIANCE')
    tk = tk if '.' in tk else tk + '.NS'
    data = yf.download(tk, period='5y', interval='1d', progress=False, auto_adjust=True)
    print("Prediction :", predict_from_frame(data, float(_clean(data)['Close'].iloc[-1])))
    print("Back-test  :", backtest(data))
