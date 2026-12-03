"""
accuracy_tracker.py
===================
How did the scout's recommendations perform?  Two accuracies, always shown at the top:

  1. ACCURACY BASED ON TARGET PRICE
        % of the stocks recommended in the period whose price REACHED the target the scout
        gave (the day's High touched the target on any trading day after the recommendation,
        up to the last trading day before the email is sent).
  2. ACCURACY BASED ON CMP
        % of the stocks recommended in the period that are ABOVE their recommended price at
        the CMP = last close of the trading day just before the email is sent.

Period: 'weekly' = recommendations of the last 7 days, 'monthly' = last 30 days.
Each ticker counts once (its first recommendation in the period) so a stock repeated on
several days is not counted several times; the PDF still lists every recommendation.

Each pick is also compared with Nifty 50 from its recommendation date to the same CMP date.

Public API
    get_recommendation_accuracy(force=False, period='monthly') -> dict | None  (memoised/day)
    compute_accuracy(picks, frames, nifty, sectors=None, today=None, period='monthly')  (pure)
    generate_accuracy_pdf(acc) -> bytes | None
    send_accuracy_email(acc)
    send_accuracy_report(period='weekly')      (what the weekly / monthly jobs call)
"""

import html as _html
import io
from bisect import bisect_right
from datetime import date, datetime, timedelta

import pandas as pd

PERIODS = {'weekly': (7, 'Weekly'), 'monthly': (30, 'Monthly')}
HORIZON_CAL_DAYS = 56      # the target model's window: 40 trading days ~ 8 weeks
NIFTY_SYMBOL = '^NSEI'

_CACHE        = {}
_SECTOR_CACHE = {}


# ── small helpers ─────────────────────────────────────────────────────────────

def _f(value, default=None):
    """Tolerant float parser ('1,234.5', '₹12', None, NaN)."""
    try:
        x = float(str(value).replace(',', '').replace('₹', '').strip())
        return default if x != x else x
    except (TypeError, ValueError):
        return default


def _parse_date(value):
    try:
        return datetime.strptime(str(value)[:10], '%Y-%m-%d').date()
    except (TypeError, ValueError):
        return None


def _flatten(df):
    """yfinance can return MultiIndex columns (Price, Ticker); keep the Price level."""
    if df is None:
        return None
    if getattr(df.columns, 'nlevels', 1) > 1:
        df = df.copy()
        df.columns = df.columns.get_level_values(0)
    if df.columns.duplicated().any():
        df = df.loc[:, ~df.columns.duplicated()]
    return df


def _normalise(frame):
    """Clean Open/High/Low/Close frame with a tz-naive sorted DatetimeIndex, or None."""
    df = _flatten(frame)
    if df is None or len(df) == 0:
        return None
    need = ['Open', 'High', 'Low', 'Close']
    if not all(c in df.columns for c in need):
        return None
    df = df[need].dropna()
    if df.empty:
        return None
    idx = pd.to_datetime(df.index)
    if getattr(idx, 'tz', None) is not None:
        idx = idx.tz_localize(None)
    df = df.copy()
    df.index = idx
    return df.sort_index()


def _close_pairs(obj):
    """(dates, closes) from a Series or OHLC DataFrame; ([], []) if unusable."""
    if obj is None:
        return [], []
    try:
        s = _flatten(obj)['Close'] if hasattr(obj, 'columns') else obj
        s = s.dropna()
        idx = pd.to_datetime(s.index)
        if getattr(idx, 'tz', None) is not None:
            idx = idx.tz_localize(None)
        pairs = sorted(zip([ts.date() for ts in idx], [float(v) for v in s.values]))
        return [p[0] for p in pairs], [p[1] for p in pairs]
    except Exception:
        return [], []


def _nifty_return(dates, closes, d0, d1):
    if not dates:
        return None
    i0, i1 = bisect_right(dates, d0) - 1, bisect_right(dates, d1) - 1
    if i0 < 0 or i1 < 0 or closes[i0] <= 0:
        return None
    return round((closes[i1] / closes[i0] - 1) * 100, 2)


def _signed(x, suffix='%'):
    return '-' if x is None else f"{'+' if x >= 0 else ''}{x:.1f}{suffix}"


# ── step 1: RecommendationsLog rows -> picks ──────────────────────────────────

def load_picks(records, today=None, lookback=30):
    """Valid rows inside the period, de-duplicated by (date, ticker), repeats flagged."""
    today  = today or date.today()
    cutoff = today - timedelta(days=lookback)
    rows = []
    for r in records or []:
        d = _parse_date(r.get('Date'))
        t = str(r.get('Ticker', '')).strip().upper()
        p = _f(r.get('Recommended Price'))
        if not d or not t or not p or p <= 0 or d < cutoff or d > today:
            continue
        target = _f(r.get('Target Price'), 0.0) or 0.0
        if target <= p:                       # a target at/below the entry price is meaningless
            target = 0.0
        rows.append((d, t, p, target, str(r.get('Sector', '') or '').strip()))
    rows.sort(key=lambda x: (x[0], x[1]))

    picks, seen_keys, seen_tickers = [], set(), set()
    for d, t, p, target, sector in rows:
        if (d, t) in seen_keys:
            continue
        seen_keys.add((d, t))
        picks.append({'date': d, 'ticker': t, 'rec_price': p, 'target': target,
                      'sector': sector, 'is_repeat': t in seen_tickers})
        seen_tickers.add(t)
    return picks


# ── step 2: one pick against its price history ────────────────────────────────

def evaluate_pick(pick, df, today=None):
    """
    target_reached : any trading day AFTER the recommendation date, up to `today`, with High >= target
    cmp            : close of the last trading day on/before `today`
    """
    today = today or date.today()
    d0, target = pick['date'], pick['target']
    reached_on = None
    cmp_price, cmp_date = None, None
    for ts, (h, c) in zip(df.index, df[['High', 'Close']].itertuples(index=False)):
        day = ts.date()
        if day > today:
            break
        cmp_price, cmp_date = float(c), day
        if reached_on is None and day > d0 and target > 0 and h >= target:
            reached_on = day
    if cmp_price is None:
        return None
    return {'target_reached': reached_on is not None, 'target_date': reached_on,
            'cmp': cmp_price, 'cmp_date': cmp_date}


# ── step 3: whole period (pure function) ──────────────────────────────────────

def compute_accuracy(picks, frames, nifty=None, sectors=None, today=None, period='monthly'):
    today = today or date.today()
    days, label = PERIODS.get(period, PERIODS['monthly'])
    sectors = sectors or {}
    n_dates, n_closes = _close_pairs(nifty)

    results, nodata = [], 0
    for p in picks:
        df = _normalise((frames or {}).get(p['ticker']))
        ev = evaluate_pick(p, df, today) if df is not None else None
        if ev is None:
            nodata += 1
            continue
        price   = p['rec_price']
        ret     = round((ev['cmp'] / price - 1) * 100, 2)
        elapsed = (ev['cmp_date'] - p['date']).days
        pending = (not ev['target_reached']) and p['target'] > 0 and elapsed < HORIZON_CAL_DAYS
        n_ret   = _nifty_return(n_dates, n_closes, p['date'], ev['cmp_date'])
        results.append({
            'ticker':           p['ticker'],
            'sector':           p['sector'] or sectors.get(p['ticker']) or 'N/A',
            'date':             p['date'].strftime('%Y-%m-%d'),
            'rec_price':        round(price, 2),
            'target':           round(p['target'], 2),
            'current':          round(ev['cmp'], 2),                 # CMP
            'cmp_date':         ev['cmp_date'].strftime('%Y-%m-%d'),
            'target_hit':       ev['target_reached'],
            'target_date':      ev['target_date'].strftime('%Y-%m-%d') if ev['target_date'] else None,
            'status':           'TARGET' if ev['target_reached'] else 'OPEN',
            'return_pct':       ret,                                 # CMP vs recommended price
            'current_return_pct': ret,
            'nifty_return_pct': n_ret,
            'excess_pct':       round(ret - n_ret, 2) if n_ret is not None else None,
            'is_repeat':        p['is_repeat'],
            'pending':          pending,     # not reached yet, but still inside its 8-week window
        })

    if not results:
        return None

    uniq        = [r for r in results if not r['is_repeat']]
    total       = len(uniq)
    with_target = [r for r in uniq if r['target'] > 0]
    hits        = sum(1 for r in with_target if r['target_hit'])
    profitable  = sum(1 for r in uniq if r['return_pct'] > 0)
    n_pending   = sum(1 for r in with_target if r['pending'])
    n_missed    = sum(1 for r in with_target if not r['target_hit'] and not r['pending'])
    with_n      = [r for r in uniq if r['excess_pct'] is not None]
    return {
        'period':              period,
        'period_label':        label,
        'days':                days,
        'total':               total,
        'total_picks':         len(results),
        'target_total':        len(with_target),
        'target_hits':         hits,
        'target_accuracy_pct': round(hits / len(with_target) * 100, 1) if with_target else None,
        'profitable':          profitable,
        'n_pending':           n_pending,
        'n_missed':            n_missed,
        'matured_accuracy_pct': round(hits / (hits + n_missed) * 100, 1) if (hits + n_missed) else None,
        'cmp_accuracy_pct':    round(profitable / total * 100, 1),
        'accuracy_pct':        round(profitable / total * 100, 1),   # legacy key (dashboard) = CMP based
        'n_target':            hits,                                  # legacy key
        'avg_return':          round(sum(r['return_pct'] for r in uniq) / total, 2),
        'beat_nifty_pct':      round(sum(1 for r in with_n if r['excess_pct'] > 0) / len(with_n) * 100, 1)
                               if with_n else None,
        'avg_excess':          round(sum(r['excess_pct'] for r in with_n) / len(with_n), 2) if with_n else None,
        'cmp_as_of':           max(r['cmp_date'] for r in results),
        'no_data':             nodata,
        'generated':           today.strftime('%Y-%m-%d'),
        'results':             results,
    }


def unique_results(acc):
    return [r for r in acc['results'] if not r.get('is_repeat')]


# ── data access (yfinance / Sheets) ───────────────────────────────────────────

def _suffix():
    try:
        from config import NSE_SUFFIX
        return NSE_SUFFIX
    except Exception:
        return '.NS'


def _download(symbol, start, end):
    import yfinance as yf
    return yf.download(symbol, start=start.isoformat(), end=end.isoformat(),
                       interval='1d', progress=False, auto_adjust=False)


def _download_frames(picks, today):
    first = {}
    for p in picks:
        first[p['ticker']] = min(first.get(p['ticker'], p['date']), p['date'])
    frames = {}
    for ticker, d in first.items():
        try:
            frames[ticker] = _download(ticker + _suffix(), d - timedelta(days=5), today + timedelta(days=1))
        except Exception as e:
            print(f"[accuracy] Price download failed for {ticker}: {e}")
    return frames


def _lookup_sector(ticker):
    if ticker not in _SECTOR_CACHE:
        sector = 'N/A'
        try:
            import yfinance as yf
            sector = yf.Ticker(ticker + _suffix()).info.get('sector') or 'N/A'
        except Exception:
            pass
        _SECTOR_CACHE[ticker] = sector
    return _SECTOR_CACHE[ticker]


def get_recommendation_accuracy(force=False, period='monthly'):
    """Accuracy stats for 'weekly' (7 days) or 'monthly' (30 days), or None. Memoised per day+period."""
    key = (date.today().isoformat(), period)
    if not force and key in _CACHE:
        return _CACHE[key]
    try:
        from sheets_handler import get_recommendations_log
        today = date.today()
        days  = PERIODS.get(period, PERIODS['monthly'])[0]
        picks = load_picks(get_recommendations_log(), today=today, lookback=days)
        if not picks:
            acc = None
        else:
            frames = _download_frames(picks, today)
            first  = min(p['date'] for p in picks)
            try:
                nifty = _download(NIFTY_SYMBOL, first - timedelta(days=7), today + timedelta(days=1))
            except Exception as e:
                print(f"[accuracy] Nifty download failed (vs-Nifty skipped): {e}")
                nifty = None
            sectors = {p['ticker']: _lookup_sector(p['ticker'])
                       for p in picks if not p['is_repeat'] and not p['sector']}
            acc = compute_accuracy(picks, frames, nifty, sectors, today, period)
        _CACHE[key] = acc
        return acc
    except Exception as e:
        print(f"[accuracy] Error calculating recommendation accuracy: {e}")
        return None


# ── PDF (plain text only: Helvetica cannot draw emoji or the rupee sign) ──────

def _pct(x):
    return 'n/a' if x is None else f"{x}%"


def generate_accuracy_pdf(acc):
    try:
        from reportlab.lib import colors
        from reportlab.lib.pagesizes import A4, landscape
        from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
        from reportlab.lib.units import cm
        from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle
    except ImportError:
        print("[accuracy] reportlab not installed - PDF skipped (add it to the YML pip line)")
        return None
    try:
        buf = io.BytesIO()
        doc = SimpleDocTemplate(buf, pagesize=landscape(A4), rightMargin=1.5*cm,
                                leftMargin=1.5*cm, topMargin=1.5*cm, bottomMargin=1.5*cm)
        styles = getSampleStyleSheet()
        title = ParagraphStyle('T', parent=styles['Title'], fontSize=16,
                               textColor=colors.HexColor('#1B3A6B'), spaceAfter=4)
        sub   = ParagraphStyle('S', parent=styles['Normal'], fontSize=10,
                               textColor=colors.HexColor('#4A5568'), spaceAfter=10)
        note  = ParagraphStyle('N', parent=styles['Normal'], fontSize=7,
                               textColor=colors.HexColor('#777777'))
        el = [Paragraph(f"Portfolio AI - {acc['period_label']} Recommendation Accuracy", title),
              Paragraph(f"Last {acc['days']} days | Generated {acc['generated']} | CMP = last close on "
                        f"{acc['cmp_as_of']} | {acc['total']} stocks recommended "
                        f"({acc['total_picks']} picks incl. repeats)", sub)]

        head = [['ACCURACY BASED ON TARGET PRICE', 'ACCURACY BASED ON CMP', 'STOCKS', 'AVG RETURN (CMP)', 'AVG VS NIFTY'],
                [f"{_pct(acc['target_accuracy_pct'])}  ({acc['target_hits']} of {acc['target_total']} reached target)",
                 f"{_pct(acc['cmp_accuracy_pct'])}  ({acc['profitable']} of {acc['total']} above rec. price)",
                 str(acc['total']), _signed(acc['avg_return']), _signed(acc.get('avg_excess'))]]
        ht = Table(head, colWidths=[7.4*cm, 7.4*cm, 2.6*cm, 4.4*cm, 4.4*cm])
        ht.setStyle(TableStyle([
            ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#1B3A6B')),
            ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
            ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'), ('FONTSIZE', (0, 0), (-1, 0), 8),
            ('BACKGROUND', (0, 1), (-1, 1), colors.HexColor('#F0F4F8')),
            ('FONTNAME', (0, 1), (-1, 1), 'Helvetica-Bold'), ('FONTSIZE', (0, 1), (-1, 1), 10),
            ('ALIGN', (0, 0), (-1, -1), 'CENTER'), ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
            ('TOPPADDING', (0, 0), (-1, -1), 5), ('BOTTOMPADDING', (0, 0), (-1, -1), 5),
            ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#CCCCCC'))]))
        el += [ht, Spacer(1, 0.5*cm)]

        rows = [['#', 'DATE', 'TICKER', 'SECTOR', 'REC (Rs.)', 'TARGET (Rs.)', 'CMP (Rs.)',
                 'CMP RETURN', 'VS NIFTY', 'TARGET REACHED?']]
        ordered = sorted(acc['results'], key=lambda r: (r['date'], r['ticker']))
        for i, r in enumerate(ordered, 1):
            reached = (f"Yes ({r['target_date']})" if r['target_hit']
                       else (('Not yet (in window)' if r.get('pending') else 'No (missed)') if r['target'] > 0 else 'n/a'))
            rows.append([str(i), r['date'], r['ticker'] + ('*' if r['is_repeat'] else ''),
                         str(r['sector'])[:22], f"{r['rec_price']:,.2f}",
                         f"{r['target']:,.2f}" if r['target'] > 0 else 'N/A', f"{r['current']:,.2f}",
                         _signed(r['return_pct']), _signed(r['excess_pct']), reached])
        widths = [0.8*cm, 2.1*cm, 2.5*cm, 4.0*cm, 2.3*cm, 2.5*cm, 2.3*cm, 2.3*cm, 2.1*cm, 3.8*cm]
        t = Table(rows, colWidths=widths, repeatRows=1)
        style = [('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#1565C0')),
                 ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
                 ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
                 ('FONTSIZE', (0, 0), (-1, -1), 8), ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
                 ('ALIGN', (3, 1), (3, -1), 'LEFT'),
                 ('GRID', (0, 0), (-1, -1), 0.3, colors.HexColor('#DDDDDD')),
                 ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.white, colors.HexColor('#F7F9FC')]),
                 ('TOPPADDING', (0, 0), (-1, -1), 3), ('BOTTOMPADDING', (0, 0), (-1, -1), 3)]
        for i, r in enumerate(ordered, 1):
            style.append(('TEXTCOLOR', (7, i), (7, i),
                          colors.HexColor('#2E7D32') if r['return_pct'] >= 0 else colors.HexColor('#C62828')))
            if r['target_hit']:
                style.append(('BACKGROUND', (0, i), (-1, i), colors.HexColor('#E8F5E9')))
        t.setStyle(TableStyle(style))
        el += [t, Spacer(1, 0.4*cm), Paragraph(
            "Accuracy based on target price = stocks whose High reached the recommended target on any trading day after "
            "the recommendation / stocks recommended. Accuracy based on CMP = stocks whose last close (CMP) is above the "
            "recommended price / stocks recommended. * = repeat recommendation of a ticker already listed earlier "
            "(counted once in the accuracies). VS NIFTY = CMP return minus Nifty 50 return over the same dates. "
            "Not financial advice.", note)]
        doc.build(el)
        return buf.getvalue()
    except Exception as e:
        print(f"[accuracy] PDF generation error: {e}")
        return None


# ── email ─────────────────────────────────────────────────────────────────────

def _send_html_with_pdf(subject, html_body, pdf_bytes, filename):
    """HTML email with a PDF attachment via Gmail SMTP; falls back to HTML-only."""
    import smtplib
    from email.mime.application import MIMEApplication
    from email.mime.multipart import MIMEMultipart
    from email.mime.text import MIMEText
    from config import EMAIL_PASSWORD, EMAIL_RECEIVER, EMAIL_SENDER
    try:
        msg = MIMEMultipart('mixed')
        msg['Subject'], msg['From'], msg['To'] = subject, EMAIL_SENDER, EMAIL_RECEIVER
        alt = MIMEMultipart('alternative')
        alt.attach(MIMEText(html_body, 'html', 'utf-8'))
        msg.attach(alt)
        part = MIMEApplication(pdf_bytes, _subtype='pdf')
        part.add_header('Content-Disposition', 'attachment', filename=filename)
        msg.attach(part)
        with smtplib.SMTP_SSL('smtp.gmail.com', 465) as server:
            server.login(EMAIL_SENDER, EMAIL_PASSWORD)
            server.sendmail(EMAIL_SENDER, EMAIL_RECEIVER, msg.as_string())
        print(f"[accuracy] Accuracy email with PDF sent to {EMAIL_RECEIVER}")
        return True
    except Exception as e:
        print(f"[accuracy] Could not send PDF email ({e}) - falling back to HTML only")
        from email_handler import send_report_email
        send_report_email(subject, html_body)
        return False


def build_accuracy_html(acc, has_pdf):
    esc = _html.escape
    uniq = unique_results(acc)
    ta, ca = acc['target_accuracy_pct'], acc['cmp_accuracy_pct']
    color = lambda v: '#9E9E9E' if v is None else '#2E7D32' if v >= 60 else '#E65100' if v >= 40 else '#C62828'
    beat = _pct(acc.get('beat_nifty_pct'))

    sec = {}
    for r in uniq:
        s = sec.setdefault(r['sector'], {'n': 0, 'tn': 0, 'hit': 0, 'up': 0})
        s['n'] += 1
        s['up'] += r['return_pct'] > 0
        if r['target'] > 0:
            s['tn'] += 1
            s['hit'] += r['target_hit']
    td = "padding:8px;text-align:center;border-bottom:1px solid #eee;"
    sector_rows = ''.join(
        f"<tr><td style='padding:8px 12px;border-bottom:1px solid #eee;'>{esc(str(k))}</td>"
        f"<td style='{td}'>{v['n']}</td><td style='{td}'>{v['hit']}/{v['tn']}</td>"
        f"<td style='{td}font-weight:bold;'>{round(v['hit'] / v['tn'] * 100) if v['tn'] else 0}%</td>"
        f"<td style='{td}'>{v['up']}/{v['n']}</td>"
        f"<td style='{td}font-weight:bold;'>{round(v['up'] / v['n'] * 100)}%</td></tr>"
        for k, v in sorted(sec.items(), key=lambda kv: kv[1]['n'], reverse=True))

    ranked = sorted(uniq, key=lambda r: r['return_pct'], reverse=True)

    def mini(picks):
        out = ''
        for r in picks:
            c = '#2E7D32' if r['return_pct'] >= 0 else '#C62828'
            flag = 'target reached' if r['target_hit'] else ''
            out += (f"<tr><td style='padding:6px 10px;border-bottom:1px solid #eee;font-weight:bold;'>{esc(r['ticker'])}</td>"
                    f"<td style='padding:6px 10px;border-bottom:1px solid #eee;font-size:11px;color:#666;'>{esc(str(r['sector'])[:15])}</td>"
                    f"<td style='padding:6px 10px;border-bottom:1px solid #eee;color:{c};font-weight:bold;'>{_signed(r['return_pct'])}</td>"
                    f"<td style='padding:6px 10px;border-bottom:1px solid #eee;font-size:11px;color:#888;'>{flag}</td></tr>")
        return out

    def big(title, value, sub, col):
        return (f"<div style='flex:1;background:white;padding:18px;border-radius:10px;text-align:center;min-width:240px;"
                f"box-shadow:0 2px 6px rgba(0,0,0,0.1);border-top:5px solid {col};'>"
                f"<div style='font-size:12px;color:#555;text-transform:uppercase;font-weight:bold;margin-bottom:8px;'>{title}</div>"
                f"<div style='font-size:40px;font-weight:bold;color:{col};'>{value}</div>"
                f"<div style='font-size:12px;color:#777;margin-top:6px;'>{sub}</div></div>")

    def small(title, value):
        return (f"<div style='flex:1;background:white;padding:12px;border-radius:10px;text-align:center;min-width:110px;"
                f"box-shadow:0 2px 6px rgba(0,0,0,0.08);'><div style='font-size:11px;color:#888;text-transform:uppercase;'>{title}</div>"
                f"<div style='font-size:22px;font-weight:bold;'>{value}</div></div>")

    pdf_note = ("<div style='background:#E3F2FD;border-left:4px solid #1565C0;padding:12px 16px;border-radius:4px;"
                f"margin-bottom:16px;font-size:13px;'><strong>Full list of all {acc['total_picks']} picks is attached as a PDF.</strong></div>"
                ) if has_pdf else ("<div style='background:#FFF3E0;border-left:4px solid #E65100;padding:12px 16px;border-radius:4px;"
                                   "margin-bottom:16px;font-size:13px;'>PDF could not be generated this time - check the run log.</div>")
    nodata = (f"<div style='font-size:12px;color:#E65100;margin-bottom:12px;'>{acc['no_data']} pick(s) skipped: no price data.</div>"
              ) if acc.get('no_data') else ''
    pending_line = (f"{acc['n_pending']} of the {acc['target_total']} targets are still inside their {HORIZON_CAL_DAYS // 7}-week window "
                    f"(not yet reached, not yet missed). Of the targets whose window has closed: "
                    f"{acc['target_hits']} reached, {acc['n_missed']} missed "
                    f"({_pct(acc.get('matured_accuracy_pct'))} reached).")
    return f"""<!DOCTYPE html><html><head><meta charset="UTF-8"></head>
<body style="font-family:Arial,sans-serif;max-width:820px;margin:auto;background:#f5f5f5;padding:20px;">
  <div style="background:linear-gradient(135deg,#0D47A1,#1565C0);color:white;padding:24px;border-radius:12px;margin-bottom:20px;">
    <h1 style="margin:0;font-size:22px;">{acc['period_label']} AI Recommendation Accuracy</h1>
    <p style="margin:6px 0 0;opacity:0.85;">Last {acc['days']} days | {acc['total']} stocks recommended | CMP = last close on {acc['cmp_as_of']}</p>
  </div>
  <div style="display:flex;gap:12px;margin-bottom:14px;flex-wrap:wrap;">
    {big('Accuracy based on target price', _pct(ta), f"{acc['target_hits']} of {acc['target_total']} stocks reached the recommended target", color(ta))}
    {big('Accuracy based on CMP', _pct(ca), f"{acc['profitable']} of {acc['total']} stocks are above the recommended price", color(ca))}
  </div>
  <div style="font-size:12px;color:#777;margin:0 4px 14px;">{pending_line}</div>
  <div style="display:flex;gap:12px;margin-bottom:20px;flex-wrap:wrap;">
    {small('Stocks recommended', acc['total'])}{small('Avg return (CMP)', _signed(acc['avg_return']))}
    {small('Avg vs Nifty', _signed(acc.get('avg_excess')))}{small('Beat Nifty', beat)}
  </div>
  {nodata}
  <div style="background:white;border-radius:10px;padding:16px;margin-bottom:20px;box-shadow:0 2px 6px rgba(0,0,0,0.08);">
    <h3 style="margin:0 0 12px;font-size:15px;color:#1565C0;">By sector</h3>
    <table style="width:100%;border-collapse:collapse;font-size:13px;">
      <tr style="background:#1565C0;color:white;"><th style="padding:8px 12px;text-align:left;">Sector</th><th>Stocks</th><th>Reached target</th><th>Target acc.</th><th>Above rec. price</th><th>CMP acc.</th></tr>
      {sector_rows}
    </table>
  </div>
  <div style="display:flex;gap:16px;margin-bottom:20px;">
    <div style="flex:1;background:white;border-radius:10px;padding:16px;box-shadow:0 2px 6px rgba(0,0,0,0.08);">
      <h3 style="margin:0 0 10px;font-size:14px;color:#2E7D32;">Top 5 (CMP return)</h3>
      <table style="width:100%;border-collapse:collapse;font-size:12px;">{mini(ranked[:5])}</table></div>
    <div style="flex:1;background:white;border-radius:10px;padding:16px;box-shadow:0 2px 6px rgba(0,0,0,0.08);">
      <h3 style="margin:0 0 10px;font-size:14px;color:#C62828;">Bottom 5 (CMP return)</h3>
      <table style="width:100%;border-collapse:collapse;font-size:12px;">{mini(ranked[-5:][::-1])}</table></div>
  </div>
  {pdf_note}
  <div style="font-size:11px;color:#888;line-height:1.6;margin-bottom:12px;">
    Target accuracy: the stock's daily High touched the recommended target on any trading day after the recommendation.
    CMP accuracy: last close before this email vs the recommended price. Each ticker is counted once.
  </div>
  <div style="text-align:center;color:#aaa;font-size:11px;padding:12px;">Generated by Portfolio AI | Not financial advice</div>
</body></html>"""


def send_accuracy_email(acc):
    if not acc:
        print("[accuracy] No accuracy data - skipping accuracy email.")
        return
    pdf  = generate_accuracy_pdf(acc)
    body = build_accuracy_html(acc, has_pdf=bool(pdf))
    today_str = datetime.now().strftime('%d %B %Y')
    subject = (f"{acc['period_label']} AI Accuracy | Target price: {_pct(acc['target_accuracy_pct'])} | "
               f"CMP: {_pct(acc['cmp_accuracy_pct'])} | {acc['total']} stocks | {today_str}")
    if pdf:
        _send_html_with_pdf(subject, body, pdf, f"AI_Accuracy_{acc['period_label']}_{today_str.replace(' ', '_')}.pdf")
    else:
        from email_handler import send_report_email
        send_report_email(subject, body)
    print("[accuracy] AI accuracy email sent.")


def send_accuracy_report(period='weekly'):
    """What the weekly / monthly jobs call. Never raises."""
    try:
        send_accuracy_email(get_recommendation_accuracy(force=True, period=period))
    except Exception as e:
        print(f"[accuracy] send_accuracy_report failed: {e}")


if __name__ == "__main__":
    import sys
    per = 'monthly' if '--monthly' in sys.argv else 'weekly'
    result = get_recommendation_accuracy(force=True, period=per)
    if result is None:
        print("No accuracy data.")
    else:
        print({k: v for k, v in result.items() if k != 'results'})
        if '--send' in sys.argv:
            send_accuracy_email(result)
