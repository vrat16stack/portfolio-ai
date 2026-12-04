"""
main.py  — PORTFOLIO AI MASTER SCRIPT

Pipeline:
  1. Read holdings from Google Sheets
  2. Check if market traded today (yfinance-based — Rule 1.1)
  3. Fetch live prices from NSE (yfinance)
  4. Run technical analysis (RSI, MACD, Bollinger Bands, ADX, Stochastic, EMA, OBV)
  5. Fetch news + AI sentiment (Google News + Groq) with 5-day memory
  6. Apply decision engine (SELL/HOLD rules with 2-consecutive-BEARISH guard)
  7. Generate HTML report
  8. Send email
  9. Flag SELL stocks as PENDING_SELL — actual execution next morning at open price
 10. Scout new growth stocks (market-dependent)
 11. Weekly/Monthly summary (market-independent — runs even on holidays)

Reliability upgrade (this version):
  * A failed AI verdict (analysis_failed) is NEVER written to SentimentHistory, so it can no
    longer reset the consecutive-BEARISH streak.
  * flag_pending_sell is retried and its False return is treated as a failure (immediate-sell
    fallback + health issue). The Holdings sheet columns it needs are checked at start-up.
  * Morning job: robust open-price lookup, and a loud alert email if a pending sell is not executed.
  * Scout: recommendations are logged ONLY when the scout email can actually go out (after the
    15:30 IST gate), so the accuracy stats never include picks you were never shown.
  * Health email at the end of the run when anything went wrong (see HEALTH_EMAIL_ALWAYS).

Usage:
  python main.py              # Run immediately (3:45 PM job)
  python main.py --morning    # Morning job (9:20 AM) — execute pending sells at open price
  python main.py --schedule   # Run on APScheduler
  python main.py --test       # Test with 2 stocks, no email
"""

import sys
import json
import time
import html as _html
import os
from datetime import datetime, date, timedelta, timezone

from config import USE_GOOGLE_SHEETS
from price_fetcher import enrich_holdings_with_prices
from technical_analysis import calculate_indicators
from news_sentiment import get_full_sentiment
from decision_engine import process_all_holdings
from report_generator import generate_html_report, generate_subject_line
from email_handler import send_report_email
from pnl_updater import process_sell
from stock_scout import find_growth_stocks, send_scout_email, send_no_picks_email, is_after_market_close
from weekly_monthly_summary import should_send_weekly, should_send_monthly, send_weekly_summary, send_monthly_summary
from fear_greed import get_fear_greed
from approval_checker import process_approvals
from llm_client import get_stats as llm_get_stats, reset_stats as llm_reset_stats

if USE_GOOGLE_SHEETS:
    from sheets_handler import (
        read_holdings, update_holdings_prices, update_pnl_prices,
        check_and_fix_stock_splits, log_sentiment_history,
        get_sentiment_history, log_recommendation,
        flag_pending_sell, get_pending_sells, clear_pending_sell_flag
    )
    print("[main] Using Google Sheets as data source")
else:
    from excel_reader import read_holdings
    print("[main] Using Excel as data source")


# ── WHICH TRADING DAY IS THIS RUN ABOUT? ──────────────────────────────────────
# GitHub often starts the 3:45 PM job hours late - sometimes after midnight IST. The run is still
# about the session that just closed, so dates come from IST with a 09:15 cut-off, not the UTC clock.

IST = timezone(timedelta(hours=5, minutes=30))


def _ist_now():
    return datetime.now(IST)


def _trade_date():
    """Today (IST) once the market could have opened (>= 09:15), otherwise yesterday."""
    now = _ist_now()
    d = now.date()
    if now.hour * 60 + now.minute < 9 * 60 + 15:
        d -= timedelta(days=1)
    return d


try:
    from sheets_handler import analysis_done, mark_analysis_done
except ImportError:                       # sheets_handler.py not updated yet: no once-a-day guard
    def analysis_done(session_date): return False
    def mark_analysis_done(session_date, status='done'): return None

# FORCE_RUN: the workflow sets it ('false' for scheduled / outside-trigger runs, 'true' for a manual run).
# Not set at all (running on your own computer) = force.
FORCE_RUN = os.environ.get('FORCE_RUN', 'true').strip().lower() == 'true'


# ── HEALTH TRACKING ───────────────────────────────────────────────────────────

HEALTH = {'issues': [], 'failed_verdicts': []}
HEALTH_EMAIL_ALWAYS = True      # True = a receipt e-mail after every analysis run (set False once you trust it)
REQUIRED_SELL_COLUMNS = ['Pending Sell', 'Decision Price', 'Target Hit']


def _note_issue(message):
    print(f"[health] {message}")
    HEALTH['issues'].append(message)


def _send_alert(subject, lines, color='#B71C1C'):
    """Immediate alert email. Never raises."""
    try:
        items = ''.join(f"<li style='margin-bottom:6px;'>{_html.escape(str(l))}</li>" for l in lines)
        body = f"""<!DOCTYPE html><html><head><meta charset="UTF-8"></head>
<body style="font-family:Arial,sans-serif;max-width:640px;margin:auto;background:#f5f5f5;padding:20px;">
  <div style="background:{color};color:white;padding:20px;border-radius:12px;margin-bottom:16px;">
    <h2 style="margin:0;">{_html.escape(subject)}</h2>
    <p style="margin:6px 0 0;opacity:0.85;font-size:13px;">{datetime.now().strftime('%d %B %Y %H:%M')}</p>
  </div>
  <div style="background:white;border-radius:10px;padding:18px;font-size:14px;line-height:1.6;">
    <ul style="margin:0;padding-left:18px;">{items}</ul>
  </div>
</body></html>"""
        send_report_email(subject, body)
    except Exception as e:
        print(f"[main] Could not send alert email '{subject}': {e}")


def _send_health_email(stats, issues, failed_verdicts):
    """Sent only when something needs attention (or HEALTH_EMAIL_ALWAYS is True)."""
    try:
        problems = list(issues)
        if stats.get('failed'):
            problems.append(f"{stats['failed']} Groq call(s) failed on every model.")
        if stats.get('fallbacks'):
            problems.append(f"{stats['fallbacks']} call(s) were answered by a FALLBACK model "
                            f"(primary model failed) — check the Groq model list.")
        if failed_verdicts:
            problems.append(f"{len(failed_verdicts)} stock verdict(s) FAILED and were not stored: "
                            + '; '.join(v[:90] for v in failed_verdicts))
        if not problems and not HEALTH_EMAIL_ALWAYS:
            print("[health] All good — no health email needed.")
            return
        ok = not problems
        rows = ''.join(f"<li style='margin-bottom:6px;'>{_html.escape(p)}</li>" for p in problems) \
            or "<li>No issues.</li>"
        models = ', '.join(f"{m}: {n}" for m, n in stats.get('models', {}).items()) or 'none'
        errs = ''.join(f"<li style='font-size:12px;color:#666;'>{_html.escape(e)}</li>"
                       for e in stats.get('errors', [])[-5:])
        banner = '#2E7D32' if ok else '#E65100'
        body = f"""<!DOCTYPE html><html><head><meta charset="UTF-8"></head>
<body style="font-family:Arial,sans-serif;max-width:680px;margin:auto;background:#f5f5f5;padding:20px;">
  <div style="background:{banner};color:white;padding:20px;border-radius:12px;margin-bottom:16px;">
    <h2 style="margin:0;">Portfolio AI health report</h2>
    <p style="margin:6px 0 0;opacity:0.9;font-size:13px;">Run finished {_ist_now().strftime('%d %B %Y %H:%M')} IST |
      session analysed: {_trade_date().strftime('%a %d %b %Y')} | trigger: {_html.escape(os.environ.get('RUN_CONTEXT', 'manual / local'))}</p>
  </div>
  <div style="background:white;border-radius:10px;padding:18px;margin-bottom:14px;">
    <h3 style="margin:0 0 10px;font-size:15px;">Needs attention</h3>
    <ul style="margin:0;padding-left:18px;font-size:14px;line-height:1.6;">{rows}</ul>
  </div>
  <div style="background:white;border-radius:10px;padding:18px;font-size:13px;line-height:1.7;">
    <h3 style="margin:0 0 10px;font-size:15px;">Groq usage this run</h3>
    Calls: {stats.get('calls', 0)} | OK: {stats.get('ok', 0)} | Failed: {stats.get('failed', 0)} |
    429 retries: {stats.get('retries_429', 0)} | Fallbacks: {stats.get('fallbacks', 0)}<br>
    Models used: {_html.escape(models)}
    <ul style="margin:8px 0 0;padding-left:18px;">{errs}</ul>
  </div>
</body></html>"""
        send_report_email(("⚠️ Portfolio AI health: attention needed" if not ok
                           else "✅ Portfolio AI health: all good"), body)
    except Exception as e:
        print(f"[health] Could not send health email: {e}")


def _check_sell_columns():
    """Holdings must have the PENDING SELL columns, otherwise sells cannot be flagged."""
    try:
        from sheets_handler import get_sheets
        holdings_sheet, _ = get_sheets()
        headers = [h.strip() for h in holdings_sheet.row_values(1)]
        missing = [c for c in REQUIRED_SELL_COLUMNS if c not in headers]
        if missing:
            _note_issue(f"Holdings sheet is MISSING column(s) {missing} — SELL decisions cannot be "
                        f"flagged for the morning job (falling back to immediate sell at the close). "
                        f"Add these headers to row 1 of the Holdings tab.")
    except Exception as e:
        _note_issue(f"Could not verify Holdings columns ({e}).")


# ── RULE 1.1: Market status via yfinance (replaces hardcoded holiday list) ────

BASKET = ['RELIANCE.NS', 'HDFCBANK.NS', 'TCS.NS', 'INFY.NS', 'ICICIBANK.NS']
MARKET_NOTES = []       # what each data source said on the last market check (shown in the "closed" e-mail)


def _last_candle_date(symbol):
    """Date of the newest daily candle Yahoo has for `symbol` (None if no data)."""
    import yfinance as yf
    try:
        df = _flatten_columns(yf.download(symbol, period="7d", interval="1d", progress=False))
        if df is not None and not df.empty:
            if 'Close' in df.columns:
                df = df.dropna(subset=['Close'])
            if not df.empty:
                return df.index[-1].date()
    except Exception as e:
        print(f"[main] Candle fetch failed for {symbol}: {e}")
    return None


def _history_date(symbol):
    """Same question through a second Yahoo route."""
    import yfinance as yf
    try:
        df = _flatten_columns(yf.Ticker(symbol).history(period="7d", interval="1d"))
        if df is not None and not df.empty:
            return df.index[-1].date()
    except Exception as e:
        print(f"[main] History fetch failed for {symbol}: {e}")
    return None


def _quote_date(symbol):
    """IST date of the last trade according to Yahoo's quote service (independent of the chart data)."""
    import yfinance as yf
    try:
        t = yf.Ticker(symbol).info.get('regularMarketTime')
        if t:
            return datetime.fromtimestamp(float(t), IST).date()
    except Exception as e:
        print(f"[main] Quote fetch failed for {symbol}: {e}")
    return None


def did_market_trade_today():
    """
    True  = at least one data source shows trading on the session this run is about
    False = sources answered, but NONE shows that session (weekend / holiday - or Yahoo still lagging)
    None  = no data from any source (Yahoo blocked / rate-limited / down)

    A single source is not trusted: Yahoo's Nifty chart can lag for hours after the close, which made
    a normal trading day look like a holiday. The sources are tried in order and the first that shows
    the session wins. MARKET_NOTES records what each one said.
    """
    today = _trade_date()
    MARKET_NOTES.clear()
    seen = []

    def check(label, d):
        if d:
            seen.append(label)
            MARKET_NOTES.append(f"{label}: {d}")
            print(f"[main] {label}: {d} (session wanted: {today})")
            return d == today
        return False

    d = None
    for attempt in (1, 2, 3):
        d = _last_candle_date("^NSEI")
        if d:
            break
        print(f"[main] Nifty fetch attempt {attempt}/3 returned nothing")
        if attempt < 3:
            time.sleep(5 * attempt)
    if d is None:
        d = _history_date("^NSEI")
    if check("Nifty 50 chart (newest candle)", d):
        print(f"[main] Market traded ({today})")
        return True

    # Not confirmed by the Nifty chart. Ask independent sources before concluding "closed".
    for sym in BASKET:
        if check(f"{sym} chart (newest candle)", _last_candle_date(sym)):
            print(f"[main] Market traded ({today}) - confirmed by {sym}")
            return True
    for sym in ("^NSEI", "RELIANCE.NS"):
        if check(f"{sym} quote service (last trade)", _quote_date(sym)):
            print(f"[main] Market traded ({today}) - confirmed by the {sym} quote")
            return True

    if not seen:
        print("[main] Could not determine market status: no data from any source")
        return None
    print(f"[main] No source shows a session on {today}: " + "; ".join(MARKET_NOTES))
    return False


def _is_final_attempt():
    """Late evening or early next morning: later attempts of the day are over, so a 'closed' verdict is final."""
    now = _ist_now()
    minutes = now.hour * 60 + now.minute
    return minutes >= 21 * 60 or minutes < 9 * 60 + 15


# ── MORNING JOB: Execute pending sells at open price (Flaw 3.4 Option A) ─────

def _flatten_columns(df):
    """Newer yfinance returns MultiIndex columns (Price, Ticker); keep only the Price level."""
    if df is None:
        return None
    if getattr(df.columns, 'nlevels', 1) > 1:
        df = df.copy()
        df.columns = df.columns.get_level_values(0)
    if df.columns.duplicated().any():
        df = df.loc[:, ~df.columns.duplicated()]
    return df


def _get_open_price(ticker_yf):
    """Today's opening price: first 1-minute candle's Open, else the daily candle's Open. None if unknown."""
    import yfinance as yf
    today = date.today()

    try:
        hist = _flatten_columns(yf.download(ticker_yf, period="1d", interval="1m", progress=False))
        if hist is not None and not hist.empty and 'Open' in hist.columns:
            mask = [ts.date() == today for ts in hist.index]
            todays = hist[mask]
            if not todays.empty:
                value = float(todays['Open'].iloc[0])
                if value > 0:
                    return round(value, 2)
    except Exception as e:
        print(f"[main] 1-minute open lookup failed for {ticker_yf}: {e}")

    try:
        daily = _flatten_columns(yf.Ticker(ticker_yf).history(period="5d", interval="1d"))
        if daily is not None and not daily.empty and 'Open' in daily.columns:
            mask = [ts.date() == today for ts in daily.index]
            todays = daily[mask]
            if not todays.empty:
                value = float(todays['Open'].iloc[0])
                if value > 0:
                    return round(value, 2)
    except Exception as e:
        print(f"[main] Daily open lookup failed for {ticker_yf}: {e}")
    return None


def execute_pending_sells():
    """
    Runs at 9:20 AM IST via --morning flag (plus a 9:50 AM retry).
    Sells every stock flagged PENDING_SELL at TODAY'S real opening price.

    A sale is executed ONLY with a real opening price from today's session:
      * before 09:16 IST or on a weekend nothing is sold (the market has not opened);
      * if today's open price cannot be fetched, the stock stays flagged, you get an alert,
        and the next run (the 9:50 retry / next trading morning) tries again.
    It never falls back to yesterday's decision price - that recorded fake trades.
    """
    print("\n[main] Morning job: Executing pending sells at open price...")
    failures = []

    try:
        pending = get_pending_sells()
        if not pending:
            print("[main] No pending sells to execute.")
            return

        now = _ist_now()
        if now.weekday() >= 5 or now.hour * 60 + now.minute < 9 * 60 + 16:
            msg = (f"The morning sell job ran at {now.strftime('%a %H:%M')} IST, before today's market open "
                   f"(09:15 IST, weekdays). Nothing was sold.")
            print(f"[main] {msg}")
            _send_alert("ℹ️ Pending sells NOT executed — market not open yet",
                        [msg, "Still pending: " + ', '.join(p['ticker'] for p in pending),
                         "They will be sold at the real open price on the next run after 09:16 IST."],
                        color='#546E7A')
            return

        for stock in pending:
            ticker = stock['ticker']
            try:
                open_price = _get_open_price(ticker + ".NS")
                if not open_price:
                    failures.append(f"{ticker}: today's open price is not available yet — NOT sold, "
                                    f"flag kept, will retry on the next run.")
                    continue

                print(f"[main] {ticker} -- today's open price: Rs.{open_price}")

                pnl_result = process_sell(
                    stock={
                        'ticker':       ticker,
                        'stock_name':   stock.get('stock_name', ticker),
                        'industry':     stock.get('industry', 'N/A'),
                        'buying_price': stock['buying_price'],
                        'buying_date':  stock['buying_date'],
                        'qty':          stock['qty'],
                        'target_hit':   stock.get('target_hit', False),
                    },
                    selling_price=open_price
                )

                if pnl_result:
                    clear_pending_sell_flag(ticker, stock['buying_price'], stock['buying_date'])
                    print(f"[main] {ticker} sell executed at Rs.{open_price}")
                else:
                    failures.append(f"{ticker}: process_sell returned nothing (P&L record failed) — "
                                    f"holding and PENDING flag kept, will retry on the next run.")

            except Exception as e:
                failures.append(f"{ticker}: error while selling — {e}")

    except Exception as e:
        failures.append(f"execute_pending_sells crashed: {e}")

    if failures:
        _send_alert("⚠️ Pending sell NOT executed", failures)


def _flag_sell_with_retry(ticker, decision_price, target_hit):
    """flag_pending_sell up to 2 times (5 s apart). A False return counts as a failure."""
    for attempt in (1, 2):
        try:
            if flag_pending_sell(ticker=ticker, decision_price=decision_price, target_hit=target_hit):
                return True
            print(f"[main] flag_pending_sell({ticker}) returned False (attempt {attempt}/2)")
        except Exception as e:
            print(f"[main] flag_pending_sell({ticker}) raised {e} (attempt {attempt}/2)")
        if attempt == 1:
            time.sleep(5)
    return False


def _log_pick(c):
    """Log one scout pick with what the target model promised (falls back if sheets_handler is older)."""
    base = dict(ticker=c['ticker'], recommended_price=c['current_price'],
                target_price=c.get('ai_target_price'),
                recommended_date=_trade_date().strftime('%Y-%m-%d'))
    attempts = [dict(sector=c.get('sector'), model=c.get('target_model') or None,
                     hit_prob=c.get('hit_prob'), est_days=c.get('est_trading_days')),
                dict(sector=c.get('sector')), {}]
    for extra in attempts:
        try:
            log_recommendation(**base, **extra)
            return
        except TypeError:
            continue                      # older sheets_handler signature - try the next, simpler call
        except Exception as e:
            print(f"   [warning] Could not log recommendation for {c['ticker']}: {e}")
            return


# ── MAIN ANALYSIS ─────────────────────────────────────────────────────────────

def run_analysis(test_mode=False, morning_job=False):

    if morning_job:
        # Part 1: Execute pending sells at open price
        execute_pending_sells()

        # Part 2: Execute pending buys with gap decision tree
        try:
            from pending_buys_handler import execute_pending_buys
            execute_pending_buys()
        except Exception as e:
            print(f"[main] Pending buys execution error: {e}")
            _send_alert("⚠️ Pending buys execution failed", [str(e)])

        return []

    HEALTH['issues'].clear()
    HEALTH['failed_verdicts'].clear()
    llm_reset_stats()

    print("\n" + "="*60)
    print(f"  PORTFOLIO AI -- Starting at {datetime.now().strftime('%d-%m-%Y %H:%M:%S')}")
    print("="*60 + "\n")

    # Market status check (Rule 1.1)
    market_status = did_market_trade_today() if not test_mode else True
    if market_status is None:
        if _trade_date().weekday() < 5:
            _note_issue("Could not confirm whether the market traded today (Yahoo data unavailable) — "
                        "running the analysis anyway because today is a weekday.")
            market_open_today = True
        else:
            market_open_today = False
    else:
        market_open_today = market_status

    session = _trade_date().strftime('%Y-%m-%d')
    if not test_mode and not FORCE_RUN and analysis_done(session):
        print(f"[main] The analysis for {session} already completed - this retry has nothing to do.")
        return []

    def _send_periodic():
        """Weekly / monthly summaries (market-independent - they go out even on holidays)."""
        if test_mode:
            return
        if should_send_weekly():
            print("Sending weekly portfolio summary...")
            send_weekly_summary()
        if should_send_monthly():
            print("Sending monthly portfolio summary...")
            send_monthly_summary()

    weekday = _trade_date().weekday() < 5

    # A manual / forced run overrides a "closed" verdict on a weekday (Yahoo may simply be late)
    if market_status is False and FORCE_RUN and weekday and not test_mode:
        _note_issue("The market check found no trading session (" + "; ".join(MARKET_NOTES) +
                    ") but this is a manual run, so the analysis ran anyway. If today was a real holiday, "
                    "ignore today's report.")
        market_open_today = True

    # Gate: no trading session found
    if not market_open_today and not test_mode:
        if weekday and not _is_final_attempt():
            # Yahoo can take hours to publish the day's data: say nothing, and let a later attempt re-check
            print("[main] No trading session found yet - a later attempt today will check again. Nothing sent.")
            return []
        print("[main] Market closed today -- skipping all market-dependent tasks.")
        _send_periodic()
        if weekday:
            _send_alert("ℹ️ Portfolio AI: market closed today — analysis skipped",
                        ["No data source showed a trading session on " + session + " (a holiday, or Yahoo has no data).",
                         "What each source said: " + ("; ".join(MARKET_NOTES) or "no data at all") + ".",
                         "If the market WAS open, run the 'analysis' job manually from the Actions tab - a manual run "
                         "ignores this check. Pending sells/buys are untouched."],
                        color='#546E7A')
        mark_analysis_done(session, 'market closed')
        print("="*60 + "\n")
        return []

    _send_periodic()

    if not test_mode and USE_GOOGLE_SHEETS:
        _check_sell_columns()

    # Step 0: Split detection (Flaw 1.4)
    if not test_mode:
        print("Step 0: Checking for stock splits...")
        try:
            check_and_fix_stock_splits()
        except Exception as e:
            print(f"[main] Split check error (non-fatal): {e}")
        print()

    # Step 1: Read Holdings
    print("Step 1: Reading holdings from Google Sheets...")
    holdings = read_holdings()
    if test_mode:
        holdings = holdings[:2]
    print(f"   -> {len(holdings)} stocks loaded.\n")

    # Fear & Greed
    print("Fetching Fear & Greed Index...")
    fear_greed = get_fear_greed()
    print(f"   Market Mood: {fear_greed['score']} -- {fear_greed['rating']} {fear_greed['emoji']}\n")

    # Update sheet prices
    if not test_mode:
        print("Updating live prices in Sheets...")
        update_holdings_prices()
        update_pnl_prices()
        print()

    # Step 2: Fetch Live Prices
    print("Step 2: Fetching live prices from NSE...")
    enriched = enrich_holdings_with_prices(holdings)
    print()

    # Step 3: Technical Analysis (Flaw 1.3 -- data sufficiency checks inside calculate_indicators)
    print("Step 3: Running technical analysis...")
    for stock in enriched:
        tech = calculate_indicators(stock['ticker_yf'])
        stock.update(tech)
        insuff = tech.get('insufficient_indicators', [])
        note = f" | Skipped: {', '.join(insuff)}" if insuff else ""
        print(f"   {stock['ticker']}: RSI={stock.get('rsi')} | Signal={stock.get('technical_signal')}{note}")
    print()

    # Step 4: News + AI Sentiment (Flaw 2.1 -- 5-day memory, Flaw 2.2 -- tiered news, Flaw 2.3 -- earnings)
    print("Step 4: Fetching news & AI sentiment with 5-day memory...")
    for stock in enriched:

        sentiment_history = []
        if not test_mode:
            try:
                sentiment_history = get_sentiment_history(stock['ticker'], days=5)
            except Exception as e:
                print(f"   [warning] Could not fetch sentiment history for {stock['ticker']}: {e}")

        technical_data = {
            'rsi':                     stock.get('rsi'),
            'macd':                    stock.get('macd'),
            'macd_signal':             stock.get('macd_signal'),
            'adx':                     stock.get('adx'),
            'stoch_k':                 stock.get('stoch_k'),
            'ema50':                   stock.get('ema50'),
            'ema200':                  stock.get('ema200'),
            'bb_upper':                stock.get('bb_upper'),
            'bb_lower':                stock.get('bb_lower'),
            'bull_pct':                stock.get('bull_pct', 50),
            'technical_notes':         stock.get('technical_notes', []),
            'insufficient_indicators': stock.get('insufficient_indicators', []),
        }
        stock_data = {
            'buying_price':  stock.get('buying_price', 0),
            'current_price': stock.get('live_price', 0),
            'growth_pct':    stock.get('growth_pct', 0),
            'qty':           stock.get('qty', 0),
        }
        sentiment = get_full_sentiment(
            stock['stock_name'],
            stock['ticker'],
            technical_data,
            stock_data,
            sentiment_history=sentiment_history
        )
        stock.update(sentiment)

        if sentiment.get('analysis_failed'):
            # A failed call must NOT be stored: it would look like a NEUTRAL day and reset the BEARISH streak.
            HEALTH['failed_verdicts'].append(f"{stock['ticker']}: {sentiment.get('recommendation', 'analysis failed')}")
            print(f"   [warning] {stock['ticker']}: AI analysis FAILED — verdict not stored.")
        elif not test_mode:
            # Store today's verdict for future 5-day memory
            try:
                log_sentiment_history(
                    ticker=stock['ticker'],
                    verdict=sentiment.get('overall_sentiment', 'NEUTRAL'),
                    run_date=_trade_date().strftime('%Y-%m-%d')
                )
            except Exception as e:
                print(f"   [warning] Could not log sentiment for {stock['ticker']}: {e}")

        print(f"   {stock['ticker']}: News={sentiment.get('news_sentiment')} | AI={sentiment.get('overall_sentiment')} | Flip={sentiment.get('sentiment_flip','NO')}"
              + (" | FAILED" if sentiment.get('analysis_failed') else ""))
    print()

    # Step 5: Decision Engine
    # Attach sentiment history so engine can count consecutive BEARISH days (Flaw 2.1)
    print("Step 5: Running decision engine...")
    for stock in enriched:
        if not test_mode:
            try:
                stock['sentiment_history'] = get_sentiment_history(stock['ticker'], days=5)
            except Exception:
                stock['sentiment_history'] = []
        else:
            stock['sentiment_history'] = []

    results = process_all_holdings(enriched)
    print()

    # Step 6: Report
    print("Step 6: Generating report...")
    html    = generate_html_report(results, fear_greed=fear_greed)
    subject = generate_subject_line(results)
    print(f"   Subject: {subject}")

    # Step 7: Send Email + Flag PENDING SELLs (Flaw 3.4)
    if not test_mode:
        print("Step 7: Sending email report...")
        send_report_email(subject, html)

        sell_stocks = [s for s in results if s.get('decision') == 'SELL']
        for s in sell_stocks:
            target_hit = 'TARGET PRICE HIT' in s.get('reason', '')
            print(f"[main] SELL decision for {s['ticker']} -- flagging as PENDING_SELL")
            if _flag_sell_with_retry(s['ticker'], s['live_price'], target_hit):
                continue

            # Fallback: execute immediately if flagging fails
            _note_issue(f"{s['ticker']}: could not flag PENDING_SELL — selling immediately at the closing price.")
            try:
                sold = process_sell(
                    stock={
                        'ticker':       s['ticker'],
                        'stock_name':   s['stock_name'],
                        'industry':     s['industry'],
                        'buying_price': s['buying_price'],
                        'buying_date':  s['buying_date'],
                        'qty':          s['qty'],
                        'target_hit':   target_hit,
                    },
                    selling_price=s['live_price']
                )
                if not sold:
                    _note_issue(f"{s['ticker']}: immediate-sell fallback ALSO failed — SELL NOT RECORDED. Act manually.")
            except Exception as e:
                _note_issue(f"{s['ticker']}: immediate-sell fallback raised {e} — SELL NOT RECORDED. Act manually.")
    else:
        print("   [TEST MODE] Email not sent.")
        with open("test_report.html", "w", encoding="utf-8") as f:
            f.write(html)
        print("   Report saved to: test_report.html")

    # Step 8: Check YES/NO Approval Replies
    if not test_mode:
        print("Step 8: Checking Gmail for stock approval replies...")
        process_approvals()
        print()

    # Step 9: Scout New Growth Stocks + log recommendations (Flaw 2.4)
    if not test_mode:
        print("Step 9: Scouting new growth stocks...")
        candidates = find_growth_stocks(top_n=5)
        after_close = is_after_market_close()

        if not after_close:
            # The scout email is withheld before 15:30 IST, so these picks must NOT be logged:
            # the accuracy report would otherwise count picks you were never shown.
            _note_issue("Scout ran before the 15:30 IST gate — scout email withheld and "
                        f"{len(candidates or [])} pick(s) NOT logged. Re-run the job after 15:30 IST.")
        elif candidates:
            try:
                send_scout_email(candidates)
                print(f"   -> Scout email sent with {len(candidates)} candidates.")
                for c in candidates:
                    _log_pick(c)
            except Exception as e:
                _note_issue(f"Scout email failed ({e}) — picks NOT logged.")
        else:
            send_no_picks_email()
            print("   -> No strong candidates found today. Notification email sent.")
        print()

    # Save dashboard cache
    if not test_mode:
        _save_dashboard_cache(results, fear_greed)

    # Health email (only when something needs attention)
    if not test_mode:
        _send_health_email(llm_get_stats(), HEALTH['issues'], HEALTH['failed_verdicts'])
        mark_analysis_done(session, 'done')

    print("\n" + "="*60)
    print(f"  DONE -- Analysis complete at {datetime.now().strftime('%H:%M:%S')}")
    print("="*60 + "\n")

    return results


def _save_dashboard_cache(results, fear_greed):
    """Save all data needed by index.html to last_analysis.json"""
    try:
        import yfinance as yf
        from accuracy_tracker import get_recommendation_accuracy

        idx_list = [
            {"symbol": "^NSEI",             "name": "NIFTY 50"},
            {"symbol": "^BSESN",            "name": "SENSEX"},
            {"symbol": "^NSEBANK",          "name": "BANK NIFTY"},
            {"symbol": "NIFTYMIDCAP150.NS", "name": "MIDCAP 150"},
        ]
        indices_data = []
        for idx in idx_list:
            try:
                info  = yf.Ticker(idx['symbol']).info
                price = info.get('regularMarketPrice') or info.get('currentPrice') or 0
                prev  = info.get('previousClose') or price
                chg   = round(price - prev, 2)
                pct   = round((chg / prev * 100), 2) if prev else 0
                indices_data.append({"name": idx['name'], "price": round(price,2), "change": chg, "change_pct": pct})
            except Exception:
                indices_data.append({"name": idx['name'], "price": 0, "change": 0, "change_pct": 0})

        total_investment = sum(s.get('investment_amt') or 0 for s in results)
        total_current    = sum(s.get('current_value') or 0 for s in results)
        total_profit     = round(total_current - total_investment, 2)
        total_growth     = round((total_profit / total_investment * 100), 2) if total_investment else 0

        clean_stocks = []
        for s in results:
            clean_stocks.append({
                'ticker':                 s.get('ticker', ''),
                'stock_name':             s.get('stock_name', ''),
                'industry':               s.get('industry', ''),
                'sector':                 s.get('sector', ''),
                'cap_category':           s.get('cap_category', ''),
                'buying_price':           s.get('buying_price'),
                'buying_date':            str(s.get('buying_date', '')),
                'live_price':             s.get('live_price'),
                'growth_pct':             s.get('growth_pct'),
                'total_profit':           s.get('total_profit'),
                'investment_amt':         s.get('investment_amt'),
                'current_value':          s.get('current_value'),
                'qty':                    s.get('qty'),
                'decision':               s.get('decision', 'HOLD'),
                'urgency':                s.get('urgency', 'LOW'),
                'reason':                 s.get('reason', ''),
                'technical_signal':       s.get('technical_signal', 'NEUTRAL'),
                'rsi':                    s.get('rsi'),
                'overall_sentiment':      s.get('overall_sentiment', 'NEUTRAL'),
                'news_sentiment':         s.get('news_sentiment', 'NEUTRAL'),
                'ai_decision':            s.get('ai_decision', 'HOLD'),
                'ai_confidence':          s.get('ai_confidence', 'LOW'),
                'recommendation':         s.get('recommendation', ''),
                'risk_factors':           s.get('risk_factors', ''),
                'consecutive_bearish':    s.get('consecutive_bearish', 0),
                'stop_loss_threshold':    s.get('stop_loss_threshold'),
                'profit_threshold':       s.get('profit_threshold'),
                'pending_sell':           s.get('pending_sell', False),
                'nifty_return_since_buy': s.get('nifty_return_since_buy'),
                'sentiment_flip':         s.get('sentiment_flip', 'NO'),
                'analysis_failed':        s.get('analysis_failed', False),
            })

        rec_accuracy = None
        try:
            rec_accuracy = get_recommendation_accuracy()
        except Exception as e:
            print(f"[main] Could not fetch recommendation accuracy: {e}")

        cache = {
            'stocks':                  clean_stocks,
            'indices':                 indices_data,
            'fear_greed':              fear_greed,
            'total_investment':        round(total_investment, 2),
            'total_current':           round(total_current, 2),
            'total_profit':            total_profit,
            'total_growth':            total_growth,
            'last_updated':            datetime.now().strftime('%d-%m-%Y %H:%M'),
            'data_date':               date.today().strftime('%d %B %Y'),
            'recommendation_accuracy': rec_accuracy,
        }

        with open('last_analysis.json', 'w') as f:
            json.dump(cache, f, default=str)
        print("[main] Dashboard cache saved.")

    except Exception as e:
        print(f"[main] Cache save failed: {e}")


def run_scheduled():
    from apscheduler.schedulers.blocking import BlockingScheduler
    from config import RUN_HOUR, RUN_MINUTE
    scheduler = BlockingScheduler(timezone="Asia/Kolkata")
    scheduler.add_job(run_analysis, 'cron', hour=RUN_HOUR, minute=RUN_MINUTE)
    print(f"Scheduler started. Will run daily at {RUN_HOUR:02d}:{RUN_MINUTE:02d} IST")
    try:
        scheduler.start()
    except (KeyboardInterrupt, SystemExit):
        print("\nScheduler stopped.")


if __name__ == "__main__":
    if "--schedule" in sys.argv:
        run_scheduled()
    elif "--test" in sys.argv:
        run_analysis(test_mode=True)
    elif "--morning" in sys.argv:
        run_analysis(morning_job=True)
    else:
        run_analysis(test_mode=False)
