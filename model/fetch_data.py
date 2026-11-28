"""
Download and cache the market data used by the model.

Run once: `python model/fetch_data.py`. Everything is written under data/raw/,
and model.py / validate.py read only these cached files, so the analysis is
reproducible offline and does not change when the websites update.

Series downloaded
  ^NSEI       Nifty 50 price index, daily close (NSE Indices), via Yahoo Finance chart API
  ^INDIAVIX   India VIX, daily close (NSE), via Yahoo Finance chart API
  ABSL trackers  Aditya Birla Sun Life AMC "Daily Fixed Income Tracker" PDFs, which
                 reproduce ICRA Analytics / Refinitiv G-sec and corporate bond yields

Term sheets, the CRISIL default study and the IBBI newsletter are primary documents;
they were downloaded once into data/raw/docs/ (URLs and access dates in
data/sources.csv) and are not re-fetched here.
"""
import csv, json, os, sys, urllib.parse, urllib.request
from datetime import datetime, timezone, timedelta

HERE = os.path.dirname(os.path.abspath(__file__))
RAW = os.path.join(HERE, "..", "data", "raw")
DOCS = os.path.join(RAW, "docs")
UA = {"User-Agent": "Mozilla/5.0 (academic term-paper data script)"}
IST = timezone(timedelta(hours=5, minutes=30))


def get(url, timeout=90):
    return urllib.request.urlopen(urllib.request.Request(url, headers=UA), timeout=timeout).read()


def yahoo_daily(symbol, out_csv):
    url = ("https://query1.finance.yahoo.com/v8/finance/chart/" + urllib.parse.quote(symbol)
           + "?period1=0&period2=" + str(int(datetime.now().timestamp())) + "&interval=1d")
    res = json.loads(get(url))["chart"]["result"][0]
    q = res["indicators"]["quote"][0]
    rows = []
    for t, o, h, l, c in zip(res["timestamp"], q["open"], q["high"], q["low"], q["close"]):
        if c is None:
            continue
        d = datetime.fromtimestamp(t, IST).date().isoformat()
        rows.append((d, o, h, l, round(c, 2)))
    # keep last observation per date (Yahoo occasionally repeats the live bar)
    dedup = {}
    for r in rows:
        dedup[r[0]] = r
    with open(out_csv, "w", newline="") as f:
        w = csv.writer(f)
        w.writerow(["date", "open", "high", "low", "close"])
        for d in sorted(dedup):
            w.writerow(dedup[d])
    print(f"{symbol}: {len(dedup)} rows {min(dedup)} .. {max(dedup)} -> {os.path.relpath(out_csv)}")


ABSL = ("https://mutualfund.adityabirlacapital.com/-/media/knowledgecenter/pdf/all-about-market/"
        "daily-fixed-income-tracker-{}.pdf")
# dates whose yield tables the model uses (see data/parameters.csv)
TRACKERS = ["27-nov-2026", "16-feb-2026", "29-feb-2024", "01-mar-2024"]


def trackers():
    for d in TRACKERS:
        dt = datetime.strptime(d, "%d-%b-%Y").date().isoformat()
        out = os.path.join(DOCS, f"absl_daily_fixed_income_tracker_{dt}.pdf")
        if os.path.exists(out):
            print("cached", os.path.relpath(out)); continue
        try:
            b = get(ABSL.format(d))
            if not b.startswith(b"%PDF"):
                raise ValueError("not a PDF")
            open(out, "wb").write(b); print("saved", os.path.relpath(out), len(b))
        except Exception as e:
            print("tracker", d, "failed:", e)


if __name__ == "__main__":
    os.makedirs(DOCS, exist_ok=True)
    yahoo_daily("^NSEI", os.path.join(RAW, "nifty50_daily.csv"))
    yahoo_daily("^INDIAVIX", os.path.join(RAW, "indiavix_daily.csv"))
    trackers()
    with open(os.path.join(RAW, "FETCHED_AT.txt"), "w") as f:
        f.write(datetime.now(IST).isoformat(timespec="seconds") + "\n")
    sys.exit(0)
