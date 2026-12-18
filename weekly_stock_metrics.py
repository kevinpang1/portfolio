"""Public quote inputs for the local percent dashboard, cached by holdings date."""
import json
import re
import subprocess
from concurrent.futures import ThreadPoolExecutor
from datetime import date, datetime, timedelta
from html.parser import HTMLParser
from pathlib import Path
from urllib.parse import quote

ROOT = Path(__file__).resolve().parent / "stock_dashboard_versions/sources/metric_sources"
ALIASES = {"BRK/B": "BRK-B", "GOOG/GOOGL": "GOOGL", "LVMUY/LVMHF": "LVMUY"}
LVMH = "https://stockanalysis.com/quote/otc/LVMUY/"
CAPE_URL = "https://www.gurufocus.com/term/shiller-pe-ratio/"


class QuotePage(HTMLParser):
    def __init__(self, body):
        super().__init__()
        self.cells, self.words, self.dates = [], [], []
        self.cell = None
        self.in_date = False
        self.feed(body)
        self.text = " ".join(" ".join(self.words).split())

    def handle_starttag(self, tag, attrs):
        if tag == "td":
            self.cell = []
        if "quote-price_date" in dict(attrs).get("class", "").split():
            self.in_date = True

    def handle_data(self, data):
        self.words.append(data)
        if self.cell is not None:
            self.cell.append(data)
        if self.in_date and data.strip():
            self.dates.append(data.strip())
            self.in_date = False

    def handle_endtag(self, tag):
        if tag == "td" and self.cell is not None:
            self.cells.append("".join(self.cell).strip())
            self.cell = None


def fetch(url):
    body = subprocess.check_output(
        ["curl", "-fsSL", "--max-time", "20", url], text=True, stderr=subprocess.PIPE
    )
    return QuotePage(body)


def number(raw, percent=False):
    if raw in ("-", "--", "N/A"):
        return None
    if not re.fullmatch(r"[+-]?\d+(?:\.\d+)?" + ("%" if percent else ""), raw):
        raise ValueError(f"unexpected numeric field {raw[:24]!r}")
    return float(raw.rstrip("%"))


def fundamentals(symbol, day):
    ticker = ALIASES.get(symbol, symbol)
    checked = date.today().isoformat()
    if ticker == "LVMUY":
        url = LVMH + "statistics/"
        stats, sales = fetch(url).text, fetch(LVMH + "revenue/").text
        for page in (stats, sales):
            if "LVMUY" not in page or day.strftime("%b %d, %Y").replace(" 0", " ") not in page:
                raise ValueError("no matching LVMH date")
        return dict(pe=number(stats.split("PE Ratio ")[1].split()[0]),
                    forwardPe=number(stats.split("Forward PE ")[1].split()[0]),
                    beta=number(stats.split("Beta (5Y) ")[1].split()[0]),
                    revenueGrowth=number(sales.split("Revenue (ttm)")[1].split("Revenue Growth ")[1].split()[0], True),
                    source="Stock Analysis", url=url, revenueUrl=LVMH + "revenue/", checkedOn=checked)

    url = "https://finviz.com/quote.ashx?t=" + quote(ticker, safe="")
    page = fetch(url)
    if not page.text.startswith(ticker + " - ") or not page.dates or page.dates[0] not in (
        day.strftime("%b %d"), f"{day:%b} {day.day}"
    ):
        raise ValueError(f"ticker or quote date mismatch {page.dates[:1]}")

    def field(label):
        if "ETF Type" in page.cells and label != "Beta":
            return None
        return number(page.cells[page.cells.index(label) + 1], label == "Sales Y/Y TTM")

    return dict(pe=field("P/E"), forwardPe=field("Forward P/E"), beta=field("Beta"),
                revenueGrowth=field("Sales Y/Y TTM"), checkedOn=checked,
                source="Finviz quote snapshots", url=url)


def cape_quote(symbol, day):
    ticker = ALIASES.get(symbol, symbol).replace("BRK-B", "BRK.B")
    url = CAPE_URL + quote(ticker, safe="")
    page = fetch(url)
    match = re.search(r"Shiller PE Ratio \(CAPE Ratio or Cyclically Adjusted Price-to-Earnings Ratio\): "
                      r"(-?[\d.,]*)\s*\(As of (\w+)\.? (\d+), (\d{4})\)", page.text)
    if not match or ticker not in page.text:
        raise ValueError("no dated CAPE")
    value, month, d, year = match.groups()
    as_of = datetime.strptime(f"{month[:3]} {d} {year}", "%b %d %Y").date()
    if not day - timedelta(days=7) <= as_of <= day:
        raise ValueError("CAPE outside snapshot week")
    return dict(cape=number(value.replace(",", "") or "-"), asOf=as_of.isoformat(),
                url=url, checkedOn=date.today().isoformat())


def collect(day, symbols, name, getter):
    path = ROOT / day.isoformat() / name
    records = json.loads(path.read_text()) if path.exists() else {}
    missing = sorted(set(symbols) - records.keys())
    if not missing or not 0 <= (date.today() - day).days <= 6:
        return records

    def attempt(symbol):
        try:
            return getter(symbol, day)
        except (ValueError, IndexError, subprocess.SubprocessError) as exc:
            print(f"{symbol}: {exc}", flush=True)
            return None

    if getter == cape_quote:
        # A blocked source should not get a second request for every ticker.
        try:
            records[missing[0]] = getter(missing[0], day)
            missing.pop(0)
        except subprocess.SubprocessError as exc:
            print(f"CAPE source unavailable: {exc}")
            return records
        except ValueError:
            missing.pop(0)
    with ThreadPoolExecutor(max_workers=2) as pool:
        for symbol, row in zip(missing, pool.map(attempt, missing)):
            if row is not None:
                records[symbol] = row
    if records:
        path.parent.mkdir(parents=True, exist_ok=True)
        tmp = path.with_suffix(".tmp")
        tmp.write_text(json.dumps(records, indent=2, sort_keys=True) + "\n")
        tmp.replace(path)
    return records


# Portfolio_Simplified_Valuation_Model.xlsx, Assumptions!A13:B23.
TARGETS = {
    "Technology & Semiconductors": 24, "Internet / Software": 26,
    "Consumer Discretionary": 22, "Consumer Staples": 24, "Travel & Leisure": 20,
    "Financials": 16, "Healthcare": 20, "Industrials & Aerospace": 21,
    "Energy & Utilities": 16, "Real Estate / Housing": 18, "Communications & Media": 22,
}


def simplified(item, price, snapshot):
    target = TARGETS.get(item["sector"])
    multiple = next((v for v in (item.get("forwardPe"), item.get("pe")) if v and v > 0), None)
    growth = item.get("revenueGrowth")
    if not target or not multiple or growth is None or not price or price <= 0:
        return None
    # Match the five-year proxy in build_portfolio_valuation_model.mjs.
    eps = price / multiple
    rate = min(.15, max(-.05, growth / 100 * .75))
    flows = [eps * .85 * ((1 + rate) / 1.10) ** n for n in range(1, 6)]
    return dict(dcfValue=sum(flows) + flows[-1] * 1.025 / (.10 - .025),
                peCrossCheck=eps * (1 + rate) * target,
                modelDate=snapshot, valuationDate=snapshot, scenario="Base", currency="USD",
                dcfBasis="Simplified 5-year earnings proxy; 85% cash conversion, 10% discount, 2.5% terminal growth",
                peBasis=f"Simplified next-year EPS proxy at {target}x sector target",
                inputs=f"Snapshot price / {multiple:g}x; EPS growth {rate:.2%}")


def previous_records(day, name):
    records = {}
    for path in sorted(ROOT.glob("????-??-??/" + name)):
        if path.parent.name < day.isoformat():
            records.update(json.loads(path.read_text()))
    return records


def refresh(version, price_for, models):
    holdings = version["holdings"]
    day = date.fromisoformat(version["id"][:10])
    symbols = {row["symbol"] for row in holdings}
    stocks = {row["symbol"] for row in holdings if row["sector"] in TARGETS}
    quotes = collect(day, symbols, "weekly.json", fundamentals)
    if not symbols.intersection(quotes):
        raise RuntimeError(f"No verified quotes for {day}; dashboard not replaced.")
    capes = collect(day, stocks, "weekly_cape.json", cape_quote)
    prior = previous_records(day, "weekly.json")
    prior_capes = previous_records(day, "weekly_cape.json")
    for item in holdings:
        symbol = item["symbol"]
        quote_row = quotes.get(symbol, prior.get(symbol))
        if quote_row:
            item["metricSource"] = quote_row
            for key in ("pe", "forwardPe", "beta", "revenueGrowth"):
                item[key] = quote_row[key]
        cape = capes.get(symbol, prior_capes.get(symbol))
        if cape:
            item["capeSource"] = cape
            item["cape"] = cape["cape"]
        saved = models.get(symbol, {})
        if saved.get("method") == "Detailed source-backed model":
            item["model"] = saved
        elif symbol in quotes:
            item["model"] = simplified(item, price_for(item), day.isoformat())
        else:
            item["model"] = None
    recent = sum(1 for row in holdings if row.get("cape") is not None
                 and row.get("capeSource", {}).get("asOf", "") >= (day - timedelta(days=6)).isoformat())
    total = sum(row.get("cape") is not None for row in holdings)
    count = len(symbols.intersection(quotes))
    stamp = f"Metrics {day}: {count}/{len(symbols)} checked · CAPE {recent}/{total} this week"
    print(stamp)
    for label, missing in (("quotes", symbols - quotes.keys()), ("CAPE", stocks - capes.keys())):
        if missing:
            print(f"No new {label} for: {', '.join(sorted(missing))}")
    return stamp
