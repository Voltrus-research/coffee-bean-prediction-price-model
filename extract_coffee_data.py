#!/usr/bin/env python3
"""
extract_coffee_data.py

Reads one or more parameter-catalogue JSON files (e.g. data-1.json, data-2.json),
follows every data link in them, downloads whatever file is needed, and writes one
time series per parameter.

  * FRED series pages              -> FRED's CSV export for the series id
  * Our World in Data CSV          -> the parameter's country, tonnes parameters only
  * World Bank Pink Sheet (.xlsx)  -> arabica / robusta monthly price column
  * USDA PSD report CSV            -> country + attribute (production, exports, ...)
  * Banco Central do Brasil        -> Selic target rate (SGS series 432), public API
  * Any other CSV / XLSX / JSON    -> read generically; column matched by parameter name
  * Any other web page             -> a linked CSV/XLSX/JSON whose name or link text
                                      matches the parameter is downloaded; if there is
                                      none, the entry is reported as "manual"
  * Copernicus CDS                 -> "needs_credentials" (account + API key required)
  * Derived features               -> "derived" (computed from other series)
  * Company filings / text-only    -> "manual"

Outputs (in --out-dir)
  series/<parameter_name>.csv   parameter_name, date, value, source_url
  all_series_long.csv           every extracted series stacked together
  extraction_report.csv         one row per catalogue entry: status, detail, source, dates
  downloads/<hash>/             each downloaded file in its own folder (reused on re-runs)

Requirements: Python 3.9+, pandas, openpyxl, requests
Run:          python3 extract_coffee_data.py data-1.json data-2.json --out-dir coffee_output
"""
from __future__ import annotations

import argparse
import hashlib
import json
import re
import shutil
import sys
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path
from urllib.parse import urljoin, urlparse

import pandas as pd
import requests

TIMEOUT_SECONDS = 120
SESSION = requests.Session()
SESSION.headers["User-Agent"] = "Mozilla/5.0 (compatible; coffee-data-extractor/1.0)"

# Set from the command line in main().
DOWNLOAD_ROOT = Path("downloads")
REFRESH = False

BCB_SELIC_SERIES = 432  # SGS series for the Selic target rate
BCB_SELIC_URL = f"https://api.bcb.gov.br/dados/serie/bcdata.sgs.{BCB_SELIC_SERIES}/dados?formato=json"
COUNTRY_ALIASES = {"car": "Central African Republic", "world": "World"}
PSD_METRICS = [
    ("production", "production"),
    ("exports", "export"),
    ("ending_stocks", "ending stock"),
    ("domestic_consumption", "domestic consumption"),
]
NAME_STOPWORDS = {"ico", "price", "prices", "us", "usd", "cents", "lb", "kg", "pct",
                  "daily", "monthly", "indicator"}
DATA_SUFFIXES = (".csv", ".xlsx", ".json")
MAX_PAGE_FILES = 5   # data files to try per web page
LINK_PATTERN = re.compile(r"""<a\b[^>]*?\bhref\s*=\s*["']([^"'#]+)["'][^>]*>(.*?)</a>""",
                          re.IGNORECASE | re.DOTALL)
# When an entry has several links, the most actionable status is reported.
STATUS_ORDER = ["needs_credentials", "download_error", "not_extracted", "manual", "no_source"]


# ----------------------------------------------------------------------------
# Data model
# ----------------------------------------------------------------------------

@dataclass
class Entry:
    source_file: str
    group: str
    parameter_name: str
    country: str | None
    links: dict = field(default_factory=dict)   # role -> URL, or a free-text note

    @property
    def urls(self) -> dict:
        return {role: v for role, v in self.links.items() if v.startswith(("http://", "https://"))}


@dataclass
class Result:
    status: str
    detail: str = ""
    series: pd.DataFrame | None = None
    source_url: str = ""


@dataclass
class Fetched:
    url: str
    final_url: str
    path: Path
    kind: str   # csv | xlsx | json | html


# ----------------------------------------------------------------------------
# Catalogue loading
# ----------------------------------------------------------------------------

def load_catalogue(path: Path) -> dict:
    text = path.read_text(encoding="utf-8-sig")
    try:
        return json.loads(text)
    except json.JSONDecodeError:
        # Some catalogue files have a line of prose or a "json" label above the object.
        match = re.search(r"^\s*\{", text, flags=re.MULTILINE)
        if match is None:
            raise
        catalogue, _ = json.JSONDecoder().raw_decode(text[match.start():].lstrip())
        print(f"[note] {path.name}: ignored {match.start()} characters of text before the JSON object")
        return catalogue


def collect_entries(node, source_file: str, group: str = "", country: str | None = None,
                    out: list | None = None) -> list[Entry]:
    """Walk any catalogue shape and return one Entry per parameter."""
    if out is None:
        out = []
    if isinstance(node, list):
        for item in node:
            collect_entries(item, source_file, group, country, out)
    elif isinstance(node, dict):
        links = {k: v for k, v in node.items() if k.endswith("link") and isinstance(v, str)}
        if "parameter_name" in node:
            out.append(Entry(source_file, group, node["parameter_name"], country, links))
        elif isinstance(node.get("parameters"), list):
            # Per-country block: one entry per parameter, sharing the block's links.
            for name in node["parameters"]:
                out.append(Entry(source_file, group, name, node.get("country", country), dict(links)))
        else:
            for key, value in node.items():
                if isinstance(value, (dict, list)):
                    collect_entries(value, source_file, group or key, country, out)
    return out


# ----------------------------------------------------------------------------
# Name helpers
# ----------------------------------------------------------------------------

def normalise(text: str) -> str:
    return re.sub(r"[^a-z0-9]+", " ", str(text).lower()).strip()


def tokens_of(parameter_name: str) -> list[str]:
    return [t for t in normalise(parameter_name).split() if len(t) > 2 and t not in NAME_STOPWORDS]


def country_of(entry: Entry) -> str:
    if entry.country:
        return entry.country.replace("_", " ")
    prefix = entry.parameter_name.split("_")[0]
    return COUNTRY_ALIASES.get(prefix, prefix.capitalize())


def psd_metric(parameter_name: str) -> str:
    for key, text in PSD_METRICS:
        if key in parameter_name:
            return text
    raise ValueError(f"no USDA PSD attribute known for '{parameter_name}'")


# ----------------------------------------------------------------------------
# Downloading
# ----------------------------------------------------------------------------

def sniff_kind(data: bytes) -> str:
    if data[:2] == b"PK":
        return "xlsx"
    head = data[:1024].lstrip().lower()
    if head.startswith(b"<"):
        return "html"
    if head.startswith((b"{", b"[")):
        return "json"
    return "csv"


def fetch(url: str) -> Fetched:
    """Download url into its own folder under DOWNLOAD_ROOT, or reuse the cached copy."""
    folder = DOWNLOAD_ROOT / hashlib.sha1(url.encode("utf-8")).hexdigest()[:16]
    if REFRESH and folder.exists():
        shutil.rmtree(folder)
    if folder.exists():
        cached = next(folder.glob("download.*"), None)
        if cached is not None:
            source = folder / "source.txt"
            final_url = source.read_text(encoding="utf-8") if source.exists() else url
            return Fetched(url, final_url, cached, cached.suffix[1:])
        shutil.rmtree(folder)   # left over from an interrupted run
    folder.mkdir(parents=True)
    response = SESSION.get(url, timeout=TIMEOUT_SECONDS, allow_redirects=True)
    response.raise_for_status()
    kind = sniff_kind(response.content)
    path = folder / f"download.{kind}"
    path.write_bytes(response.content)
    (folder / "source.txt").write_text(response.url, encoding="utf-8")
    return Fetched(url, response.url, path, kind)


def discover_data_links(html: str, base_url: str) -> list[tuple[str, str]]:
    found = []
    for href, label in LINK_PATTERN.findall(html):
        url = urljoin(base_url, href.strip())
        if urlparse(url).path.lower().endswith(DATA_SUFFIXES):
            found.append((url, re.sub(r"<[^>]+>", " ", label)))
    return found


# ----------------------------------------------------------------------------
# Parsers (pure functions: file or table in, date/value table out)
# ----------------------------------------------------------------------------

def parse_fred_csv(path: Path) -> pd.DataFrame:
    df = pd.read_csv(path, na_values=["."])
    return pd.DataFrame({
        "date": pd.to_datetime(df.iloc[:, 0]).dt.strftime("%Y-%m-%d"),
        "value": pd.to_numeric(df.iloc[:, 1], errors="coerce"),
    }).dropna()


def parse_owid_csv(path: Path, entity: str) -> pd.DataFrame:
    df = pd.read_csv(path)
    value_cols = [c for c in df.columns if c not in ("Entity", "Code", "Year")]
    if len(value_cols) != 1:
        raise ValueError(f"expected one value column, found {value_cols}")
    rows = df[df["Entity"].astype(str).str.lower() == entity.lower()].dropna(subset=["Year"])
    if rows.empty:
        raise ValueError(f"no rows for entity '{entity}'")
    return pd.DataFrame({
        "date": rows["Year"].astype(int).astype(str),
        "value": pd.to_numeric(rows[value_cols[0]], errors="coerce"),
    }).dropna()


def parse_pink_sheet(path: Path, keyword: str) -> pd.DataFrame:
    """World Bank Pink Sheet: find the header cell containing keyword, read the column below it."""
    sheets = pd.read_excel(path, sheet_name=None, header=None)
    ordered = sorted(sheets.items(), key=lambda item: "month" not in item[0].lower())
    for _, raw in ordered:
        for row_index in range(min(len(raw), 80)):
            header = raw.iloc[row_index].map(lambda v: "" if pd.isna(v) else str(v).lower())
            hits = [col for col, text in header.items() if keyword in text]
            if not hits:
                continue
            body = raw.iloc[row_index + 1:]
            first_col = body.iloc[:, 0].map(lambda v: "" if pd.isna(v) else str(v).strip())
            stamps = first_col.str.extract(r"^(\d{4})M(\d{2})$")
            if stamps[0].notna().any():                       # e.g. "1960M01"
                dates = stamps[0] + "-" + stamps[1]
            else:
                dates = pd.to_datetime(body.iloc[:, 0], errors="coerce").dt.strftime("%Y-%m")
            out = pd.DataFrame({"date": dates,
                                "value": pd.to_numeric(body[hits[0]], errors="coerce")}).dropna()
            if not out.empty:
                return out
    raise ValueError(f"no sheet has a column headed '{keyword}' with data below it")


def parse_psd_csv(path: Path, country: str, metric_text: str) -> pd.DataFrame:
    df = pd.read_csv(path, dtype=str)

    def column(pred):
        return next((c for c in df.columns if pred(str(c).lower())), None)

    cols = {
        "country": column(lambda c: "country" in c),
        "year": column(lambda c: "year" in c),
        "attribute": column(lambda c: "attribute" in c),
        "value": column(lambda c: "value" in c),
    }
    missing = [name for name, col in cols.items() if col is None]
    if missing:
        raise ValueError(f"PSD layout not recognised (missing {missing}); columns: {list(df.columns)}")
    rows = df[df[cols["country"]].str.strip().str.lower() == country.lower()]
    rows = rows[rows[cols["attribute"]].str.lower().str.contains(metric_text, regex=False, na=False)]
    if rows.empty:
        raise ValueError(f"no PSD rows for '{country}' with attribute '{metric_text}'")
    if rows[cols["year"]].duplicated().any():
        raise ValueError("several PSD rows per year; a commodity or breakdown filter is needed")
    return pd.DataFrame({
        "date": rows[cols["year"]].str.strip(),
        "value": pd.to_numeric(rows[cols["value"]].str.replace(",", "", regex=False), errors="coerce"),
    }).dropna()


def generic_series(df: pd.DataFrame, tokens: list[str], allow_two_column: bool = False) -> pd.DataFrame:
    df = df.dropna(how="all").dropna(axis=1, how="all")
    date_col = None
    for col in df.columns[:3]:
        if pd.api.types.is_numeric_dtype(df[col]):
            continue
        if pd.to_datetime(df[col], errors="coerce").notna().mean() >= 0.8:
            date_col = col
            break
    if date_col is None:
        raise ValueError(f"no date column in {list(df.columns)[:8]}")
    value_cols = [c for c in df.columns if c != date_col]
    matches = [c for c in value_cols if tokens and all(t in normalise(c) for t in tokens)]
    # A plain date + value file is accepted only when the catalogue names it directly;
    # a page's unrelated table must match the parameter's name, never be assumed.
    if not matches and allow_two_column and len(df.columns) == 2:
        matches = value_cols
    if len(matches) != 1:
        raise ValueError(f"need one column matching {tokens or 'a single value'}, "
                         f"found {matches or 'none'}; columns: {list(df.columns)[:10]}")
    return pd.DataFrame({
        "date": pd.to_datetime(df[date_col], errors="coerce").dt.strftime("%Y-%m-%d"),
        "value": pd.to_numeric(df[matches[0]], errors="coerce"),
    }).dropna()


def read_generic(f: Fetched, tokens: list[str], allow_two_column: bool = False) -> pd.DataFrame:
    if f.kind == "csv":
        tables = [pd.read_csv(f.path)]
    elif f.kind == "xlsx":
        tables = list(pd.read_excel(f.path, sheet_name=None).values())
    elif f.kind == "json":
        tables = [pd.DataFrame(json.loads(f.path.read_text(encoding="utf-8")))]
    else:
        raise ValueError(f"a {f.kind} page is not a data file")
    error: Exception = ValueError("workbook has no sheets")
    for table in tables:
        try:
            return generic_series(table, tokens, allow_two_column)
        except ValueError as exc:
            error = exc
    raise error


# ----------------------------------------------------------------------------
# Source-specific fetchers
# ----------------------------------------------------------------------------

def fetch_selic_target() -> pd.DataFrame:
    """Selic target rate from the BCB public API, in 10-year chunks."""
    rows, today = [], date.today()
    for start_year in range(2000, today.year + 1, 10):
        end = min(date(start_year + 9, 12, 31), today)
        url = (f"https://api.bcb.gov.br/dados/serie/bcdata.sgs.{BCB_SELIC_SERIES}/dados"
               f"?formato=json&dataInicial=01/01/{start_year}&dataFinal={end:%d/%m/%Y}")
        f = fetch(url)
        if f.kind != "json":
            raise ValueError(f"BCB API returned {f.kind}, not JSON")
        rows += json.loads(f.path.read_text(encoding="utf-8"))
    if not rows:
        raise ValueError("BCB API returned no rows")
    df = pd.DataFrame(rows)
    return pd.DataFrame({
        "date": pd.to_datetime(df["data"], format="%d/%m/%Y").dt.strftime("%Y-%m-%d"),
        "value": pd.to_numeric(df["valor"].astype(str).str.replace(",", ".", regex=False), errors="coerce"),
    }).dropna()


def fetch_generic(entry: Entry, url: str) -> Result:
    """Direct data file, or a web page that links to one."""
    f = fetch(url)
    tokens = tokens_of(entry.parameter_name)
    if f.kind != "html":
        return Result("ok", "direct data file", read_generic(f, tokens, allow_two_column=True), url)
    page = f.path.read_text(encoding="utf-8", errors="replace")
    links = discover_data_links(page, f.final_url)
    if not links:
        return Result("manual", f"web page with no linked CSV/XLSX/JSON file; open {url} and download the data")
    # Try the files whose name or link text mentions the parameter first, then the rest.
    links.sort(key=lambda ul: -sum(t in normalise(f"{ul[0]} {ul[1]}") for t in tokens))
    problems = []
    for link_url, _ in links[:MAX_PAGE_FILES]:
        data_file = fetch(link_url)
        if data_file.kind == "html":
            problems.append(f"{link_url} is a web page")
            continue
        try:
            series = read_generic(data_file, tokens)
            return Result("ok", f"column matched {tokens or 'single value'} in file linked from {url}",
                          series, link_url)
        except ValueError as exc:
            problems.append(f"{link_url}: {exc}")
    return Result("not_extracted", "linked files had no matching column: " + " || ".join(problems))


def fetch_series_from_url(entry: Entry, url: str) -> Result:
    host = urlparse(url).netloc.lower()
    name = entry.parameter_name
    try:
        if "copernicus" in host:
            return Result("needs_credentials",
                          "Copernicus CDS needs a free account, an API key and a retrieval request "
                          "per variable and region; this script does not automate it")

        if "fred.stlouisfed.org" in host:
            match = re.search(r"(?:series/|id=)([A-Za-z0-9_]+)", url)
            if not match:
                raise ValueError("no FRED series id in link")
            csv_url = f"https://fred.stlouisfed.org/graph/fredgraph.csv?id={match.group(1)}"
            f = fetch(csv_url)
            if f.kind != "csv":
                raise ValueError(f"FRED returned {f.kind}, not CSV")
            return Result("ok", "FRED CSV export", parse_fred_csv(f.path), csv_url)

        if "bcb.gov.br" in host and "policy_rate" in name:
            return Result("ok", "BCB SGS series 432 (Selic target rate)", fetch_selic_target(), BCB_SELIC_URL)

        if "ourworldindata.org" in host:
            if not name.endswith("tonnes"):
                return Result("manual",
                              "Our World in Data only has production in tonnes; this parameter "
                              "(1000-bag units) needs its USDA PSD source downloaded manually")
            f = fetch(url)
            if f.kind != "csv":
                raise ValueError(f"expected CSV, got {f.kind}")
            return Result("ok", "Our World in Data CSV", parse_owid_csv(f.path, country_of(entry)), url)

        if "psdonline" in host and "reportHandler" in url:
            f = fetch(url)
            if f.kind != "csv":
                raise ValueError("USDA export did not return CSV; the link may need query parameters")
            return Result("ok", "USDA PSD report export",
                          parse_psd_csv(f.path, country_of(entry), psd_metric(name)), url)

        if "worldbank.org" in host and url.lower().endswith(".xlsx") and ("arabica" in name or "robusta" in name):
            keyword = "arabica" if "arabica" in name else "robusta"
            f = fetch(url)
            return Result("ok", "World Bank Pink Sheet, monthly prices", parse_pink_sheet(f.path, keyword), url)

        return fetch_generic(entry, url)

    except requests.RequestException as exc:
        return Result("download_error", f"{type(exc).__name__}: {str(exc)[:200]}")
    except Exception as exc:   # a file arrived but could not be read: report and carry on
        return Result("not_extracted", f"{type(exc).__name__}: {str(exc)[:300]}")


def resolve(entry: Entry) -> Result:
    if "derived" in entry.group:
        return Result("derived", "computed from other series; not downloaded")
    if not entry.links:
        return Result("no_source", "no link in the catalogue")

    attempts: list[tuple[str, Result]] = []
    first_url = ""
    for role, value in entry.links.items():
        if not value.startswith(("http://", "https://")):
            attempts.append((role, Result("manual", value)))       # e.g. "Use the investor-relations page"
            continue
        first_url = first_url or value
        result = fetch_series_from_url(entry, value)
        if result.status == "ok" and (result.series is None or result.series.empty):
            result = Result("not_extracted", "file read but no values matched", source_url=value)
        if result.status == "ok":
            return result
        attempts.append((role, result))

    statuses = {r.status for _, r in attempts}
    final = next((s for s in STATUS_ORDER if s in statuses), "no_source")
    detail = " | ".join(f"{role}: {r.status}: {r.detail}" for role, r in attempts)
    return Result(final, detail, source_url=first_url)


# ----------------------------------------------------------------------------
# Run
# ----------------------------------------------------------------------------

def run(json_paths: list[Path], out_dir: Path) -> None:
    missing = [str(p) for p in json_paths if not p.exists()]
    if missing:
        raise SystemExit(f"catalogue file(s) not found: {', '.join(missing)}")

    entries: list[Entry] = []
    for path in json_paths:
        entries += collect_entries(load_catalogue(path), path.name)
    print(f"[info] {len(entries)} catalogue entries in {len(json_paths)} file(s)")

    cache: dict[tuple, Result] = {}
    outcomes: list[tuple[Entry, Result]] = []
    best: dict[str, Result] = {}
    for entry in entries:
        key = (entry.parameter_name, tuple(sorted(entry.links.items())), entry.group)
        if key not in cache:
            print(f"[fetch] {entry.parameter_name}")
            cache[key] = resolve(entry)
        result = cache[key]
        outcomes.append((entry, result))
        previous = best.get(entry.parameter_name)
        if previous is None or (result.status == "ok" and previous.status != "ok"):
            best[entry.parameter_name] = result

    series_dir = out_dir / "series"
    series_dir.mkdir(parents=True, exist_ok=True)
    long_parts = []
    for name, result in best.items():
        if result.status != "ok":
            continue
        table = result.series.assign(parameter_name=name, source_url=result.source_url)
        table = table[["parameter_name", "date", "value", "source_url"]]
        table.to_csv(series_dir / f"{name}.csv", index=False)
        long_parts.append(table)
    if long_parts:
        pd.concat(long_parts).to_csv(out_dir / "all_series_long.csv", index=False)

    rows = []
    for entry, result in outcomes:
        series = result.series if result.status == "ok" else None
        rows.append({
            "source_file": entry.source_file,
            "group": entry.group,
            "parameter_name": entry.parameter_name,
            "country": entry.country or "",
            "status": result.status,
            "detail": result.detail,
            "rows": 0 if series is None else len(series),
            "first_date": "" if series is None else series["date"].min(),
            "last_date": "" if series is None else series["date"].max(),
            "source_url": result.source_url,
            "output_file": (f"series/{entry.parameter_name}.csv"
                            if best[entry.parameter_name].status == "ok" else ""),
        })
    pd.DataFrame(rows).to_csv(out_dir / "extraction_report.csv", index=False)

    print("\nStatus counts (catalogue entries):")
    print(pd.Series([r.status for _, r in outcomes]).value_counts().to_string())
    ok_names = sorted(n for n, r in best.items() if r.status == "ok")
    print(f"\nParameters with extracted series: {len(ok_names)} -> {series_dir}")
    for status in STATUS_ORDER + ["derived"]:
        names = sorted({e.parameter_name for e, r in outcomes if r.status == status})
        if names:
            shown = ", ".join(names[:12]) + (" ..." if len(names) > 12 else "")
            print(f"  {status} ({len(names)}): {shown}")
    print(f"\nFull report: {out_dir / 'extraction_report.csv'}")


def main(argv: list[str] | None = None) -> int:
    global DOWNLOAD_ROOT, REFRESH
    parser = argparse.ArgumentParser(description="Extract time series from the links in parameter-catalogue JSON files.")
    parser.add_argument("json_files", nargs="+", type=Path, help="e.g. data-1.json data-2.json")
    parser.add_argument("--out-dir", type=Path, default=Path("coffee_data_output"))
    parser.add_argument("--refresh", action="store_true", help="ignore cached downloads and fetch again")
    args = parser.parse_args(argv)

    out_dir = args.out_dir.resolve()
    out_dir.mkdir(parents=True, exist_ok=True)
    DOWNLOAD_ROOT = out_dir / "downloads"
    REFRESH = args.refresh
    run(args.json_files, out_dir)
    return 0


if __name__ == "__main__":
    sys.exit(main())
