"""Scraper to pull in all IMSA historical data at https://imsa.results.alkamelcloud.com"""

import gzip
import time
import random
from collections import defaultdict
from pathlib import Path
from urllib.parse import urljoin, urlencode, unquote

from curl_cffi import requests
from bs4 import BeautifulSoup

# settings

# paths
BASE_URL = "https://imsa.results.alkamelcloud.com/"
INDEX_URL = urljoin(BASE_URL, "index.php")
OUT_DIR = Path("data/raw")

# time lag
MIN_LAG = 0.2
MEAN_JITTER = 0.2

# filters
WANTED_EXTENSIONS = (".csv", ".json")
WANTED_CHAMPIONSHIPS = ("imsa weathertech sportscar championship",
                        "imsa michelin pilot challenge",
                        "imsa continental tire sportscar challenge")
WANTED_SESSIONS = ("qualifying", "race")

# dry run options
DRY_RUN = False
DRY_RUN_LIMIT = 5


session = requests.Session(impersonate="chrome")
problems: list[str] = []


def get(url):
    """Fetch URL with pause"""
    time.sleep(MIN_LAG + random.expovariate(1 / MEAN_JITTER))
    response = session.get(url, timeout = 60)
    response.raise_for_status()
    return response


def option_values(html_soup, select_name):
    """Return option values of named <select>, in document order."""
    select = html_soup.find("select", attrs={"name": select_name})
    if select is None:
        return []
    return [opt["value"] for opt in select.find_all("option") if opt.get("value")]


def strip_index_prefix(name):
    """Convert '01_IMSA Weathertech....' -> 'IMSA WeatherTech...' """
    head, _, tail = name.partition("_")
    return tail if head.isdigit() and tail else name


def file_stem(href):
    """Lower-cased filename without extension for csv/json match"""
    return unquote(href).rsplit("/", 1)[-1].rsplit(".", 1)[0].lower()


def is_wanted(href):
    """Keep only CSV/JSON files for the correct championships and quali/race"""
    if not href.lower().endswith(WANTED_EXTENSIONS):
        return False
    parts = unquote(href).split("/")
    # Need at least Results/<season>/<event>/<championship>/<session>/<file>;
    # shorter paths are series-level files (e.g. points) with no session.
    if len(parts) < 6 or parts[0] != "Results":
        return False
    championship = strip_index_prefix(parts[3]).lower()
    session_name = parts[4].lower()
    return (any(c in championship for c in WANTED_CHAMPIONSHIPS)
            and any(s in session_name for s in WANTED_SESSIONS))


def prefer_csv(hrefs):
    """Keep every CSV; keep a JSON only if no same-named CSV shares its folder."""
    by_folder = defaultdict(list)
    for href in hrefs:
        by_folder[href.rsplit("/", 1)[0]].append(href)

    chosen = []
    for group in by_folder.values():
        csv_stems = {file_stem(h) for h in group if h.lower().endswith(".csv")}
        chosen += [h for h in group
                   if h.lower().endswith(".csv") or file_stem(h) not in csv_stems]
    return chosen


def wanted_links(html_soup):
    result_anchors = [a["href"] for a in html_soup.find_all("a", href=True) if "Results/" in a["href"]]
    if not result_anchors:
        return [], False

    wanted = list(dict.fromkeys(h for h in result_anchors if is_wanted(h)))
    return prefer_csv(wanted), True


def download(href):
    """Download one file to mirrored local path"""
    destination = OUT_DIR / (unquote(href) + ".gz")
    if destination.exists() and destination.stat().st_size:
        return False
    data = get(urljoin(BASE_URL, href)).content
    destination.parent.mkdir(parents=True, exist_ok=True)
    # Write to a temp file first so an interrupted run can't leave a truncated
    # .gz that the skip-if-exists check would mistake for a complete download.
    tmp = destination.with_name(destination.name + ".part")
    with gzip.open(tmp, "wb") as fh:
        fh.write(data)
    tmp.replace(destination)
    return True


def soup_of(url):
    return BeautifulSoup(get(url).text, "html.parser")


def scrape():
    seasons = option_values(soup_of(INDEX_URL), "season")
    if not seasons:
        problems.append("No seasons parsed from index page.")
        return
    print(f"Found {len(seasons)}: {', '.join(seasons)}")

    seen = set()
    attempts = 0  # files touched (downloaded or skipped); caps the dry run
    for season in seasons:
        try:
            events = option_values(soup_of(f"{INDEX_URL}?{urlencode({'season': season})}"), "evvent")
        except Exception as err:
            problems.append(f"{season}: failed to load events ({err})")
            continue
        if not events:
            problems.append(f"{season}: no events parsed")
        print(f"\n{season}: {len(events)} events")
        for event in events:
            query = urlencode({"season": season, "evvent": event})
            try:
                links, ok = wanted_links(soup_of(f"{INDEX_URL}?{query}"))
            except Exception as err:
                problems.append(f"{season}/{event}: failed to load event page {err}")
                continue
            if not ok:
                problems.append(f"{season}/{event}: page had no result links")
            
            new = [h for h in links if h not in seen]
            seen.update(new)
            downloaded = 0
            for href in new:
                if DRY_RUN and attempts >= DRY_RUN_LIMIT:
                    break
                attempts += 1
                try:
                    downloaded += download(href)
                except Exception as err:
                    problems.append(f"download failed {href} ({err})")
            print(f"    {event}: {len(new)} files ({downloaded} new)")
            if DRY_RUN and attempts >= DRY_RUN_LIMIT:
                break
        if DRY_RUN and attempts >= DRY_RUN_LIMIT:
            print(f"\n[dry run] stopping after {attempts} file(s)")
            break

    print(f"\nDone. {len(seen)} unique files mirrored under {OUT_DIR}/")
    if problems:
        print(f"\n{len(problems)} problem(s) flagged:")
        for note in problems:
            print(f"  - {note}")

if __name__ == "__main__":
    scrape()