"""Mirror IMSA's results archive (https://imsa.results.alkamelcloud.com) into data/raw/.

    uv run imsa-scrape                                      # everything (hours; resumable)
    uv run imsa-scrape --season 2025 --event indianapolis   # one event
    uv run imsa-scrape --dry-run 5                          # stop after 5 files

Keeps CSV/JSON files of WeatherTech and Michelin Pilot Challenge (including its Continental
Tire years) qualifying and race sessions, each gzipped under the same path it has on the
site. Files already mirrored are skipped, so an interrupted run just resumes.
"""

import argparse
import gzip
import random
import time
from collections import defaultdict
from pathlib import Path
from urllib.parse import unquote, urlencode, urljoin

from bs4 import BeautifulSoup
from curl_cffi import requests

BASE_URL = "https://imsa.results.alkamelcloud.com/"
INDEX_URL = urljoin(BASE_URL, "index.php")
OUT_DIR = Path("data/raw")

# politeness: a minimum pause plus random jitter between requests
MIN_LAG = 0.2
MEAN_JITTER = 0.2

WANTED_EXTENSIONS = (".csv", ".json")
WANTED_CHAMPIONSHIPS = (
    "imsa weathertech sportscar championship",
    "imsa michelin pilot challenge",
    "imsa continental tire sportscar challenge",
)
WANTED_SESSIONS = ("qualifying", "race")

session = requests.Session(impersonate="chrome")
problems: list[str] = []


def get(url):
    """Fetch a URL after a polite pause."""
    time.sleep(MIN_LAG + random.expovariate(1 / MEAN_JITTER))
    response = session.get(url, timeout=60)
    response.raise_for_status()
    return response


def option_values(html_soup, select_name):
    """Option values of the named <select>, in document order."""
    select = html_soup.find("select", attrs={"name": select_name})
    if select is None:
        return []
    return [opt["value"] for opt in select.find_all("option") if opt.get("value")]


def strip_index_prefix(name):
    """'01_IMSA WeatherTech ...' -> 'IMSA WeatherTech ...'"""
    head, _, tail = name.partition("_")
    return tail if head.isdigit() and tail else name


def file_stem(href):
    """Lower-cased filename without extension, for CSV/JSON pairing."""
    return unquote(href).rsplit("/", 1)[-1].rsplit(".", 1)[0].lower()


def is_wanted(href):
    """Only CSV/JSON files of the wanted championships' qualifying and race sessions."""
    if not href.lower().endswith(WANTED_EXTENSIONS):
        return False
    parts = unquote(href).split("/")
    # Need at least Results/<season>/<event>/<championship>/<session>/<file>;
    # shorter paths are series-level files (e.g. points) with no session.
    if len(parts) < 6 or parts[0] != "Results":
        return False
    championship = strip_index_prefix(parts[3]).lower()
    session_name = parts[4].lower()
    return any(c in championship for c in WANTED_CHAMPIONSHIPS) and any(
        s in session_name for s in WANTED_SESSIONS
    )


def prefer_csv(hrefs):
    """Keep every CSV; keep a JSON only if no same-named CSV shares its folder."""
    by_folder = defaultdict(list)
    for href in hrefs:
        by_folder[href.rsplit("/", 1)[0]].append(href)

    chosen = []
    for group in by_folder.values():
        csv_stems = {file_stem(h) for h in group if h.lower().endswith(".csv")}
        chosen += [h for h in group if h.lower().endswith(".csv") or file_stem(h) not in csv_stems]
    return chosen


def wanted_links(html_soup):
    """(wanted result links on an event page, whether the page had any result links)."""
    result_anchors = [
        a["href"] for a in html_soup.find_all("a", href=True) if "Results/" in a["href"]
    ]
    if not result_anchors:
        return [], False
    wanted = list(dict.fromkeys(h for h in result_anchors if is_wanted(h)))
    return prefer_csv(wanted), True


def matches(value, wanted):
    """Case-insensitive substring filter; an empty filter keeps everything."""
    return not wanted or any(w.lower() in value.lower() for w in wanted)


def download(href, out_dir=OUT_DIR):
    """Download one file to its mirrored path. False if it was already there."""
    destination = out_dir / (unquote(href) + ".gz")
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


def scrape(seasons_wanted=(), events_wanted=(), out_dir=OUT_DIR, limit=None):
    """Mirror the archive. `seasons_wanted` / `events_wanted` are substrings of the site's
    season and event names (e.g. "2025", "indianapolis"); `limit` caps files touched."""
    seasons = [s for s in option_values(soup_of(INDEX_URL), "season") if matches(s, seasons_wanted)]
    if not seasons:
        problems.append("No (matching) seasons parsed from the index page.")
        return
    print(f"Found {len(seasons)}: {', '.join(seasons)}")

    seen = set()
    attempts = 0  # files touched (downloaded or skipped); caps a limited run
    for season in seasons:
        try:
            events = option_values(
                soup_of(f"{INDEX_URL}?{urlencode({'season': season})}"), "evvent"
            )
        except Exception as err:
            problems.append(f"{season}: failed to load events ({err})")
            continue
        if not events:
            problems.append(f"{season}: no events parsed")
        events = [e for e in events if matches(e, events_wanted)]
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
                if limit is not None and attempts >= limit:
                    break
                attempts += 1
                try:
                    downloaded += download(href, out_dir)
                except Exception as err:
                    problems.append(f"download failed {href} ({err})")
            print(f"    {event}: {len(new)} files ({downloaded} new)")
            if limit is not None and attempts >= limit:
                break
        if limit is not None and attempts >= limit:
            print(f"\n[limit] stopping after {attempts} file(s)")
            break

    print(f"\nDone. {len(seen)} unique files mirrored under {out_dir}/")
    if problems:
        print(f"\n{len(problems)} problem(s) flagged:")
        for note in problems:
            print(f"  - {note}")


def main(argv=None):
    parser = argparse.ArgumentParser(description="Mirror IMSA's results archive into data/raw/.")
    parser.add_argument(
        "--season",
        action="append",
        default=[],
        help="only seasons whose name contains this (repeatable), e.g. 2025",
    )
    parser.add_argument(
        "--event",
        action="append",
        default=[],
        help="only events whose name contains this (repeatable)",
    )
    parser.add_argument("--out", type=Path, default=OUT_DIR, help="mirror root (default data/raw)")
    parser.add_argument(
        "--dry-run", type=int, metavar="N", dest="limit", help="stop after touching N files"
    )
    args = parser.parse_args(argv)
    scrape(args.season, args.event, args.out, args.limit)
    return 1 if problems else 0


if __name__ == "__main__":
    raise SystemExit(main())
