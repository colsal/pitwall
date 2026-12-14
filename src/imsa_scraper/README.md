# imsa_scraper

The historical data side: it mirrors IMSA's public results archive and turns it into tidy tables.
It has nothing to do with the live bridge.

| File | Does |
|---|---|
| `scraper.py` | Mirrors `https://imsa.results.alkamelcloud.com` into `data/raw/Results/<season>/<event>/<championship>/<session>/`, gzipped. WeatherTech and Michelin Pilot Challenge (called Continental Tire before 2019), qualifying and races. Skips files it already has, so a stopped run resumes. |
| `aggregator.py` | Reads the mirror and writes one CSV per table to `data/processed/`: `race_results`, `qualifying_results`, `drivers`, `laps`, `weather`, `hourly_standings`, `pit_stops`, `flags` |

```bash
uv run imsa-scrape --season 2025 --event indy   # one event (the whole archive takes hours)
uv run imsa-scrape --dry-run 5                  # stop after 5 files
uv run imsa-aggregate                           # data/raw -> data/processed
```

**Things that will bite you** (details in the root [`CLAUDE.md`](../../CLAUDE.md)):
- The site's CSVs are semicolon-delimited with a BOM.
- Each file can exist in several versions (Amended > Official > Provisional > Unofficial); the
  aggregator keeps the most authoritative one.
- Names drift between seasons.
- Long races are split into `Hour N` folders, and per-hour time cards are cumulative.
- Car numbers are strings: `01` and `1` are different cars.
- Raw timing strings are kept verbatim. Each gets a derived companion: `<col>_seconds`, plus
  `<col>_laps` for laps-down gaps. Which columns get one is set by the `DURATION_COLUMNS`,
  `TIME_OF_DAY_COLUMNS` and `GAP_COLUMNS` maps in `aggregator.py`.
- Starting-grid and track-limits files are skipped on purpose (redundant or too sparse).

`data/` is gitignored, so a fresh clone has no data until you run both commands.
