# imsa_api

One data layer over the historical tables and the live journal, served over HTTP. The
Streamlit dashboard (`src/app/`) uses the same layer, so both always agree. Every endpoint is
listed in [`docs/api.md`](../../docs/api.md).

| File | Does |
|---|---|
| `store.py` | Reads `data/processed/` (`IMSA_DATA_DIR` overrides it). `laps.csv` is mirrored once into a column-pruned `data/cache/laps-v<N>.parquet` and read per event; bump `LAPS_CACHE_VERSION` when what goes into it changes. |
| `analysis.py` | Pure DataFrame analyses: green laps, pace, stints, caution bands |
| `live.py` | Reads the live journal the same way the Excel add-in does (`%LOCALAPPDATA%\Pitwall\Journals`, `PITWALL_HOME` overrides it) |
| `app.py` | FastAPI routes: `/races/...` (historical) and `/live/...` (the journal) |

```bash
uv run imsa-api        # http://127.0.0.1:8000, interactive docs at /docs
uv run pytest tests/api
```

Events are addressed as `/races/{season}/{series}/{event}`, where `series` is `wsc`
(WeatherTech) or `mpc` (Michelin Pilot Challenge). The API is a side tool and isn't on the
race-day path: Excel reads the journal directly.
