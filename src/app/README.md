# Dashboard (Streamlit)

A single-page lap-time explorer over the historical data. Pick an event and compare cars' pace,
stints and cautions.

```bash
uv run streamlit run src/app/streamlit_app.py
```

- `streamlit_app.py` is the page itself.
- `core/data.py` is Streamlit caching over [`imsa_api.store`](../imsa_api/), the same data
  layer as the HTTP API.

It needs `data/processed/` (see [`imsa_scraper`](../imsa_scraper/)). To grow it into several
pages, turn `streamlit_app.py` into an `st.navigation` entry point and move page bodies into
`app_pages/`.
