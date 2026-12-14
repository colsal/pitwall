# Python tests

```bash
uv run pytest                    # everything (CI runs this, plus ruff)
uv run ruff check src tests && uv run ruff format src tests
```

| Folder | Tests |
|---|---|
| `api/` | The HTTP API against a tiny made-up data folder and live journal (`conftest.py`) |
| `app/` | The Streamlit dashboard loads and renders |
| `workbook/` | The generated `Pitwall.xlsx`: layout rules, every live call wrapped in `IFERROR`, and race scenarios calculated with the `PW.*` functions stubbed (`calc.py`, using the `formulas` package) |

The C# tests are in `src/windows/tests/Pitwall.Tests` (`dotnet test`).
