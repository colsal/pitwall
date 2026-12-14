# pitwall_workbook

The Python generator for the race workbook. It writes [`src/workbook/Pitwall.xlsx`](../workbook/),
which is committed because `Pitwall.exe` installs it on laptops without Python. Layout, house
style and how to add a section: [`src/workbook/README.md`](../workbook/README.md).

```bash
uv run pitwall-workbook          # regenerate src/workbook/Pitwall.xlsx; commit both together
uv run pytest tests/workbook     # calculates the sheet with the PW.* add-in stubbed
```
