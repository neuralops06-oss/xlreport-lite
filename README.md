# xlreport-lite

Turn a CSV or a list of dicts into a **styled, filterable Excel sheet** in two lines:

```python
from xlreport_lite import Report

Report.from_csv("sales.csv", delimiter=";").save("styled.xlsx")
```

You get: coloured header row, auto-filter on every column, frozen header, number
formatting on numeric columns, and column widths fitted to the content. Only
dependency: `openpyxl`.

## Install & run

```bash
python -m venv venv && source venv/bin/activate   # Windows: .\venv\Scripts\Activate.ps1
pip install -r requirements.txt
python examples/quickstart.py
```

## Free vs. full edition

| | lite (this repo) | **full toolkit** |
|---|---|---|
| Styled data sheet (header, filter, freeze) | ✔ | ✔ |
| CSV / records input, numeric inference | ✔ | ✔ |
| KPI dashboard with **live Excel formulas** | — | ✔ |
| Bar / line / pie charts | — | ✔ |
| In-cell data bars | — | ✔ |
| 4 colour themes + custom branding | — | ✔ |
| 5 ready-made report templates | — | ✔ |
| User guide | — | ✔ |

**Full toolkit:** https://neuralist52.gumroad.com/l/rujoo

## License

MIT — see [LICENSE] Prostean Radu. The full edition ships under its own commercial license.
