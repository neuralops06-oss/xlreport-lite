"""xlreport-lite quickstart: styled Excel sheet in two lines."""

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

from xlreport_lite import Report

records = [
    {"order_id": "A-100", "region": "Nord", "product": "Bürostuhl", "units": 3, "revenue": 749.70},
    {"order_id": "A-101", "region": "Süd", "product": "Monitor", "units": 1, "revenue": 329.99},
    {"order_id": "A-102", "region": "Nord", "product": "Dockingstation", "units": 2, "revenue": 378.00},
    {"order_id": "A-103", "region": "West", "product": "Headset", "units": 5, "revenue": 745.00},
]

Report.from_records(records).save("output/styled.xlsx")
print("Done -> output/styled.xlsx")
