"""xlreport-lite — styled Excel data sheets from CSV or records, in two lines.

    from xlreport_lite import Report
    Report.from_csv("sales.csv").save("styled.xlsx")

This is the free edition. The full toolkit adds KPI dashboards with live Excel
formulas, bar/line/pie charts, in-cell data bars, 4 colour themes + custom
branding, 5 ready-made report templates, and a full user guide:
https://GUMROAD_LINK_HERE
"""

from .data import DataTable
from .report import Report

__version__ = "1.0.0"
__all__ = ["Report", "DataTable"]
