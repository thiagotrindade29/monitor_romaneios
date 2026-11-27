"""Application use cases for the romaneio monitor, independent of Streamlit."""

from dataclasses import dataclass
from datetime import date

import pandas as pd

from core import count_by_status, process_file, summarize_by_carrier
from filters import filter_pending
from reports import build_report_xlsx


@dataclass
class DashboardData:
    """Derived datasets shared by dashboard sections for one filter selection."""

    view: pd.DataFrame
    status_counts: dict[str, int]
    carrier_summary: pd.DataFrame
    critical: pd.DataFrame


def process_workbook(
    file_bytes: bytes, reference_date: date
) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Process XLSX bytes and preserve the current (pending, raw) result contract."""
    return process_file(file_bytes, reference_date)


def prepare_dashboard(
    pending: pd.DataFrame,
    statuses: list[str] | None = None,
    carriers: list[str] | None = None,
    clients: list[str] | None = None,
    period_start: date | None = None,
    period_end: date | None = None,
) -> DashboardData:
    """Apply existing filters and prepare the dashboard's shared data views."""
    view = filter_pending(
        pending,
        statuses=statuses,
        carriers=carriers,
        clients=clients,
        period_start=period_start,
        period_end=period_end,
    )
    view = view.sort_values(["Dias", "Liberacao"], ascending=[False, True])
    critical = view[view["Status"] == "CRÍTICO"].sort_values(
        ["Dias", "Liberacao"], ascending=[False, True]
    )
    return DashboardData(
        view=view,
        status_counts=count_by_status(view),
        carrier_summary=summarize_by_carrier(view),
        critical=critical,
    )


def generate_report(
    all_pending: pd.DataFrame, filtered_pending: pd.DataFrame
) -> bytes:
    """Generate the existing XLSX report for complete and filtered data views."""
    return build_report_xlsx(all_pending, filtered_pending)
