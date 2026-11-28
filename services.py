"""Application use cases for the romaneio monitor, independent of Streamlit."""

from dataclasses import dataclass
from datetime import date

import pandas as pd

from core import count_by_status, process_dataframe, process_file, summarize_by_carrier
from data_loader import read_xlsx_preserving_headers_with_row_numbers
from erp_adapter import (
    ERPImportDiagnostics,
    MONITORING_DATE_COLUMN,
    adapt_erp_export,
)
from filters import filter_pending
from reports import build_report_xlsx


@dataclass
class DashboardData:
    """Derived datasets shared by dashboard sections for one filter selection."""

    view: pd.DataFrame
    status_counts: dict[str, int]
    carrier_summary: pd.DataFrame
    critical: pd.DataFrame
    diagnostics: ERPImportDiagnostics | None = None


@dataclass
class ProcessedWorkbook:
    """Processed views and optional ERP quality diagnostics for the UI."""

    pending: pd.DataFrame | None
    raw: pd.DataFrame
    diagnostics: ERPImportDiagnostics | None = None
    row_quality: pd.DataFrame | None = None
    unmonitored_records: pd.DataFrame | None = None


class ERPProcessingBlocked(ValueError):
    """Raised by the legacy tuple facade when ERP input is unsafe to process."""

    def __init__(self, reason: str):
        super().__init__(reason)


def process_workbook(
    file_bytes: bytes, reference_date: date, profile: str = "canonical"
) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Compatibility facade preserving the existing ``(pending, raw)`` contract."""
    result = process_workbook_with_diagnostics(file_bytes, reference_date, profile)
    if result.pending is None:
        raise ERPProcessingBlocked(
            result.diagnostics.blocked_reason
            if result.diagnostics and result.diagnostics.blocked_reason
            else "Processamento ERP bloqueado por identificadores inseguros."
        )
    return result.pending, result.raw


def process_workbook_with_diagnostics(
    file_bytes: bytes, reference_date: date, profile: str = "canonical"
) -> ProcessedWorkbook:
    """Process an explicit profile and retain ERP diagnostics for presentation."""
    if profile == "canonical":
        pending, raw = process_file(file_bytes, reference_date)
        return ProcessedWorkbook(pending=pending, raw=raw)
    if profile == "erp":
        raw, source_row_numbers = read_xlsx_preserving_headers_with_row_numbers(
            file_bytes
        )
        adaptation = adapt_erp_export(raw, source_row_numbers)
        if adaptation.data is None:
            return ProcessedWorkbook(
                pending=None,
                raw=raw,
                diagnostics=adaptation.diagnostics,
                row_quality=adaptation.row_quality,
                # A blocked workbook keeps the existing stop path; the queue is
                # not exposed as an alternate route around that block.
                unmonitored_records=None,
            )
        pending, _ = process_dataframe(
            adaptation.data,
            reference_date,
            reference_date_column=MONITORING_DATE_COLUMN,
        )
        return ProcessedWorkbook(
            pending,
            raw,
            adaptation.diagnostics,
            adaptation.row_quality,
            adaptation.unmonitored_records,
        )
    raise ValueError("Perfil de arquivo não suportado.")


def prepare_dashboard(
    pending: pd.DataFrame,
    statuses: list[str] | None = None,
    carriers: list[str] | None = None,
    clients: list[str] | None = None,
    period_start: date | None = None,
    period_end: date | None = None,
    diagnostics: ERPImportDiagnostics | None = None,
    row_quality: pd.DataFrame | None = None,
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
    scoped_diagnostics = diagnostics
    if diagnostics is not None and row_quality is not None:
        scoped_diagnostics = diagnostics.with_operational_scopes(
            row_quality,
            set(pending["Romaneio"].astype(str)),
            set(view["Romaneio"].astype(str)),
        )
    return DashboardData(
        view=view,
        status_counts=count_by_status(view),
        carrier_summary=summarize_by_carrier(view),
        critical=critical,
        diagnostics=scoped_diagnostics,
    )


def generate_report(
    all_pending: pd.DataFrame | None,
    filtered_pending: pd.DataFrame | None,
    diagnostics: ERPImportDiagnostics | None = None,
) -> bytes:
    """Generate the existing XLSX report for complete and filtered data views."""
    if all_pending is None or filtered_pending is None:
        raise ERPProcessingBlocked(
            "Não é possível gerar relatório operacional para um processamento bloqueado."
        )
    diagnostic_rows = diagnostics.report_rows() if diagnostics is not None else None
    return build_report_xlsx(all_pending, filtered_pending, diagnostic_rows)
