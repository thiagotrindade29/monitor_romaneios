"""Application use cases for the romaneio monitor, independent of Streamlit."""

from dataclasses import dataclass, replace
from io import BytesIO
from datetime import date

import pandas as pd

from core import (
    apply_thresholds,
    count_by_status,
    process_dataframe_with_relations,
    process_file_with_relations,
    summarize_by_carrier,
)
from data_loader import ensure_xlsx_bytes, read_xlsx_preserving_headers_with_row_numbers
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
    identifier_links: pd.DataFrame | None = None
    unsearchable_pedido_count: int = 0


@dataclass
class IdentifierSearchResults:
    """Separate operational and ERP diagnostic matches for an exact query."""

    operational: pd.DataFrame
    diagnostics: pd.DataFrame
    unsearchable_pedido_count: int = 0


class ERPProcessingBlocked(ValueError):
    """Raised by the legacy tuple facade when ERP input is unsafe to process."""

    def __init__(self, reason: str):
        super().__init__(reason)


SCENARIOS = {
    "separacao": "Separação — não confirmados",
    "confirmados": "Confirmados com NF — aguardando expedição",
}


def detect_profile(file_bytes: bytes) -> str:
    """Pick the processing profile from the first sheet's headers.

    The ERP profile is identified by its ``Financeiro`` column; everything else
    (such as the separation list with ``Faturamento``) uses the canonical one.
    """
    from openpyxl import load_workbook

    workbook = load_workbook(
        BytesIO(ensure_xlsx_bytes(file_bytes)), read_only=True, data_only=True
    )
    try:
        first_row = next(workbook.worksheets[0].iter_rows(values_only=True), ())
    finally:
        workbook.close()
    headers = {str(value).strip() for value in first_row if value is not None}
    return "erp" if "Financeiro" in headers else "canonical"


def with_thresholds(
    processed: "ProcessedWorkbook", attention_from: int, critical_from: int
) -> "ProcessedWorkbook":
    """Return the processed workbook reclassified with the scenario's deadlines."""
    if processed.pending is None:
        return processed
    return replace(
        processed,
        pending=apply_thresholds(processed.pending, attention_from, critical_from),
    )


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
    """Process an explicit profile and retain ERP diagnostics for presentation.

    Accepts XLSX or legacy XLS bytes; XLS is converted before processing.
    """
    file_bytes = ensure_xlsx_bytes(file_bytes)
    if profile == "canonical":
        pending, raw, identifier_links = process_file_with_relations(
            file_bytes, reference_date
        )
        return ProcessedWorkbook(
            pending=pending, raw=raw, identifier_links=identifier_links
        )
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
                identifier_links=None,
                unsearchable_pedido_count=adaptation.unsearchable_pedido_count,
            )
        pending, _, identifier_links = process_dataframe_with_relations(
            adaptation.data,
            reference_date,
            reference_date_column=MONITORING_DATE_COLUMN,
            searchable_order_mask=adaptation.searchable_pedido_mask,
        )
        return ProcessedWorkbook(
            pending=pending,
            raw=raw,
            diagnostics=adaptation.diagnostics,
            row_quality=adaptation.row_quality,
            unmonitored_records=adaptation.unmonitored_records,
            identifier_links=identifier_links,
            unsearchable_pedido_count=adaptation.unsearchable_pedido_count,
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


def search_records(
    processed: ProcessedWorkbook,
    identifier_type: str,
    query: str,
    filtered_pending: pd.DataFrame,
) -> IdentifierSearchResults:
    """Find exact matches without changing pending data or the filtered view."""
    if identifier_type not in {"Romaneio", "Pedido"}:
        raise ValueError("Tipo de identificador não suportado.")
    if processed.pending is None:
        raise ERPProcessingBlocked(
            "A busca operacional não está disponível para um processamento bloqueado."
        )

    normalized_query = str(query or "").strip()
    pending = processed.pending
    identifier_links = getattr(processed, "identifier_links", None)
    unmonitored_records = getattr(processed, "unmonitored_records", None)
    operational = pending.iloc[0:0].copy()
    diagnostics = (
        unmonitored_records.iloc[0:0].copy()
        if unmonitored_records is not None
        else pd.DataFrame()
    )

    if normalized_query:
        pending_romaneios = pending["Romaneio"].astype(str)
        if identifier_type == "Romaneio":
            operational = pending.loc[pending_romaneios.eq(normalized_query)].copy()
        elif identifier_links is not None:
            links = identifier_links
            required_columns = {"Romaneio", "Pedido", "PedidoPesquisavel"}
            if required_columns.issubset(links.columns):
                searchable = links["PedidoPesquisavel"].fillna(False).astype(bool)
                matching_links = links.loc[
                    searchable & links["Pedido"].astype(str).eq(normalized_query),
                    "Romaneio",
                ].astype(str)
                matching_romaneios = set(matching_links.tolist())
                operational = pending.loc[
                    pending_romaneios.isin(matching_romaneios)
                ].copy()
                if not operational.empty:
                    operational["Pedido localizado"] = normalized_query

        if not operational.empty:
            filtered_ids = set(filtered_pending["Romaneio"].astype(str))
            operational["Fora dos filtros ativos"] = ~operational[
                "Romaneio"
            ].astype(str).isin(filtered_ids)

        if unmonitored_records is not None:
            diagnostic_column = (
                "romaneio" if identifier_type == "Romaneio" else "pedido"
            )
            if diagnostic_column in unmonitored_records.columns:
                diagnostics = unmonitored_records.loc[
                    unmonitored_records[diagnostic_column]
                    .astype("string")
                    .eq(normalized_query)
                    .fillna(False)
                ].copy()

    return IdentifierSearchResults(
        operational=operational,
        diagnostics=diagnostics,
        unsearchable_pedido_count=(
            getattr(processed, "unsearchable_pedido_count", 0)
            if identifier_type == "Pedido"
            else 0
        ),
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
