"""Excel report generation for processed romaneio data."""

from io import BytesIO

import pandas as pd

from core import summarize_by_carrier


REPORT_COLUMNS = [
    "Romaneio", "Cliente", "Transportadora", "Quantidade_KG", "Valor",
    "Liberacao", "Dias", "Status", "Pedidos",
]


def build_report_xlsx(
    all_pending: pd.DataFrame,
    filtered_pending: pd.DataFrame,
    diagnostic_rows: list[dict[str, object]] | None = None,
) -> bytes:
    """Return the standard views and summaries, plus diagnostics when provided."""
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        filtered_pending[REPORT_COLUMNS].to_excel(
            writer, index=False, sheet_name="Pendentes filtrados"
        )
        summarize_by_carrier(filtered_pending).to_excel(
            writer, index=False, sheet_name="Resumo filtrado"
        )
        all_pending[REPORT_COLUMNS].to_excel(
            writer, index=False, sheet_name="Todos pendentes"
        )
        summarize_by_carrier(all_pending).to_excel(
            writer, index=False, sheet_name="Resumo todos"
        )
        if diagnostic_rows is not None:
            pd.DataFrame(diagnostic_rows).to_excel(
                writer, index=False, sheet_name="Diagnóstico ERP"
            )
    return output.getvalue()
