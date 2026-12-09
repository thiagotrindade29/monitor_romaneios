"""Excel report generation for processed romaneio data."""

from dataclasses import dataclass
from io import BytesIO

from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
import pandas as pd

from core import summarize_by_carrier


REPORT_COLUMNS = [
    "Romaneio", "Cliente", "Transportadora", "Quantidade_KG", "Valor",
    "Liberacao", "Dias", "Status", "Pedidos",
]

# Header shown in the exported workbook for each internal column.
REPORT_HEADERS = {
    "Romaneio": "Romaneio",
    "Cliente": "Cliente",
    "Transportadora": "Transportadora",
    "Quantidade_KG": "Quantidade (kg)",
    "Valor": "Valor (R$)",
    "Liberacao": "Data de liberação",
    "Dias": "Dias decorridos",
    "Status": "Criticidade",
    "Pedidos": "Pedidos relacionados",
}

SUMMARY_HEADERS = {
    "Transportadora": "Transportadora",
    "Romaneios": "Romaneios pendentes",
    "Kg": "Quantidade (kg)",
    "Criticos": "Críticos",
}

_NUMBER_FORMATS = {
    "Quantidade (kg)": "#,##0.00",
    "Valor (R$)": '"R$" #,##0.00',
    "Data de liberação": "DD/MM/YYYY HH:MM",
    "Dias decorridos": "0",
    "Romaneios pendentes": "0",
    "Críticos": "0",
}

_STATUS_FILLS = {
    "CRÍTICO": ("991B1B", "FEE2E2"),
    "ATENÇÃO": ("92400E", "FEF3C7"),
    "NORMAL": ("166534", "DCFCE7"),
}

_HEADER_FILL = PatternFill("solid", fgColor="1F3A5F")
_HEADER_FONT = Font(bold=True, color="FFFFFF")


def _romaneio_sheet(pending: pd.DataFrame) -> pd.DataFrame:
    sheet = pending[REPORT_COLUMNS].copy()
    # Real dates sort and filter correctly in Excel; text dates do not.
    sheet["Liberacao"] = pd.to_datetime(
        sheet["Liberacao"], format="%d/%m/%Y %H:%M", errors="coerce"
    )
    return sheet.rename(columns=REPORT_HEADERS)


def _summary_sheet(pending: pd.DataFrame) -> pd.DataFrame:
    return summarize_by_carrier(pending).rename(columns=SUMMARY_HEADERS)


def _format_sheet(worksheet) -> None:
    """Style header, freeze it, add autofilter, number formats and widths."""
    if worksheet.max_column == 0 or worksheet.max_row == 0:
        return
    headers = [cell.value for cell in worksheet[1]]
    for cell in worksheet[1]:
        cell.fill = _HEADER_FILL
        cell.font = _HEADER_FONT
        cell.alignment = Alignment(vertical="center", wrap_text=True)
    worksheet.freeze_panes = "A2"
    worksheet.auto_filter.ref = worksheet.dimensions

    for col_index, header in enumerate(headers, start=1):
        letter = get_column_letter(col_index)
        number_format = _NUMBER_FORMATS.get(header)
        longest = len(str(header or ""))
        for (cell,) in worksheet.iter_rows(
            min_row=2, min_col=col_index, max_col=col_index
        ):
            if number_format and cell.value is not None:
                cell.number_format = number_format
            if header == "Criticidade" and cell.value in _STATUS_FILLS:
                font_color, fill_color = _STATUS_FILLS[cell.value]
                cell.font = Font(bold=True, color=font_color)
                cell.fill = PatternFill("solid", fgColor=fill_color)
            shown = 16 if number_format == "DD/MM/YYYY HH:MM" else len(str(cell.value or ""))
            longest = max(longest, shown)
        worksheet.column_dimensions[letter].width = min(max(longest + 2, 10), 50)


def build_report_xlsx(
    all_pending: pd.DataFrame,
    filtered_pending: pd.DataFrame,
    diagnostic_rows: list[dict[str, object]] | None = None,
) -> bytes:
    """Return the standard views and summaries, plus diagnostics when provided."""
    sheets = {
        "Pendentes filtrados": _romaneio_sheet(filtered_pending),
        "Resumo filtrado": _summary_sheet(filtered_pending),
        "Todos pendentes": _romaneio_sheet(all_pending),
        "Resumo todos": _summary_sheet(all_pending),
    }
    if diagnostic_rows is not None:
        sheets["Diagnóstico ERP"] = pd.DataFrame(diagnostic_rows)

    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        for name, frame in sheets.items():
            frame.to_excel(writer, index=False, sheet_name=name)
            _format_sheet(writer.sheets[name])
    return output.getvalue()


@dataclass
class ReportSection:
    """One monitored scenario (for example, separação or confirmados com NF)."""

    title: str
    short_name: str
    all_pending: pd.DataFrame
    filtered_pending: pd.DataFrame
    diagnostic_rows: list[dict[str, object]] | None = None


def _overview_row(section: ReportSection) -> dict[str, object]:
    pending = section.all_pending
    status = pending["Status"].value_counts()
    return {
        "Cenário": section.title,
        "Romaneios pendentes": len(pending),
        "Críticos": int(status.get("CRÍTICO", 0)),
        "Em atenção": int(status.get("ATENÇÃO", 0)),
        "Dentro do prazo": int(status.get("NORMAL", 0)),
        "Quantidade (kg)": float(pd.to_numeric(pending["Quantidade_KG"]).sum()),
        "Valor (R$)": float(pd.to_numeric(pending["Valor"]).sum()),
        "Mais antigo (dias)": int(pending["Dias"].max()) if not pending.empty else 0,
    }


_NUMBER_FORMATS.update({"Em atenção": "0", "Dentro do prazo": "0", "Mais antigo (dias)": "0"})


def build_scenarios_report(sections: list[ReportSection]) -> bytes:
    """Return one workbook with an overview and the sheets of every scenario.

    Each scenario contributes its filtered view, its complete pending list and
    its carrier summary; ERP diagnostics are added when present.
    """
    if not sections:
        raise ValueError("Nenhum cenário carregado para exportar.")
    sheets = {"Resumo geral": pd.DataFrame([_overview_row(s) for s in sections])}
    for section in sections:
        name = section.short_name[:18]
        sheets[f"{name} - filtrados"] = _romaneio_sheet(section.filtered_pending)
        sheets[f"{name} - todos"] = _romaneio_sheet(section.all_pending)
        sheets[f"{name} - transp."] = _summary_sheet(section.all_pending)
        if section.diagnostic_rows is not None:
            sheets[f"{name} - diagnóstico"] = pd.DataFrame(section.diagnostic_rows)

    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        for sheet_name, frame in sheets.items():
            frame.to_excel(writer, index=False, sheet_name=sheet_name)
            _format_sheet(writer.sheets[sheet_name])
    return output.getvalue()
