"""Reusable operational logic for processing romaneio spreadsheets."""

from datetime import date
from io import BytesIO

import pandas as pd


REQUIRED = ["Romaneio", "Cliente", "Transportadora", "Faturamento", "Expedido"]
REPORT_COLUMNS = [
    "Romaneio", "Cliente", "Transportadora", "Quantidade_KG", "Valor",
    "Liberacao", "Dias", "Status", "Pedidos",
]


def clean_text(value):
    """Normalize a spreadsheet value to trimmed text, using empty for nulls."""
    if pd.isna(value):
        return ""
    return str(value).strip()


def truthy_status(value):
    """Apply the existing convention for whether an Expedido cell is filled."""
    text = clean_text(value).lower()
    return text not in ("", "nan", "none", "null", "-", "0", "não", "nao", "false")


def parse_date(value):
    """Parse a date with the existing pandas defaults, coercing invalid values."""
    return pd.to_datetime(value, errors="coerce", dayfirst=False)


def process_file(file_bytes: bytes, reference_date: date | pd.Timestamp):
    """Read an XLSX and return pending romaneios plus its normalized raw data."""
    raw = pd.read_excel(BytesIO(file_bytes))
    raw.columns = [str(column).strip() for column in raw.columns]
    missing = [column for column in REQUIRED if column not in raw.columns]
    if missing:
        raise ValueError("Colunas obrigatórias ausentes: " + ", ".join(missing))

    df = raw.copy()
    df["Romaneio"] = df["Romaneio"].map(clean_text)
    df = df[df["Romaneio"].ne("")]
    df = df[~df["Romaneio"].str.lower().isin(["nan", "total geral", "total"])]
    df["Faturamento_dt"] = pd.to_datetime(df["Faturamento"], errors="coerce")
    df = df[df["Faturamento_dt"].notna()]
    df["Expedido_bool"] = df["Expedido"].map(truthy_status)

    # A romaneio is pending if all rows associated with it have no expedição marker.
    grouped = df.groupby("Romaneio", dropna=False).agg(
        Cliente=("Cliente", lambda values: next((clean_text(value) for value in values if clean_text(value)), "")),
        Transportadora=("Transportadora", lambda values: next((clean_text(value) for value in values if clean_text(value)), "")),
        Quantidade_KG=("Qtde [KG]", "sum"),
        Valor=("Valor [R$]", "sum"),
        Liberacao=("Faturamento_dt", "min"),
        Expedido=("Expedido_bool", "max"),
        Pedidos=("Pedido", lambda values: ", ".join(sorted(set(clean_text(value) for value in values if clean_text(value))))),
    ).reset_index()

    pending = grouped[~grouped["Expedido"]].copy()
    pending["Dias"] = (pd.Timestamp(reference_date) - pending["Liberacao"].dt.normalize()).dt.days
    pending["Status"] = pending["Dias"].apply(
        lambda days: "CRÍTICO" if days > 2 else ("ATENÇÃO" if days == 2 else "NORMAL")
    )
    pending["Liberacao"] = pending["Liberacao"].dt.strftime("%d/%m/%Y %H:%M")
    return pending, raw


def summarize_by_carrier(pending: pd.DataFrame) -> pd.DataFrame:
    """Build the dashboard/export carrier summary using the existing metrics."""
    return (
        pending.groupby("Transportadora")
        .agg(
            Romaneios=("Romaneio", "count"),
            Kg=("Quantidade_KG", "sum"),
            Criticos=("Status", lambda values: (values == "CRÍTICO").sum()),
        )
        .reset_index()
        .sort_values("Criticos", ascending=False)
    )


def count_by_status(pending: pd.DataFrame) -> dict[str, int]:
    """Count pending romaneios by the existing status labels."""
    counts = pending["Status"].value_counts()
    return {status: int(counts.get(status, 0)) for status in ("CRÍTICO", "ATENÇÃO", "NORMAL")}


def build_report_xlsx(all_pending: pd.DataFrame, filtered_pending: pd.DataFrame) -> bytes:
    """Create a workbook with clearly separated filtered and complete views."""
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
    return output.getvalue()
