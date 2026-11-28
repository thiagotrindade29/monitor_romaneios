"""Reusable operational logic for processing romaneio spreadsheets."""

from datetime import date

import pandas as pd

from data_loader import REQUIRED, load_xlsx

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
    """Compatibility facade: load XLSX bytes before operational processing."""
    return process_dataframe(load_xlsx(file_bytes), reference_date)


def process_dataframe(
    raw: pd.DataFrame,
    reference_date: date | pd.Timestamp,
    reference_date_column: str = "Faturamento",
):
    """Apply operational rules to a loaded DataFrame and return pending rows and source."""
    df = raw.copy()
    df["Romaneio"] = df["Romaneio"].map(clean_text)
    df = df[df["Romaneio"].ne("")]
    df = df[~df["Romaneio"].str.lower().isin(["nan", "total geral", "total"])]
    df["DataMonitoramento_dt"] = pd.to_datetime(
        df[reference_date_column], errors="coerce"
    )
    df = df[df["DataMonitoramento_dt"].notna()]
    required_processing_columns = [
        "Cliente", "Transportadora", "Expedido", "Qtde [KG]", "Valor [R$]", "Pedido"
    ]
    missing_processing_column = next(
        (column for column in required_processing_columns if column not in df.columns),
        None,
    )
    if missing_processing_column is not None:
        raise KeyError(missing_processing_column)
    if df.empty:
        pending = pd.DataFrame(
            {
                "Romaneio": pd.Series(dtype="object"),
                "Cliente": pd.Series(dtype="object"),
                "Transportadora": pd.Series(dtype="object"),
                "Quantidade_KG": pd.Series(dtype="float64"),
                "Valor": pd.Series(dtype="float64"),
                "Liberacao": pd.Series(dtype="object"),
                "Expedido": pd.Series(dtype="bool"),
                "Pedidos": pd.Series(dtype="object"),
                "Dias": pd.Series(dtype="int64"),
                "Status": pd.Series(dtype="object"),
            }
        )
        return pending, raw
    df["Expedido_bool"] = df["Expedido"].map(truthy_status)

    # A romaneio is pending if all rows associated with it have no expedição marker.
    grouped = df.groupby("Romaneio", dropna=False).agg(
        Cliente=("Cliente", lambda values: next((clean_text(value) for value in values if clean_text(value)), "")),
        Transportadora=("Transportadora", lambda values: next((clean_text(value) for value in values if clean_text(value)), "")),
        Quantidade_KG=("Qtde [KG]", "sum"),
        Valor=("Valor [R$]", "sum"),
        Liberacao=("DataMonitoramento_dt", "min"),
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
    """Compatibility facade for the XLSX report writer in :mod:`reports`."""
    from reports import build_report_xlsx as generate_report

    return generate_report(all_pending, filtered_pending)
