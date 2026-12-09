"""Reusable operational logic for processing romaneio spreadsheets."""

from datetime import date

import pandas as pd

from data_loader import REQUIRED, load_xlsx

DEFAULT_ATTENTION_FROM_DAYS = 2
DEFAULT_CRITICAL_FROM_DAYS = 3


def classify_days(
    days,
    attention_from: int = DEFAULT_ATTENTION_FROM_DAYS,
    critical_from: int = DEFAULT_CRITICAL_FROM_DAYS,
) -> str:
    """Classify elapsed days: CRÍTICO from ``critical_from``, ATENÇÃO from ``attention_from``."""
    if days >= critical_from:
        return "CRÍTICO"
    if days >= attention_from:
        return "ATENÇÃO"
    return "NORMAL"


def apply_thresholds(
    pending: pd.DataFrame, attention_from: int, critical_from: int
) -> pd.DataFrame:
    """Return a copy of ``pending`` reclassified with the given day thresholds."""
    if attention_from < 0:
        raise ValueError("O prazo de ATENÇÃO não pode ser negativo.")
    if critical_from <= attention_from:
        raise ValueError("O prazo de CRÍTICO deve ser maior que o de ATENÇÃO.")
    result = pending.copy()
    result["Status"] = result["Dias"].map(
        lambda days: classify_days(days, attention_from, critical_from)
    ).astype("object")
    return result


def clean_text(value):
    """Normalize a spreadsheet value to trimmed text, using empty for nulls."""
    if pd.isna(value):
        return ""
    return str(value).strip()


def truthy_status(value):
    """Apply the existing convention for whether an Expedido cell is filled."""
    text = clean_text(value).lower()
    return text not in (
        "", "nan", "none", "null", "-", "0", "não", "nao", "false", "n/a", "na", "pendente",
    )


def parse_date(value):
    """Parse a date with the existing pandas defaults, coercing invalid values."""
    return pd.to_datetime(value, errors="coerce", dayfirst=False)


def process_file(file_bytes: bytes, reference_date: date | pd.Timestamp):
    """Compatibility facade: load XLSX bytes before operational processing."""
    return process_dataframe(load_xlsx(file_bytes), reference_date)


def process_file_with_relations(
    file_bytes: bytes, reference_date: date | pd.Timestamp
):
    """Internal extended path returning pending rows and their identifier links."""
    return process_dataframe_with_relations(load_xlsx(file_bytes), reference_date)


def process_dataframe(
    raw: pd.DataFrame,
    reference_date: date | pd.Timestamp,
    reference_date_column: str = "Faturamento",
):
    """Apply operational rules and preserve the existing ``(pending, raw)`` contract."""
    pending, source, _ = process_dataframe_with_relations(
        raw, reference_date, reference_date_column
    )
    return pending, source


def process_dataframe_with_relations(
    raw: pd.DataFrame,
    reference_date: date | pd.Timestamp,
    reference_date_column: str = "Faturamento",
    searchable_order_mask: list[bool] | None = None,
):
    """Process once and return pending rows plus searchable pending order links.

    ``searchable_order_mask`` is positional and is used by adapters that know
    which source identifiers can be trusted for exact search. The operational
    rules and the legacy public return values remain unchanged.
    """
    if searchable_order_mask is not None and len(searchable_order_mask) != len(raw):
        raise ValueError("A máscara de pesquisa não corresponde às linhas de origem.")
    order_is_searchable = (
        list(searchable_order_mask)
        if searchable_order_mask is not None
        else [True] * len(raw)
    )
    # A unique positional index keeps the adapter's per-row safety mask aligned
    # even if a caller supplied a DataFrame with duplicate index labels.
    df = raw.copy().reset_index(drop=True)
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
        return pending, raw, _empty_identifier_links()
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
    pending["Status"] = pending["Dias"].map(classify_days)
    pending["Liberacao"] = pending["Liberacao"].dt.strftime("%d/%m/%Y %H:%M")
    pending_romaneios = set(pending["Romaneio"].astype(str))
    relation_rows = df[df["Romaneio"].astype(str).isin(pending_romaneios)]
    relations = relation_rows[["Romaneio", "Pedido"]].copy()
    relations["Romaneio"] = relations["Romaneio"].map(clean_text)
    relations["Pedido"] = relations["Pedido"].map(clean_text)
    relations["PedidoPesquisavel"] = [
        order_is_searchable[position] for position in relation_rows.index
    ]
    relations = relations[relations["Pedido"].ne("")]
    relations = (
        relations.groupby(["Romaneio", "Pedido"], as_index=False, sort=False)
        .agg(PedidoPesquisavel=("PedidoPesquisavel", "any"))
        .reset_index(drop=True)
    )
    return pending, raw, relations


def _empty_identifier_links() -> pd.DataFrame:
    return pd.DataFrame(
        {
            "Romaneio": pd.Series(dtype="object"),
            "Pedido": pd.Series(dtype="object"),
            "PedidoPesquisavel": pd.Series(dtype="bool"),
        }
    )


def summarize_by_carrier(pending: pd.DataFrame) -> pd.DataFrame:
    """Build the dashboard/export carrier summary using the existing metrics.

    Tie-breaking: same number of Criticos → sort by Kg descending; if still tied,
    sort by Transportadora alphabetically.
    """
    return (
        pending.groupby("Transportadora")
        .agg(
            Romaneios=("Romaneio", "count"),
            Kg=("Quantidade_KG", "sum"),
            Criticos=("Status", lambda values: (values == "CRÍTICO").sum()),
        )
        .reset_index()
        .sort_values(
            ["Criticos", "Kg", "Transportadora"],
            ascending=[False, False, True],
        )
    )


def count_by_status(pending: pd.DataFrame) -> dict[str, int]:
    """Count pending romaneios by the existing status labels."""
    counts = pending["Status"].value_counts()
    return {status: int(counts.get(status, 0)) for status in ("CRÍTICO", "ATENÇÃO", "NORMAL")}


def build_report_xlsx(all_pending: pd.DataFrame, filtered_pending: pd.DataFrame) -> bytes:
    """Compatibility facade for the XLSX report writer in :mod:`reports`."""
    from reports import build_report_xlsx as generate_report

    return generate_report(all_pending, filtered_pending)
