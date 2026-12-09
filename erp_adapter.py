"""Adapt ERP exports to the monitor's internal data contract.

Text dates use the explicit formats listed in :data:`DATE_FORMATS`. Slash
dates are day-first (``DD/MM/YYYY``) for the ERP profile. Other ambiguous
separators are reported instead of guessed.
"""

from dataclasses import dataclass, field, replace
from datetime import date, datetime
import math
from numbers import Integral, Real
import re

import pandas as pd


MONITORING_DATE_COLUMN = "DataMonitoramento"

# Exact source names only; critical fields are never matched fuzzily.
ERP_TO_INTERNAL = {
    "Romaneio": "Romaneio",
    "Cliente": "Cliente",
    "Transportadora": "Transportadora",
    "Financeiro": MONITORING_DATE_COLUMN,
    "Qtde [KG]": "Qtde [KG]",
    "Valor [R$]": "Valor [R$]",
    "Pedido": "Pedido",
}

DATE_FORMATS = (
    "%Y-%m-%d",
    "%Y-%m-%d %H:%M:%S",
    "%Y-%m-%d %H:%M",
    "%d/%m/%Y",
    "%d/%m/%Y %H:%M:%S",
    "%d/%m/%Y %H:%M",
)


class ERPAdapterError(ValueError):
    """A safe, value-free diagnostic for an unsupported ERP export."""


@dataclass(frozen=True)
class ERPImportDiagnostics:
    """Counts describing import quality without retaining cell values."""

    rows_received: int
    valid_monitoring_dates: int
    missing_monitoring_dates: int
    invalid_monitoring_dates: int
    ambiguous_monitoring_dates: int
    missing_numeric_values: dict[str, int] = field(default_factory=dict)
    invalid_numeric_values: dict[str, int] = field(default_factory=dict)
    numeric_identifier_cells: int = 0
    text_identifier_cells: int = 0
    unsafe_numeric_identifier_cells: int = 0
    blocked_romaneio_cells: int = 0
    expedicao_unvalidated: bool = False
    blocked_reason: str | None = None
    pending_source_rows: int | None = None
    excluded_source_rows: int | None = None
    pending_missing_numeric_values: dict[str, int] | None = None
    pending_invalid_numeric_values: dict[str, int] | None = None
    filtered_source_rows: int | None = None
    filtered_missing_numeric_values: dict[str, int] | None = None
    filtered_invalid_numeric_values: dict[str, int] | None = None

    def with_operational_scopes(
        self, quality: pd.DataFrame, pending_ids: set[str], filtered_ids: set[str]
    ) -> "ERPImportDiagnostics":
        """Attach numeric quality counts for the pending and visible populations."""
        pending_mask = quality["Romaneio"].isin(pending_ids) & quality["DataValida"]
        filtered_mask = quality["Romaneio"].isin(filtered_ids) & quality["DataValida"]

        def counts(mask: pd.Series, column: str) -> tuple[int, int]:
            return (
                int((quality[f"{column}_Ausente"] & mask).sum()),
                int((quality[f"{column}_Invalido"] & mask).sum()),
            )

        pending_missing, pending_invalid = {}, {}
        filtered_missing, filtered_invalid = {}, {}
        for column in ("Qtde [KG]", "Valor [R$]"):
            missing, invalid = counts(pending_mask, column)
            pending_missing[column], pending_invalid[column] = missing, invalid
            missing, invalid = counts(filtered_mask, column)
            filtered_missing[column], filtered_invalid[column] = missing, invalid

        pending_rows = int(pending_mask.sum())
        return replace(
            self,
            pending_source_rows=pending_rows,
            excluded_source_rows=max(0, self.rows_received - pending_rows),
            pending_missing_numeric_values=pending_missing,
            pending_invalid_numeric_values=pending_invalid,
            filtered_source_rows=int(filtered_mask.sum()),
            filtered_missing_numeric_values=filtered_missing,
            filtered_invalid_numeric_values=filtered_invalid,
        )

    def report_rows(self) -> list[dict[str, object]]:
        """Return a flat, value-free representation suitable for an XLSX sheet."""
        rows: list[dict[str, object]] = [
            {"Indicador": "Linhas recebidas", "Quantidade": self.rows_received},
            {"Indicador": "Linhas de origem associadas a romaneios pendentes", "Quantidade": self.pending_source_rows if self.pending_source_rows is not None else "Não calculado"},
            {"Indicador": "Linhas não incluídas na população de pendentes", "Quantidade": self.excluded_source_rows if self.excluded_source_rows is not None else "Não calculado"},
            {"Indicador": "Linhas com Financeiro válido", "Quantidade": self.valid_monitoring_dates},
            {"Indicador": "Linhas sem Financeiro", "Quantidade": self.missing_monitoring_dates},
            {"Indicador": "Linhas com Financeiro inválido", "Quantidade": self.invalid_monitoring_dates},
            {"Indicador": "Datas textuais ambíguas (incluídas em inválidas)", "Quantidade": self.ambiguous_monitoring_dates},
            {"Indicador": "Identificadores armazenados como número", "Quantidade": self.numeric_identifier_cells},
            {"Indicador": "Identificadores textuais preservados", "Quantidade": self.text_identifier_cells},
            {"Indicador": "Identificadores numéricos com risco de precisão", "Quantidade": self.unsafe_numeric_identifier_cells},
            {"Indicador": "Identificadores de romaneio que bloquearam o processamento", "Quantidade": self.blocked_romaneio_cells},
            {"Indicador": "Expedicao usado como Expedido", "Quantidade": "Não"},
        ]
        for column in ("Qtde [KG]", "Valor [R$]"):
            rows.extend(
                [
                    {"Indicador": f"Arquivo — {column}: valores ausentes em linhas com Financeiro válido", "Quantidade": self.missing_numeric_values.get(column, 0)},
                    {"Indicador": f"Arquivo — {column}: valores inválidos em linhas com Financeiro válido", "Quantidade": self.invalid_numeric_values.get(column, 0)},
                    {"Indicador": f"Pendentes — {column}: valores ausentes", "Quantidade": self.pending_missing_numeric_values.get(column, 0) if self.pending_missing_numeric_values is not None else "Não calculado"},
                    {"Indicador": f"Pendentes — {column}: valores inválidos", "Quantidade": self.pending_invalid_numeric_values.get(column, 0) if self.pending_invalid_numeric_values is not None else "Não calculado"},
                    {"Indicador": f"Visão filtrada — {column}: valores ausentes", "Quantidade": self.filtered_missing_numeric_values.get(column, 0) if self.filtered_missing_numeric_values is not None else "Não calculado"},
                    {"Indicador": f"Visão filtrada — {column}: valores inválidos", "Quantidade": self.filtered_invalid_numeric_values.get(column, 0) if self.filtered_invalid_numeric_values is not None else "Não calculado"},
                ]
            )
        rows.append({"Indicador": "Linhas de origem associadas à visão filtrada", "Quantidade": self.filtered_source_rows if self.filtered_source_rows is not None else "Não calculado"})
        if self.expedicao_unvalidated:
            rows.append(
                {"Indicador": "Equivalência Expedicao/Expedido", "Quantidade": "Não validada"}
            )
        return rows


@dataclass(frozen=True)
class ERPAdaptation:
    """Adapted operational data plus independent import diagnostics.

    ``unmonitored_records`` contains only rows whose existing Financeiro date
    status is not valid. Physical source rows are populated when supplied by the
    XLSX loader; direct DataFrame callers have no asserted worksheet position.
    """

    data: pd.DataFrame | None
    diagnostics: ERPImportDiagnostics
    row_quality: pd.DataFrame
    unmonitored_records: pd.DataFrame = field(default_factory=pd.DataFrame)
    searchable_pedido_mask: list[bool] = field(default_factory=list)
    unsearchable_pedido_count: int = 0


def _is_empty(value) -> bool:
    if value is None:
        return True
    if isinstance(value, str) and not value.strip():
        return True
    try:
        return bool(pd.isna(value))
    except (TypeError, ValueError):
        return False


def _normalize_headers(frame: pd.DataFrame) -> pd.DataFrame:
    headers = ["" if _is_empty(column) else str(column).strip() for column in frame.columns]
    if "" in headers:
        raise ERPAdapterError("Cabeçalho vazio no arquivo ERP.")
    duplicates = sorted({name for name in headers if headers.count(name) > 1})
    if duplicates:
        raise ERPAdapterError(
            "Cabeçalhos duplicados ou em colisão após normalização: "
            + ", ".join(duplicates)
        )
    result = frame.copy()
    result.columns = headers
    return result


def _normalize_identifier(value) -> tuple[str, bool, bool]:
    """Return the displayed identifier plus numeric and precision-risk flags."""
    if _is_empty(value):
        return "", False, False
    if isinstance(value, str):
        return value.strip(), False, False
    if isinstance(value, bool):
        return str(value), False, True
    if isinstance(value, Integral):
        digits = len(str(abs(value)))
        return str(value), True, digits > 15
    if isinstance(value, Real):
        numeric_value = float(value)
        if not math.isfinite(numeric_value):
            return "", True, True
        if numeric_value.is_integer():
            normalized = str(int(numeric_value))
        else:
            normalized = repr(numeric_value)
        digits = len(str(abs(int(numeric_value)))) if numeric_value.is_integer() else 16
        return normalized, True, digits > 15 or not numeric_value.is_integer()
    # Unknown cell types are preserved for diagnosis but never trusted as IDs.
    return str(value).strip(), False, True


def _parse_explicit_date(value) -> tuple[object, str]:
    if _is_empty(value):
        return pd.NaT, "missing"
    if isinstance(value, (pd.Timestamp, datetime, date)):
        return pd.Timestamp(value), "valid"
    if isinstance(value, str):
        text = value.strip()
        for date_format in DATE_FORMATS:
            try:
                return pd.Timestamp(datetime.strptime(text, date_format)), "valid"
            except ValueError:
                continue
        ambiguous = re.fullmatch(
            r"(\d{1,2})([/.\-])(\d{1,2})\2(\d{2,4})", text
        )
        if ambiguous:
            first, second = int(ambiguous.group(1)), int(ambiguous.group(3))
            two_digit_year = len(ambiguous.group(4)) == 2
            unsupported_separator = ambiguous.group(2) != "/"
            if two_digit_year or (
                unsupported_separator and first <= 12 and second <= 12 and first != second
            ):
                return pd.NaT, "ambiguous"
    return pd.NaT, "invalid"


def _normalize_date_column(values: pd.Series):
    parsed_status = values.map(_parse_explicit_date)
    dates = parsed_status.map(lambda result: result[0])
    statuses = parsed_status.map(lambda result: result[1])
    return pd.to_datetime(dates), statuses


def _safe_original_value(value, max_length: int = 120) -> str | None:
    """Return a bounded scalar representation without interpreting the value."""
    if _is_empty(value):
        return None
    if not isinstance(value, (str, bool, Integral, Real, date, datetime, pd.Timestamp)):
        return None
    if isinstance(value, Real) and not math.isfinite(float(value)):
        return None
    text = str(value)
    if len(text) > max_length:
        return text[: max_length - 3] + "..."
    return text


def _normalize_numeric_column(values: pd.Series, relevant_rows: pd.Series):
    empty = values.map(_is_empty)
    numeric = pd.to_numeric(values.where(~empty), errors="coerce")
    invalid = ~empty & numeric.isna()
    non_finite = numeric.map(
        lambda value: False if _is_empty(value) else not math.isfinite(float(value))
    )
    invalid |= non_finite
    numeric = numeric.mask(invalid)
    return numeric, int((empty & relevant_rows).sum()), int((invalid & relevant_rows).sum())


def adapt_erp_export(
    raw: pd.DataFrame, source_row_numbers: list[int] | None = None
) -> ERPAdaptation:
    """Return normalized data and a separate queue for invalid Financeiro rows.

    Empty or invalid Financeiro dates become ``NaT`` and are excluded from time
    metrics by the existing core. Empty or invalid numeric values remain
    missing, so totals are partial and explicitly marked in diagnostics. The
    queue uses the date statuses calculated below and never supplies operational
    data or fallback dates. ``source_row_numbers`` comes from the XLSX reader;
    callers with only a DataFrame may omit it, in which case source rows are null.
    """
    source = _normalize_headers(raw)
    if source_row_numbers is not None and len(source_row_numbers) != len(source):
        raise ValueError("A quantidade de linhas de origem não corresponde aos dados ERP.")
    physical_rows = source_row_numbers or [None] * len(source)
    missing = [column for column in ERP_TO_INTERNAL if column not in source.columns]
    if missing:
        raise ERPAdapterError("Colunas ERP obrigatórias ausentes: " + ", ".join(missing))

    has_expedicao = "Expedicao" in source.columns
    has_expedido = "Expedido" in source.columns
    if has_expedicao and has_expedido:
        raise ERPAdapterError(
            "Colisão nos campos Expedicao e Expedido; importação interrompida "
            "para evitar escolher um marcador operacional silenciosamente."
        )
    if not has_expedicao and not has_expedido:
        raise ERPAdapterError(
            "Coluna de expedição ausente: informe Expedicao ou Expedido."
        )

    adapted = pd.DataFrame(index=source.index)
    for source_name, internal_name in ERP_TO_INTERNAL.items():
        adapted[internal_name] = source[source_name]

    numeric_identifier_cells = 0
    text_identifier_cells = 0
    unsafe_numeric_identifier_cells = 0
    unsafe_romaneio_cells = 0
    safe_romaneio_for_display = [False] * len(adapted)
    searchable_pedido_mask = [False] * len(adapted)
    unsearchable_pedido_count = 0
    for column in ("Romaneio", "Pedido"):
        normalized = adapted[column].map(_normalize_identifier)
        adapted[column] = normalized.map(lambda result: result[0])
        numeric_identifier_cells += int(normalized.map(lambda result: result[1]).sum())
        text_identifier_cells += int(
            normalized.map(
                lambda result: bool(result[0]) and not result[1] and not result[2]
            ).sum()
        )
        unsafe_numeric_identifier_cells += int(
            (normalized.map(lambda result: result[1])
             & normalized.map(lambda result: result[2])).sum()
        )
        if column == "Romaneio":
            unsafe_romaneio_cells = int(normalized.map(lambda result: result[2]).sum())
            safe_romaneio_for_display = [
                bool(result[0]) and not result[2] for result in normalized.tolist()
            ]
        else:
            searchable_pedido_mask = [
                bool(result[0]) and not result[2] for result in normalized.tolist()
            ]
            unsearchable_pedido_count = int(
                normalized.map(lambda result: result[2]).sum()
            )

    if has_expedicao:
        # Preserve the ERP source but never let it exclude a row from pending.
        adapted["Expedicao_ERP"] = source["Expedicao"].copy()
        adapted["Expedido"] = ""
    else:
        adapted["Expedido"] = source["Expedido"]

    adapted[MONITORING_DATE_COLUMN], date_statuses = _normalize_date_column(
        adapted[MONITORING_DATE_COLUMN]
    )
    rows_with_valid_date = date_statuses.eq("valid")

    missing_numeric_values: dict[str, int] = {}
    invalid_numeric_values: dict[str, int] = {}
    for column in ("Qtde [KG]", "Valor [R$]"):
        adapted[column], missing_count, invalid_count = _normalize_numeric_column(
            adapted[column], rows_with_valid_date
        )
        missing_numeric_values[column] = missing_count
        invalid_numeric_values[column] = invalid_count

    row_quality = pd.DataFrame({
        "Romaneio": adapted["Romaneio"].astype(str),
        "DataValida": rows_with_valid_date.to_numpy(),
    })
    for column in ("Qtde [KG]", "Valor [R$]"):
        original = source[column]
        empty = original.map(_is_empty)
        numeric = pd.to_numeric(original.where(~empty), errors="coerce")
        invalid = ~empty & numeric.isna()
        invalid |= numeric.map(
            lambda value: False if _is_empty(value) else not math.isfinite(float(value))
        )
        row_quality[f"{column}_Ausente"] = (empty & rows_with_valid_date).to_numpy()
        row_quality[f"{column}_Invalido"] = (invalid & rows_with_valid_date).to_numpy()

    blocked_reason = None
    if unsafe_romaneio_cells:
        blocked_reason = (
            "O arquivo contém identificador(es) de romaneio que não podem ser "
            "representados com segurança como texto. Reexporte esses identificadores "
            "como texto para continuar."
        )

    diagnostics = ERPImportDiagnostics(
        rows_received=len(source),
        valid_monitoring_dates=int(date_statuses.eq("valid").sum()),
        missing_monitoring_dates=int(date_statuses.eq("missing").sum()),
        invalid_monitoring_dates=int(date_statuses.isin(["invalid", "ambiguous"]).sum()),
        ambiguous_monitoring_dates=int(date_statuses.eq("ambiguous").sum()),
        missing_numeric_values=missing_numeric_values,
        invalid_numeric_values=invalid_numeric_values,
        numeric_identifier_cells=numeric_identifier_cells,
        text_identifier_cells=text_identifier_cells,
        unsafe_numeric_identifier_cells=unsafe_numeric_identifier_cells,
        blocked_romaneio_cells=unsafe_romaneio_cells,
        expedicao_unvalidated=has_expedicao,
        blocked_reason=blocked_reason,
    )
    status_reasons = {
        "missing": "O campo Financeiro está vazio.",
        "invalid": "O valor de Financeiro não corresponde a um formato aceito.",
        "ambiguous": "O valor de Financeiro é ambíguo e não foi interpretado.",
    }
    source_financial = source["Financeiro"].tolist()
    diagnostic_records = []
    for position, status in enumerate(date_statuses.tolist()):
        if status == "valid":
            continue
        diagnostic_records.append(
            {
                "source_row": physical_rows[position],
                "romaneio": (
                    adapted["Romaneio"].iloc[position]
                    if safe_romaneio_for_display[position]
                    else None
                ),
                "pedido": (
                    adapted["Pedido"].iloc[position]
                    if searchable_pedido_mask[position]
                    else None
                ),
                "date_status": status,
                "reason": status_reasons[status],
                "financial_original": _safe_original_value(
                    source_financial[position]
                ),
            }
        )
    unmonitored_records = pd.DataFrame(
        {
            "source_row": pd.array(
                [record["source_row"] for record in diagnostic_records], dtype="Int64"
            ),
            "romaneio": pd.Series(
                [record["romaneio"] for record in diagnostic_records], dtype="object"
            ),
            "pedido": pd.Series(
                [record["pedido"] for record in diagnostic_records], dtype="object"
            ),
            "date_status": pd.Series(
                [record["date_status"] for record in diagnostic_records], dtype="object"
            ),
            "reason": pd.Series(
                [record["reason"] for record in diagnostic_records], dtype="object"
            ),
            "financial_original": pd.Series(
                [record["financial_original"] for record in diagnostic_records],
                dtype="object",
            ),
        }
    )
    return ERPAdaptation(
        None if blocked_reason else adapted.reset_index(drop=True),
        diagnostics,
        row_quality.reset_index(drop=True),
        unmonitored_records,
        searchable_pedido_mask,
        unsearchable_pedido_count,
    )
