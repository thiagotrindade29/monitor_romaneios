"""XLSX input loading and validation for the romaneio workflow."""

from io import BytesIO

import pandas as pd


REQUIRED = ["Romaneio", "Cliente", "Transportadora", "Faturamento", "Expedido"]


def load_xlsx(file_bytes: bytes) -> pd.DataFrame:
    """Read XLSX bytes, trim header whitespace, and validate current required columns."""
    raw = pd.read_excel(BytesIO(file_bytes))
    raw.columns = [str(column).strip() for column in raw.columns]
    missing = [column for column in REQUIRED if column not in raw.columns]
    if missing:
        raise ValueError("Colunas obrigatórias ausentes: " + ", ".join(missing))
    return raw
