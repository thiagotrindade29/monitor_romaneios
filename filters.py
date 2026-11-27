"""Pure filtering helpers for the romaneio table."""

import pandas as pd
from datetime import date


def filter_pending(
    pending: pd.DataFrame,
    statuses: list[str] | None = None,
    carriers: list[str] | None = None,
    clients: list[str] | None = None,
    period_start: date | None = None,
    period_end: date | None = None,
) -> pd.DataFrame:
    """Return rows matching all selected filters, without modifying the source."""
    mask = pd.Series(True, index=pending.index)
    if statuses:
        mask &= pending["Status"].isin(statuses)
    if carriers:
        mask &= pending["Transportadora"].isin(carriers)
    if clients:
        mask &= pending["Cliente"].isin(clients)
    if period_start is not None or period_end is not None:
        released = pd.to_datetime(
            pending["Liberacao"], format="%d/%m/%Y %H:%M", errors="coerce"
        ).dt.date
        if period_start is not None:
            mask &= released >= period_start
        if period_end is not None:
            mask &= released <= period_end
    return pending.loc[mask].copy()
