"""Pure filtering helpers for the romaneio table."""

import pandas as pd


def filter_pending(
    pending: pd.DataFrame,
    statuses: list[str] | None = None,
    carriers: list[str] | None = None,
    clients: list[str] | None = None,
) -> pd.DataFrame:
    """Return rows matching all selected filters, without modifying the source."""
    mask = pd.Series(True, index=pending.index)
    if statuses:
        mask &= pending["Status"].isin(statuses)
    if carriers:
        mask &= pending["Transportadora"].isin(carriers)
    if clients:
        mask &= pending["Cliente"].isin(clients)
    return pending.loc[mask].copy()
