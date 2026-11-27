import unittest
from datetime import date

import pandas as pd

from filters import filter_pending


class FilterPendingTests(unittest.TestCase):
    def setUp(self):
        self.pending = pd.DataFrame(
            [
                {"Romaneio": "R1", "Cliente": "A", "Transportadora": "T1", "Status": "CRÍTICO"},
                {"Romaneio": "R2", "Cliente": "A", "Transportadora": "T2", "Status": "NORMAL"},
                {"Romaneio": "R3", "Cliente": "B", "Transportadora": "T1", "Status": "ATENÇÃO"},
            ]
        )

    def test_filters_combine(self):
        result = filter_pending(
            self.pending,
            statuses=["CRÍTICO", "ATENÇÃO"],
            carriers=["T1"],
            clients=["B"],
        )
        self.assertEqual(result["Romaneio"].tolist(), ["R3"])

    def test_clearing_filters_restores_every_row(self):
        filter_pending(self.pending, statuses=["NORMAL"], clients=["A"])
        result = filter_pending(self.pending, statuses=[], carriers=[], clients=[])
        self.assertEqual(result["Romaneio"].tolist(), ["R1", "R2", "R3"])

    def test_source_is_not_modified(self):
        original = self.pending.copy(deep=True)
        result = filter_pending(self.pending, carriers=["T2"])
        self.assertEqual(result["Romaneio"].tolist(), ["R2"])
        pd.testing.assert_frame_equal(self.pending, original)

    def test_period_filter_combines_with_other_filters(self):
        dated = self.pending.assign(
            Liberacao=["01/05/2025 08:00", "02/05/2025 08:00", "03/05/2025 08:00"]
        )
        result = filter_pending(
            dated,
            carriers=["T1"],
            period_start=date(2025, 5, 2),
            period_end=date(2025, 5, 3),
        )
        self.assertEqual(result["Romaneio"].tolist(), ["R3"])

    def test_period_start_and_end_are_inclusive(self):
        dated = self.pending.assign(
            Liberacao=["01/05/2025 08:00", "02/05/2025 08:00", "03/05/2025 08:00"]
        )
        original = dated.copy(deep=True)

        result = filter_pending(
            dated,
            period_start=date(2025, 5, 2),
            period_end=date(2025, 5, 3),
        )

        self.assertEqual(result["Romaneio"].tolist(), ["R2", "R3"])
        pd.testing.assert_frame_equal(dated, original)

    def test_invalid_release_date_is_excluded_when_period_is_applied(self):
        dated = self.pending.assign(
            Liberacao=["01/05/2025 08:00", "data inválida", "03/05/2025 08:00"]
        )

        result = filter_pending(
            dated,
            period_start=date(2025, 5, 1),
            period_end=date(2025, 5, 3),
        )

        self.assertEqual(result["Romaneio"].tolist(), ["R1", "R3"])


if __name__ == "__main__":
    unittest.main()
