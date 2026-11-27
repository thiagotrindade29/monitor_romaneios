import unittest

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


if __name__ == "__main__":
    unittest.main()
