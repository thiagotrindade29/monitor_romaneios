import unittest
from datetime import date
from io import BytesIO

import pandas as pd

from services import generate_report, prepare_dashboard, process_workbook


class PrepareDashboardTests(unittest.TestCase):
    def setUp(self):
        self.pending = pd.DataFrame(
            [
                {"Romaneio": "R1", "Cliente": "A", "Transportadora": "T1", "Quantidade_KG": 5, "Valor": 50, "Liberacao": "01/05/2025 08:00", "Dias": 5, "Status": "CRÍTICO", "Pedidos": "P1"},
                {"Romaneio": "R2", "Cliente": "A", "Transportadora": "T2", "Quantidade_KG": 3, "Valor": 30, "Liberacao": "03/05/2025 08:00", "Dias": 3, "Status": "CRÍTICO", "Pedidos": "P2"},
                {"Romaneio": "R3", "Cliente": "B", "Transportadora": "T1", "Quantidade_KG": 2, "Valor": 20, "Liberacao": "04/05/2025 08:00", "Dias": 2, "Status": "ATENÇÃO", "Pedidos": "P3"},
                {"Romaneio": "R4", "Cliente": "A", "Transportadora": "T1", "Quantidade_KG": 1, "Valor": 10, "Liberacao": "05/05/2025 08:00", "Dias": 1, "Status": "NORMAL", "Pedidos": "P4"},
            ]
        )

    def test_dashboard_data_is_derived_from_one_sorted_filtered_view(self):
        result = prepare_dashboard(self.pending, statuses=["CRÍTICO", "NORMAL"])

        self.assertEqual(result.view["Romaneio"].tolist(), ["R1", "R2", "R4"])
        self.assertEqual(
            result.status_counts, {"CRÍTICO": 2, "ATENÇÃO": 0, "NORMAL": 1}
        )
        self.assertEqual(result.critical["Romaneio"].tolist(), ["R1", "R2"])
        summaries = result.carrier_summary.set_index("Transportadora")
        self.assertEqual(summaries.loc["T1", "Romaneios"], 2)
        self.assertEqual(summaries.loc["T1", "Kg"], 6)
        self.assertEqual(summaries.loc["T1", "Criticos"], 1)

    def test_dashboard_combines_all_filter_arguments(self):
        result = prepare_dashboard(
            self.pending,
            statuses=["CRÍTICO", "ATENÇÃO"],
            carriers=["T1"],
            clients=["B"],
            period_start=date(2025, 5, 4),
            period_end=date(2025, 5, 4),
        )

        self.assertEqual(result.view["Romaneio"].tolist(), ["R3"])
        self.assertEqual(result.status_counts["ATENÇÃO"], 1)
        self.assertTrue(result.critical.empty)
        self.assertEqual(result.carrier_summary["Romaneios"].tolist(), [1])

    def test_empty_filter_selections_keep_all_rows_and_do_not_mutate_source(self):
        original = self.pending.copy(deep=True)

        result = prepare_dashboard(
            self.pending, statuses=[], carriers=[], clients=[]
        )

        self.assertEqual(result.view["Romaneio"].tolist(), ["R1", "R2", "R3", "R4"])
        pd.testing.assert_frame_equal(self.pending, original)


class ServiceIntegrationTests(unittest.TestCase):
    def make_xlsx(self):
        source = pd.DataFrame(
            [["R1", "Cliente A", "T1", "2025-01-07", "", 5, 50, "P1"]],
            columns=[
                "Romaneio", "Cliente", "Transportadora", "Faturamento", "Expedido",
                "Qtde [KG]", "Valor [R$]", "Pedido",
            ],
        )
        output = BytesIO()
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            source.to_excel(writer, index=False)
        return output.getvalue()

    def test_process_workbook_preserves_pending_and_raw_contract(self):
        pending, raw = process_workbook(self.make_xlsx(), date(2025, 1, 10))

        self.assertEqual(pending["Romaneio"].tolist(), ["R1"])
        self.assertEqual(pending["Status"].tolist(), ["CRÍTICO"])
        self.assertEqual(pending["Dias"].tolist(), [3])
        self.assertEqual(raw["Romaneio"].tolist(), ["R1"])

    def test_generate_report_delegates_to_existing_xlsx_contract(self):
        pending, _ = process_workbook(self.make_xlsx(), date(2025, 1, 10))
        report_bytes = generate_report(pending, pending)

        with pd.ExcelFile(BytesIO(report_bytes)) as report:
            self.assertEqual(
                report.sheet_names,
                ["Pendentes filtrados", "Resumo filtrado", "Todos pendentes", "Resumo todos"],
            )

    def test_services_import_without_streamlit(self):
        import subprocess
        import sys

        result = subprocess.run(
            [
                sys.executable,
                "-c",
                "import sys; import services; assert 'streamlit' not in sys.modules",
            ],
            check=False,
            capture_output=True,
            text=True,
        )

        self.assertEqual(result.returncode, 0, result.stderr)


if __name__ == "__main__":
    unittest.main()
