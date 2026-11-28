import unittest
from io import BytesIO

import pandas as pd

from reports import REPORT_COLUMNS, build_report_xlsx


class ReportTests(unittest.TestCase):
    def setUp(self):
        self.all_pending = pd.DataFrame(
            [
                {
                    "Romaneio": "R1", "Cliente": "A", "Transportadora": "T1",
                    "Quantidade_KG": 5, "Valor": 20, "Liberacao": "01/05/2025 08:00",
                    "Dias": 3, "Status": "CRÍTICO", "Pedidos": "P1",
                },
                {
                    "Romaneio": "R2", "Cliente": "B", "Transportadora": "T2",
                    "Quantidade_KG": 2, "Valor": 10, "Liberacao": "02/05/2025 08:00",
                    "Dias": 1, "Status": "NORMAL", "Pedidos": "P2",
                },
            ]
        )

    def test_report_preserves_sheet_names_order_and_filtered_content(self):
        filtered = self.all_pending[self.all_pending["Romaneio"] == "R1"]
        report_bytes = build_report_xlsx(self.all_pending, filtered)

        with pd.ExcelFile(BytesIO(report_bytes)) as report:
            self.assertEqual(
                report.sheet_names,
                [
                    "Pendentes filtrados", "Resumo filtrado",
                    "Todos pendentes", "Resumo todos",
                ],
            )
            filtered_rows = pd.read_excel(report, sheet_name="Pendentes filtrados")
            all_rows = pd.read_excel(report, sheet_name="Todos pendentes")

        self.assertEqual(filtered_rows["Romaneio"].tolist(), ["R1"])
        self.assertEqual(filtered_rows.columns.tolist(), REPORT_COLUMNS)
        self.assertEqual(all_rows["Romaneio"].tolist(), ["R1", "R2"])
        self.assertEqual(all_rows.columns.tolist(), REPORT_COLUMNS)

    def test_report_summaries_preserve_carrier_and_criticality_metrics(self):
        filtered = self.all_pending[self.all_pending["Romaneio"] == "R1"]
        report_bytes = build_report_xlsx(self.all_pending, filtered)

        with pd.ExcelFile(BytesIO(report_bytes)) as report:
            filtered_summary = pd.read_excel(report, sheet_name="Resumo filtrado")
            all_summary = pd.read_excel(report, sheet_name="Resumo todos")

        self.assertEqual(
            filtered_summary[["Transportadora", "Romaneios", "Kg", "Criticos"]].iloc[0].tolist(),
            ["T1", 1, 5, 1],
        )
        summaries = all_summary.set_index("Transportadora")
        self.assertEqual(
            summaries.loc["T1", ["Romaneios", "Kg", "Criticos"]].tolist(), [1, 5, 1]
        )
        self.assertEqual(
            summaries.loc["T2", ["Romaneios", "Kg", "Criticos"]].tolist(), [1, 2, 0]
        )

    def test_empty_report_views_are_supported(self):
        empty = pd.DataFrame(columns=REPORT_COLUMNS)

        report_bytes = build_report_xlsx(empty, empty)

        self.assertTrue(report_bytes.startswith(b"PK"))

    def test_empty_filtered_view_preserves_complete_view(self):
        empty = self.all_pending.iloc[0:0]

        with pd.ExcelFile(BytesIO(build_report_xlsx(self.all_pending, empty))) as report:
            filtered_rows = pd.read_excel(report, sheet_name="Pendentes filtrados")
            all_rows = pd.read_excel(report, sheet_name="Todos pendentes")

        self.assertTrue(filtered_rows.empty)
        self.assertEqual(all_rows["Romaneio"].tolist(), ["R1", "R2"])

    def test_diagnostics_are_exported_only_when_supplied(self):
        diagnostic_rows = [
            {"Indicador": "Linhas sem Financeiro", "Quantidade": 1},
            {"Indicador": "Equivalência Expedicao/Expedido", "Quantidade": "Não validada"},
        ]
        report_bytes = build_report_xlsx(
            self.all_pending, self.all_pending, diagnostic_rows=diagnostic_rows
        )

        with pd.ExcelFile(BytesIO(report_bytes)) as report:
            self.assertEqual(report.sheet_names[-1], "Diagnóstico ERP")
            diagnostics = pd.read_excel(report, sheet_name="Diagnóstico ERP")

        self.assertEqual(diagnostics["Indicador"].tolist(), [
            "Linhas sem Financeiro", "Equivalência Expedicao/Expedido"
        ])


if __name__ == "__main__":
    unittest.main()
