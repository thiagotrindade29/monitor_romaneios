import unittest
from datetime import date
from io import BytesIO

import pandas as pd

from core import (
    build_report_xlsx,
    clean_text,
    count_by_status,
    process_file,
    summarize_by_carrier,
    truthy_status,
)


class CoreTests(unittest.TestCase):
    def make_xlsx(self, rows):
        source = pd.DataFrame(
            rows,
            columns=[
                "Romaneio", "Cliente", "Transportadora", "Faturamento", "Expedido",
                "Qtde [KG]", "Valor [R$]", "Pedido",
            ],
        )
        output = BytesIO()
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            source.to_excel(writer, index=False)
        return output.getvalue()

    def test_process_file_preserves_pending_and_criticality_rules(self):
        file_bytes = self.make_xlsx(
            [
                ["R-C", "Cliente A", "Transp 1", "2025-01-07", "", 10, 100, "P2"],
                ["R-A", "Cliente B", "Transp 1", "2025-01-08", "não", 5, 50, "P1"],
                ["R-N", "Cliente B", "Transp 2", "2025-01-09", "0", 3, 30, "P3"],
                ["R-D", "Cliente A", "Transp 2", "2025-01-07", "OK", 7, 70, "P4"],
                ["Total Geral", "", "", "2025-01-07", "", 25, 250, ""],
            ]
        )

        pending, raw = process_file(file_bytes, date(2025, 1, 10))

        self.assertEqual(set(pending["Romaneio"]), {"R-C", "R-A", "R-N"})
        statuses = pending.set_index("Romaneio")["Status"].to_dict()
        self.assertEqual(statuses, {"R-C": "CRÍTICO", "R-A": "ATENÇÃO", "R-N": "NORMAL"})
        self.assertEqual(pending.set_index("Romaneio").loc["R-C", "Quantidade_KG"], 10)
        self.assertIn("Faturamento", raw.columns)

    def test_existing_text_and_status_conventions(self):
        self.assertEqual(clean_text("  R1  "), "R1")
        self.assertEqual(clean_text(None), "")
        self.assertFalse(truthy_status("não"))
        self.assertTrue(truthy_status("sim"))

    def test_carrier_summary_keeps_existing_metrics(self):
        pending = pd.DataFrame(
            [
                {"Romaneio": "R1", "Transportadora": "T1", "Quantidade_KG": 5, "Status": "CRÍTICO"},
                {"Romaneio": "R2", "Transportadora": "T1", "Quantidade_KG": 2, "Status": "NORMAL"},
            ]
        )
        summary = summarize_by_carrier(pending).iloc[0]
        self.assertEqual(summary["Romaneios"], 2)
        self.assertEqual(summary["Kg"], 7)
        self.assertEqual(summary["Criticos"], 1)

    def test_status_counts_are_derived_from_filtered_rows(self):
        view = pd.DataFrame(
            {"Status": ["CRÍTICO", "NORMAL", "CRÍTICO"]}
        )
        self.assertEqual(
            count_by_status(view), {"CRÍTICO": 2, "ATENÇÃO": 0, "NORMAL": 1}
        )

    def test_report_contains_filtered_and_complete_views(self):
        pending = pd.DataFrame(
            [
                {"Romaneio": "R1", "Cliente": "A", "Transportadora": "T1", "Quantidade_KG": 5, "Valor": 20, "Liberacao": "01/05/2025 08:00", "Dias": 3, "Status": "CRÍTICO", "Pedidos": "P1"},
                {"Romaneio": "R2", "Cliente": "B", "Transportadora": "T2", "Quantidade_KG": 2, "Valor": 10, "Liberacao": "02/05/2025 08:00", "Dias": 1, "Status": "NORMAL", "Pedidos": "P2"},
            ]
        )
        report_bytes = build_report_xlsx(pending, pending[pending["Romaneio"] == "R1"])

        with pd.ExcelFile(BytesIO(report_bytes)) as report:
            self.assertEqual(
                report.sheet_names,
                ["Pendentes filtrados", "Resumo filtrado", "Todos pendentes", "Resumo todos"],
            )
            filtered = pd.read_excel(report, sheet_name="Pendentes filtrados")
            all_rows = pd.read_excel(report, sheet_name="Todos pendentes")
            self.assertEqual(filtered["Romaneio"].tolist(), ["R1"])
            self.assertEqual(len(all_rows), 2)
            self.assertIn("Pedidos", all_rows.columns)

    def test_empty_report_views_are_supported(self):
        empty = pd.DataFrame(
            columns=[
                "Romaneio", "Cliente", "Transportadora", "Quantidade_KG", "Valor",
                "Liberacao", "Dias", "Status", "Pedidos",
            ]
        )
        report_bytes = build_report_xlsx(empty, empty)
        self.assertTrue(report_bytes.startswith(b"PK"))


if __name__ == "__main__":
    unittest.main()
