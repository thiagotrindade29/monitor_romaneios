import unittest
from datetime import date
from io import BytesIO
from pathlib import Path
from unittest.mock import patch

import pandas as pd
from streamlit.testing.v1 import AppTest

from erp_adapter import ERPImportDiagnostics
from services import ProcessedWorkbook


XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


class AppIntegrationTests(unittest.TestCase):
    def make_xlsx(self, frame):
        output = BytesIO()
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            frame.to_excel(writer, index=False)
        return output.getvalue()

    def app(self):
        app_path = Path(__file__).resolve().parents[1] / "app.py"
        return AppTest.from_file(str(app_path)).run()

    def test_canonical_profile_filters_can_empty_and_restore_view(self):
        content = self.make_xlsx(
            pd.DataFrame(
                [
                    ["R1", "A", "T1", "2025-01-08", "", 5, 20, "P1"],
                    ["R2", "A", "T2", "2025-01-08", "", 3, 10, "P2"],
                    ["R3", "B", "T1", "2025-01-09", "OK", 2, 8, "P3"],
                ],
                columns=[
                    "Romaneio", "Cliente", "Transportadora", "Faturamento",
                    "Expedido", "Qtde [KG]", "Valor [R$]", "Pedido",
                ],
            )
        )
        app = self.app()
        app.date_input[0].set_value(date(2025, 1, 10))
        app.file_uploader[0].set_value(("canônico.xlsx", content, XLSX_MIME))
        app.run()
        self.assertFalse(app.exception)
        self.assertEqual(app.metric[0].value, "2")
        self.assertEqual(app.multiselect[0].value, [])
        self.assertFalse(
            any("Registros não monitorados por Financeiro" in item.value for item in app.subheader)
        )
        self.assertEqual(len(app.get("download_button")), 1)

        app.multiselect[1].set_value(["T1"])
        app.multiselect[2].set_value(["A"])
        app.run()
        self.assertFalse(app.exception)
        self.assertEqual(app.metric[0].value, "1")
        filter_summary = " ".join(item.value for item in app.caption)
        self.assertIn("Filtros ativos", filter_summary)
        self.assertIn("Transportadora: T1", filter_summary)
        self.assertIn("Cliente: A", filter_summary)

        app.multiselect[0].set_value(["CRÍTICO"])
        app.run()
        self.assertFalse(app.exception)
        self.assertEqual(app.metric[0].value, "0")

        app.multiselect[0].set_value(["CRÍTICO", "ATENÇÃO", "NORMAL"])
        app.multiselect[1].set_value([])
        app.multiselect[2].set_value([])
        app.run()
        self.assertFalse(app.exception)
        self.assertEqual(app.metric[0].value, "2")
        self.assertEqual(len(app.get("download_button")), 1)
        self.assertTrue(
            any("Sem filtros restritivos" in item.value for item in app.caption)
        )
        self.assertIn("visão filtrada e todos os pendentes", app.get("download_button")[0].label)

    def test_erp_profile_displays_quality_warnings_and_keeps_expedicao_pending(self):
        content = self.make_xlsx(
            pd.DataFrame(
                [
                    ["E1", "A", "T1", "2025-01-01", "2025-01-08", "OK", 5, None, "P1"],
                    ["E2", "B", "T2", "2025-01-01", "data inválida sintética", "", 2, 10, "P2"],
                ],
                columns=[
                    "Romaneio", "Cliente", "Transportadora", "Lista", "Financeiro",
                    "Expedicao", "Qtde [KG]", "Valor [R$]", "Pedido",
                ],
            )
        )
        app = self.app()
        app.date_input[0].set_value(date(2025, 1, 10))
        app.selectbox[0].select("Exportação ERP")
        app.file_uploader[0].set_value(("erp-sintetico.xlsx", content, XLSX_MIME))
        app.run()

        self.assertFalse(app.exception)
        self.assertEqual(app.metric[0].value, "1")
        self.assertEqual(len(app.get("download_button")), 1)
        warning_text = " ".join(item.value for item in app.warning)
        self.assertIn("Expedicao", warning_text)
        self.assertIn("Totais da visão filtrada são parciais", warning_text)
        info_text = " ".join(item.value for item in app.info)
        self.assertIn("Financeiro válido", info_text)
        self.assertIn("Financeiro inválido", info_text)

    def test_erp_unmonitored_queue_is_separate_from_operational_metrics(self):
        content = self.make_xlsx(
            pd.DataFrame(
                [
                    ["R-MISSING", "A", "T1", None, "", 5, 20, "P1"],
                    ["R-INVALID", "B", "T1", "data inválida sintética", "", 3, 10, "P2"],
                    ["R-AMBIG", "C", "T1", "01-02-2025", "", 2, 8, "P3"],
                    ["R-VALID", "D", "T1", "2025-01-07", "", 1, 5, "P4"],
                ],
                columns=[
                    "Romaneio", "Cliente", "Transportadora", "Financeiro",
                    "Expedicao", "Qtde [KG]", "Valor [R$]", "Pedido",
                ],
            )
        )
        app = self.app()
        app.date_input[0].set_value(date(2025, 1, 10))
        app.selectbox[0].select("Exportação ERP")
        app.file_uploader[0].set_value(("erp-fila-sintetico.xlsx", content, XLSX_MIME))
        app.run()

        self.assertFalse(app.exception)
        self.assertEqual(app.metric[0].value, "1")
        self.assertEqual(app.metric[1].value, "1")
        self.assertTrue(
            any("Registros não monitorados por Financeiro" in item.value for item in app.subheader)
        )
        captions = " ".join(item.value for item in app.caption)
        self.assertIn("3 registro(s) não monitorado(s)", captions)
        self.assertIn("Financeiro ausente: 1", captions)
        self.assertIn("Financeiro inválido: 1", captions)
        self.assertIn("Financeiro ambíguo: 1", captions)

    def test_erp_empty_time_view_still_exposes_diagnostics_and_report(self):
        content = self.make_xlsx(
            pd.DataFrame(
                [["E1", "A", "T1", "2025-01-01", None, "", 1, 10, "P1"]],
                columns=[
                    "Romaneio", "Cliente", "Transportadora", "Lista", "Financeiro",
                    "Expedicao", "Qtde [KG]", "Valor [R$]", "Pedido",
                ],
            )
        )
        app = self.app()
        app.selectbox[0].select("Exportação ERP")
        app.file_uploader[0].set_value(("erp-vazio.xlsx", content, XLSX_MIME))
        app.run()

        self.assertFalse(app.exception)
        self.assertEqual(app.metric[0].value, "0")
        self.assertEqual(len(app.get("download_button")), 1)
        self.assertTrue(any("Financeiro" in item.value for item in app.warning))
        self.assertFalse(app.error)

    def test_same_workbook_isolated_between_canonical_and_erp_cache_profiles(self):
        content = self.make_xlsx(
            pd.DataFrame(
                [["R1", "A", "T1", "2025-01-08", "", 1, 10, "P1", "2025-01-01"]],
                columns=[
                    "Romaneio", "Cliente", "Transportadora", "Faturamento",
                    "Expedido", "Qtde [KG]", "Valor [R$]", "Pedido", "Financeiro",
                ],
            )
        )
        app = self.app()
        app.date_input[0].set_value(date(2025, 1, 10))
        app.file_uploader[0].set_value(("multi-perfil.xlsx", content, XLSX_MIME))
        app.run()
        self.assertFalse(app.exception)
        self.assertEqual(app.metric[1].value, "0")  # Faturamento: 2 dias
        self.assertEqual(app.metric[2].value, "1")

        app.selectbox[0].select("Exportação ERP")
        app.run()
        self.assertFalse(app.exception)
        self.assertEqual(app.metric[1].value, "1")  # Financeiro: 9 dias
        self.assertEqual(app.metric[0].value, "1")
        self.assertTrue(any("Financeiro válido" in item.value for item in app.info))
        self.assertFalse(
            any("Registros não monitorados por Financeiro" in item.value for item in app.subheader)
        )

    def test_unsafe_erp_identifier_stops_before_metrics_or_download(self):
        content = self.make_xlsx(
            pd.DataFrame(
                [[1234567890123456, "A", "T1", "2025-01-01", "2025-01-08", "", 1, 10, "P1"]],
                columns=[
                    "Romaneio", "Cliente", "Transportadora", "Lista", "Financeiro",
                    "Expedicao", "Qtde [KG]", "Valor [R$]", "Pedido",
                ],
            )
        )
        app = self.app()
        app.selectbox[0].select("Exportação ERP")
        app.file_uploader[0].set_value(("id-inseguro-sintetico.xlsx", content, XLSX_MIME))
        app.run()

        self.assertFalse(app.exception)
        self.assertTrue(any("Processamento interrompido" in item.value for item in app.error))
        self.assertEqual(len(app.metric), 0)
        self.assertEqual(len(app.get("download_button")), 0)
        self.assertFalse(
            any("Registros não monitorados por Financeiro" in item.value for item in app.subheader)
        )

    def test_numeric_identifier_message_does_not_claim_zero_risk_is_proof(self):
        content = self.make_xlsx(
            pd.DataFrame(
                [[123, "A", "T1", "2026-11-01", "", 10, 100, "P1"]],
                columns=[
                    "Romaneio", "Cliente", "Transportadora", "Financeiro",
                    "Expedicao", "Qtde [KG]", "Valor [R$]", "Pedido",
                ],
            )
        )
        app = self.app()
        app.date_input[0].set_value(date(2026, 11, 27))
        app.selectbox[0].select("Exportação ERP")
        app.file_uploader[0].set_value(("id-numerico-sintetico.xlsx", content, XLSX_MIME))
        app.run()

        self.assertFalse(app.exception)
        warning_text = " ".join(item.value for item in app.warning)
        self.assertIn("1 chegaram como número e 1 como texto", warning_text)
        self.assertIn("Riscos numéricos detectados: 0", warning_text)
        self.assertIn("Risco detectado zero não confirma preservação integral", warning_text)
        self.assertEqual(len(app.get("download_button")), 1)

    def test_missing_cached_row_quality_is_reported_without_crashing_dashboard(self):
        pending = pd.DataFrame(
            [["R-CACHE", "A", "T1", 10, 100, "01/11/2026 00:00", 26, "CRÍTICO", "P1"]],
            columns=[
                "Romaneio", "Cliente", "Transportadora", "Quantidade_KG", "Valor",
                "Liberacao", "Dias", "Status", "Pedidos",
            ],
        )
        diagnostics = ERPImportDiagnostics(
            rows_received=1,
            valid_monitoring_dates=1,
            missing_monitoring_dates=0,
            invalid_monitoring_dates=0,
            ambiguous_monitoring_dates=0,
            missing_numeric_values={},
            invalid_numeric_values={},
        )
        cached_result = ProcessedWorkbook(
            pending=pending,
            raw=pd.DataFrame(),
            diagnostics=diagnostics,
            row_quality=None,
        )
        del cached_result.unmonitored_records
        app_path = Path(__file__).resolve().parents[1] / "app.py"

        with patch(
            "services.process_workbook_with_diagnostics", return_value=cached_result
        ):
            app = AppTest.from_file(str(app_path)).run()
            app.date_input[0].set_value(date(2026, 11, 27))
            app.selectbox[0].select("Exportação ERP")
            app.file_uploader[0].set_value(("cache-antigo-sintetico.xlsx", b"test", XLSX_MIME))
            app.run()

        self.assertFalse(app.exception)
        self.assertEqual(app.metric[0].value, "1")
        self.assertTrue(
            any(
                "Diagnóstico numérico da visão filtrada não calculado" in item.value
                for item in app.caption
            )
        )
        self.assertFalse(
            any("Registros não monitorados por Financeiro" in item.value for item in app.subheader)
        )
        self.assertEqual(len(app.get("download_button")), 1)


if __name__ == "__main__":
    unittest.main()
