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
XLS_MIME = "application/vnd.ms-excel"
FIXTURES = Path(__file__).resolve().parent / "fixtures"
# Streamlit's 3 s default is too tight on a busy Windows machine.
APP_TIMEOUT_SECONDS = 30


class AppIntegrationTests(unittest.TestCase):
    def make_xlsx(self, frame):
        output = BytesIO()
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            frame.to_excel(writer, index=False)
        return output.getvalue()

    def app(self):
        app_path = Path(__file__).resolve().parents[1] / "app.py"
        return AppTest.from_file(str(app_path), default_timeout=APP_TIMEOUT_SECONDS).run()

    def separation_list(self, rows):
        return self.make_xlsx(
            pd.DataFrame(
                rows,
                columns=[
                    "Responsável", "Pedido", "Romaneio", "Nota fiscal", "Cliente",
                    "Transportadora", "Qtde [KG]", "Valor [R$]", "Faturamento",
                    "Expedido", "Emissão CTE", "Entrega no Cliente",
                ],
            )
        )

    def test_auto_detects_erp_profile_and_accepts_legacy_xls(self):
        content = (FIXTURES / "erp_sintetico.xls").read_bytes()
        app = self.app()
        app.date_input[0].set_value(date(2025, 1, 10))
        app.file_uploader[0].set_value(("erp-sintetico.xls", content, XLS_MIME))
        app.run()

        self.assertFalse(app.exception)
        self.assertEqual(app.selectbox[0].value, "Detectar automaticamente")
        self.assertEqual(app.metric[0].value, "2")
        self.assertEqual(app.metric[1].value, "1")
        self.assertEqual(len(app.get("download_button")), 1)

    def test_two_scenarios_have_separate_tabs_and_one_export(self):
        separacao = self.separation_list([
            ["U1", 10, 501, "1/2", "A", "T1", 5, 20, "2025-01-09 10:00", "", "", ""],
            ["U1", 11, 502, "2/2", "B", "T1", 3, 10, "2025-01-01 10:00", "", "", ""],
            ["Total geral", None, None, None, None, None, 8, 30, None, None, None, None],
        ])
        confirmados = self.separation_list([
            ["U2", 20, 601, "3/2", "C", "T2", 7, 40, "2025-01-08 09:00", "", "", ""],
        ])
        app = self.app()
        app.date_input[0].set_value(date(2025, 1, 10))
        app.file_uploader(key="separacao_file").set_value(("sep.xlsx", separacao, XLSX_MIME))
        app.file_uploader(key="confirmados_file").set_value(("nfe.xlsx", confirmados, XLSX_MIME))
        app.run()

        self.assertFalse(app.exception)
        self.assertEqual([tab.label for tab in app.tabs], [
            "Separação — não confirmados",
            "Confirmados com NF — aguardando expedição",
        ])
        separacao_metrics = [m.value for m in app.tabs[0].metric]
        confirmados_metrics = [m.value for m in app.tabs[1].metric]
        self.assertEqual(separacao_metrics, ["2", "1", "0", "1"])
        self.assertEqual(confirmados_metrics, ["1", "0", "1", "0"])

        buttons = app.get("download_button")
        self.assertEqual(len(buttons), 1)
        self.assertIn("Separação + Confirmados NF", buttons[0].label)

    def test_scenario_thresholds_reclassify_only_that_scenario(self):
        separacao = self.separation_list([
            ["U1", 10, 501, "1/2", "A", "T1", 5, 20, "2025-01-01 10:00", "", "", ""],
        ])
        app = self.app()
        app.date_input[0].set_value(date(2025, 1, 10))
        app.file_uploader(key="separacao_file").set_value(("sep.xlsx", separacao, XLSX_MIME))
        app.run()
        self.assertEqual(app.tabs[0].metric[1].value, "1")  # 9 dias: CRÍTICO

        app.number_input(key="separacao_attention_days").set_value(7)
        app.number_input(key="separacao_critical_days").set_value(15)
        app.run()

        self.assertFalse(app.exception)
        self.assertEqual(app.tabs[0].metric[1].value, "0")
        self.assertEqual(app.tabs[0].metric[2].value, "1")  # 9 dias: ATENÇÃO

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
        app.selectbox[0].select("Formato canônico")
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
        self.assertIn("Exportar Excel — Separação", app.get("download_button")[0].label)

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

    def test_canonical_search_is_independent_of_filters_and_clear_preserves_them(self):
        content = self.make_xlsx(
            pd.DataFrame(
                [
                    ["R1", "A", "T1", "2025-01-08", "", 5, 20, "P-1"],
                    ["R2", "B", "T2", "2025-01-07", "", 3, 10, "P-2"],
                ],
                columns=[
                    "Romaneio", "Cliente", "Transportadora", "Faturamento",
                    "Expedido", "Qtde [KG]", "Valor [R$]", "Pedido",
                ],
            )
        )
        app = self.app()
        app.date_input[0].set_value(date(2025, 1, 10))
        app.selectbox[0].select("Formato canônico")
        app.file_uploader[0].set_value(("busca-canonica.xlsx", content, XLSX_MIME))
        app.run()
        app.multiselect[1].set_value(["T1"])
        app.run()
        self.assertEqual(app.metric[0].value, "1")

        app.radio[0].set_value("Pedido")
        app.text_input[0].set_value(" P-2 ")
        next(button for button in app.button if button.label == "Buscar").click()
        app.run()

        self.assertFalse(app.exception)
        self.assertEqual(app.metric[0].value, "1")
        self.assertEqual(app.multiselect[1].value, ["T1"])
        self.assertTrue(any("Resultados operacionais" in item.value for item in app.markdown))
        self.assertTrue(
            any("estão fora dos filtros ativos" in item.value for item in app.caption)
        )

        next(button for button in app.button if button.label == "Limpar").click()
        app.run()

        self.assertFalse(app.exception)
        self.assertEqual(app.text_input[0].value, "")
        self.assertEqual(app.metric[0].value, "1")
        self.assertEqual(app.multiselect[1].value, ["T1"])
        self.assertFalse(any("Resultados operacionais" in item.value for item in app.markdown))
        self.assertTrue(any("Transportadora: T1" in item.value for item in app.caption))

    def test_erp_search_separates_diagnostics_and_warns_for_unsafe_pedidos(self):
        content = self.make_xlsx(
            pd.DataFrame(
                [
                    ["R-OP", "A", "T1", "2025-01-07", "", 1, 10, "P-OP"],
                    ["R-DIAG", "B", "T2", None, "", 2, 20, "P-DIAG"],
                    ["R-UNSAFE-P", "C", "T3", "2025-01-08", "", 3, 30, 1234567890123456],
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
        app.file_uploader[0].set_value(("busca-erp-sintetica.xlsx", content, XLSX_MIME))
        app.run()
        self.assertFalse(app.exception)
        self.assertEqual(app.metric[0].value, "2")

        app.radio[0].set_value("Pedido")
        app.text_input[0].set_value("P-DIAG")
        next(button for button in app.button if button.label == "Buscar").click()
        app.run()

        self.assertFalse(app.exception)
        self.assertTrue(
            any(
                "Resultados diagnósticos ERP — fora do monitoramento" in item.value
                for item in app.markdown
            )
        )
        self.assertFalse(any("Resultados operacionais" in item.value for item in app.markdown))
        self.assertEqual(app.metric[0].value, "2")

        app.text_input[0].set_value("1234567890123456")
        next(button for button in app.button if button.label == "Buscar").click()
        app.run()

        self.assertFalse(app.exception)
        warning_text = " ".join(item.value for item in app.warning)
        self.assertIn("busca por Pedido pode estar incompleta", warning_text)
        self.assertIn("1 pedido(s) ERP não são pesquisáveis", warning_text)
        self.assertTrue(
            any("Nenhuma correspondência confiável" in item.value for item in app.info)
        )
        self.assertEqual(app.metric[0].value, "2")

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
        app.selectbox[0].select("Formato canônico")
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
            app = AppTest.from_file(str(app_path), default_timeout=APP_TIMEOUT_SECONDS).run()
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
