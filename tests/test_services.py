import unittest
from datetime import date
from io import BytesIO

import pandas as pd

from services import (
    ProcessedWorkbook,
    generate_report,
    prepare_dashboard,
    process_workbook,
    process_workbook_with_diagnostics,
    search_records,
)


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

    def test_process_workbook_preserves_canonical_reference_result(self):
        pending, raw = process_workbook(self.make_xlsx(), date(2025, 1, 10))

        self.assertEqual(pending["Romaneio"].tolist(), ["R1"])
        self.assertEqual(pending["Status"].tolist(), ["CRÍTICO"])
        self.assertEqual(pending["Dias"].tolist(), [3])
        self.assertEqual(pending["Liberacao"].tolist(), ["07/01/2025 00:00"])
        self.assertEqual(raw["Romaneio"].tolist(), ["R1"])
        self.assertIn("Faturamento", raw.columns)
        processed = process_workbook_with_diagnostics(
            self.make_xlsx(), date(2025, 1, 10)
        )
        self.assertIsNone(processed.unmonitored_records)
        self.assertEqual(
            list(
                processed.identifier_links[
                    ["Romaneio", "Pedido", "PedidoPesquisavel"]
                ].itertuples(index=False, name=None)
            ),
            [("R1", "P1", True)],
        )

    def make_erp_xlsx(self):
        source = pd.DataFrame(
            [
                ["R-ERP-1", "Cliente A", "T1", "2025-01-01", "2025-01-08", "", "inválida", 5, 50, "P1"],
                ["R-ERP-2", "Cliente B", "T2", "2025-01-01", "2025-01-09", "OK", None, 2, None, "P2"],
            ],
            columns=[
                "Romaneio", "Cliente", "Transportadora", "Lista", "Financeiro",
                "Expedicao", "Faturamento", "Qtde [KG]", "Valor [R$]", "Pedido",
            ],
        )
        output = BytesIO()
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            source.to_excel(writer, index=False)
        return output.getvalue()

    def test_erp_profile_uses_financeiro_for_rb01(self):
        pending, raw = process_workbook(
            self.make_erp_xlsx(), date(2025, 1, 10), profile="erp"
        )

        # Financeiro gives 2 and 1 days. Lista would make both older; Faturamento
        # is intentionally invalid. Expedicao must not remove R-ERP-2.
        self.assertEqual(pending["Romaneio"].tolist(), ["R-ERP-1", "R-ERP-2"])
        self.assertEqual(pending["Dias"].tolist(), [2, 1])
        self.assertEqual(pending["Status"].tolist(), ["ATENÇÃO", "NORMAL"])
        self.assertIn("Financeiro", raw.columns)
        self.assertEqual(raw["Romaneio"].tolist(), ["R-ERP-1", "R-ERP-2"])

    def test_erp_diagnostics_report_unvalidated_dispatch_and_missing_fields(self):
        result = process_workbook_with_diagnostics(
            self.make_erp_xlsx(), date(2025, 1, 10), profile="erp"
        )

        self.assertTrue(result.diagnostics.expedicao_unvalidated)
        self.assertEqual(result.diagnostics.rows_received, 2)
        self.assertEqual(result.diagnostics.valid_monitoring_dates, 2)
        self.assertEqual(result.diagnostics.missing_numeric_values["Valor [R$]"], 1)
        self.assertEqual(len(result.pending), 2)

    def test_erp_service_transports_physical_line_queue_separately_from_pending(self):
        from openpyxl import Workbook

        workbook = Workbook()
        worksheet = workbook.active
        worksheet.append(
            ["Romaneio", "Cliente", "Transportadora", "Financeiro", "Expedicao", "Qtde [KG]", "Valor [R$]", "Pedido"]
        )
        worksheet.append(["R-MISSING", "A", "T1", None, "", 1, 10, "P1"])
        worksheet.append([None] * 8)
        worksheet.append(["R-AMBIG", "A", "T1", "01-02-2025", "", 2, 20, "P2"])
        worksheet.append(["R-VALID", "A", "T1", "2025-01-07", "", 3, 30, "P3"])
        output = BytesIO()
        workbook.save(output)

        result = process_workbook_with_diagnostics(
            output.getvalue(), date(2025, 1, 10), profile="erp"
        )
        dashboard = prepare_dashboard(
            result.pending,
            diagnostics=result.diagnostics,
            row_quality=result.row_quality,
        )

        self.assertEqual(result.unmonitored_records["source_row"].tolist(), [2, 4])
        self.assertEqual(
            result.unmonitored_records["date_status"].tolist(), ["missing", "ambiguous"]
        )
        self.assertEqual(result.pending["Romaneio"].tolist(), ["R-VALID"])
        self.assertEqual(dashboard.view["Romaneio"].tolist(), ["R-VALID"])
        self.assertEqual(
            dashboard.status_counts, {"CRÍTICO": 1, "ATENÇÃO": 0, "NORMAL": 0}
        )
        self.assertNotIn("source_row", result.raw.columns)
        self.assertEqual(result.identifier_links["Pedido"].tolist(), ["P3"])
        diagnostic_match = search_records(
            result, "Pedido", "P2", filtered_pending=dashboard.view
        )
        self.assertTrue(diagnostic_match.operational.empty)
        self.assertEqual(diagnostic_match.diagnostics["pedido"].tolist(), ["P2"])
        self.assertNotIn("Status", diagnostic_match.diagnostics.columns)

    def test_unsafe_erp_romaneio_blocks_processing_and_report(self):
        from services import ERPProcessingBlocked

        source = pd.DataFrame(
            [[1234567890123456, "A", "T1", "2025-01-08", "", 1, 10, "P1"]],
            columns=[
                "Romaneio", "Cliente", "Transportadora", "Financeiro",
                "Expedicao", "Qtde [KG]", "Valor [R$]", "Pedido",
            ],
        )
        output = BytesIO()
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            source.to_excel(writer, index=False)

        result = process_workbook_with_diagnostics(
            output.getvalue(), date(2025, 1, 10), profile="erp"
        )
        self.assertIsNone(result.pending)
        self.assertIsNotNone(result.diagnostics.blocked_reason)
        self.assertIsNone(result.unmonitored_records)
        with self.assertRaises(ERPProcessingBlocked):
            process_workbook(output.getvalue(), date(2025, 1, 10), profile="erp")
        with self.assertRaisesRegex(ERPProcessingBlocked, "bloqueado"):
            generate_report(result.pending, result.pending, result.diagnostics)

    def test_numeric_diagnostics_distinguish_file_pending_and_filtered_scopes(self):
        result = process_workbook_with_diagnostics(
            self.make_erp_xlsx(), date(2025, 1, 10), profile="erp"
        )
        dashboard = prepare_dashboard(
            result.pending,
            carriers=["T1"],
            diagnostics=result.diagnostics,
            row_quality=result.row_quality,
        )
        diagnostics = dashboard.diagnostics
        self.assertEqual(diagnostics.rows_received, 2)
        self.assertEqual(diagnostics.valid_monitoring_dates, 2)
        self.assertEqual(diagnostics.pending_source_rows, 2)
        self.assertEqual(diagnostics.excluded_source_rows, 0)
        self.assertEqual(diagnostics.missing_numeric_values["Valor [R$]"], 1)
        self.assertEqual(diagnostics.pending_missing_numeric_values["Valor [R$]"], 1)
        self.assertEqual(diagnostics.filtered_source_rows, 1)
        self.assertEqual(diagnostics.filtered_missing_numeric_values["Valor [R$]"], 0)

        report_bytes = generate_report(
            result.pending, dashboard.view, diagnostics=diagnostics
        )
        with pd.ExcelFile(BytesIO(report_bytes)) as report:
            diag = pd.read_excel(report, sheet_name="Diagnóstico ERP")
        report_map = diag.set_index("Indicador")["Quantidade"].to_dict()
        self.assertEqual(report_map["Arquivo — Valor [R$]: valores ausentes em linhas com Financeiro válido"], 1)
        self.assertEqual(report_map["Pendentes — Valor [R$]: valores ausentes"], 1)
        self.assertEqual(report_map["Visão filtrada — Valor [R$]: valores ausentes"], 0)

    def test_invalid_and_missing_financeiro_rows_are_counted_and_excluded(self):
        source = pd.DataFrame(
            [
                ["R-OK", "A", "T1", "2025-01-08", "", 1, 10, "P1"],
                ["R-MISSING", "A", "T1", None, "", 1, 10, "P2"],
                ["R-INVALID", "A", "T1", "data inválida sintética", "", 1, 10, "P3"],
            ],
            columns=["Romaneio", "Cliente", "Transportadora", "Financeiro", "Expedicao", "Qtde [KG]", "Valor [R$]", "Pedido"],
        )
        output = BytesIO()
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            source.to_excel(writer, index=False)

        result = process_workbook_with_diagnostics(
            output.getvalue(), date(2025, 1, 10), profile="erp"
        )

        self.assertEqual(result.diagnostics.rows_received, 3)
        self.assertEqual(result.diagnostics.valid_monitoring_dates, 1)
        self.assertEqual(result.diagnostics.missing_monitoring_dates, 1)
        self.assertEqual(result.diagnostics.invalid_monitoring_dates, 1)
        self.assertEqual(result.pending["Romaneio"].tolist(), ["R-OK"])
        dashboard = prepare_dashboard(
            result.pending,
            diagnostics=result.diagnostics,
            row_quality=result.row_quality,
        )
        self.assertEqual(dashboard.diagnostics.pending_source_rows, 1)
        self.assertEqual(dashboard.diagnostics.excluded_source_rows, 2)

    def test_unsupported_workbook_profile_is_rejected(self):
        with self.assertRaisesRegex(ValueError, "Perfil de arquivo"):
            process_workbook(self.make_xlsx(), date(2025, 1, 10), profile="automatic")

    def test_generate_report_delegates_to_existing_xlsx_contract(self):
        pending, _ = process_workbook(self.make_xlsx(), date(2025, 1, 10))
        report_bytes = generate_report(pending, pending)

        with pd.ExcelFile(BytesIO(report_bytes)) as report:
            self.assertEqual(
                report.sheet_names,
                ["Pendentes filtrados", "Resumo filtrado", "Todos pendentes", "Resumo todos"],
            )

    def test_erp_report_includes_import_diagnostics(self):
        result = process_workbook_with_diagnostics(
            self.make_erp_xlsx(), date(2025, 1, 10), profile="erp"
        )
        dashboard = prepare_dashboard(
            result.pending,
            carriers=["T1"],
            diagnostics=result.diagnostics,
            row_quality=result.row_quality,
        )
        report_bytes = generate_report(
            result.pending, dashboard.view, diagnostics=dashboard.diagnostics
        )

        with pd.ExcelFile(BytesIO(report_bytes)) as report:
            self.assertEqual(
                report.sheet_names,
                ["Pendentes filtrados", "Resumo filtrado", "Todos pendentes", "Resumo todos", "Diagnóstico ERP"],
            )
            diagnostics = pd.read_excel(report, sheet_name="Diagnóstico ERP")
            filtered = pd.read_excel(report, sheet_name="Pendentes filtrados")
            complete = pd.read_excel(report, sheet_name="Todos pendentes")
            filtered_summary = pd.read_excel(report, sheet_name="Resumo filtrado")
        diagnostic_map = diagnostics.set_index("Indicador")["Quantidade"].to_dict()
        self.assertEqual(diagnostic_map["Linhas recebidas"], 2)
        self.assertEqual(diagnostic_map["Equivalência Expedicao/Expedido"], "Não validada")
        self.assertEqual(filtered["Romaneio"].tolist(), ["R-ERP-1"])
        self.assertEqual(complete["Romaneio"].tolist(), ["R-ERP-1", "R-ERP-2"])
        self.assertEqual(filtered_summary["Transportadora"].tolist(), ["T1"])
        self.assertEqual(
            diagnostic_map[
                "Visão filtrada — Valor [R$]: valores ausentes"
            ],
            0,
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


class IdentifierSearchTests(unittest.TestCase):
    def setUp(self):
        self.pending = pd.DataFrame(
            [
                ["R1", "A", "T1", 10, 100, "01/05/2025 08:00", 5, "CRÍTICO", "P-1, P-10"],
                ["R2", "B", "T2", 5, 50, "02/05/2025 08:00", 4, "CRÍTICO", "P-1"],
                ["R3", "C", "T1", 2, 20, "03/05/2025 08:00", 3, "CRÍTICO", "P-10"],
                ["R12", "D", "T3", 1, 10, "04/05/2025 08:00", 2, "ATENÇÃO", "12"],
                ["R0012", "E", "T3", 1, 10, "05/05/2025 08:00", 1, "NORMAL", "0012"],
            ],
            columns=[
                "Romaneio", "Cliente", "Transportadora", "Quantidade_KG", "Valor",
                "Liberacao", "Dias", "Status", "Pedidos",
            ],
        )
        self.links = pd.DataFrame(
            [
                ["R1", "P-1", True],
                ["R1", "P-1", True],
                ["R1", "P-10", True],
                ["R2", "P-1", True],
                ["R3", "P-10", True],
                ["R12", "12", True],
                ["R0012", "0012", True],
                ["R1", "1234567890123456", False],
            ],
            columns=["Romaneio", "Pedido", "PedidoPesquisavel"],
        )
        self.queue = pd.DataFrame(
            [[8, "R-DIAG", "P-DIAG", "missing", "Financeiro ausente", None]],
            columns=[
                "source_row", "romaneio", "pedido", "date_status", "reason",
                "financial_original",
            ],
        )
        self.processed = ProcessedWorkbook(
            pending=self.pending,
            raw=pd.DataFrame(),
            unmonitored_records=self.queue,
            identifier_links=self.links,
            unsearchable_pedido_count=1,
        )

    def test_exact_pedido_search_returns_distinct_romaneios_and_out_of_filter_flag(self):
        filtered = self.pending[self.pending["Romaneio"].eq("R1")].copy()
        filtered_before = filtered.copy(deep=True)
        pending_before = self.pending.copy(deep=True)

        result = search_records(self.processed, "Pedido", " P-1 ", filtered)

        self.assertEqual(result.operational["Romaneio"].tolist(), ["R1", "R2"])
        self.assertEqual(
            result.operational["Fora dos filtros ativos"].tolist(), [False, True]
        )
        self.assertEqual(
            result.operational["Pedido localizado"].tolist(), ["P-1", "P-1"]
        )
        self.assertEqual(result.unsearchable_pedido_count, 1)
        pd.testing.assert_frame_equal(filtered, filtered_before)
        pd.testing.assert_frame_equal(self.pending, pending_before)

    def test_search_is_exact_case_sensitive_and_preserves_leading_zeroes(self):
        filtered = self.pending.iloc[0:0]

        exact = search_records(self.processed, "Pedido", "P-1", filtered)
        case_mismatch = search_records(self.processed, "Pedido", "p-1", filtered)
        zero_padded = search_records(self.processed, "Pedido", "0012", filtered)
        unpadded = search_records(self.processed, "Pedido", "12", filtered)

        self.assertEqual(exact.operational["Romaneio"].tolist(), ["R1", "R2"])
        self.assertNotIn("R3", exact.operational["Romaneio"].tolist())
        self.assertTrue(case_mismatch.operational.empty)
        self.assertEqual(zero_padded.operational["Romaneio"].tolist(), ["R0012"])
        self.assertEqual(unpadded.operational["Romaneio"].tolist(), ["R12"])

    def test_romaneio_search_is_exact_and_trimmed(self):
        result = search_records(
            self.processed, "Romaneio", " R2 ", filtered_pending=self.pending
        )
        partial = search_records(
            self.processed, "Romaneio", "R", filtered_pending=self.pending
        )

        self.assertEqual(result.operational["Romaneio"].tolist(), ["R2"])
        self.assertFalse(result.operational.iloc[0]["Fora dos filtros ativos"])
        self.assertTrue(partial.operational.empty)

    def test_blank_or_unknown_search_values_do_not_produce_matches(self):
        blank = search_records(
            self.processed, "Pedido", "   ", filtered_pending=self.pending
        )
        missing = search_records(
            self.processed, "Pedido", "NOT-FOUND", filtered_pending=self.pending
        )

        self.assertTrue(blank.operational.empty)
        self.assertTrue(blank.diagnostics.empty)
        self.assertTrue(missing.operational.empty)
        self.assertTrue(missing.diagnostics.empty)

    def test_diagnostic_matches_are_separate_from_operation_and_have_no_criticality(self):
        result = search_records(
            self.processed, "Pedido", "P-DIAG", filtered_pending=self.pending
        )

        self.assertTrue(result.operational.empty)
        self.assertEqual(result.diagnostics["source_row"].tolist(), [8])
        self.assertEqual(result.diagnostics["date_status"].tolist(), ["missing"])
        self.assertNotIn("Status", result.diagnostics.columns)
        self.assertNotIn("Dias", result.diagnostics.columns)

    def test_unsafe_order_is_not_a_match_and_blocked_workbook_cannot_be_searched(self):
        unsafe = search_records(
            self.processed,
            "Pedido",
            "1234567890123456",
            filtered_pending=self.pending,
        )
        blocked = ProcessedWorkbook(pending=None, raw=pd.DataFrame())

        self.assertTrue(unsafe.operational.empty)
        self.assertEqual(unsafe.unsearchable_pedido_count, 1)
        with self.assertRaisesRegex(ValueError, "bloqueado"):
            search_records(blocked, "Romaneio", "R1", filtered_pending=self.pending)

    def test_search_handles_ten_thousand_synthetic_links(self):
        count = 10_000
        pending = pd.DataFrame(
            {
                "Romaneio": [f"R-{i}" for i in range(count)],
                "Cliente": ["A"] * count,
                "Transportadora": ["T1"] * count,
                "Quantidade_KG": [1] * count,
                "Valor": [1] * count,
                "Liberacao": ["01/05/2025 08:00"] * count,
                "Dias": [1] * count,
                "Status": ["NORMAL"] * count,
                "Pedidos": [""] * count,
            }
        )
        links = pd.DataFrame(
            {
                "Romaneio": pending["Romaneio"],
                "Pedido": [f"P-{i}" for i in range(count)],
                "PedidoPesquisavel": [True] * count,
            }
        )
        processed = ProcessedWorkbook(
            pending=pending,
            raw=pd.DataFrame(),
            identifier_links=links,
        )

        result = search_records(
            processed, "Pedido", "P-9999", filtered_pending=pending
        )

        self.assertEqual(result.operational["Romaneio"].tolist(), ["R-9999"])
        self.assertEqual(len(result.operational), 1)



class ProfileDetectionTests(unittest.TestCase):
    def make_xlsx(self, columns):
        output = BytesIO()
        pd.DataFrame(columns=columns).to_excel(output, index=False)
        return output.getvalue()

    def test_financeiro_column_selects_erp_profile(self):
        from services import detect_profile
        content = self.make_xlsx(["Romaneio", "Cliente", "Financeiro"])
        self.assertEqual(detect_profile(content), "erp")

    def test_separation_list_selects_canonical_profile(self):
        from services import detect_profile
        content = self.make_xlsx(
            ["Responsável", "Pedido", "Romaneio", "Nota fiscal", "Faturamento", "Expedido"]
        )
        self.assertEqual(detect_profile(content), "canonical")


if __name__ == "__main__":
    unittest.main()
