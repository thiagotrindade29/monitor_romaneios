import unittest
from datetime import datetime
from io import BytesIO

import pandas as pd
from openpyxl import Workbook

from data_loader import read_xlsx_preserving_headers
from erp_adapter import ERPAdapterError, MONITORING_DATE_COLUMN, adapt_erp_export


class ERPAdapterTests(unittest.TestCase):
    def make_source(self):
        return pd.DataFrame(
            {
                " Romaneio ": [1001.0, " 0002 "],
                "Cliente": ["Cliente sintético A", "Cliente sintético B"],
                "Transportadora": ["Transp A", "Transp B"],
                "Financeiro": [pd.Timestamp("2025-01-08"), "09/01/2025"],
                "Expedicao": ["", "OK"],
                "Qtde [KG]": ["5.5", 2],
                "Valor [R$]": ["10.25", 20],
                "Pedido": [42.0, " 0007 "],
                "Lista": [pd.Timestamp("2025-01-01")] * 2,
                "Faturamento": ["data inválida", None],
                "Observacao extra": ["ignorar", "ignorar"],
            }
        )

    def make_xlsx(self, frame):
        output = BytesIO()
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            frame.to_excel(writer, index=False)
        return output.getvalue()

    def test_exact_mapping_preserves_unvalidated_expedicao_without_using_it(self):
        result = adapt_erp_export(self.make_source())

        self.assertEqual(
            result.data.columns.tolist(),
            [
                "Romaneio", "Cliente", "Transportadora", MONITORING_DATE_COLUMN,
                "Qtde [KG]", "Valor [R$]", "Pedido", "Expedicao_ERP", "Expedido",
            ],
        )
        self.assertEqual(result.data["Romaneio"].tolist(), ["1001", "0002"])
        self.assertEqual(result.data["Pedido"].tolist(), ["42", "0007"])
        self.assertEqual(result.data["Expedicao_ERP"].tolist(), ["", "OK"])
        self.assertEqual(result.data["Expedido"].tolist(), ["", ""])
        self.assertTrue(result.diagnostics.expedicao_unvalidated)
        self.assertEqual(result.diagnostics.numeric_identifier_cells, 2)
        self.assertEqual(result.diagnostics.text_identifier_cells, 2)
        self.assertNotIn("Faturamento", result.data.columns)
        self.assertNotIn("Lista", result.data.columns)

    def test_existing_expedido_is_used_only_when_expedicao_is_absent(self):
        source = self.make_source().drop(columns="Expedicao")
        source["Expedido"] = ["", "OK"]

        result = adapt_erp_export(source)

        self.assertEqual(result.data["Expedido"].tolist(), ["", "OK"])
        self.assertFalse(result.diagnostics.expedicao_unvalidated)

    def test_both_dispatch_columns_are_rejected_as_a_semantic_collision(self):
        source = self.make_source().assign(Expedido=["", ""])

        with self.assertRaisesRegex(ERPAdapterError, "Colisão.*Expedicao.*Expedido"):
            adapt_erp_export(source)

    def test_missing_dispatch_columns_are_rejected(self):
        source = self.make_source().drop(columns="Expedicao")

        with self.assertRaisesRegex(ERPAdapterError, "Expedido"):
            adapt_erp_export(source)

    def test_duplicate_headers_after_trimming_are_rejected(self):
        source = self.make_source()
        headers = source.columns.tolist()
        headers[0], headers[1] = "Romaneio", " Romaneio "
        source.columns = headers

        with self.assertRaisesRegex(ERPAdapterError, "duplicados"):
            adapt_erp_export(source)

    def test_blank_headers_are_rejected(self):
        source = self.make_source()
        headers = source.columns.tolist()
        headers[-1] = "  "
        source.columns = headers

        with self.assertRaisesRegex(ERPAdapterError, "Cabeçalho vazio"):
            adapt_erp_export(source)

    def test_date_diagnostics_count_valid_missing_invalid_and_ambiguous(self):
        source = self.make_source().iloc[:1].copy()
        source.loc[0, "Financeiro"] = pd.Timestamp("2025-01-08")
        second = source.iloc[0].copy()
        third = source.iloc[0].copy()
        fourth = source.iloc[0].copy()
        fifth = source.iloc[0].copy()
        second["Financeiro"] = None
        third["Financeiro"] = "texto de data inválido sintético"
        fourth["Financeiro"] = "01-02-2025"
        fifth["Financeiro"] = "01/02/25"
        source = pd.DataFrame([source.iloc[0], second, third, fourth, fifth])

        result = adapt_erp_export(source)
        diagnostics = result.diagnostics

        self.assertEqual(diagnostics.rows_received, 5)
        self.assertEqual(diagnostics.valid_monitoring_dates, 1)
        self.assertEqual(diagnostics.missing_monitoring_dates, 1)
        self.assertEqual(diagnostics.invalid_monitoring_dates, 3)
        self.assertEqual(diagnostics.ambiguous_monitoring_dates, 2)
        self.assertTrue(result.data[MONITORING_DATE_COLUMN].isna().iloc[1:].all())

    def test_unmonitored_queue_uses_existing_date_statuses_and_source_rows(self):
        source = pd.DataFrame(
            [
                ["R-MISSING", "A", "T1", None, "", 1, 10, "P1", "2025-01-08", "2025-01-01"],
                ["R-INVALID", "B", "T1", "x" * 180, "", 1, 10, "P2", "2025-01-08", "2025-01-01"],
                ["R-AMBIG", "C", "T1", "01-02-2025", "", 1, 10, "P3", "2025-01-08", "2025-01-01"],
                ["R-VALID", "D", "T1", "2025-01-08", "", 1, 10, "P4", "2025-01-08", "2025-01-01"],
            ],
            columns=[
                "Romaneio", "Cliente", "Transportadora", "Financeiro", "Expedicao",
                "Qtde [KG]", "Valor [R$]", "Pedido", "Faturamento", "Lista",
            ],
        )

        result = adapt_erp_export(source, source_row_numbers=[2, 4, 5, 6])

        queue = result.unmonitored_records
        self.assertEqual(queue["source_row"].tolist(), [2, 4, 5])
        self.assertEqual(
            queue["romaneio"].tolist(), ["R-MISSING", "R-INVALID", "R-AMBIG"]
        )
        self.assertEqual(queue["pedido"].tolist(), ["P1", "P2", "P3"])
        self.assertEqual(
            queue["date_status"].tolist(), ["missing", "invalid", "ambiguous"]
        )
        self.assertIsNone(queue.loc[0, "financial_original"])
        self.assertEqual(len(queue.loc[1, "financial_original"]), 120)
        self.assertTrue(queue.loc[1, "financial_original"].endswith("..."))
        self.assertEqual(queue.loc[2, "financial_original"], "01-02-2025")
        self.assertEqual(result.diagnostics.missing_monitoring_dates, 1)
        self.assertEqual(result.diagnostics.invalid_monitoring_dates, 2)
        self.assertEqual(result.diagnostics.ambiguous_monitoring_dates, 1)
        self.assertEqual(len(result.data), 4)
        self.assertEqual(result.data[MONITORING_DATE_COLUMN].isna().sum(), 3)

    def test_searchable_pedido_mask_omits_unsafe_values_without_blocking_romaneio(self):
        source = self.make_source().copy()
        source["Pedido"] = ["0007", 1234567890123456]

        result = adapt_erp_export(source)

        self.assertIsNotNone(result.data)
        self.assertEqual(result.searchable_pedido_mask, [True, False])
        self.assertEqual(result.unsearchable_pedido_count, 1)
        self.assertEqual(result.data["Pedido"].tolist(), ["0007", "1234567890123456"])

    def test_diagnostic_queue_includes_only_safe_pedido_identifiers(self):
        source = self.make_source().copy()
        source["Financeiro"] = [None, "data inválida sintética"]
        source["Pedido"] = ["P-SAFE", 1234567890123456]

        result = adapt_erp_export(source, source_row_numbers=[2, 3])

        self.assertEqual(result.unmonitored_records["pedido"].tolist(), ["P-SAFE", None])
        self.assertEqual(result.unsearchable_pedido_count, 1)
        self.assertIsNotNone(result.data)

    def test_unmonitored_queue_never_displays_unsafe_identifier(self):
        source = self.make_source().iloc[:1].copy()
        source.loc[0, " Romaneio "] = 1234567890123456
        source.loc[0, "Financeiro"] = None

        result = adapt_erp_export(source, source_row_numbers=[7])

        self.assertIsNone(result.data)
        self.assertIsNotNone(result.diagnostics.blocked_reason)
        self.assertIsNone(result.unmonitored_records.loc[0, "romaneio"])
        self.assertEqual(result.unmonitored_records.loc[0, "source_row"], 7)

    def test_source_row_count_must_match_adapter_rows(self):
        with self.assertRaisesRegex(ValueError, "quantidade de linhas de origem"):
            adapt_erp_export(self.make_source(), source_row_numbers=[2])

    def test_supported_text_dates_use_documented_day_first_format(self):
        for text, expected in (
            ("25/11/2026", "2026-11-25"),
            ("03/04/2026", "2026-04-03"),
            ("31/12/2026", "2026-12-31"),
            ("13/01/2025 14:30:00", "2025-01-13 14:30:00"),
            ("2026-04-03", "2026-04-03"),
        ):
            with self.subTest(text=text):
                source = self.make_source().iloc[:1].copy()
                source.loc[0, "Financeiro"] = text
                result = adapt_erp_export(source)
                self.assertEqual(
                    result.data.loc[0, MONITORING_DATE_COLUMN], pd.Timestamp(expected)
                )

    def test_native_excel_datetime_and_empty_or_unsupported_dates(self):
        source = self.make_source().iloc[:1].copy()
        source.iat[0, source.columns.get_loc("Financeiro")] = datetime(2026, 4, 3, 9, 15)
        result = adapt_erp_export(source)
        self.assertEqual(
            result.data.loc[0, MONITORING_DATE_COLUMN],
            pd.Timestamp("2026-04-03 09:15:00"),
        )

        source.iat[0, source.columns.get_loc("Financeiro")] = ""
        empty_result = adapt_erp_export(source)
        self.assertEqual(empty_result.diagnostics.missing_monitoring_dates, 1)

        source.iat[0, source.columns.get_loc("Financeiro")] = "04.03.2026"
        unsupported = adapt_erp_export(source)
        self.assertEqual(unsupported.diagnostics.invalid_monitoring_dates, 1)

    def test_blank_and_invalid_numeric_values_are_diagnosed_and_remain_missing(self):
        source = self.make_source()
        source.loc[0, "Qtde [KG]"] = ""
        source.loc[1, "Valor [R$]"] = "texto numérico inválido sintético"

        result = adapt_erp_export(source)

        self.assertEqual(result.diagnostics.missing_numeric_values["Qtde [KG]"], 1)
        self.assertEqual(result.diagnostics.invalid_numeric_values["Valor [R$]"], 1)
        self.assertTrue(pd.isna(result.data.loc[0, "Qtde [KG]"]))
        self.assertTrue(pd.isna(result.data.loc[1, "Valor [R$]"]))
        self.assertNotIn(
            "texto numérico inválido sintético",
            str(result.diagnostics.report_rows()),
        )

    def test_numeric_identifiers_are_not_rounded_and_risks_are_counted(self):
        source = self.make_source().iloc[:1].copy()
        long_text = "123456789012345678901234567890"
        source.iat[0, 0] = long_text
        source["Pedido"] = pd.Series([1234567890123456], dtype="int64")

        result = adapt_erp_export(source)

        self.assertEqual(result.data.loc[0, "Romaneio"], long_text)
        self.assertEqual(result.data.loc[0, "Pedido"], "1234567890123456")
        self.assertEqual(result.diagnostics.numeric_identifier_cells, 1)
        self.assertEqual(result.diagnostics.text_identifier_cells, 1)
        self.assertEqual(result.diagnostics.unsafe_numeric_identifier_cells, 1)

    def test_safe_text_numeric_zero_padded_and_masked_identifiers_are_preserved(self):
        source = self.make_source().iloc[:1].copy()
        source.iat[0, source.columns.get_loc(" Romaneio ")] = "0000123"
        source.loc[0, "Pedido"] = 123456789012345
        result = adapt_erp_export(source)
        self.assertEqual(result.data.loc[0, "Romaneio"], "0000123")
        self.assertEqual(result.data.loc[0, "Pedido"], "123456789012345")
        self.assertEqual(result.diagnostics.unsafe_numeric_identifier_cells, 0)

    def test_unsafe_numeric_romaneio_blocks_operational_data(self):
        for identifier in (1234567890123456, 123.5):
            with self.subTest(identifier=identifier):
                source = self.make_source().iloc[:1].copy()
                source.iat[0, source.columns.get_loc(" Romaneio ")] = identifier
                result = adapt_erp_export(source)
                self.assertIsNone(result.data)
                self.assertIsNotNone(result.diagnostics.blocked_reason)
                self.assertEqual(result.diagnostics.unsafe_numeric_identifier_cells, 1)

    def test_invalid_identifier_object_is_blocked_without_guessing(self):
        source = self.make_source().iloc[:1].copy()
        source.iat[0, source.columns.get_loc(" Romaneio ")] = complex(3, 2)
        result = adapt_erp_export(source)
        self.assertIsNone(result.data)
        self.assertIsNotNone(result.diagnostics.blocked_reason)

    def test_xlsx_loader_preserves_duplicate_headers_for_adapter_validation(self):
        output = self.make_xlsx(pd.DataFrame([["R1", "R2"]], columns=["Romaneio", "Romaneio"]))

        result = read_xlsx_preserving_headers(output)

        self.assertEqual(result.columns.tolist(), ["Romaneio", "Romaneio"])
        with self.assertRaisesRegex(ERPAdapterError, "duplicados"):
            adapt_erp_export(result)

    def test_xlsx_loader_selects_first_sheet_even_if_another_sheet_is_active(self):
        workbook = Workbook()
        first = workbook.active
        first.title = "Primeira"
        first.append(["Romaneio", "Cliente", "Transportadora", "Financeiro", "Expedicao", "Qtde [KG]", "Valor [R$]", "Pedido"])
        first.append(["R1", "A", "T1", datetime(2025, 1, 8), "", 1, 10, "P1"])
        second = workbook.create_sheet("Outra")
        second.append(["Coluna", "Sem contrato"])
        second.append(["valor", "ignorar"])
        workbook.active = 1
        output = BytesIO()
        workbook.save(output)

        loaded = read_xlsx_preserving_headers(output.getvalue())
        adapted = adapt_erp_export(loaded)

        self.assertEqual(adapted.data["Romaneio"].tolist(), ["R1"])

    def test_xlsx_loader_rejects_data_without_a_header(self):
        workbook = Workbook()
        worksheet = workbook.active
        worksheet.append(["Romaneio"])
        worksheet.append(["R1", "unheaded synthetic cell"])
        output = BytesIO()
        workbook.save(output)

        with self.assertRaisesRegex(ValueError, "sem cabeçalho"):
            read_xlsx_preserving_headers(output.getvalue())

    def test_xlsx_loader_preserves_zero_padding_from_simple_number_format(self):
        output = BytesIO()
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            pd.DataFrame(
                [[1001, "A", "T1", "2025-01-08", "", 1, 10, "P1"]],
                columns=["Romaneio", "Cliente", "Transportadora", "Financeiro", "Expedicao", "Qtde [KG]", "Valor [R$]", "Pedido"],
            ).to_excel(writer, index=False)
            writer.sheets["Sheet1"]["A2"].number_format = "000000"

        adapted = adapt_erp_export(read_xlsx_preserving_headers(output.getvalue()))

        self.assertEqual(adapted.data.loc[0, "Romaneio"], "001001")


if __name__ == "__main__":
    unittest.main()
