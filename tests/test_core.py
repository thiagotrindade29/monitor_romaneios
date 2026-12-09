import unittest
from datetime import date
from io import BytesIO

import pandas as pd

from core import (
    build_report_xlsx,
    clean_text,
    count_by_status,
    process_file,
    process_dataframe,
    process_dataframe_with_relations,
    summarize_by_carrier,
    truthy_status,
)


class CoreTests(unittest.TestCase):
    def make_xlsx(self, rows, columns=None):
        if columns is None:
            columns = [
                "Romaneio", "Cliente", "Transportadora", "Faturamento", "Expedido",
                "Qtde [KG]", "Valor [R$]", "Pedido",
            ]
        source = pd.DataFrame(
            rows,
            columns=columns,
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
        days = pending.set_index("Romaneio")["Dias"].to_dict()
        self.assertEqual(days, {"R-C": 3, "R-A": 2, "R-N": 1})
        self.assertEqual(pending.set_index("Romaneio").loc["R-C", "Quantidade_KG"], 10)
        self.assertIn("Faturamento", raw.columns)

    def test_romaneio_with_multiple_rows_is_not_pending_if_any_row_is_expedited(self):
        pending, _ = process_file(
            self.make_xlsx(
                [
                    ["R-M", "Cliente A", "Transp 1", "2025-01-07", "", 10, 100, "P1"],
                    ["R-M", "Cliente A", "Transp 1", "2025-01-08", "OK", 5, 50, "P2"],
                    ["R-P", "Cliente B", "Transp 2", "2025-01-09", "", 2, 20, "P3"],
                ]
            ),
            date(2025, 1, 10),
        )

        self.assertEqual(pending["Romaneio"].tolist(), ["R-P"])

    def test_identifier_relations_follow_pending_rows_and_deduplicate_pairs(self):
        raw = pd.DataFrame(
            [
                ["R-A", "A", "T1", "2025-01-07", "", 1, 10, "P-1"],
                ["R-A", "A", "T1", "2025-01-08", "", 2, 20, "P-1"],
                ["R-A", "A", "T1", "2025-01-08", "", 3, 30, "P-2"],
                ["R-B", "B", "T1", "2025-01-09", "", 4, 40, "P-1"],
                ["R-SHIPPED", "C", "T1", "2025-01-07", "OK", 5, 50, "P-3"],
                ["R-INVALID-DATE", "D", "T1", None, "", 6, 60, "P-4"],
            ],
            columns=[
                "Romaneio", "Cliente", "Transportadora", "Faturamento", "Expedido",
                "Qtde [KG]", "Valor [R$]", "Pedido",
            ],
        )

        pending, returned_raw, links = process_dataframe_with_relations(
            raw, date(2025, 1, 10)
        )

        self.assertEqual(set(pending["Romaneio"]), {"R-A", "R-B"})
        self.assertEqual(
            list(links.itertuples(index=False, name=None)),
            [
                ("R-A", "P-1", True),
                ("R-A", "P-2", True),
                ("R-B", "P-1", True),
            ],
        )
        pd.testing.assert_frame_equal(returned_raw, raw)

    def test_identifier_relations_preserve_existing_text_and_numeric_rendering(self):
        raw = pd.DataFrame(
            [
                ["R1", "A", "T1", "2025-01-08", "", 1, 10, "0012"],
                ["R1", "A", "T1", "2025-01-08", "", 1, 10, 12],
                ["R1", "A", "T1", "2025-01-08", "", 1, 10, 12.0],
                ["R1", "A", "T1", "2025-01-08", "", 1, 10, "12"],
            ],
            columns=[
                "Romaneio", "Cliente", "Transportadora", "Faturamento", "Expedido",
                "Qtde [KG]", "Valor [R$]", "Pedido",
            ],
        )

        _, _, links = process_dataframe_with_relations(raw, date(2025, 1, 10))

        self.assertEqual(links["Pedido"].tolist(), ["0012", "12", "12.0"])

    def test_identifier_relation_deduplicates_pair_and_preserves_searchable_source(self):
        raw = pd.DataFrame(
            [
                ["R1", "A", "T1", "2025-01-08", "", 1, 10, "P1"],
                ["R1", "A", "T1", "2025-01-08", "", 1, 10, "P1"],
            ],
            columns=[
                "Romaneio", "Cliente", "Transportadora", "Faturamento", "Expedido",
                "Qtde [KG]", "Valor [R$]", "Pedido",
            ],
        )

        _, _, links = process_dataframe_with_relations(
            raw,
            date(2025, 1, 10),
            searchable_order_mask=[False, True],
        )

        self.assertEqual(
            links.to_dict("records"),
            [{"Romaneio": "R1", "Pedido": "P1", "PedidoPesquisavel": True}],
        )

    def test_extended_processing_preserves_public_dataframe_contract(self):
        raw = pd.DataFrame(
            [["R1", "A", "T1", "2025-01-08", "", 1, 10, "P1"]],
            columns=[
                "Romaneio", "Cliente", "Transportadora", "Faturamento", "Expedido",
                "Qtde [KG]", "Valor [R$]", "Pedido",
            ],
        )

        public_result = process_dataframe(raw, date(2025, 1, 10))
        extended_result = process_dataframe_with_relations(raw, date(2025, 1, 10))

        self.assertEqual(len(public_result), 2)
        pd.testing.assert_frame_equal(public_result[0], extended_result[0])
        pd.testing.assert_frame_equal(public_result[1], extended_result[1])

    def test_no_valid_reference_dates_returns_empty_pending_contract(self):
        raw = pd.DataFrame(
            [["R1", "Cliente A", "Transp 1", None, "", 1, 10, "P1"]],
            columns=[
                "Romaneio", "Cliente", "Transportadora", "Faturamento", "Expedido",
                "Qtde [KG]", "Valor [R$]", "Pedido",
            ],
        )

        pending, returned_raw = process_dataframe(raw, date(2025, 1, 10))

        self.assertTrue(pending.empty)
        self.assertEqual(
            pending.columns.tolist(),
            [
                "Romaneio", "Cliente", "Transportadora", "Quantidade_KG", "Valor",
                "Liberacao", "Expedido", "Pedidos", "Dias", "Status",
            ],
        )
        pd.testing.assert_frame_equal(returned_raw, raw)

    def test_empty_date_result_still_requires_processing_columns(self):
        raw = pd.DataFrame(
            [["R1", "Cliente A", "Transp 1", None, "", 1, 10]],
            columns=[
                "Romaneio", "Cliente", "Transportadora", "Faturamento", "Expedido",
                "Qtde [KG]", "Valor [R$]",
            ],
        )

        with self.assertRaises(KeyError):
            process_dataframe(raw, date(2025, 1, 10))

    def test_processing_columns_not_in_explicit_validation_raise_key_error(self):
        columns = [
            "Romaneio", "Cliente", "Transportadora", "Faturamento", "Expedido",
            "Qtde [KG]", "Valor [R$]", "Pedido",
        ]
        row = ["R1", "Cliente A", "Transp 1", "2025-01-07", "", 1, 10, "P1"]

        for unvalidated_column in columns[5:]:
            with self.subTest(unvalidated_column=unvalidated_column):
                remaining_columns = [column for column in columns if column != unvalidated_column]
                remaining_row = [value for column, value in zip(columns, row) if column != unvalidated_column]
                with self.assertRaises(KeyError):
                    process_dataframe(
                        pd.DataFrame([remaining_row], columns=remaining_columns),
                        date(2025, 1, 10),
                    )

    def test_process_file_remains_a_compatibility_facade(self):
        file_bytes = self.make_xlsx(
            [["R1", "Cliente A", "Transp 1", "2025-01-07", "", 1, 10, "P1"]]
        )
        raw = pd.read_excel(BytesIO(file_bytes))

        direct_result = process_dataframe(raw, date(2025, 1, 10))
        compatibility_result = process_file(file_bytes, date(2025, 1, 10))

        pd.testing.assert_frame_equal(compatibility_result[0], direct_result[0])
        pd.testing.assert_frame_equal(compatibility_result[1], direct_result[1])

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

    def test_carrier_summary_tie_break_by_kg_descending(self):
        """Same Criticos → higher Kg comes first, even when its name sorts last."""
        pending = pd.DataFrame(
            [
                {"Romaneio": "R1", "Transportadora": "A_LEVE", "Quantidade_KG": 5, "Status": "CRÍTICO"},
                {"Romaneio": "R2", "Transportadora": "Z_PESADA", "Quantidade_KG": 10, "Status": "CRÍTICO"},
            ]
        )
        summary = summarize_by_carrier(pending)
        self.assertEqual(summary["Transportadora"].tolist(), ["Z_PESADA", "A_LEVE"])

    def test_carrier_summary_tie_break_by_name_alphabetical(self):
        """Same Criticos and same Kg → alphabetical by Transportadora (documents the order;
        groupby already yields carriers alphabetically)."""
        pending = pd.DataFrame(
            [
                {"Romaneio": "R1", "Transportadora": "ZEBRA", "Quantidade_KG": 5, "Status": "CRÍTICO"},
                {"Romaneio": "R2", "Transportadora": "ALFA", "Quantidade_KG": 5, "Status": "CRÍTICO"},
            ]
        )
        summary = summarize_by_carrier(pending)
        self.assertEqual(summary.iloc[0]["Transportadora"], "ALFA")
        self.assertEqual(summary.iloc[1]["Transportadora"], "ZEBRA")

    def test_status_counts_are_derived_from_filtered_rows(self):
        view = pd.DataFrame(
            {"Status": ["CRÍTICO", "NORMAL", "CRÍTICO"]}
        )
        self.assertEqual(
            count_by_status(view), {"CRÍTICO": 2, "ATENÇÃO": 0, "NORMAL": 1}
        )

    def test_report_compatibility_facade_returns_expected_workbook(self):
        pending = pd.DataFrame(
            [
                {"Romaneio": "R1", "Cliente": "A", "Transportadora": "T1", "Quantidade_KG": 5, "Valor": 20, "Liberacao": "01/05/2025 08:00", "Dias": 3, "Status": "CRÍTICO", "Pedidos": "P1"},
            ]
        )
        report_bytes = build_report_xlsx(pending, pending)

        with pd.ExcelFile(BytesIO(report_bytes)) as report:
            self.assertEqual(
                report.sheet_names,
                ["Pendentes filtrados", "Resumo filtrado", "Todos pendentes", "Resumo todos"],
            )
            self.assertEqual(
                pd.read_excel(report, sheet_name="Pendentes filtrados")["Romaneio"].tolist(),
                ["R1"],
            )

    def test_truthy_status_treats_na_and_pendente_as_not_expedited(self):
        """N/A, na, and pendente (case-insensitive) should be treated as not expedited."""
        self.assertFalse(truthy_status("N/A"))
        self.assertFalse(truthy_status("n/a"))
        self.assertFalse(truthy_status("Na"))
        self.assertFalse(truthy_status("NA"))
        self.assertFalse(truthy_status("na"))
        self.assertFalse(truthy_status("Pendente"))
        self.assertFalse(truthy_status("pendente"))
        self.assertFalse(truthy_status("PENDENTE"))
        # Existing values should still work
        self.assertFalse(truthy_status("não"))
        self.assertFalse(truthy_status("nao"))
        self.assertFalse(truthy_status("-"))
        self.assertFalse(truthy_status("0"))
        self.assertFalse(truthy_status("false"))
        # Positive cases remain true
        self.assertTrue(truthy_status("sim"))
        self.assertTrue(truthy_status("OK"))
        self.assertTrue(truthy_status("EXPEDIDO"))
        self.assertTrue(truthy_status("1"))

    def test_romaneio_with_expedido_pendente_remains_pending(self):
        """A romaneio with Expedido='pendente' should remain in the pending list."""
        raw = pd.DataFrame(
            [
                ["R-PENDENTE", "Cliente A", "Transp 1", "2025-01-07", "pendente", 10, 100, "P1"],
                ["R-OK", "Cliente B", "Transp 2", "2025-01-08", "OK", 5, 50, "P2"],
            ],
            columns=[
                "Romaneio", "Cliente", "Transportadora", "Faturamento", "Expedido",
                "Qtde [KG]", "Valor [R$]", "Pedido",
            ],
        )

        pending, _ = process_dataframe(raw, date(2025, 1, 10))

        self.assertEqual(set(pending["Romaneio"]), {"R-PENDENTE"})
        self.assertEqual(pending["Romaneio"].tolist(), ["R-PENDENTE"])

    def test_romaneio_with_expedido_na_remains_pending(self):
        """A romaneio with Expedido='N/A' should remain in the pending list."""
        raw = pd.DataFrame(
            [
                ["R-NA", "Cliente A", "Transp 1", "2025-01-07", "N/A", 10, 100, "P1"],
                ["R-OK", "Cliente B", "Transp 2", "2025-01-08", "OK", 5, 50, "P2"],
            ],
            columns=[
                "Romaneio", "Cliente", "Transportadora", "Faturamento", "Expedido",
                "Qtde [KG]", "Valor [R$]", "Pedido",
            ],
        )

        pending, _ = process_dataframe(raw, date(2025, 1, 10))

        self.assertEqual(set(pending["Romaneio"]), {"R-NA"})
        self.assertEqual(pending["Romaneio"].tolist(), ["R-NA"])


class ThresholdTests(unittest.TestCase):
    def test_default_thresholds_match_original_rule(self):
        from core import classify_days
        self.assertEqual([classify_days(d) for d in (0, 1, 2, 3, 40)],
                         ["NORMAL", "NORMAL", "ATENÇÃO", "CRÍTICO", "CRÍTICO"])

    def test_apply_thresholds_reclassifies_copy(self):
        from core import apply_thresholds
        pending = pd.DataFrame({"Dias": [1, 5, 9], "Status": ["NORMAL", "CRÍTICO", "CRÍTICO"]})
        result = apply_thresholds(pending, attention_from=5, critical_from=8)
        self.assertEqual(result["Status"].tolist(), ["NORMAL", "ATENÇÃO", "CRÍTICO"])
        self.assertEqual(pending["Status"].tolist(), ["NORMAL", "CRÍTICO", "CRÍTICO"])

    def test_apply_thresholds_rejects_inverted_limits(self):
        from core import apply_thresholds
        with self.assertRaises(ValueError):
            apply_thresholds(pd.DataFrame({"Dias": [1]}), attention_from=5, critical_from=5)

    def test_apply_thresholds_rejects_negative_attention_from(self):
        from core import apply_thresholds
        with self.assertRaises(ValueError) as cm:
            apply_thresholds(pd.DataFrame({"Dias": [1]}), attention_from=-1, critical_from=5)
        self.assertEqual(str(cm.exception), "O prazo de ATENÇÃO não pode ser negativo.")

    def test_apply_thresholds_accepts_zero_attention_from(self):
        from core import apply_thresholds
        pending = pd.DataFrame({"Dias": [0, 1, 2], "Status": ["NORMAL", "NORMAL", "NORMAL"]})
        result = apply_thresholds(pending, attention_from=0, critical_from=2)
        self.assertEqual(result["Status"].tolist(), ["ATENÇÃO", "ATENÇÃO", "CRÍTICO"])


if __name__ == "__main__":
    unittest.main()
