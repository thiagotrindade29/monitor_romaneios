import unittest
from datetime import datetime
from io import BytesIO
from pathlib import Path

import pandas as pd

from data_loader import (
    REQUIRED,
    ensure_xlsx_bytes,
    load_xlsx,
    read_xlsx_preserving_headers,
    read_xlsx_preserving_headers_with_row_numbers,
)


class DataLoaderTests(unittest.TestCase):
    def make_xlsx(self, frame):
        output = BytesIO()
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            frame.to_excel(writer, index=False)
        return output.getvalue()

    def test_loads_xlsx_and_trims_header_whitespace(self):
        source = pd.DataFrame(
            [["R1", "Cliente A", "T1", "2025-01-07", "", 4, 40, "P1"]],
            columns=[
                " Romaneio ", " Cliente ", " Transportadora ", " Faturamento ",
                " Expedido ", " Qtde [KG] ", " Valor [R$] ", " Pedido ",
            ],
        )

        loaded = load_xlsx(self.make_xlsx(source))

        self.assertEqual(loaded.columns.tolist(), source.columns.str.strip().tolist())
        self.assertEqual(loaded.loc[0, "Romaneio"], "R1")
        self.assertEqual(loaded.loc[0, "Qtde [KG]"], 4)

    def test_each_currently_required_column_is_validated(self):
        columns = [
            "Romaneio", "Cliente", "Transportadora", "Faturamento", "Expedido",
            "Qtde [KG]", "Valor [R$]", "Pedido",
        ]
        row = ["R1", "Cliente A", "Transp 1", "2025-01-07", "", 1, 10, "P1"]

        for missing_column in REQUIRED:
            with self.subTest(missing_column=missing_column):
                remaining_columns = [column for column in columns if column != missing_column]
                remaining_row = [
                    value for column, value in zip(columns, row) if column != missing_column
                ]
                with self.assertRaisesRegex(ValueError, missing_column):
                    load_xlsx(self.make_xlsx(pd.DataFrame([remaining_row], columns=remaining_columns)))

    def test_empty_workbook_keeps_current_missing_columns_error(self):
        empty_workbook = self.make_xlsx(pd.DataFrame())

        with self.assertRaisesRegex(
            ValueError,
            "Colunas obrigatórias ausentes: " + ", ".join(REQUIRED),
        ):
            load_xlsx(empty_workbook)

    def test_invalid_xlsx_keeps_pandas_value_error(self):
        with self.assertRaises(ValueError):
            load_xlsx(b"not an xlsx workbook")

    def test_erp_reader_preserves_physical_rows_across_blank_rows_and_legacy_contract(self):
        from openpyxl import Workbook

        workbook = Workbook()
        worksheet = workbook.active
        worksheet.append(
            ["Romaneio", "Cliente", "Transportadora", "Financeiro", "Expedicao", "Qtde [KG]", "Valor [R$]", "Pedido"]
        )
        worksheet.append(["R1", "A", "T1", None, "", 1, 10, "P1"])
        worksheet.append([None] * 8)
        worksheet.append(["R2", "B", "T2", "data inválida sintética", "", 2, 20, "P2"])
        output = BytesIO()
        workbook.save(output)

        raw, source_rows = read_xlsx_preserving_headers_with_row_numbers(
            output.getvalue()
        )
        legacy_raw = read_xlsx_preserving_headers(output.getvalue())

        self.assertEqual(source_rows, [2, 4])
        self.assertEqual(raw["Romaneio"].tolist(), ["R1", "R2"])
        pd.testing.assert_frame_equal(raw, legacy_raw)



class LegacyXlsConversionTests(unittest.TestCase):
    fixture = Path(__file__).resolve().parent / "fixtures" / "erp_sintetico.xls"

    def test_xlsx_bytes_pass_through_unchanged(self):
        output = BytesIO()
        pd.DataFrame({"A": [1]}).to_excel(output, index=False)
        content = output.getvalue()
        self.assertIs(ensure_xlsx_bytes(content), content)

    def test_xls_keeps_headers_dates_numbers_and_zero_masked_ids(self):
        converted = ensure_xlsx_bytes(self.fixture.read_bytes())
        self.assertTrue(converted.startswith(b"PK"))

        raw = read_xlsx_preserving_headers(converted)

        self.assertEqual(raw.columns.tolist(), [
            "Romaneio", "Cliente", "Transportadora", "Financeiro",
            "Expedicao", "Qtde [KG]", "Valor [R$]", "Pedido",
        ])
        self.assertEqual(raw["Romaneio"].tolist(), ["000123", "000124"])
        self.assertEqual(raw.loc[0, "Financeiro"], datetime(2025, 1, 6, 8, 0))
        self.assertEqual(raw.loc[0, "Qtde [KG]"], 150.5)
        self.assertEqual(raw.loc[1, "Valor [R$]"], 500)

    def test_html_disguised_as_xls_is_rejected_with_guidance(self):
        html = b"<html><body><table><tr><td>Romaneio</td></tr></table></body></html>"
        with self.assertRaisesRegex(ValueError, "HTML"):
            ensure_xlsx_bytes(html)

    def test_unknown_format_is_rejected(self):
        with self.assertRaisesRegex(ValueError, "não reconhecido"):
            ensure_xlsx_bytes(b"Romaneio;Cliente;1;A")


if __name__ == "__main__":
    unittest.main()
