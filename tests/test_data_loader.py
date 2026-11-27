import unittest
from io import BytesIO

import pandas as pd

from data_loader import REQUIRED, load_xlsx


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


if __name__ == "__main__":
    unittest.main()
