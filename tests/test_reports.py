import unittest
from io import BytesIO

import pandas as pd

from openpyxl import load_workbook

from reports import (
    REPORT_COLUMNS,
    REPORT_HEADERS,
    ReportSection,
    build_report_xlsx,
    build_scenarios_report,
)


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
        expected_headers = [REPORT_HEADERS[column] for column in REPORT_COLUMNS]
        self.assertEqual(filtered_rows.columns.tolist(), expected_headers)
        self.assertEqual(all_rows["Romaneio"].tolist(), ["R1", "R2"])
        self.assertEqual(all_rows.columns.tolist(), expected_headers)

    def test_report_summaries_preserve_carrier_and_criticality_metrics(self):
        filtered = self.all_pending[self.all_pending["Romaneio"] == "R1"]
        report_bytes = build_report_xlsx(self.all_pending, filtered)

        with pd.ExcelFile(BytesIO(report_bytes)) as report:
            filtered_summary = pd.read_excel(report, sheet_name="Resumo filtrado")
            all_summary = pd.read_excel(report, sheet_name="Resumo todos")

        self.assertEqual(
            filtered_summary[
                ["Transportadora", "Romaneios pendentes", "Quantidade (kg)", "Críticos"]
            ].iloc[0].tolist(),
            ["T1", 1, 5, 1],
        )
        summaries = all_summary.set_index("Transportadora")
        self.assertEqual(
            summaries.loc["T1", ["Romaneios pendentes", "Quantidade (kg)", "Críticos"]].tolist(), [1, 5, 1]
        )
        self.assertEqual(
            summaries.loc["T2", ["Romaneios pendentes", "Quantidade (kg)", "Críticos"]].tolist(), [1, 2, 0]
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

    def test_report_is_formatted_for_direct_use(self):
        workbook = load_workbook(BytesIO(build_report_xlsx(self.all_pending, self.all_pending)))
        sheet = workbook["Todos pendentes"]
        headers = [cell.value for cell in sheet[1]]

        self.assertEqual(sheet.freeze_panes, "A2")
        self.assertEqual(sheet.auto_filter.ref, sheet.dimensions)
        self.assertTrue(sheet["A1"].font.bold)

        release = sheet.cell(row=2, column=headers.index("Data de liberação") + 1)
        self.assertEqual(release.value.strftime("%d/%m/%Y %H:%M"), "01/05/2025 08:00")
        self.assertEqual(release.number_format, "DD/MM/YYYY HH:MM")
        value = sheet.cell(row=2, column=headers.index("Valor (R$)") + 1)
        self.assertEqual(value.number_format, '"R$" #,##0.00')

        status_column = headers.index("Criticidade") + 1
        critical = sheet.cell(row=2, column=status_column)
        normal = sheet.cell(row=3, column=status_column)
        self.assertEqual(critical.fill.fgColor.rgb, "00FEE2E2")
        self.assertEqual(normal.fill.fgColor.rgb, "00DCFCE7")

    def test_scenarios_report_has_overview_and_sheets_per_scenario(self):
        sections = [
            ReportSection("Separação — não confirmados", "Separação",
                          self.all_pending, self.all_pending.iloc[0:1]),
            ReportSection("Confirmados com NF", "Confirmados NF",
                          self.all_pending.iloc[1:2], self.all_pending.iloc[1:2]),
        ]
        report = build_scenarios_report(sections)

        with pd.ExcelFile(BytesIO(report)) as workbook:
            self.assertEqual(workbook.sheet_names, [
                "Resumo geral",
                "Separação - filtrados", "Separação - todos", "Separação - transp.",
                "Confirmados NF - filtrados", "Confirmados NF - todos",
                "Confirmados NF - transp.",
            ])
            overview = pd.read_excel(workbook, sheet_name="Resumo geral")
            filtered = pd.read_excel(workbook, sheet_name="Separação - filtrados")

        self.assertEqual(overview["Romaneios pendentes"].tolist(), [2, 1])
        self.assertEqual(overview["Críticos"].tolist(), [1, 0])
        self.assertEqual(overview["Mais antigo (dias)"].tolist(), [3, 1])
        self.assertEqual(filtered["Romaneio"].tolist(), ["R1"])

    def test_scenarios_report_requires_a_section(self):
        with self.assertRaises(ValueError):
            build_scenarios_report([])


if __name__ == "__main__":
    unittest.main()
