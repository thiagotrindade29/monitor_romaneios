from datetime import date

import pandas as pd
import streamlit as st

from services import (
    generate_report,
    prepare_dashboard,
    process_workbook_with_diagnostics,
)


st.set_page_config(page_title="Monitor de Romaneios", page_icon="📦", layout="wide")

# Change this token when the cached ProcessedWorkbook contract changes. The
# Streamlit cache hashes this function and its arguments, not service internals.
PROCESSING_CACHE_VERSION = "erp-quality-scope-v2"


@st.cache_data(show_spinner="Processando arquivo XLSX...")
def cached_process_file(file_bytes, reference_date, profile, cache_version):
    return process_workbook_with_diagnostics(file_bytes, reference_date, profile)


header, header_tag = st.columns([5, 1])
with header:
    st.title("📦 Monitor de Romaneios")
    st.caption("Acompanhamento operacional de romaneios pendentes e prazos logísticos.")
with header_tag:
    st.markdown("### OPERAÇÃO")

with st.sidebar:
    st.header("Configuração")
    ref_date = st.date_input("Data de referência", value=date.today())
    profile_label = st.selectbox(
        "Formato do arquivo",
        options=["Formato canônico", "Exportação ERP"],
    )
    file_profile = "erp" if profile_label == "Exportação ERP" else "canonical"
    st.caption(
        "Dias corridos: mais de 2 = CRÍTICO; 2 = ATENÇÃO; até 1 = NORMAL."
    )
    st.caption("No perfil canônico, o campo Expedido preenchido é considerado expedido.")
    if file_profile == "erp":
        st.caption(
            "Perfil ERP: Financeiro inicia o monitoramento. Expedicao ainda não "
            "tem equivalência operacional validada e não será usado para excluir romaneios. "
            "Datas textuais com barras seguem DD/MM/AAAA."
        )

file = st.file_uploader("Carregue o arquivo XLSX", type=["xlsx"])
if file:
    try:
        processed = cached_process_file(
            file.getvalue(), ref_date, file_profile, PROCESSING_CACHE_VERSION
        )
        pending, raw = processed.pending, processed.raw
        diagnostics = processed.diagnostics
        if diagnostics is not None:
            st.info(
                "Diagnóstico ERP — "
                f"{diagnostics.rows_received} linhas recebidas; "
                f"{diagnostics.valid_monitoring_dates} com Financeiro válido; "
                f"{diagnostics.missing_monitoring_dates} sem Financeiro; "
                f"{diagnostics.invalid_monitoring_dates} com Financeiro inválido."
            )
            if diagnostics.missing_monitoring_dates or diagnostics.invalid_monitoring_dates:
                st.warning(
                    "Linhas sem data Financeiro válida não entram nos indicadores de "
                    "tempo, criticidade ou pendências processadas. "
                    f"Datas ambíguas: {diagnostics.ambiguous_monitoring_dates}."
                )
            if diagnostics.expedicao_unvalidated:
                st.warning(
                    "A coluna Expedicao não foi interpretada como expedição confirmada "
                    "nem altera o status. Esses romaneios permanecem no monitoramento "
                    "e podem incluir romaneios já expedidos."
                )
            if diagnostics.numeric_identifier_cells:
                st.warning(
                    f"Identificadores: {diagnostics.numeric_identifier_cells} chegaram "
                    f"como número e {diagnostics.text_identifier_cells} como texto "
                    "(preservados). "
                    "Riscos numéricos detectados: "
                    f"{diagnostics.unsafe_numeric_identifier_cells}; "
                    f"romaneios bloqueados: {diagnostics.blocked_romaneio_cells}. "
                    "Risco detectado zero não confirma preservação integral: zeros à "
                    "esquerda eventualmente perdidos antes da importação não podem ser "
                    "verificados nem reconstruídos."
                )
            if diagnostics.blocked_reason:
                st.error(
                    "Processamento interrompido para proteger os identificadores dos "
                    "romaneios. " + diagnostics.blocked_reason
                )
                st.stop()
        st.caption(
            f"Arquivo: **{file.name}** · {file.size / 1024:,.1f} KB · "
            f"Perfil: {'ERP' if file_profile == 'erp' else 'canônico'} · "
            f"Referência operacional: {ref_date:%d/%m/%Y}"
        )

        st.subheader("Filtros operacionais")
        filter_cols = st.columns([1, 1, 1, 2])
        with filter_cols[0]:
            filt_status = st.multiselect(
                "Criticidade",
                ["CRÍTICO", "ATENÇÃO", "NORMAL"],
                default=["CRÍTICO", "ATENÇÃO", "NORMAL"],
            )
        with filter_cols[1]:
            filt_trans = st.multiselect(
                "Transportadora",
                sorted(pending["Transportadora"].dropna().unique().tolist()),
            )
        with filter_cols[2]:
            filt_client = st.multiselect(
                "Cliente", sorted(pending["Cliente"].dropna().unique().tolist())
            )

        period_start = period_end = None
        if not pending.empty:
            release_dates = pd.to_datetime(
                pending["Liberacao"], format="%d/%m/%Y %H:%M", errors="coerce"
            ).dt.date
            min_release, max_release = release_dates.min(), release_dates.max()
            with filter_cols[3]:
                period = st.date_input(
                    (
                        "Período de liberação financeira (Financeiro)"
                        if file_profile == "erp"
                        else "Período de faturamento/liberação"
                    ),
                    value=(min_release, max_release),
                    min_value=min_release,
                    max_value=max_release,
                )
            if isinstance(period, tuple):
                if len(period) == 2:
                    period_start, period_end = period
                elif len(period) == 1:
                    period_start = period[0]
            elif period:
                period_start = period_end = period

        # Every dashboard section below uses this same filtered copy.
        dashboard = prepare_dashboard(
            pending,
            statuses=filt_status,
            carriers=filt_trans,
            clients=filt_client,
            period_start=period_start,
            period_end=period_end,
            diagnostics=diagnostics,
            row_quality=processed.row_quality,
        )
        view = dashboard.view
        status_counts = dashboard.status_counts
        carrier_summary = dashboard.carrier_summary

        if dashboard.diagnostics is not None:
            scoped = dashboard.diagnostics
            if (
                diagnostics.missing_numeric_values is None
                or diagnostics.invalid_numeric_values is None
            ):
                st.caption("Diagnóstico numérico global não calculado nesta execução.")
            else:
                file_incomplete = {
                    column: diagnostics.missing_numeric_values.get(column, 0)
                    + diagnostics.invalid_numeric_values.get(column, 0)
                    for column in ("Qtde [KG]", "Valor [R$]")
                }
                file_incomplete = {
                    column: count for column, count in file_incomplete.items() if count
                }
                if file_incomplete:
                    details = "; ".join(
                        f"{column}: {count} célula(s) ausente(s) ou inválida(s)"
                        for column, count in file_incomplete.items()
                    )
                    st.caption(
                        "Diagnóstico do arquivo (linhas com Financeiro válido): "
                        + details
                    )

            if (
                scoped.filtered_missing_numeric_values is None
                or scoped.filtered_invalid_numeric_values is None
            ):
                st.caption(
                    "Diagnóstico numérico da visão filtrada não calculado nesta "
                    "execução; os totais dessa visão não foram avaliados quanto a "
                    "valores ausentes ou inválidos."
                )
            else:
                filtered_incomplete = {
                    column: scoped.filtered_missing_numeric_values.get(column, 0)
                    + scoped.filtered_invalid_numeric_values.get(column, 0)
                    for column in ("Qtde [KG]", "Valor [R$]")
                }
                filtered_incomplete = {
                    column: count
                    for column, count in filtered_incomplete.items()
                    if count
                }
                if filtered_incomplete:
                    details = "; ".join(
                        f"{column}: {count} célula(s) ausente(s) ou inválida(s)"
                        for column, count in filtered_incomplete.items()
                    )
                    st.warning("Totais da visão filtrada são parciais: " + details)

        st.divider()
        st.caption("Indicadores e análises abaixo refletem os filtros selecionados.")
        kpi_cols = st.columns(4)
        kpis = [
            ("Romaneios pendentes", len(view)),
            ("Críticos", status_counts["CRÍTICO"]),
            ("Em atenção", status_counts["ATENÇÃO"]),
            ("Dentro do prazo", status_counts["NORMAL"]),
        ]
        for column, (label, value) in zip(kpi_cols, kpis):
            with column.container(border=True):
                st.metric(label, value)

        st.divider()
        st.subheader("Prioridade de atendimento")
        critical = dashboard.critical
        priority_cols = [
            "Romaneio", "Cliente", "Transportadora", "Quantidade_KG",
            "Liberacao", "Dias", "Status",
        ]
        if critical.empty:
            st.info("Não há romaneios críticos para os filtros selecionados.")
        else:
            critical_display = critical[priority_cols].rename(
                columns={"Liberacao": "Data de liberação", "Dias": "Dias decorridos"}
            )
            st.dataframe(
                critical_display.style.map(
                    lambda _: "color: #991b1b; background-color: #fee2e2",
                    subset=["Status"],
                ),
                width="stretch",
                hide_index=True,
            )

        st.divider()
        analysis_cols = st.columns([3, 2])
        with analysis_cols[0]:
            st.subheader("Pendências por transportadora")
            if carrier_summary.empty:
                st.info("Sem dados para exibir com os filtros selecionados.")
            else:
                st.bar_chart(
                    carrier_summary.set_index("Transportadora")[["Romaneios", "Criticos"]],
                    width="stretch",
                )
                st.dataframe(carrier_summary, width="stretch", hide_index=True)
        with analysis_cols[1]:
            st.subheader("Distribuição por criticidade")
            distribution = pd.DataFrame(
                {"Romaneios": status_counts}
            )
            st.bar_chart(distribution, width="stretch")

        st.divider()
        st.subheader("Tabela operacional")
        st.dataframe(
            view[
                [
                    "Romaneio", "Cliente", "Transportadora", "Quantidade_KG",
                    "Valor", "Liberacao", "Dias", "Status", "Pedidos",
                ]
            ],
            width="stretch",
            hide_index=True,
        )
        if view.empty:
            st.info("Nenhum registro corresponde aos filtros selecionados.")

        report = generate_report(
            pending, view, diagnostics=dashboard.diagnostics
        )
        st.download_button(
            "⬇️ Exportar relatório Excel",
            data=report,
            file_name=f"relatorio_romaneios_{ref_date:%Y%m%d}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
        st.caption(
            "O arquivo contém abas para a visão filtrada e para todos os romaneios pendentes."
        )
    except Exception as error:
        st.error(f"Erro ao processar o arquivo: {error}")
else:
    st.info("Faça upload do arquivo XLSX para começar.")

st.caption(
    "Protótipo: confira os critérios de pendência e a coluna de data antes de usar "
    "os resultados como controle oficial."
)
