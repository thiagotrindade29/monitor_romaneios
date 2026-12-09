from datetime import date

import pandas as pd
import streamlit as st

from reports import ReportSection, build_scenarios_report
from services import (
    SCENARIOS,
    detect_profile,
    prepare_dashboard,
    process_workbook_with_diagnostics,
    search_records,
    with_thresholds,
)


st.set_page_config(page_title="Monitor de Romaneios", page_icon="📦", layout="wide")

# Change this token when the cached ProcessedWorkbook contract changes. The
# Streamlit cache hashes this function and its arguments, not service internals.
PROCESSING_CACHE_VERSION = "identifier-search-v4"

SHORT_NAMES = {"separacao": "Separação", "confirmados": "Confirmados NF"}
SCENARIO_QUESTIONS = {
    "separacao": (
        "Pedidos ainda em andamento, sem confirmação do romaneio. "
        "Use para descobrir **por que estão parados**."
    ),
    "confirmados": (
        "Romaneios confirmados, com NF emitida e prontos para embarque. "
        "Use para descobrir **por que ainda não foram expedidos**."
    ),
}
UPLOAD_LABELS = {
    "separacao": "Arquivo da lista de separação (.xls ou .xlsx)",
    "confirmados": "Arquivo dos confirmados com NF (.xls ou .xlsx)",
}
PROFILE_OPTIONS = {
    "Detectar automaticamente": "auto",
    "Formato canônico": "canonical",
    "Exportação ERP": "erp",
}


@st.cache_data(show_spinner="Processando arquivo...")
def cached_process_file(file_bytes, reference_date, profile, cache_version):
    return process_workbook_with_diagnostics(file_bytes, reference_date, profile)


def clear_identifier_search(key):
    """Clear only search widgets/results, preserving dashboard filters."""
    st.session_state[f"{key}_search_input"] = ""
    st.session_state[f"{key}_search_submitted_query"] = None
    st.session_state[f"{key}_search_submitted_type"] = None


st.title("📦 Monitor de Romaneios")
st.caption("Acompanhamento operacional de romaneios pendentes e prazos logísticos.")

with st.sidebar:
    st.header("Configuração")
    ref_date = st.date_input("Data de referência", value=date.today())
    profile_label = st.selectbox("Formato do arquivo", options=list(PROFILE_OPTIONS))
    profile_choice = PROFILE_OPTIONS[profile_label]

    thresholds = {}
    for scenario_key, short_name in SHORT_NAMES.items():
        st.subheader(f"Prazos · {short_name}")
        attention_col, critical_col = st.columns(2)
        attention_days = attention_col.number_input(
            "ATENÇÃO a partir de (dias)",
            min_value=0,
            value=2,
            step=1,
            key=f"{scenario_key}_attention_days",
        )
        critical_days = critical_col.number_input(
            "CRÍTICO a partir de (dias)",
            min_value=1,
            value=3,
            step=1,
            key=f"{scenario_key}_critical_days",
        )
        if critical_days <= attention_days:
            st.warning("CRÍTICO deve ser maior que ATENÇÃO; usando ATENÇÃO + 1.")
            critical_days = attention_days + 1
        thresholds[scenario_key] = (int(attention_days), int(critical_days))
        st.caption(
            f"Dias desde o faturamento: menos de {attention_days} NORMAL · "
            f"{attention_days} a {critical_days - 1} ATENÇÃO · "
            f"{critical_days} ou mais CRÍTICO."
        )

    st.caption("No perfil canônico, o campo Expedido preenchido é considerado expedido.")
    if profile_choice == "erp":
        st.caption(
            "Perfil ERP: Financeiro inicia o monitoramento. Expedicao ainda não "
            "tem equivalência operacional validada e não será usado para excluir romaneios. "
            "Datas textuais com barras seguem DD/MM/AAAA."
        )


def render_monitor(file, key, attention_from, critical_from):
    """Render one scenario's dashboard and return its section for the export."""
    try:
        file_bytes = file.getvalue()
        file_profile = (
            detect_profile(file_bytes) if profile_choice == "auto" else profile_choice
        )
        processed = with_thresholds(
            cached_process_file(
                file_bytes, ref_date, file_profile, PROCESSING_CACHE_VERSION
            ),
            attention_from,
            critical_from,
        )
        pending, raw = processed.pending, processed.raw
        diagnostics = processed.diagnostics
        if diagnostics is not None:
            has_import_alerts = any(
                (
                    diagnostics.missing_monitoring_dates,
                    diagnostics.invalid_monitoring_dates,
                    diagnostics.expedicao_unvalidated,
                    diagnostics.numeric_identifier_cells,
                    diagnostics.blocked_reason,
                )
            )
            with st.expander(
                "Diagnóstico da importação",
                expanded=bool(has_import_alerts),
            ):
                st.info(
                    "ERP — "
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
                    return None

        # getattr also tolerates a cached result created before this optional
        # diagnostic field existed; the version token invalidates normal cache use.
        unmonitored_records = getattr(processed, "unmonitored_records", None)
        if (
            file_profile == "erp"
            and unmonitored_records is not None
            and not unmonitored_records.empty
        ):
            st.subheader("Registros não monitorados por Financeiro")
            status_labels = {
                "missing": "Financeiro ausente",
                "invalid": "Financeiro inválido",
                "ambiguous": "Financeiro ambíguo",
            }
            status_counts = unmonitored_records["date_status"].value_counts()
            status_summary = " · ".join(
                f"{status_labels[status]}: {int(status_counts.get(status, 0))}"
                for status in ("missing", "invalid", "ambiguous")
                if status_counts.get(status, 0)
            )
            st.caption(
                f"{len(unmonitored_records)} registro(s) não monitorado(s). "
                "Eles não entram nos indicadores, filtros ou criticidade. "
                + status_summary
            )
            diagnostic_view = unmonitored_records.rename(
                columns={
                    "source_row": "Linha de origem",
                    "romaneio": "Romaneio",
                    "pedido": "Pedido",
                    "date_status": "Status do Financeiro",
                    "reason": "Motivo",
                    "financial_original": "Financeiro original",
                }
            ).copy()
            diagnostic_view["Status do Financeiro"] = diagnostic_view[
                "Status do Financeiro"
            ].map(status_labels)
            status_colors = {
                "Financeiro ausente": "color: #92400e; background-color: #fef3c7",
                "Financeiro inválido": "color: #991b1b; background-color: #fee2e2",
                "Financeiro ambíguo": "color: #1e40af; background-color: #dbeafe",
            }
            st.dataframe(
                diagnostic_view.style.map(
                    lambda value: status_colors.get(value, ""),
                    subset=["Status do Financeiro"],
                ),
                width="stretch",
                hide_index=True,
            )

        st.success(
            f"Processamento concluído — {len(pending)} romaneio(s) pendente(s)."
        )
        st.caption(
            f"Arquivo: **{file.name}** · {file.size / 1024:,.1f} KB · "
            f"Perfil: {'ERP' if file_profile == 'erp' else 'canônico'} · "
            f"Referência operacional: {ref_date:%d/%m/%Y}"
        )

        st.subheader("Filtros da visão")
        st.caption(
            "Combine os filtros para restringir os resultados. Sem seleção em um filtro, "
            "todos os valores daquela categoria são considerados."
        )
        filter_cols = st.columns([1, 1, 1, 2])
        with filter_cols[0]:
            filt_status = st.multiselect(
                "Criticidade",
                ["CRÍTICO", "ATENÇÃO", "NORMAL"],
                default=[],
                help="Selecione uma ou mais classificações. Sem seleção, considera todas.",
                key=f"{key}_status",
            )
        with filter_cols[1]:
            filt_trans = st.multiselect(
                "Transportadora",
                sorted(pending["Transportadora"].dropna().unique().tolist()),
                help="Sem seleção, considera todas as transportadoras.",
                key=f"{key}_carriers",
            )
        with filter_cols[2]:
            filt_client = st.multiselect(
                "Cliente",
                sorted(pending["Cliente"].dropna().unique().tolist()),
                help="Sem seleção, considera todos os clientes.",
                key=f"{key}_clients",
            )

        period_start = period_end = min_release = max_release = None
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
                    help="As datas inicial e final são incluídas no filtro.",
                    key=f"{key}_period",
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

        active_filters = []
        all_statuses = {"CRÍTICO", "ATENÇÃO", "NORMAL"}
        if filt_status and set(filt_status) != all_statuses:
            active_filters.append("Criticidade: " + ", ".join(filt_status))
        if filt_trans:
            active_filters.append("Transportadora: " + ", ".join(filt_trans))
        if filt_client:
            active_filters.append("Cliente: " + ", ".join(filt_client))
        period_is_restrictive = (
            (period_start is not None and period_start != min_release)
            or (period_end is not None and period_end != max_release)
        )
        if period_is_restrictive:
            start_label = (
                f"desde {period_start:%d/%m/%Y}"
                if period_start is not None
                else "sem início"
            )
            end_label = (
                f"até {period_end:%d/%m/%Y}"
                if period_end is not None
                else "sem fim"
            )
            active_filters.append(
                f"Período: {start_label} {end_label}"
            )
        if active_filters:
            st.caption("Filtros ativos · " + " · ".join(active_filters))
        else:
            st.caption("Sem filtros restritivos; exibindo todos os romaneios pendentes.")
        st.caption(f"Exibindo {len(view)} de {len(pending)} romaneio(s) pendente(s).")

        st.subheader("Busca direta")
        st.caption(
            "Busca exata nos romaneios pendentes e, no perfil ERP, nos registros "
            "diagnósticos de Financeiro. Não inclui romaneios expedidos do Canonical "
            "nem outras linhas fora dessas populações."
        )
        search_cols = st.columns([1, 2, 1, 1])
        with search_cols[0]:
            search_type = st.radio(
                "Buscar por",
                options=["Romaneio", "Pedido"],
                horizontal=True,
                key=f"{key}_search_type",
            )
        with search_cols[1]:
            search_input = st.text_input(
                "Identificador exato",
                key=f"{key}_search_input",
                help="A busca remove apenas espaços externos e diferencia maiúsculas de minúsculas.",
            )
        with search_cols[2]:
            search_clicked = st.button("Buscar", key=f"{key}_search_button")
        with search_cols[3]:
            st.button(
                "Limpar",
                key=f"{key}_search_clear_button",
                on_click=clear_identifier_search,
                args=(key,),
            )
        if f"{key}_search_submitted_query" not in st.session_state:
            st.session_state[f"{key}_search_submitted_query"] = None
            st.session_state[f"{key}_search_submitted_type"] = None
        if search_clicked:
            st.session_state[f"{key}_search_submitted_query"] = search_input.strip()
            st.session_state[f"{key}_search_submitted_type"] = search_type

        submitted_query = st.session_state[f"{key}_search_submitted_query"]
        submitted_type = st.session_state[f"{key}_search_submitted_type"]
        if submitted_query is not None:
            if not submitted_query:
                st.info("Digite um identificador para iniciar a busca.")
            else:
                search_result = search_records(
                    processed,
                    submitted_type,
                    submitted_query,
                    filtered_pending=view,
                )
                if submitted_type == "Pedido" and search_result.unsearchable_pedido_count:
                    st.warning(
                        "A busca por Pedido pode estar incompleta: "
                        f"{search_result.unsearchable_pedido_count} pedido(s) ERP não "
                        "são pesquisáveis com segurança e foram omitidos das correspondências."
                    )

                has_matches = False
                if not search_result.operational.empty:
                    has_matches = True
                    st.markdown("**Resultados operacionais**")
                    outside_filter_count = int(
                        search_result.operational["Fora dos filtros ativos"].sum()
                    )
                    if outside_filter_count:
                        st.caption(
                            f"{outside_filter_count} resultado(s) operacional(is) "
                            "estão fora dos filtros ativos."
                        )
                    result_columns = [
                        "Romaneio", "Cliente", "Transportadora", "Quantidade_KG",
                        "Valor", "Liberacao", "Dias", "Status", "Pedidos",
                    ]
                    if "Pedido localizado" in search_result.operational.columns:
                        result_columns.append("Pedido localizado")
                    result_columns.append("Fora dos filtros ativos")
                    operational_view = search_result.operational[result_columns].rename(
                        columns={
                            "Quantidade_KG": "Quantidade (kg)",
                            "Valor": "Valor (R$)",
                            "Liberacao": "Data de liberação",
                            "Dias": "Dias decorridos",
                            "Status": "Criticidade",
                            "Pedidos": "Pedidos relacionados",
                        }
                    )
                    st.dataframe(
                        operational_view,
                        width="stretch",
                        hide_index=True,
                        column_config={
                            "Quantidade (kg)": st.column_config.NumberColumn(format="%.2f"),
                            "Valor (R$)": st.column_config.NumberColumn(format="R$ %.2f"),
                            "Dias decorridos": st.column_config.NumberColumn(format="%d"),
                        },
                    )

                if not search_result.diagnostics.empty:
                    has_matches = True
                    st.markdown("**Resultados diagnósticos ERP — fora do monitoramento**")
                    diagnostic_results = search_result.diagnostics.rename(
                        columns={
                            "source_row": "Linha de origem",
                            "romaneio": "Romaneio",
                            "pedido": "Pedido",
                            "date_status": "Status do Financeiro",
                            "reason": "Motivo",
                            "financial_original": "Financeiro original",
                        }
                    ).copy()
                    diagnostic_results["Status do Financeiro"] = diagnostic_results[
                        "Status do Financeiro"
                    ].map(
                        {
                            "missing": "Financeiro ausente",
                            "invalid": "Financeiro inválido",
                            "ambiguous": "Financeiro ambíguo",
                        }
                    )
                    st.dataframe(
                        diagnostic_results,
                        width="stretch",
                        hide_index=True,
                    )

                if not has_matches:
                    st.info(
                        f"Nenhuma correspondência confiável para {submitted_type} "
                        f"'{submitted_query}'."
                    )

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
        st.caption("Indicadores e análises refletem a visão filtrada acima.")
        kpi_cols = st.columns(4)
        kpis = [
            ("Pendentes na visão", len(view), "Após aplicar os filtros selecionados."),
            ("Críticos", status_counts["CRÍTICO"], "Pendentes classificados como críticos na visão."),
            ("Em atenção", status_counts["ATENÇÃO"], "Pendentes classificados em atenção na visão."),
            ("Dentro do prazo", status_counts["NORMAL"], "Pendentes dentro do prazo na visão."),
        ]
        for column, (label, value, help_text) in zip(kpi_cols, kpis):
            with column.container(border=True):
                st.metric(label, value, help=help_text)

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
                columns={
                    "Quantidade_KG": "Quantidade (kg)",
                    "Liberacao": "Data de liberação",
                    "Dias": "Dias decorridos",
                    "Status": "Criticidade",
                }
            )
            st.dataframe(
                critical_display.style.map(
                    lambda _: "color: #991b1b; background-color: #fee2e2",
                    subset=["Criticidade"],
                ),
                width="stretch",
                hide_index=True,
                column_config={
                    "Quantidade (kg)": st.column_config.NumberColumn(format="%.2f"),
                    "Dias decorridos": st.column_config.NumberColumn(format="%d"),
                },
            )

        st.divider()
        analysis_cols = st.columns([3, 2])
        with analysis_cols[0]:
            st.subheader("Pendências por transportadora")
            if carrier_summary.empty:
                st.info("Sem dados para exibir com os filtros selecionados.")
            else:
                st.bar_chart(
                    carrier_summary.set_index("Transportadora")[
                        ["Romaneios", "Criticos"]
                    ].rename(columns={"Romaneios": "Pendentes", "Criticos": "Críticos"}),
                    width="stretch",
                )
                carrier_display = carrier_summary.rename(
                    columns={
                        "Romaneios": "Romaneios pendentes",
                        "Kg": "Quantidade (kg)",
                        "Criticos": "Críticos",
                    }
                )
                st.dataframe(
                    carrier_display,
                    width="stretch",
                    hide_index=True,
                    column_config={
                        "Romaneios pendentes": st.column_config.NumberColumn(format="%d"),
                        "Quantidade (kg)": st.column_config.NumberColumn(format="%.2f"),
                        "Críticos": st.column_config.NumberColumn(format="%d"),
                    },
                )
        with analysis_cols[1]:
            st.subheader("Distribuição por criticidade")
            distribution = pd.DataFrame(
                {"Romaneios": status_counts}
            )
            st.bar_chart(distribution, width="stretch")

        st.divider()
        st.subheader("Tabela operacional")
        table_view = view[
            [
                "Romaneio", "Cliente", "Transportadora", "Quantidade_KG",
                "Valor", "Liberacao", "Dias", "Status", "Pedidos",
            ]
        ].rename(
            columns={
                "Quantidade_KG": "Quantidade (kg)",
                "Valor": "Valor (R$)",
                "Liberacao": "Data de liberação",
                "Dias": "Dias decorridos",
                "Status": "Criticidade",
                "Pedidos": "Pedidos relacionados",
            }
        )
        st.dataframe(
            table_view,
            width="stretch",
            hide_index=True,
            column_config={
                "Quantidade (kg)": st.column_config.NumberColumn(format="%.2f"),
                "Valor (R$)": st.column_config.NumberColumn(format="R$ %.2f"),
                "Dias decorridos": st.column_config.NumberColumn(format="%d"),
            },
        )
        if view.empty:
            st.info("Nenhum registro corresponde aos filtros selecionados.")

        return ReportSection(
            title=SCENARIOS[key],
            short_name=SHORT_NAMES[key],
            all_pending=pending,
            filtered_pending=view,
            diagnostic_rows=(
                dashboard.diagnostics.report_rows()
                if dashboard.diagnostics is not None
                else None
            ),
        )
    except Exception as error:
        st.error(f"Erro ao processar o arquivo: {error}")
        return None

sections = []
tabs = st.tabs([SCENARIOS[key] for key in SHORT_NAMES])
for tab, key in zip(tabs, SHORT_NAMES):
    with tab:
        st.caption(SCENARIO_QUESTIONS[key])
        uploaded = st.file_uploader(
            UPLOAD_LABELS[key],
            type=["xls", "xlsx"],
            key=f"{key}_file",
        )
        if uploaded:
            attention_from, critical_from = thresholds[key]
            section = render_monitor(uploaded, key, attention_from, critical_from)
            if section is not None:
                sections.append(section)
        else:
            st.info("Faça upload do arquivo baixado do ERP para começar.")

st.divider()
st.subheader("Exportação")
if sections:
    st.download_button(
        "⬇️ Exportar Excel — " + " + ".join(s.short_name for s in sections),
        data=build_scenarios_report(sections),
        file_name=f"relatorio_romaneios_{ref_date:%Y%m%d}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
    st.caption(
        "Um arquivo só: resumo geral e, para cada cenário carregado, a visão "
        "filtrada, todos os pendentes, o resumo por transportadora e os "
        "diagnósticos ERP quando houver."
    )
else:
    st.caption("Carregue ao menos um arquivo para exportar a planilha.")

st.caption(
    "Protótipo: confira os critérios de pendência e a coluna de data antes de usar "
    "os resultados como controle oficial."
)
