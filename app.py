from datetime import date

import pandas as pd
import streamlit as st

from core import (
    build_report_xlsx,
    count_by_status,
    process_file,
    summarize_by_carrier,
)
from filters import filter_pending


st.set_page_config(page_title="Monitor de Romaneios", page_icon="📦", layout="wide")


@st.cache_data(show_spinner="Processando arquivo XLSX...")
def cached_process_file(file_bytes, reference_date):
    return process_file(file_bytes, reference_date)


header, header_tag = st.columns([5, 1])
with header:
    st.title("📦 Monitor de Romaneios")
    st.caption("Acompanhamento operacional de romaneios pendentes e prazos logísticos.")
with header_tag:
    st.markdown("### OPERAÇÃO")

with st.sidebar:
    st.header("Configuração")
    ref_date = st.date_input("Data de referência", value=date.today())
    st.caption(
        "Dias corridos: mais de 2 = CRÍTICO; 2 = ATENÇÃO; até 1 = NORMAL."
    )
    st.caption("O campo Expedido preenchido é considerado expedido.")

file = st.file_uploader("Carregue o arquivo XLSX", type=["xlsx"])
if file:
    try:
        pending, raw = cached_process_file(file.getvalue(), ref_date)
        st.caption(
            f"Arquivo: **{file.name}** · {file.size / 1024:,.1f} KB · "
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
                    "Período de faturamento/liberação",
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
        view = filter_pending(
            pending,
            statuses=filt_status,
            carriers=filt_trans,
            clients=filt_client,
            period_start=period_start,
            period_end=period_end,
        )
        view = view.sort_values(["Dias", "Liberacao"], ascending=[False, True])
        status_counts = count_by_status(view)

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
        critical = view[view["Status"] == "CRÍTICO"].sort_values(
            ["Dias", "Liberacao"], ascending=[False, True]
        )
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
            carrier_summary = summarize_by_carrier(view)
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

        report = build_report_xlsx(pending, view)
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
