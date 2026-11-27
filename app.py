import streamlit as st
import pandas as pd
from io import BytesIO
from datetime import date
from core import process_file, summarize_by_carrier
from filters import filter_pending

st.set_page_config(page_title='Monitor de Romaneios', page_icon='📦', layout='wide')
st.title('📦 Monitor de Romaneios')
st.caption('Importe o XLSX de separação/faturamento para identificar romaneios pendentes e críticos.')

@st.cache_data(show_spinner='Processando arquivo XLSX...')
def cached_process_file(file_bytes, reference_date):
    return process_file(file_bytes, reference_date)


with st.sidebar:
    st.header('Configuração')
    ref_date=st.date_input('Data de referência', value=date.today())
    st.caption('A regra usa dias corridos: mais de 2 dias = CRÍTICO; 2 dias = ATENÇÃO; até 1 dia = NORMAL.')
    st.caption('O campo Expedido preenchido é considerado expedido. Confirme se isso corresponde à regra do seu sistema.')

file=st.file_uploader('Carregue o arquivo XLSX', type=['xlsx'])
if file:
    try:
        pending, raw=cached_process_file(file.getvalue(), ref_date)
        critical=pending[pending['Status']=='CRÍTICO']
        attention=pending[pending['Status']=='ATENÇÃO']
        normal=pending[pending['Status']=='NORMAL']
        c1,c2,c3,c4=st.columns(4)
        c1.metric('Romaneios pendentes', len(pending))
        c2.metric('Críticos (>2 dias)', len(critical))
        c3.metric('Em atenção (2 dias)', len(attention))
        c4.metric('Normais (0–1 dia)', len(normal))
        st.divider()
        filt_status=st.multiselect('Filtrar status', ['CRÍTICO','ATENÇÃO','NORMAL'], default=['CRÍTICO','ATENÇÃO','NORMAL'])
        filt_trans=st.multiselect('Transportadora', sorted(pending['Transportadora'].dropna().unique().tolist()))
        filt_client=st.multiselect('Cliente', sorted(pending['Cliente'].dropna().unique().tolist()))
        view=filter_pending(pending, filt_status, filt_trans, filt_client)
        view=view.sort_values(['Dias','Liberacao'], ascending=[False,True])
        show_cols=['Romaneio','Cliente','Transportadora','Quantidade_KG','Valor','Liberacao','Dias','Status','Pedidos']
        st.subheader('Romaneios pendentes')
        st.dataframe(view[show_cols], width='stretch', hide_index=True)
        st.subheader('Resumo por transportadora')
        if len(view):
            summary=summarize_by_carrier(view)
            st.dataframe(summary, width='stretch', hide_index=True)
        else:
            st.info('Nenhum registro corresponde aos filtros selecionados.')
        output=BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            view[show_cols].to_excel(writer, index=False, sheet_name='Pendentes')
            if len(pending):
                pending[show_cols].to_excel(writer, index=False, sheet_name='Todos pendentes')
                summarize_by_carrier(pending).to_excel(writer,index=False,sheet_name='Resumo transportadora')
        st.download_button('⬇️ Exportar relatório Excel', data=output.getvalue(), file_name=f'relatorio_romaneios_{ref_date:%Y%m%d}.xlsx', mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    except Exception as e:
        st.error(f'Erro ao processar o arquivo: {e}')
else:
    st.info('Faça upload do arquivo XLSX para começar.')

st.caption('Protótipo: confira os critérios de pendência e a coluna de data antes de usar os resultados como controle oficial.')
