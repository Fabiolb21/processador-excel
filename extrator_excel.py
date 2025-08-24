import streamlit as st
import pandas as pd
import io
import re

# --- Configuração da Página --- 
st.set_page_config(
    page_title="Processador de Relatórios Excel",
    page_icon="📊",
    layout="wide"
)

def processar_excel(uploaded_file):
    try:
        # Ler o arquivo Excel, especificando a aba 'RELATORIO'
        df = pd.read_excel(uploaded_file, sheet_name='RELATORIO', engine='openpyxl')

        # 1. Formatar a coluna PEDIDO de A a Z
        if 'PEDIDO' in df.columns:
            df['PEDIDO'] = df['PEDIDO'].astype(str) # Garante que é string para ordenação
            df = df.sort_values(by='PEDIDO', ascending=True).reset_index(drop=True)

        # 2. Formatar a coluna PRODUTO_DESCRICAO: filtrar caracteres até o primeiro '('
        if 'PRODUTO_DESCRICAO' in df.columns:
            df.loc[:, 'PRODUTO_DESCRICAO'] = df['PRODUTO_DESCRICAO'].astype(str).apply(lambda x: re.search(r'JBGF\d+', x).group(0) if re.search(r'JBGF\d+', x) else '')

        # 3. Selecionar as colunas necessárias e renomeá-las para clareza
        colunas_selecionadas = [
            'PEDIDO',
            'PRODUTO_DESCRICAO',
            'OF_NUMERO',
            'PRECO_UNIT_PDV',
            'QTD'
        ]
        
        # Filtrar apenas as colunas que realmente existem no DataFrame
        df_processado = df[[col for col in colunas_selecionadas if col in df.columns]].copy()

        # 4. Formatar a coluna PRECO_UNIT_PDV com formato em R$
        if 'PRECO_UNIT_PDV' in df_processado.columns:
            # Usando .loc para evitar SettingWithCopyWarning
            df_processado.loc[:, 'PRECO_UNIT_PDV'] = df_processado['PRECO_UNIT_PDV'].apply(lambda x: f"R$ {float(x):,.2f}".replace(",", "X").replace(".", ",").replace("X", "."))

        # Adicionar a coluna ÍNDICE
        df_processado.insert(0, 'ÍNDICE', range(1, 1 + len(df_processado)))

        return df_processado

    except Exception as e:
        st.error(f"Erro ao processar o arquivo Excel: {e}")
        return pd.DataFrame()

# --- Interface Principal da Aplicação --- 
st.title("📊 Processador de Relatórios Excel")
st.markdown("Faça o upload do seu arquivo `.xlsm` para extrair e formatar os dados da aba `RELATORIO`.")

with st.container(border=True):
    st.header("📤 1. Faça o Upload do Arquivo")
    uploaded_file = st.file_uploader(
        "Selecione ou arraste o arquivo Excel (.xlsm) aqui",
        type=["xlsm"],
        accept_multiple_files=False,
        label_visibility="collapsed"
    )

if uploaded_file:
    with st.spinner('Processando seu arquivo Excel...'):
        df_final = processar_excel(uploaded_file)

    if not df_final.empty:
        st.success("🎉 Processamento concluído com sucesso!")
        
        st.header("📈 Dados Processados")
        st.dataframe(df_final, height=600, use_container_width=True,
                     column_config={
                         "ÍNDICE": st.column_config.NumberColumn(width="tiny"),
                         "PEDIDO": st.column_config.TextColumn("Pedido", width="small"),
                         "PRODUTO_DESCRICAO": st.column_config.TextColumn("Produto (Código)", width="medium"),
                         "OF_NUMERO": st.column_config.TextColumn("O.F. Número", width="small"),
                         "PRECO_UNIT_PDV": st.column_config.TextColumn("Preço Unit. PDV", width="small"),
                         "QTD": st.column_config.NumberColumn("QTD", width="small"),
                     })

        @st.cache_data
        def converter_df_para_excel(df):
            output = io.BytesIO()
            with pd.ExcelWriter(output, engine='openpyxl') as writer:
                df.to_excel(writer, index=False, sheet_name='Relatorio_Processado')
            processed_data = output.getvalue()
            return processed_data

        excel_data = converter_df_para_excel(df_final)
        
        st.download_button(
           label="💾 Baixar dados como Excel (.xlsx)",
           data=excel_data,
           file_name='relatorio_processado.xlsx',
           mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
           use_container_width=True
        )
    else:
        st.warning("Não foi possível processar o arquivo. Verifique se a aba 'RELATORIO' existe e se o formato está correto.")
else:
    st.info("Aguardando o upload do arquivo Excel.")