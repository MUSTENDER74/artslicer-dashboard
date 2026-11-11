import streamlit as st
import pandas as pd
import os
import plotly.express as px
import plotly.graph_objects as go
from datetime import datetime

# Configuração da página em modo Wide
st.set_page_config(page_title="Dashboard ArtSlicer 3D", page_icon="🚀", layout="wide")

# --- INJEÇÃO DE CSS CUSTOMIZADO (UX & DARK MODE PROFISSIONAL) ---
st.markdown("""
    <style>
    .stApp { background-color: #0E1117 !important; color: #E6EDF3 !important; }
    h1, h2, h3, h4, h5, h6, p, span, label { color: #E6EDF3 !important; }
    [data-testid="stSidebar"] { background-color: #161B22 !important; border-right: 1px solid #30363D; }
    [data-testid="stSidebar"] p, [data-testid="stSidebar"] span, [data-testid="stSidebar"] label,
    [data-testid="stSidebar"] h1, [data-testid="stSidebar"] h2, [data-testid="stSidebar"] h3 { color: #E6EDF3 !important; }
    [data-testid="stSidebar"] input, [data-testid="stSidebar"] select { color: #E6EDF3 !important; background-color: #21262D !important; border: 1px solid #30363D !important; }

    .stButton>button { 
        background-color: #D37643 !important; 
        color: white !important; 
        border-radius: 10px !important; 
        border: none !important; 
        font-weight: bold !important; 
        font-size: 16px !important; 
        height: 48px !important;
        width: 100% !important; 
        box-shadow: 0 4px 12px rgba(211, 118, 67, 0.3);
        transition: all 0.3s ease;
    }
    .stButton>button:hover { 
        background-color: #E28552 !important; 
        box-shadow: 0 6px 16px rgba(211, 118, 67, 0.5);
        transform: translateY(-1px);
    }

    [data-testid="stMetric"] {
        background-color: #161B22;
        border: 1px solid #30363D;
        padding: 16px;
        border-radius: 12px;
        box-shadow: 0 4px 6px rgba(0,0,0,0.2);
    }
    [data-testid="stMetricValue"] { color: #D37643 !important; font-size: 28px !important; font-weight: 700 !important; }
    [data-testid="stMetricLabel"] { color: #8B949E !important; font-size: 14px !important; font-weight: 600 !important; }

    .stSelectbox div[data-baseweb="select"] { background-color: #21262D !important; border-radius: 8px; border: 1px solid #30363D; }
    .stDateInput input { background-color: #21262D !important; color: white !important; border-radius: 8px; border: 1px solid #30363D; }
    hr { border-color: #30363D !important; }
    </style>
""", unsafe_allow_html=True)

st.title("🚀 Painel de Metas Consolidado - ArtSlicer 3D")
st.markdown("Ambiente de alta performance para monitoramento de faturamento, metas e ritmo de vendas.")

# --- 1. MEMÓRIA DO PAINEL (TRAVAS) ---
if 'meta_mensal' not in st.session_state:
    st.session_state.meta_mensal = 15000.0
if 'editando_meta' not in st.session_state:
    st.session_state.editando_meta = False

# --- MOTOR ETL BLINDADO E ESPECÍFICO PARA VENDAS PESSOAIS ---
@st.cache_data
def carregar_dados_consolidados():
    lista_dfs = []
    log_diagnostico = [] 
    pasta_principal = r"H:\Meu Drive\PROJETO - ARTSLICER-3D\ADMINISTRATIVO\CONTROLE FINANCEIRO\0. RELATÓRIOS"
    
    def parse_currency(x):
        if pd.isna(x): return 0.0
        x = str(x).replace('R$', '').strip()
        if ',' in x and '.' in x:
            x = x.replace('.', '').replace(',', '.') 
        elif ',' in x:
            x = x.replace(',', '.') 
        try: return float(x)
        except: return 0.0

    if os.path.exists(pasta_principal):
        for raiz, diretorios, arquivos in os.walk(pasta_principal):
            for arquivo in arquivos:
                caminho = os.path.join(raiz, arquivo)
                if arquivo.startswith('~') or arquivo.startswith('.'): continue
                
                try:
                    caminho_min = caminho.lower()
                    raiz_min = raiz.lower()
                    df_temp = None
                    
                    canal_atribuido = "Vendas Diretas"
                    if 'shopee' in raiz_min: canal_atribuido = "Shopee"
                    elif 'nuvenshop' in raiz_min or 'nuvemshop' in raiz_min: canal_atribuido = "Nuvemshop"
                    elif 'tik tok' in raiz_min or 'tiktok' in raiz_min: canal_atribuido = "TikTok Shop"
                    elif 'vendas pessoais' in raiz_min: canal_atribuido = "Vendas Diretas"

                    # 1. Leitura Shopee
                    if canal_atribuido == "Shopee" and (arquivo.endswith('.xlsx') or arquivo.endswith('.xls')):
                        xls = pd.ExcelFile(caminho)
                        sheet = xls.sheet_names[0]
                        raw_df = pd.read_excel(caminho, sheet_name=sheet, header=None)
                        header_row = None
                        for idx, row in raw_df.iterrows():
                            row_str = row.astype(str).str.lower().values
                            if any('data' in str(val) for val in row_str) and any('vendas' in str(val) for val in row_str):
                                header_row = idx
                                break
                        df_temp = pd.read_excel(caminho, sheet_name=sheet, skiprows=header_row) if header_row is not None else pd.read_excel(caminho, sheet_name=sheet, skiprows=3)
                    
                    # 2. Leitura Padrão (Nuvemshop, Vendas Pessoais, etc.)
                    if df_temp is None or df_temp.empty:
                        if arquivo.endswith('.csv'):
                            try:
                                df_temp = pd.read_csv(caminho, sep=',', encoding='utf-8', on_bad_lines='skip')
                                if len(df_temp.columns) < 2: df_temp = pd.read_csv(caminho, sep=';', encoding='latin1', on_bad_lines='skip')
                            except: df_temp = pd.read_csv(caminho, sep=';', encoding='latin1', on_bad_lines='skip')
                        elif arquivo.endswith('.xlsx') or arquivo.endswith('.xls'):
                            df_temp = pd.read_excel(caminho)

                    if df_temp is not None and not df_temp.empty:
                        df_temp.columns = df_temp.columns.astype(str).str.strip().str.lower()
                        
                        # Mapeamento flexível adaptado ao seu formulário ('valor pago?', 'data da venda?')
                        col_valor = next((col for col in ['valor pago?', 'vendas (pedidos pagos) (brl)', 'total', 'valor total', 'valor_final', 'subtotal', 'valor', 'preço'] if col in df_temp.columns), None)
                        col_data = next((col for col in ['data da venda?', 'data', 'data de criação do pedido', 'carimbo de data/hora'] if col in df_temp.columns), None)

                        if col_valor and col_data:
                            df_temp.rename(columns={col_valor: 'Valor_Final', col_data: 'Data_Venda'}, inplace=True)
                            
                            df_temp['Valor_Final'] = df_temp['Valor_Final'].apply(parse_currency)
                            df_temp['Data_Venda'] = pd.to_datetime(df_temp['Data_Venda'], errors='coerce', dayfirst=True)
                            df_temp = df_temp.dropna(subset=['Data_Venda']) 
                            
                            df_temp['Dia'] = df_temp['Data_Venda'].dt.day
                            df_temp['Mês'] = df_temp['Data_Venda'].dt.month
                            df_temp['Ano'] = df_temp['Data_Venda'].dt.year
                            df_temp['Semana_do_Ano'] = df_temp['Data_Venda'].dt.isocalendar().week
                            
                            df_temp['Canal_de_Venda'] = canal_atribuido
                            # Margens de lucro configuradas por canal
                            margens_por_canal = {
                                "Shopee": 0.35,          # 35%
                                "Nuvemshop": 0.55,       # 55%
                                "Vendas Diretas": 0.60,  # 60%
                                "TikTok Shop": 0.40      # 40%
                            }
                            
                            margem_aplicada = margens_por_canal.get(canal_atribuido, 0.50)
                            df_temp['Margem_Lucro_%'] = margem_aplicada * 100
                            df_temp['Lucro_Estimado'] = df_temp['Valor_Final'] * margem_aplicada
                                                    
                                
                            df_final = df_temp[['Data_Venda', 'Canal_de_Venda', 'Valor_Final', 'Margem_Lucro_%', 'Lucro_Estimado', 'Dia', 'Mês', 'Ano', 'Semana_do_Ano']]
                            df_final = df_final[df_final['Valor_Final'] > 0]
                            if not df_final.empty:
                                log_diagnostico.append(f"✅ {arquivo} ({canal_atribuido}): {len(df_final)} registos.")
                                lista_dfs.append(df_final)
                            else:
                                log_diagnostico.append(f"⚠️ {arquivo}: Lido, mas sem valores válidos.")
                        else:
                            log_diagnostico.append(f"❌ {arquivo}: Colunas não batem. Encontradas: {list(df_temp.columns)[:4]}")
                except Exception as e:
                    log_diagnostico.append(f"⚠️ {arquivo}: Erro - {e}")
                    
    if lista_dfs:
        df_unificado = pd.concat(lista_dfs, ignore_index=True)
        return df_unificado.drop_duplicates(), log_diagnostico
    return pd.DataFrame(), log_diagnostico


    lista_dfs = []
    log_diagnostico = [] 
    pasta_principal = r"H:\Meu Drive\PROJETO - ARTSLICER-3D\ADMINISTRATIVO\CONTROLE FINANCEIRO\0. RELATÓRIOS"
    
    def parse_currency(x):
        if pd.isna(x): return 0.0
        x = str(x).replace('R$', '').strip()
        if ',' in x and '.' in x:
            x = x.replace('.', '').replace(',', '.') 
        elif ',' in x:
            x = x.replace(',', '.') 
        try: return float(x)
        except: return 0.0

    if os.path.exists(pasta_principal):
        for raiz, diretorios, arquivos in os.walk(pasta_principal):
            for arquivo in arquivos:
                caminho = os.path.join(raiz, arquivo)
                if arquivo.startswith('~') or arquivo.startswith('.'): continue
                
                try:
                    caminho_min = caminho.lower()
                    raiz_min = raiz.lower()
                    df_temp = None
                    
                    # Identifica o canal com base na subpasta onde o arquivo está guardado
                    canal_atribuido = "Vendas Diretas" # Padrão
                    if 'shopee' in raiz_min: canal_atribuido = "Shopee"
                    elif 'nuvenshop' in raiz_min or 'nuvemshop' in raiz_min: canal_atribuido = "Nuvemshop"
                    elif 'tik tok' in raiz_min or 'tiktok' in raiz_min: canal_atribuido = "TikTok Shop"
                    elif 'vendas pessoais' in raiz_min: canal_atribuido = "Vendas Diretas"

                    # Leitura Shopee (Visão Geral Diária)
                    if canal_atribuido == "Shopee" and (arquivo.endswith('.xlsx') or arquivo.endswith('.xls')):
                        xls = pd.ExcelFile(caminho)
                        sheet = xls.sheet_names[0]
                        raw_df = pd.read_excel(caminho, sheet_name=sheet, header=None)
                        header_row = None
                        for idx, row in raw_df.iterrows():
                            row_str = row.astype(str).str.lower().values
                            if any('data' in str(val) for val in row_str) and any('vendas' in str(val) for val in row_str):
                                header_row = idx
                                break
                        df_temp = pd.read_excel(caminho, sheet_name=sheet, skiprows=header_row) if header_row is not None else pd.read_excel(caminho, sheet_name=sheet, skiprows=3)
                    
                    # Leitura padrão para os demais arquivos (CSV ou XLSX)
                    if df_temp is None or df_temp.empty:
                        if arquivo.endswith('.csv'):
                            try:
                                df_temp = pd.read_csv(caminho, sep=',', encoding='utf-8', on_bad_lines='skip')
                                if len(df_temp.columns) < 2: df_temp = pd.read_csv(caminho, sep=';', encoding='latin1', on_bad_lines='skip')
                            except: df_temp = pd.read_csv(caminho, sep=';', encoding='latin1', on_bad_lines='skip')
                        elif arquivo.endswith('.xlsx') or arquivo.endswith('.xls'):
                            df_temp = pd.read_excel(caminho)

                    if df_temp is not None and not df_temp.empty:
                        df_temp.columns = df_temp.columns.astype(str).str.strip().str.lower()
                        col_valor = next((col for col in ['vendas (pedidos pagos) (brl)', 'total', 'valor total', 'valor_final', 'subtotal', 'valor', 'preço'] if col in df_temp.columns), None)
                        col_data = next((col for col in ['data', 'data de criação do pedido', 'data da venda?', 'carimbo de data/hora'] if col in df_temp.columns), None)

                        if col_valor and col_data:
                            df_temp.rename(columns={col_valor: 'Valor_Final', col_data: 'Data_Venda'}, inplace=True)
                            df_temp['Valor_Final'] = df_temp['Valor_Final'].apply(parse_currency)
                            df_temp['Data_Venda'] = pd.to_datetime(df_temp['Data_Venda'], errors='coerce', dayfirst=True)
                            df_temp = df_temp.dropna(subset=['Data_Venda']) 
                            
                            df_temp['Dia'] = df_temp['Data_Venda'].dt.day
                            df_temp['Mês'] = df_temp['Data_Venda'].dt.month
                            df_temp['Ano'] = df_temp['Data_Venda'].dt.year
                            df_temp['Semana_do_Ano'] = df_temp['Data_Venda'].dt.isocalendar().week
                            
                            df_temp['Canal_de_Venda'] = canal_atribuido
                                
                            df_final = df_temp[['Data_Venda', 'Canal_de_Venda', 'Valor_Final', 'Dia', 'Mês', 'Ano', 'Semana_do_Ano']]
                            df_final = df_final[df_final['Valor_Final'] > 0]
                            if not df_final.empty:
                                log_diagnostico.append(f"✅ {arquivo} ({canal_atribuido}): {len(df_final)} registos.")
                                lista_dfs.append(df_final)
                except Exception as e:
                    log_diagnostico.append(f"⚠️ {arquivo}: Erro - {e}")
                    
    if lista_dfs:
        df_unificado = pd.concat(lista_dfs, ignore_index=True)
        return df_unificado.drop_duplicates(), log_diagnostico
    return pd.DataFrame(), log_diagnostico

df_vendas, logs = carregar_dados_consolidados()

# --- 2. SIDEBAR: GESTÃO DE METAS ---
st.sidebar.markdown("### 🎯 Gestão de Metas")
if st.session_state.editando_meta:
    nova_meta = st.sidebar.number_input("Nova Meta Mensal (R$)", value=float(st.session_state.meta_mensal), step=500.0)
    if st.sidebar.button("💾 Salvar e Trancar"):
        st.session_state.meta_mensal = nova_meta
        st.session_state.editando_meta = False
        st.rerun()
else:
    st.sidebar.info(f"🔒 Meta Mensal: R$ {st.session_state.meta_mensal:,.2f}".replace(',', 'X').replace('.', ',').replace('X', '.'))
    if st.sidebar.button("🔓 Liberar Edição"):
        st.session_state.editando_meta = True
        st.rerun()

meta_mensal_salva = st.session_state.meta_mensal
meta_anual = meta_mensal_salva * 12
st.sidebar.markdown("---")

# --- 3. SIDEBAR: CONTROLE INTEGRAL DE FILTROS ---
st.sidebar.markdown("### 🔍 Controles e Filtros")
df_filtrado = pd.DataFrame()
meses_dict = {1:"Janeiro", 2:"Fevereiro", 3:"Março", 4:"Abril", 5:"Maio", 6:"Junho", 7:"Julho", 8:"Agosto", 9:"Setembro", 10:"Outubro", 11:"Novembro", 12:"Dezembro"}

if not df_vendas.empty:
    modo_filtro = st.sidebar.radio("Modo de Seleção", ["Filtro Geral por Mês/Ano", "Intervalo de Datas Personalizado"])
    
    canais_fixos = ["Shopee", "Nuvemshop", "Vendas Diretas", "TikTok Shop"]
    canais_disponiveis = sorted(list(set(df_vendas['Canal_de_Venda'].unique().tolist() + canais_fixos)))
    
    canal_selecionado = st.sidebar.selectbox("Filtrar por Canal", ["Todos"] + canais_disponiveis)
    
    # --- NOVO: SELETOR DE ANÁLISE DE LUCRO ---
    st.sidebar.markdown("---")
    st.sidebar.markdown("### 💰 Visão de Lucratividade")
    modo_lucro = st.sidebar.selectbox("Métrica Principal", ["Faturamento vs Lucro Consolidado", "Apenas Lucro Shopee (35%)", "Apenas Lucro Nuvemshop (55%)", "Apenas Lucro Vendas Diretas (60%)", "Apenas Lucro TikTok Shop (40%)"])
    
    df_filtrado = df_vendas.copy()
    
    # Aplica o filtro do modo de lucro selecionado
    if modo_lucro == "Apenas Lucro Shopee (35%)":
        df_filtrado = df_filtrado[df_filtrado['Canal_de_Venda'] == 'Shopee']
    elif modo_lucro == "Apenas Lucro Nuvemshop (55%)":
        df_filtrado = df_filtrado[df_filtrado['Canal_de_Venda'] == 'Nuvemshop']
    elif modo_lucro == "Apenas Lucro Vendas Diretas (60%)":
        df_filtrado = df_filtrado[df_filtrado['Canal_de_Venda'] == 'Vendas Diretas']
    elif modo_lucro == "Apenas Lucro TikTok Shop (40%)":
        df_filtrado = df_filtrado[df_filtrado['Canal_de_Venda'] == 'TikTok Shop']
    
    if modo_filtro == "Filtro Geral por Mês/Ano":
        anos = ["Todos"] + sorted(df_vendas['Ano'].unique().tolist(), reverse=True)
        meses_disponiveis = sorted(df_vendas['Mês'].unique().tolist())
        
        ano_selecionado = st.sidebar.selectbox("Ano", anos)
        mes_selecionado = st.sidebar.selectbox("Mês", ["Todos"] + meses_disponiveis, format_func=lambda x: meses_dict.get(x, x))
        
        if ano_selecionado != "Todos": df_filtrado = df_filtrado[df_filtrado['Ano'] == ano_selecionado]
        if mes_selecionado != "Todos": df_filtrado = df_filtrado[df_filtrado['Mês'] == mes_selecionado]
    else:
        min_data = df_vendas['Data_Venda'].min().date()
        max_data = df_vendas['Data_Venda'].max().date()
        data_inicio, data_fim = st.sidebar.date_input("Período Personalizado", [min_data, max_data], min_value=min_data, max_value=max_data)
        df_filtrado = df_filtrado[(df_filtrado['Data_Venda'].dt.date >= data_inicio) & (df_filtrado['Data_Venda'].dt.date <= data_fim)]
        mes_selecionado = "Todos"

    if canal_selecionado != "Todos": 
        df_filtrado = df_filtrado[df_filtrado['Canal_de_Venda'] == canal_selecionado]



with st.sidebar.expander("🛠️ Raio-X de Planilhas"):
    for log in logs: st.write(log)

# --- 4. MÉTRICAS E CARDS PRINCIPAIS ---
faturamento_atual = df_filtrado['Valor_Final'].sum() if not df_filtrado.empty else 0.0
meta_alvo = meta_mensal_salva if mes_selecionado != "Todos" else meta_anual
rotulo_meta = f"Mensal ({meses_dict.get(mes_selecionado, '')})" if mes_selecionado != "Todos" else "Anual"

falta_faturar = max(0.0, meta_alvo - faturamento_atual)
progresso_percentual = min(1.0, faturamento_atual / meta_alvo) if meta_alvo > 0 else 0

col1, col2, col3, col4, col5 = st.columns(5)
with col1: st.metric("Faturamento Selecionado", f"R$ {faturamento_atual:,.2f}".replace(',', 'X').replace('.', ',').replace('X', '.'))
with col2: st.metric(f"Meta {rotulo_meta}", f"R$ {meta_alvo:,.2f}".replace(',', 'X').replace('.', ',').replace('X', '.'))
with col3: st.metric("Falta Faturar", f"R$ {falta_faturar:,.2f}".replace(',', 'X').replace('.', ',').replace('X', '.'))
with col4: st.metric("Pedidos Realizados", len(df_filtrado))
with col5: st.metric("Progresso da Meta", f"{progresso_percentual*100:.1f}%")

st.markdown("### 📈 Termômetro de Desempenho")
st.progress(progresso_percentual)

# --- 5. GRÁFICOS OTIMIZADOS PARA LEITURA ---
if not df_vendas.empty:
    st.markdown("---")
    st.markdown("### 📊 Análise de Desempenho")
    
    col_graf1, col_graf2 = st.columns(2)
    
    with col_graf1:
        df_tempo = df_filtrado.groupby(df_filtrado['Data_Venda'].dt.date)['Valor_Final'].sum().reset_index()
        fig_tempo = px.bar(
            df_tempo, x='Data_Venda', y='Valor_Final', 
            title="Evolução Diária do Faturamento", 
            labels={'Data_Venda': 'Data do Pedido', 'Valor_Final': 'Faturamento (R$)'}, 
            color_discrete_sequence=['#D37643']
        )
        fig_tempo.update_layout(
            paper_bgcolor='rgba(0,0,0,0)', plot_bgcolor='rgba(0,0,0,0)',
            font=dict(color='#E6EDF3', size=12),
            xaxis=dict(showgrid=False, tickformat='%d/%m'),
            yaxis=dict(showgrid=True, gridcolor='#30363D'),
            hovermode="x unified"
        )
        st.plotly_chart(fig_tempo, use_container_width=True)
        
    with col_graf2:
        df_canal = df_filtrado.groupby('Canal_de_Venda')['Valor_Final'].sum().reset_index()
        fig_canal = px.pie(
            df_canal, values='Valor_Final', names='Canal_de_Venda', hole=0.5, 
            title="Participação por Canal de Venda", 
            color_discrete_sequence=['#D37643', '#58A6FF', '#3FB950', '#D29922']
        )
        fig_canal.update_traces(textposition='inside', textinfo='percent+label', textfont_size=14)
        fig_canal.update_layout(
            paper_bgcolor='rgba(0,0,0,0)', plot_bgcolor='rgba(0,0,0,0)',
            font=dict(color='#E6EDF3', size=12),
            showlegend=True,
            legend=dict(orientation="h", yanchor="bottom", y=-0.2, xanchor="center", x=0.5)
        )
        st.plotly_chart(fig_canal, use_container_width=True)

    # --- COMPARADOR DE MESES COM LEGENDAS DINÂMICAS ---
    st.markdown("---")
    st.markdown("### ⚖️ Comparativo Customizado entre Meses (Curva Acumulada)")
    
    meses_disponiveis = sorted(df_vendas['Mês'].unique().tolist())
    
    c1, c2 = st.columns(2)
    with c1:
        mes_a = st.selectbox("Mês Base (Principal)", meses_disponiveis, index=len(meses_disponiveis)-1, format_func=lambda x: meses_dict.get(x, x), key='comp_a')
    with c2:
        mes_b = st.selectbox("Mês para Comparar", meses_disponiveis, index=max(0, len(meses_disponiveis)-2), format_func=lambda x: meses_dict.get(x, x), key='comp_b')

    df_ma = df_vendas[df_vendas['Mês'] == mes_a].groupby('Dia')['Valor_Final'].sum().cumsum().reset_index(name='Acumulado_A')
    df_mb = df_vendas[df_vendas['Mês'] == mes_b].groupby('Dia')['Valor_Final'].sum().cumsum().reset_index(name='Acumulado_B')

    df_comp = pd.merge(pd.DataFrame({'Dia': range(1, 32)}), df_ma, on='Dia', how='left')
    df_comp = pd.merge(df_comp, df_mb, on='Dia', how='left').fillna(0)

    fig_comp = go.Figure()
    fig_comp.add_trace(go.Scatter(
        x=df_comp['Dia'], y=df_comp['Acumulado_A'], mode='lines+markers', 
        name=f"Base: {meses_dict.get(mes_a, '')}", 
        line=dict(color='#D37643', width=3.5), marker=dict(size=6)
    ))
    fig_comp.add_trace(go.Scatter(
        x=df_comp['Dia'], y=df_comp['Acumulado_B'], mode='lines+markers', 
        name=f"Comparação: {meses_dict.get(mes_b, '')}", 
        line=dict(color='#58A6FF', width=3.5), marker=dict(size=6)
    ))
    
    fig_comp.update_layout(
        title=f"Evolução Acumulada: {meses_dict.get(mes_a, '')} (Laranja) vs {meses_dict.get(mes_b, '')} (Azul)",
        xaxis_title="Dia do Mês (1 a 31)",
        yaxis_title="Faturamento Acumulado (R$)",
        paper_bgcolor='rgba(0,0,0,0)',
        plot_bgcolor='rgba(0,0,0,0)',
        font=dict(color='#E6EDF3', size=12),
        xaxis=dict(showgrid=True, gridcolor='#30363D'),
        yaxis=dict(showgrid=True, gridcolor='#30363D'),
        hovermode="x unified",
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1)
    )
    st.plotly_chart(fig_comp, use_container_width=True)

    if not df_canal.empty and faturamento_atual > 0:
        melhor_canal = df_canal.loc[df_canal['Valor_Final'].idxmax()]
        st.success(f"💡 **Insight Estratégico:** O seu melhor canal no filtro selecionado é a **{melhor_canal['Canal_de_Venda']}**, responsável por **R$ {melhor_canal['Valor_Final']:,.2f}** do faturamento.".replace(',', 'X').replace('.', ',').replace('X', '.'))

st.markdown("---")
if not df_filtrado.empty:
    st.markdown(f"### 📋 Dados Detalhados ({len(df_filtrado)} registos encontrados)")
    st.dataframe(df_filtrado, use_container_width=True)

    # --- DRE GERENCIAL: COMPARATIVO FATURAMENTO VS LUCRO ---
st.markdown("---")
st.markdown("### 🏛️ DRE Gerencial: Faturamento vs. Lucro por Canal")

if not df_filtrado.empty:
    df_dre = df_filtrado.groupby('Canal_de_Venda').agg(
        Pedidos=('Valor_Final', 'count'),
        Faturamento_Total=('Valor_Final', 'sum'),
        Margem_Media=('Margem_Lucro_%', 'mean'),
        Lucro_Total=('Lucro_Estimado', 'sum')
    ).reset_index()
    
    df_dre_exibicao = df_dre.copy()
    df_dre_exibicao['Faturamento_Total'] = df_dre_exibicao['Faturamento_Total'].apply(lambda x: f"R$ {x:,.2f}".replace(',', 'X').replace('.', ',').replace('X', '.'))
    df_dre_exibicao['Lucro_Total'] = df_dre_exibicao['Lucro_Total'].apply(lambda x: f"R$ {x:,.2f}".replace(',', 'X').replace('.', ',').replace('X', '.'))
    df_dre_exibicao['Margem_Media'] = df_dre_exibicao['Margem_Media'].apply(lambda x: f"{x:.1f}%")
    
    col_t1, col_t2 = st.columns(2)
    with col_t1:
        st.markdown("#### 📈 Faturamento por Canal")
        st.dataframe(df_dre_exibicao[['Canal_de_Venda', 'Pedidos', 'Faturamento_Total']], use_container_width=True, hide_index=True)
    with col_t2:
        st.markdown("#### 💰 Lucro Líquido por Canal")
        st.dataframe(df_dre_exibicao[['Canal_de_Venda', 'Margem_Media', 'Lucro_Total']], use_container_width=True, hide_index=True)