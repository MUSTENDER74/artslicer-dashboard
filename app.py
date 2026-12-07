import io
import json
import os
import re
import shutil
from pathlib import Path

import openpyxl
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st
from google.oauth2 import service_account
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseDownload, MediaIoBaseUpload

# ============================================================
# CONFIGURAÇÃO DA PÁGINA
# ============================================================
st.set_page_config(
    page_title="Dashboard ArtSlicer 3D",
    page_icon="🚀",
    layout="wide",
)


def obter_secret(chave, padrao=None):
    """Lê um valor de st.secrets com segurança (funciona na nuvem e localmente)."""
    try:
        if chave in st.secrets:
            return st.secrets[chave]
    except Exception:
        pass
    return padrao


# ============================================================
# ESTILO (TEMA ESCURO ARTSLICER 3D)
# ============================================================
st.markdown(
    """
    <style>
    .stApp { background-color: #0E1117 !important; color: #E6EDF3 !important; }
    h1, h2, h3, h4, h5, h6, p, span, label { color: #E6EDF3 !important; }
    [data-testid="stSidebar"] {
        background-color: #161B22 !important;
        border-right: 1px solid #30363D;
    }
    [data-testid="stSidebar"] p,
    [data-testid="stSidebar"] span,
    [data-testid="stSidebar"] label,
    [data-testid="stSidebar"] h1,
    [data-testid="stSidebar"] h2,
    [data-testid="stSidebar"] h3 {
        color: #E6EDF3 !important;
    }
    [data-testid="stSidebar"] input,
    [data-testid="stSidebar"] select {
        color: #E6EDF3 !important;
        background-color: #21262D !important;
        border: 1px solid #30363D !important;
    }
    .stButton > button {
        background-color: #D37643 !important;
        color: white !important;
        border-radius: 10px !important;
        border: none !important;
        font-weight: bold !important;
        font-size: 16px !important;
        min-height: 44px;
        width: 100% !important;
        box-shadow: 0 4px 12px rgba(211, 118, 67, 0.3);
        transition: all 0.3s ease;
    }
    .stButton > button:hover {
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
    [data-testid="stMetricValue"] {
        color: #D37643 !important;
        font-size: 28px !important;
        font-weight: 700 !important;
    }
    [data-testid="stMetricLabel"] {
        color: #8B949E !important;
        font-size: 14px !important;
        font-weight: 600 !important;
    }
    .stSelectbox div[data-baseweb="select"] {
        background-color: #21262D !important;
        border-radius: 8px;
        border: 1px solid #30363D;
    }
    .stDateInput input {
        background-color: #21262D !important;
        color: white !important;
        border-radius: 8px;
        border: 1px solid #30363D;
    }
    hr { border-color: #30363D !important; }
    </style>
    """,
    unsafe_allow_html=True,
)


# ============================================================
# AUTENTICAÇÃO (TELA DE LOGIN PARA NUVEM E COLABORADORES)
# ============================================================
PASTA_LOCAL = r"H:\Meu Drive\PROJETO - ARTSLICER-3D\ADMINISTRATIVO\CONTROLE FINANCEIRO\0. RELATÓRIOS"
PASTA_NUVEM = "dados_drive_nuvem"
NOME_ARQUIVO_META = "config_meta.json"
RODANDO_LOCAL = os.path.exists(PASTA_LOCAL)


def checar_login():
    """Exige login usando [usuarios] do st.secrets. Libera direto no PC local se sem secrets."""
    usuarios = obter_secret("usuarios")

    if not usuarios:
        if RODANDO_LOCAL:
            st.session_state["autenticado"] = True
            st.session_state["usuario_atual"] = "Local"
            return True
        st.error(
            "⚠️ Acesso bloqueado por segurança: configure a seção `[usuarios]` "
            "em **Settings → Secrets** no Streamlit Cloud."
        )
        return False

    if st.session_state.get("autenticado"):
        return True

    col_esq, col_centro, col_dir = st.columns([1, 1.2, 1])
    with col_centro:
        st.markdown("<br>", unsafe_allow_html=True)
        st.title("🔒 Acesso Restrito")
        st.markdown("**Painel de Metas Consolidado - ArtSlicer 3D**")

        with st.form("form_login"):
            usuario = st.text_input("Usuário", placeholder="Digite seu usuário")
            senha = st.text_input("Senha", type="password", placeholder="Digite sua senha")
            entrar = st.form_submit_button("Entrar")

        if entrar:
            usuario_limpo = usuario.strip()
            if usuario_limpo in usuarios and str(usuarios[usuario_limpo]) == senha:
                st.session_state["autenticado"] = True
                st.session_state["usuario_atual"] = usuario_limpo
                st.rerun()
            else:
                st.error("Usuário ou senha incorretos.")

    return False


if not checar_login():
    st.stop()


# ============================================================
# CONEXÃO COM GOOGLE DRIVE (API OFICIAL + LOCAL)
# ============================================================
LINK_PASTA_DRIVE = obter_secret(
    "LINK_PASTA_DRIVE",
    os.getenv("ARTSLICER_LINK_DRIVE", ""),
)


def extrair_id_pasta(link_ou_id: str) -> str:
    """Extrai o ID da pasta a partir de um link do Google Drive ou retorna o próprio ID."""
    match = re.search(r"/folders/([a-zA-Z0-9_-]+)", str(link_ou_id))
    return match.group(1) if match else str(link_ou_id).strip()


def criar_servico_drive(creds_info: dict):
    """Inicializa o cliente da Google Drive API com permissão de leitura e gravação."""
    creds = service_account.Credentials.from_service_account_info(
        creds_info,
        scopes=["https://www.googleapis.com/auth/drive"],
    )
    return build("drive", "v3", credentials=creds)


def carregar_meta_persistente(padrao: float = 15000.0) -> float:
    """Lê a meta salva na pasta local (PC) ou no Google Drive (Nuvem)."""
    caminho_local_meta = os.path.join(PASTA_LOCAL, NOME_ARQUIVO_META)
    if os.path.exists(caminho_local_meta):
        try:
            with open(caminho_local_meta, "r", encoding="utf-8") as f:
                dados = json.load(f)
                return float(dados.get("meta_mensal", padrao))
        except Exception:
            pass

    creds_secret = obter_secret("gcp_service_account")
    if creds_secret and LINK_PASTA_DRIVE and "COLE_AQUI" not in LINK_PASTA_DRIVE:
        try:
            service = criar_servico_drive(dict(creds_secret))
            folder_id = extrair_id_pasta(LINK_PASTA_DRIVE)
            resp = (
                service.files()
                .list(
                    q=(
                        f"name = '{NOME_ARQUIVO_META}' and "
                        f"'{folder_id}' in parents and trashed = false"
                    ),
                    fields="files(id)",
                )
                .execute()
            )
            arquivos = resp.get("files", [])
            if arquivos:
                request = service.files().get_media(fileId=arquivos[0]["id"])
                buffer = io.BytesIO()
                downloader = MediaIoBaseDownload(buffer, request)
                done = False
                while not done:
                    _, done = downloader.next_chunk()
                buffer.seek(0)
                dados = json.loads(buffer.read().decode("utf-8"))
                return float(dados.get("meta_mensal", padrao))
        except Exception:
            pass

    if os.path.exists(NOME_ARQUIVO_META):
        try:
            with open(NOME_ARQUIVO_META, "r", encoding="utf-8") as f:
                dados = json.load(f)
                return float(dados.get("meta_mensal", padrao))
        except Exception:
            pass

    return padrao


def salvar_meta_persistente(nova_meta: float):
    """Grava a meta em config_meta.json na pasta local (PC) e no Google Drive (Nuvem)."""
    conteudo_json = json.dumps({"meta_mensal": float(nova_meta)}, indent=2)

    if os.path.exists(PASTA_LOCAL):
        try:
            caminho_local_meta = os.path.join(PASTA_LOCAL, NOME_ARQUIVO_META)
            with open(caminho_local_meta, "w", encoding="utf-8") as f:
                f.write(conteudo_json)
            return True, "Meta salva e sincronizada com a pasta do Google Drive!"
        except Exception as erro:
            return False, f"Erro ao salvar meta localmente: {erro}"

    try:
        with open(NOME_ARQUIVO_META, "w", encoding="utf-8") as f:
            f.write(conteudo_json)
    except Exception:
        pass

    creds_secret = obter_secret("gcp_service_account")
    if creds_secret and LINK_PASTA_DRIVE and "COLE_AQUI" not in LINK_PASTA_DRIVE:
        try:
            service = criar_servico_drive(dict(creds_secret))
            folder_id = extrair_id_pasta(LINK_PASTA_DRIVE)
            resp = (
                service.files()
                .list(
                    q=(
                        f"name = '{NOME_ARQUIVO_META}' and "
                        f"'{folder_id}' in parents and trashed = false"
                    ),
                    fields="files(id)",
                )
                .execute()
            )
            arquivos = resp.get("files", [])
            media = MediaIoBaseUpload(
                io.BytesIO(conteudo_json.encode("utf-8")),
                mimetype="application/json",
                resumable=False,
            )

            if arquivos:
                service.files().update(
                    fileId=arquivos[0]["id"],
                    media_body=media,
                ).execute()
            else:
                service.files().create(
                    body={"name": NOME_ARQUIVO_META, "parents": [folder_id]},
                    media_body=media,
                    fields="id",
                ).execute()

            return True, "Meta salva permanentemente no Google Drive!"
        except Exception as erro:
            return (
                False,
                "Não foi possível gravar no Google Drive. Confira se "
                "`leitor-dashboard@...` está como **Editor** na pasta "
                f"`0. RELATÓRIOS`. ({erro})",
            )

    return False, "Meta salva apenas nesta sessão (Drive não configurado)."


def baixar_pasta_drive_api(folder_id: str, destino_local: str, creds_info: dict):
    """Baixa recursivamente todos os arquivos e subpastas via Google Drive API."""
    service = criar_servico_drive(creds_info)

    def _baixar_recursivo(id_pasta: str, caminho_atual: str):
        os.makedirs(caminho_atual, exist_ok=True)
        page_token = None
        while True:
            resp = (
                service.files()
                .list(
                    q=f"'{id_pasta}' in parents and trashed = false",
                    fields="nextPageToken, files(id, name, mimeType)",
                    pageToken=page_token,
                )
                .execute()
            )

            for item in resp.get("files", []):
                nome = item["name"]
                mime = item["mimeType"]
                item_id = item["id"]

                if nome == NOME_ARQUIVO_META:
                    continue

                if mime == "application/vnd.google-apps.folder":
                    _baixar_recursivo(item_id, os.path.join(caminho_atual, nome))
                elif mime == "application/vnd.google-apps.spreadsheet":
                    # Exporta Planilha Google para .xlsx
                    caminho_arquivo = os.path.join(caminho_atual, f"{nome}.xlsx")
                    request = service.files().export_media(
                        fileId=item_id,
                        mimeType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    )
                    with io.FileIO(caminho_arquivo, "wb") as fh:
                        downloader = MediaIoBaseDownload(fh, request)
                        done = False
                        while not done:
                            _, done = downloader.next_chunk()
                elif not mime.startswith("application/vnd.google-apps."):
                    # Baixa arquivos normais (.csv, .xlsx, .xls, etc.)
                    caminho_arquivo = os.path.join(caminho_atual, nome)
                    request = service.files().get_media(fileId=item_id)
                    with io.FileIO(caminho_arquivo, "wb") as fh:
                        downloader = MediaIoBaseDownload(fh, request)
                        done = False
                        while not done:
                            _, done = downloader.next_chunk()

            page_token = resp.get("nextPageToken")
            if not page_token:
                break

    _baixar_recursivo(folder_id, destino_local)


@st.cache_data(ttl=600, show_spinner="Sincronizando relatórios com o Google Drive...")
def obter_pasta_relatorios(link_drive):
    """Usa a pasta H:\\ se estiver no seu PC, ou baixa via Google Drive API na nuvem."""
    if os.path.exists(PASTA_LOCAL):
        return PASTA_LOCAL, None

    creds_secret = obter_secret("gcp_service_account")
    if not creds_secret:
        return (
            PASTA_NUVEM,
            "Credenciais `[gcp_service_account]` não configuradas em Settings → Secrets.",
        )

    if link_drive and "COLE_AQUI" not in link_drive:
        try:
            if os.path.exists(PASTA_NUVEM):
                shutil.rmtree(PASTA_NUVEM)
            os.makedirs(PASTA_NUVEM, exist_ok=True)
            folder_id = extrair_id_pasta(link_drive)
            baixar_pasta_drive_api(folder_id, PASTA_NUVEM, dict(creds_secret))
            return PASTA_NUVEM, None
        except Exception as erro:
            return PASTA_NUVEM, f"Erro ao baixar pasta do Google Drive via API: {erro}"

    return PASTA_LOCAL, "LINK_PASTA_DRIVE não configurado em Settings → Secrets."


PASTA_PADRAO_DRIVE, ERRO_SYNC_DRIVE = obter_pasta_relatorios(LINK_PASTA_DRIVE)
PASTA_RELATORIOS = os.getenv("ARTSLICER_PASTA_RELATORIOS", PASTA_PADRAO_DRIVE)

MARGENS_POR_CANAL = {
    "Shopee": 0.35,
    "Nuvemshop": 0.55,
    "Vendas Diretas": 0.60,
    "TikTok Shop": 0.40,
}

MESES = {
    1: "Janeiro", 2: "Fevereiro", 3: "Março", 4: "Abril",
    5: "Maio", 6: "Junho", 7: "Julho", 8: "Agosto",
    9: "Setembro", 10: "Outubro", 11: "Novembro", 12: "Dezembro",
}

st.title("🚀 Painel de Metas Consolidado - ArtSlicer 3D")
st.markdown(
    "Ambiente de alta performance para monitoramento de faturamento, metas e ritmo de vendas."
)

if ERRO_SYNC_DRIVE:
    st.warning(f"⚠️ {ERRO_SYNC_DRIVE}")


# ============================================================
# FUNÇÕES DE IMPORTAÇÃO E TRATAMENTO
# ============================================================
def parse_currency(value):
    """Converte valores monetários brasileiros, BRL (TikTok) ou numéricos para float."""
    if pd.isna(value):
        return 0.0

    if isinstance(value, (int, float)):
        return float(value)

    text = (
        str(value)
        .strip()
        .replace("R$", "")
        .replace("BRL", "")
        .replace("brl", "")
        .replace(" ", "")
    )
    if not text:
        return 0.0

    if "," in text and "." in text:
        if text.rfind(",") > text.rfind("."):
            text = text.replace(".", "").replace(",", ".")
        else:
            text = text.replace(",", "")
    elif "," in text:
        text = text.replace(".", "").replace(",", ".")

    try:
        return float(text)
    except (TypeError, ValueError):
        return 0.0


def identificar_canal(pasta):
    """Identifica o canal pelo nome da pasta ou do arquivo."""
    caminho = str(pasta).lower()
    if "shopee" in caminho:
        return "Shopee"
    if "nuvemshop" in caminho or "nuvenshop" in caminho or "total" in caminho:
        return "Nuvemshop"
    if (
        "tik tok" in caminho
        or "tiktok" in caminho
        or "tik_tok" in caminho
        or "tik" in caminho
    ):
        return "TikTok Shop"
    if (
        "vendas pessoais" in caminho
        or "vendas diretas" in caminho
        or "controle" in caminho
    ):
        return "Vendas Diretas"
    return "Vendas Diretas"


def ler_csv(caminho):
    """Tenta ler CSV com separadores e codificações comuns no Brasil."""
    tentativas = [
        {"sep": ",", "encoding": "utf-8-sig"},
        {"sep": ";", "encoding": "utf-8-sig"},
        {"sep": ";", "encoding": "latin1"},
        {"sep": ",", "encoding": "latin1"},
    ]
    ultimo_erro = None

    for parametros in tentativas:
        try:
            dataframe = pd.read_csv(
                caminho,
                on_bad_lines="skip",
                **parametros,
            )
            if len(dataframe.columns) > 1:
                return dataframe
        except (UnicodeDecodeError, pd.errors.ParserError, OSError) as erro:
            ultimo_erro = erro

    if ultimo_erro:
        raise ultimo_erro
    return pd.read_csv(
        caminho, sep=";", encoding="latin1", on_bad_lines="skip"
    )


def ler_excel(caminho, canal):
    """Lê Excel com padrão fixo traduzido para TikTok Shop e leitor dinâmico para Shopee/Outros."""
    nome_arq = os.path.basename(caminho).upper()
    eh_tiktok = (
        canal == "TikTok Shop" or "TIK" in nome_arq or "TIKTOK" in nome_arq
    )

    # ==========================================================
    # PADRÃO FIXO EXCLUSIVO E TRADUZIDO PARA TIKTOK SHOP
    # ==========================================================
    if eh_tiktok:
        wb = openpyxl.load_workbook(caminho, data_only=True)
        ws = wb[wb.sheetnames[0]]
        for nome_aba in wb.sheetnames:
            if "sku" in nome_aba.lower() or "order" in nome_aba.lower():
                ws = wb[nome_aba]
                break

        linhas_validas = []
        for row in ws.iter_rows(values_only=True):
            linha_str = [
                str(cell).strip() if cell is not None else "" for cell in row
            ]
            texto_completo = " ".join(linha_str)

            if not any(linha_str):
                continue
            if (
                "platform unique" in texto_completo.lower()
                or "order id" in linha_str[0].lower()
            ):
                continue

            if "BRL" in texto_completo.upper():
                linhas_validas.append(linha_str)
        wb.close()

        if not linhas_validas:
            return pd.DataFrame()

        df_tik = pd.DataFrame(linhas_validas)

        cols_brl = [
            col
            for col in df_tik.columns
            if df_tik[col].astype(str).str.upper().str.contains("BRL").any()
        ]
        col_valor_idx = cols_brl[4] if len(cols_brl) >= 5 else cols_brl[0]

        datas_encontradas = None
        padrao_data = re.compile(
            r"(\d{2}/\d{2}/\d{4})|(\d{4}-\d{2}-\d{2})"
        )
        for col in df_tik.columns:
            amostra = " ".join(df_tik[col].head(5).astype(str).tolist())
            if padrao_data.search(amostra):
                datas_col = []
                for val in df_tik[col].astype(str):
                    m_br = re.search(r"(\d{2})/(\d{2})/(\d{4})", val)
                    m_iso = re.search(r"(\d{4})-(\d{2})-(\d{2})", val)
                    if m_br:
                        datas_col.append(
                            f"{m_br.group(1)}/{m_br.group(2)}/{m_br.group(3)}"
                        )
                    elif m_iso:
                        datas_col.append(
                            f"{m_iso.group(3)}/{m_iso.group(2)}/{m_iso.group(1)}"
                        )
                    else:
                        datas_col.append(None)
                if any(datas_col):
                    datas_encontradas = datas_col
                    break

        mapa_meses = {
            "JANEIRO": "01",
            "FEVEREIRO": "02",
            "MARCO": "03",
            "MARÇO": "03",
            "ABRIL": "04",
            "MAIO": "05",
            "JUNHO": "06",
            "JULHO": "07",
            "AGOSTO": "08",
            "SETEMBRO": "09",
            "STEMBRO": "09",
            "OUTUBRO": "10",
            "NOVEMBRO": "11",
            "DEZEMBRO": "12",
        }
        mes_num = "11"
        for m_nome, m_num in mapa_meses.items():
            if m_nome in nome_arq:
                mes_num = m_num
                break
        ano_match = re.search(r"202\d", nome_arq)
        ano_num = ano_match.group(0) if ano_match else "2026"
        data_padrao_br = f"01/{mes_num}/{ano_num}"

        lista_datas_final = (
            [d if d else data_padrao_br for d in datas_encontradas]
            if datas_encontradas
            else [data_padrao_br] * len(df_tik)
        )

        col_prod_idx = 8 if df_tik.shape[1] > 8 else 0
        col_status_idx = 2 if df_tik.shape[1] > 2 else 0
        col_var_idx = 9 if df_tik.shape[1] > 9 else 0
        col_qtd_idx = 11 if df_tik.shape[1] > 11 else 0

        df_pronto = pd.DataFrame()
        df_pronto["ID do pedido"] = df_tik[0]
        df_pronto["Status do pedido"] = df_tik[col_status_idx]
        df_pronto["Data de criação do pedido"] = lista_datas_final
        df_pronto["data"] = lista_datas_final
        df_pronto["Nome do Produto"] = df_tik[col_prod_idx]
        df_pronto["produto"] = df_tik[col_prod_idx]
        df_pronto["Nome da variação"] = df_tik[col_var_idx]
        df_pronto["Quantidade"] = pd.to_numeric(
            df_tik[col_qtd_idx], errors="coerce"
        ).fillna(1)
        df_pronto["Subtotal do produto"] = df_tik[col_valor_idx]
        df_pronto["Preço acordado"] = df_tik[col_valor_idx]
        df_pronto["valor"] = df_tik[col_valor_idx]
        df_pronto["total"] = df_tik[col_valor_idx]
        df_pronto["vendas"] = df_tik[col_valor_idx]
        df_pronto["Canal"] = "TikTok Shop"
        df_pronto["canal_de_venda"] = "TikTok Shop"
        return df_pronto

    # ==========================================================
    # LEITOR PADRÃO PARA SHOPEE E VENDAS DIRETAS
    # ==========================================================
    arquivo_excel = pd.ExcelFile(caminho)
    primeira_aba = arquivo_excel.sheet_names[0]
    bruto = pd.read_excel(caminho, sheet_name=primeira_aba, header=None)

    linha_cabecalho = 0
    for indice, linha in bruto.head(15).iterrows():
        valores = [
            str(v).strip().lower() for v in linha.tolist() if pd.notna(v)
        ]
        texto_linha = " ".join(valores)
        if "data" in texto_linha and (
            "vendas" in texto_linha
            or "pedido" in texto_linha
            or "subtotal" in texto_linha
        ):
            linha_cabecalho = indice
            break

    df = pd.read_excel(
        caminho, sheet_name=primeira_aba, skiprows=linha_cabecalho
    )
    df.columns = [str(c).strip() for c in df.columns]
    return df


def localizar_coluna(colunas, opcoes):
    """Retorna a primeira coluna que corresponda aos nomes conhecidos."""
    colunas_limpas = [str(c).strip().lower() for c in colunas if pd.notna(c)]
    for opcao in opcoes:
        op_lower = str(opcao).strip().lower()
        if op_lower in colunas_limpas:
            return op_lower
        for col in colunas_limpas:
            if op_lower in col:
                return col
    return None


@st.cache_data(show_spinner="Lendo e consolidando os relatórios...")
def carregar_dados_consolidados(pasta_principal):
    dados = []
    diagnostico = []

    pasta = Path(pasta_principal).expanduser()
    if not pasta.exists():
        return pd.DataFrame(), [
            f"❌ Pasta não encontrada: {pasta}. Ajuste o caminho na barra lateral."
        ]

    extensoes = {".csv", ".xlsx", ".xls"}

    for caminho in pasta.rglob("*"):
        if not caminho.is_file():
            continue
        if caminho.name.startswith(("~$", ".", "~")):
            continue
        if caminho.suffix.lower() not in extensoes:
            continue

        canal = identificar_canal(caminho.parent)

        try:
            if caminho.suffix.lower() == ".csv":
                dataframe = ler_csv(caminho)
            else:
                dataframe = ler_excel(caminho, canal)

            if dataframe is None or dataframe.empty:
                diagnostico.append(f"⚠️ {caminho.name}: arquivo vazio.")
                continue

            dataframe.columns = (
                dataframe.columns.astype(str).str.strip().str.lower()
            )

            coluna_valor = localizar_coluna(
                dataframe.columns,
                [
                    "valor pago?",
                    "vendas (pedidos pagos) (brl)",
                    "total",
                    "valor total",
                    "valor_final",
                    "subtotal",
                    "valor",
                    "preço",
                    "preco",
                ],
            )
            coluna_data = localizar_coluna(
                dataframe.columns,
                [
                    "data da venda?",
                    "data",
                    "data de criação do pedido",
                    "carimbo de data/hora",
                    "data de criacao do pedido",
                    "created_at",
                    "created at",
                ],
            )

            if coluna_valor is None or coluna_data is None:
                diagnostico.append(
                    f"❌ {caminho.name}: não encontrei as colunas de data e valor. "
                    f"Colunas disponíveis: {list(dataframe.columns)[:8]}"
                )
                continue

            dataframe = dataframe.rename(
                columns={
                    coluna_valor: "Valor_Final",
                    coluna_data: "Data_Venda",
                }
            ).copy()

            dataframe["Valor_Final"] = dataframe["Valor_Final"].apply(parse_currency)
            dataframe["Data_Venda"] = pd.to_datetime(
                dataframe["Data_Venda"],
                errors="coerce",
                dayfirst=True,
            )
            dataframe = dataframe.dropna(subset=["Data_Venda"])
            dataframe = dataframe[dataframe["Valor_Final"] > 0].copy()

            if dataframe.empty:
                diagnostico.append(
                    f"⚠️ {caminho.name}: nenhuma venda válida após o tratamento."
                )
                continue

            dataframe["Dia"] = dataframe["Data_Venda"].dt.day
            dataframe["Mês"] = dataframe["Data_Venda"].dt.month
            dataframe["Ano"] = dataframe["Data_Venda"].dt.year
            dataframe["Semana_do_Ano"] = (
                dataframe["Data_Venda"].dt.isocalendar().week.astype(int)
            )
            dataframe["Canal_de_Venda"] = canal

            margem = MARGENS_POR_CANAL.get(canal, 0.50)
            dataframe["Margem_Lucro_%"] = margem * 100
            dataframe["Lucro_Estimado"] = dataframe["Valor_Final"] * margem

            colunas_finais = [
                "Data_Venda",
                "Canal_de_Venda",
                "Valor_Final",
                "Margem_Lucro_%",
                "Lucro_Estimado",
                "Dia",
                "Mês",
                "Ano",
                "Semana_do_Ano",
            ]
            dados.append(dataframe[colunas_finais])
            diagnostico.append(
                f"✅ {caminho.name} ({canal}): {len(dataframe)} registros."
            )

        except Exception as erro:
            diagnostico.append(f"⚠️ {caminho.name}: erro na leitura: {erro}")

    if not dados:
        return pd.DataFrame(), diagnostico

    consolidado = pd.concat(dados, ignore_index=True)
    consolidado = consolidado.drop_duplicates()
    consolidado = consolidado.sort_values("Data_Venda").reset_index(drop=True)
    return consolidado, diagnostico


def formatar_reais(valor):
    return f"R$ {valor:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def converter_data_segura(serie):
    s = serie.astype(str).str.strip()
    mask_iso = s.str.match(r"^\d{4}-\d{2}-\d{2}")
    res = pd.Series(pd.NaT, index=s.index, dtype="datetime64[ns]")
    res[mask_iso] = pd.to_datetime(s[mask_iso], errors="coerce")
    res[~mask_iso] = pd.to_datetime(s[~mask_iso], dayfirst=True, errors="coerce")
    return res


# ============================================================
# ESTADO DA META E CONFIGURAÇÃO DA PASTA
# ============================================================
if "meta_mensal" not in st.session_state:
    st.session_state.meta_mensal = carregar_meta_persistente(15000.0)
if "editando_meta" not in st.session_state:
    st.session_state.editando_meta = False

if obter_secret("usuarios"):
    usuario_logado = st.session_state.get("usuario_atual", "")
    st.sidebar.markdown(f"👤 Conectado como: **{usuario_logado}**")
    if st.sidebar.button("🚪 Sair"):
        st.session_state["autenticado"] = False
        st.session_state["usuario_atual"] = None
        st.rerun()
    st.sidebar.markdown("---")

st.sidebar.markdown("### 📁 Origem dos Relatórios")
pasta_relatorios = st.sidebar.text_input(
    "Caminho da pasta",
    value=PASTA_RELATORIOS,
    help="Informe o caminho local ou sincronizado do Google Drive.",
)
if st.sidebar.button("🔄 Recarregar relatórios"):
    obter_pasta_relatorios.clear()
    carregar_dados_consolidados.clear()
    st.session_state.meta_mensal = carregar_meta_persistente(
        st.session_state.meta_mensal
    )
    st.rerun()

df_vendas, logs = carregar_dados_consolidados(pasta_relatorios)


# ============================================================
# SIDEBAR: METAS (PERSISTENTE NO GOOGLE DRIVE)
# ============================================================
st.sidebar.markdown("---")
st.sidebar.markdown("### 🎯 Gestão de Metas")

if st.session_state.editando_meta:
    nova_meta = st.sidebar.number_input(
        "Nova Meta Mensal (R$)",
        min_value=0.0,
        value=float(st.session_state.meta_mensal),
        step=500.0,
    )
    if st.sidebar.button("💾 Salvar e Trancar"):
        st.session_state.meta_mensal = nova_meta
        st.session_state.editando_meta = False
        salvo_ok, msg_meta = salvar_meta_persistente(nova_meta)
        st.session_state["feedback_meta"] = (salvo_ok, msg_meta)
        st.rerun()
else:
    st.sidebar.info(
        f"🔒 Meta Mensal: {formatar_reais(st.session_state.meta_mensal)}"
    )
    if st.sidebar.button("🔓 Liberar Edição"):
        st.session_state.editando_meta = True
        st.rerun()

if "feedback_meta" in st.session_state:
    salvo_ok, msg_meta = st.session_state.pop("feedback_meta")
    if salvo_ok:
        st.sidebar.success(msg_meta)
    else:
        st.sidebar.warning(msg_meta)

meta_mensal_salva = float(st.session_state.meta_mensal)
meta_anual = meta_mensal_salva * 12


# ============================================================
# SIDEBAR: FILTROS
# ============================================================
st.sidebar.markdown("---")
st.sidebar.markdown("### 🔍 Controles e Filtros")

df_filtrado = df_vendas.copy()
mes_selecionado = "Todos"
modo_lucro = "Faturamento vs Lucro Consolidado"

if df_vendas.empty:
    st.warning(
        "Não encontrei vendas válidas. Confira o caminho da pasta e os avisos "
        "em **Raio-X de Planilhas**, na barra lateral."
    )
else:
    modo_filtro = st.sidebar.radio(
        "Modo de Seleção",
        ["Filtro Geral por Mês/Ano", "Intervalo de Datas Personalizado"],
    )

    canais_fixos = ["Shopee", "Nuvemshop", "Vendas Diretas", "TikTok Shop"]
    canais_disponiveis = sorted(
        set(df_vendas["Canal_de_Venda"].dropna().tolist() + canais_fixos)
    )
    canal_selecionado = st.sidebar.selectbox(
        "Filtrar por Canal",
        ["Todos"] + canais_disponiveis,
    )

    st.sidebar.markdown("---")
    st.sidebar.markdown("### 💰 Visão de Lucratividade")
    opcoes_lucro = [
        "Faturamento vs Lucro Consolidado",
        "Apenas Lucro Shopee (35%)",
        "Apenas Lucro Nuvemshop (55%)",
        "Apenas Lucro Vendas Diretas (60%)",
        "Apenas Lucro TikTok Shop (40%)",
    ]
    modo_lucro = st.sidebar.selectbox("Métrica Principal", opcoes_lucro)

    canal_do_modo = {
        "Apenas Lucro Shopee (35%)": "Shopee",
        "Apenas Lucro Nuvemshop (55%)": "Nuvemshop",
        "Apenas Lucro Vendas Diretas (60%)": "Vendas Diretas",
        "Apenas Lucro TikTok Shop (40%)": "TikTok Shop",
    }.get(modo_lucro)

    if canal_do_modo:
        df_filtrado = df_filtrado[
            df_filtrado["Canal_de_Venda"] == canal_do_modo
        ]

    if modo_filtro == "Filtro Geral por Mês/Ano":
        anos = ["Todos"] + sorted(
            df_vendas["Ano"].dropna().astype(int).unique().tolist(),
            reverse=True,
        )
        meses_disponiveis = sorted(
            df_vendas["Mês"].dropna().astype(int).unique().tolist()
        )

        ano_selecionado = st.sidebar.selectbox("Ano", anos)
        mes_selecionado = st.sidebar.selectbox(
            "Mês",
            ["Todos"] + meses_disponiveis,
            format_func=lambda valor: (
                MESES.get(valor, valor) if valor != "Todos" else "Todos"
            ),
        )

        if ano_selecionado != "Todos":
            df_filtrado = df_filtrado[df_filtrado["Ano"] == ano_selecionado]
        if mes_selecionado != "Todos":
            df_filtrado = df_filtrado[df_filtrado["Mês"] == mes_selecionado]
    else:
        min_data = df_vendas["Data_Venda"].min().date()
        max_data = df_vendas["Data_Venda"].max().date()
        periodo = st.sidebar.date_input(
            "Período Personalizado",
            value=(min_data, max_data),
            min_value=min_data,
            max_value=max_data,
        )

        if isinstance(periodo, (tuple, list)) and len(periodo) == 2:
            data_inicio, data_fim = periodo
            df_filtrado = df_filtrado[
                (df_filtrado["Data_Venda"].dt.date >= data_inicio)
                & (df_filtrado["Data_Venda"].dt.date <= data_fim)
            ]
        else:
            st.sidebar.info("Selecione a data inicial e a data final.")

        mes_selecionado = "Todos"

    if canal_selecionado != "Todos":
        df_filtrado = df_filtrado[
            df_filtrado["Canal_de_Venda"] == canal_selecionado
        ]

with st.sidebar.expander("🛠️ Raio-X de Planilhas", expanded=False):
    if logs:
        for log in logs:
            st.write(log)
    else:
        st.write("Nenhum arquivo de relatório foi processado.")


# ============================================================
# MÉTRICAS PRINCIPAIS
# ============================================================
faturamento_atual = (
    float(df_filtrado["Valor_Final"].sum()) if not df_filtrado.empty else 0.0
)
lucro_atual = (
    float(df_filtrado["Lucro_Estimado"].sum()) if not df_filtrado.empty else 0.0
)

meta_alvo = meta_mensal_salva if mes_selecionado != "Todos" else meta_anual
rotulo_meta = (
    f"Mensal ({MESES.get(mes_selecionado, '')})"
    if mes_selecionado != "Todos"
    else "Anual"
)
falta_faturar = max(0.0, meta_alvo - faturamento_atual)
progresso = min(1.0, faturamento_atual / meta_alvo) if meta_alvo > 0 else 0.0

col1, col2, col3, col4, col5 = st.columns(5)
col1.metric("Faturamento Selecionado", formatar_reais(faturamento_atual))
col2.metric(f"Meta {rotulo_meta}", formatar_reais(meta_alvo))
col3.metric("Falta Faturar", formatar_reais(falta_faturar))
col4.metric("Pedidos Realizados", f"{len(df_filtrado):,}".replace(",", "."))
col5.metric("Lucro Estimado", formatar_reais(lucro_atual))

st.markdown("### 📈 Termômetro de Desempenho")
st.progress(progresso, text=f"{progresso * 100:.1f}% da meta de faturamento")


# ============================================================
# GRÁFICOS E COMPARATIVO
# ============================================================
if not df_vendas.empty:
    st.markdown("---")
    st.markdown("### 📊 Análise de Desempenho")

    if df_filtrado.empty:
        st.info("Não há vendas para os filtros selecionados.")
    else:
        col_graf1, col_graf2 = st.columns(2)

        with col_graf1:
            df_tempo = (
                df_filtrado.groupby(df_filtrado["Data_Venda"].dt.date)["Valor_Final"]
                .sum()
                .reset_index()
            )
            fig_tempo = px.bar(
                df_tempo,
                x="Data_Venda",
                y="Valor_Final",
                title="Evolução Diária do Faturamento",
                labels={
                    "Data_Venda": "Data do Pedido",
                    "Valor_Final": "Faturamento (R$)",
                },
                color_discrete_sequence=["#D37643"],
            )
            fig_tempo.update_layout(
                paper_bgcolor="rgba(0,0,0,0)",
                plot_bgcolor="rgba(0,0,0,0)",
                font=dict(color="#E6EDF3", size=12),
                xaxis=dict(showgrid=False, tickformat="%d/%m"),
                yaxis=dict(showgrid=True, gridcolor="#30363D"),
                hovermode="x unified",
            )
            st.plotly_chart(fig_tempo, use_container_width=True)

        with col_graf2:
            df_canal = (
                df_filtrado.groupby("Canal_de_Venda")["Valor_Final"]
                .sum()
                .reset_index()
            )
            fig_canal = px.pie(
                df_canal,
                values="Valor_Final",
                names="Canal_de_Venda",
                hole=0.5,
                title="Participação por Canal de Venda",
                color_discrete_sequence=[
                    "#D37643", "#58A6FF", "#3FB950", "#D29922"
                ],
            )
            fig_canal.update_traces(
                textposition="inside",
                textinfo="percent+label",
                textfont_size=14,
            )
            fig_canal.update_layout(
                paper_bgcolor="rgba(0,0,0,0)",
                plot_bgcolor="rgba(0,0,0,0)",
                font=dict(color="#E6EDF3", size=12),
                showlegend=True,
                legend=dict(
                    orientation="h",
                    yanchor="bottom",
                    y=-0.2,
                    xanchor="center",
                    x=0.5,
                ),
            )
            st.plotly_chart(fig_canal, use_container_width=True)

        st.markdown("---")
        st.markdown("### ⚖️ Comparativo Customizado entre Meses (Curva Acumulada)")

        meses_disponiveis = sorted(
            df_vendas["Mês"].dropna().astype(int).unique().tolist()
        )
        c1, c2 = st.columns(2)

        with c1:
            mes_a = st.selectbox(
                "Mês Base (Principal)",
                meses_disponiveis,
                index=len(meses_disponiveis) - 1,
                format_func=lambda valor: MESES.get(valor, valor),
                key="comp_a",
            )
        with c2:
            mes_b = st.selectbox(
                "Mês para Comparar",
                meses_disponiveis,
                index=max(0, len(meses_disponiveis) - 2),
                format_func=lambda valor: MESES.get(valor, valor),
                key="comp_b",
            )

        df_ma = (
            df_vendas[df_vendas["Mês"] == mes_a]
            .groupby("Dia")["Valor_Final"].sum().cumsum()
            .reset_index(name="Acumulado_A")
        )
        df_mb = (
            df_vendas[df_vendas["Mês"] == mes_b]
            .groupby("Dia")["Valor_Final"].sum().cumsum()
            .reset_index(name="Acumulado_B")
        )

        df_comp = pd.DataFrame({"Dia": range(1, 32)})
        df_comp = df_comp.merge(df_ma, on="Dia", how="left")
        df_comp = df_comp.merge(df_mb, on="Dia", how="left").fillna(0)

        fig_comp = go.Figure()
        fig_comp.add_trace(
            go.Scatter(
                x=df_comp["Dia"],
                y=df_comp["Acumulado_A"],
                mode="lines+markers",
                name=f"Base: {MESES.get(mes_a, '')}",
                line=dict(color="#D37643", width=3.5),
                marker=dict(size=6),
            )
        )
        fig_comp.add_trace(
            go.Scatter(
                x=df_comp["Dia"],
                y=df_comp["Acumulado_B"],
                mode="lines+markers",
                name=f"Comparação: {MESES.get(mes_b, '')}",
                line=dict(color="#58A6FF", width=3.5),
                marker=dict(size=6),
            )
        )
        fig_comp.update_layout(
            title=(
                f"Evolução Acumulada: {MESES.get(mes_a, '')} "
                f"(Laranja) vs {MESES.get(mes_b, '')} (Azul)"
            ),
            xaxis_title="Dia do Mês (1 a 31)",
            yaxis_title="Faturamento Acumulado (R$)",
            paper_bgcolor="rgba(0,0,0,0)",
            plot_bgcolor="rgba(0,0,0,0)",
            font=dict(color="#E6EDF3", size=12),
            xaxis=dict(showgrid=True, gridcolor="#30363D"),
            yaxis=dict(showgrid=True, gridcolor="#30363D"),
            hovermode="x unified",
            legend=dict(
                orientation="h",
                yanchor="bottom",
                y=1.02,
                xanchor="right",
                x=1,
            ),
        )
        st.plotly_chart(fig_comp, use_container_width=True)

        if not df_canal.empty and faturamento_atual > 0:
            melhor_canal = df_canal.loc[df_canal["Valor_Final"].idxmax()]
            st.success(
                f"💡 **Insight Estratégico:** O melhor canal no filtro selecionado "
                f"é **{melhor_canal['Canal_de_Venda']}**, responsável por "
                f"**{formatar_reais(melhor_canal['Valor_Final'])}** do faturamento."
            )


# ============================================================
# DADOS DETALHADOS E DRE
# ============================================================
st.markdown("---")
if not df_filtrado.empty:
    st.markdown(f"### 📋 Dados Detalhados ({len(df_filtrado)} registros encontrados)")
    st.dataframe(df_filtrado, use_container_width=True)

st.markdown("---")
st.markdown("### 🏛️ DRE Gerencial: Faturamento vs. Lucro por Canal")

if not df_filtrado.empty:
    df_dre = (
        df_filtrado.groupby("Canal_de_Venda")
        .agg(
            Pedidos=("Valor_Final", "count"),
            Faturamento_Total=("Valor_Final", "sum"),
            Margem_Media=("Margem_Lucro_%", "mean"),
            Lucro_Total=("Lucro_Estimado", "sum"),
        )
        .reset_index()
    )

    df_dre_exibicao = df_dre.copy()
    df_dre_exibicao["Faturamento_Total"] = (
        df_dre_exibicao["Faturamento_Total"].apply(formatar_reais)
    )
    df_dre_exibicao["Lucro_Total"] = (
        df_dre_exibicao["Lucro_Total"].apply(formatar_reais)
    )
    df_dre_exibicao["Margem_Media"] = (
        df_dre_exibicao["Margem_Media"].map(lambda valor: f"{valor:.1f}%")
    )

    col_t1, col_t2 = st.columns(2)
    with col_t1:
        st.markdown("#### 📈 Faturamento por Canal")
        st.dataframe(
            df_dre_exibicao[
                ["Canal_de_Venda", "Pedidos", "Faturamento_Total"]
            ],
            use_container_width=True,
            hide_index=True,
        )

    with col_t2:
        st.markdown("#### 💰 Lucro Estimado por Canal")
        st.dataframe(
            df_dre_exibicao[
                ["Canal_de_Venda", "Margem_Media", "Lucro_Total"]
            ],
            use_container_width=True,
            hide_index=True,
        )
else:
    st.info("A DRE será exibida quando houver vendas válidas nos filtros.")


# ============================================================
# SEÇÃO: EVOLUÇÃO DE FATURAMENTO POR IMPRESSORA
# ============================================================
st.markdown("---")
st.subheader("🖨️ Desempenho e Faturamento por Impressora")

col_ctrl1, col_ctrl2 = st.columns([1, 2])

with col_ctrl1:
    qtd_impressoras = st.number_input(
        "Número de Impressoras:",
        min_value=1,
        max_value=100,
        value=1,
        step=1,
        key="input_imp_grafico",
    )

with col_ctrl2:
    granularidade = st.radio(
        "Agrupar visualização por:",
        options=["Diário", "Mensal", "Anual"],
        horizontal=True,
        index=1,
        key="radio_gran_grafico",
    )

if not df_filtrado.empty:
    df_imp = df_filtrado.copy()
    df_imp["Data_dt"] = converter_data_segura(df_imp["Data_Venda"])
    df_imp = df_imp.dropna(subset=["Data_dt"])

    if granularidade == "Diário":
        df_imp["Periodo"] = df_imp["Data_dt"].dt.strftime("%Y-%m-%d")
    elif granularidade == "Mensal":
        df_imp["Periodo"] = df_imp["Data_dt"].dt.strftime("%Y-%m")
    else:
        df_imp["Periodo"] = df_imp["Data_dt"].dt.strftime("%Y")

    df_agrupado = df_imp.groupby("Periodo", as_index=False)["Valor_Final"].sum()
    df_agrupado = df_agrupado.sort_values("Periodo")
    df_agrupado["Fat_Por_Impressora"] = df_agrupado["Valor_Final"] / qtd_impressoras

    media_periodo = (
        df_agrupado["Fat_Por_Impressora"].mean() if not df_agrupado.empty else 0.0
    )

    st.metric(
        label=(
            f"Média {granularidade} por Impressora "
            f"({qtd_impressoras} máquina{'s' if qtd_impressoras > 1 else ''})"
        ),
        value=formatar_reais(media_periodo),
    )

    if not df_agrupado.empty:
        fig_imp = px.bar(
            df_agrupado,
            x="Periodo",
            y="Fat_Por_Impressora",
            text_auto=".2f",
            labels={
                "Periodo": f"Período ({granularidade})",
                "Fat_Por_Impressora": "Faturamento / Impressora (R$)",
            },
            title=f"Faturamento {granularidade} por Impressora ({qtd_impressoras}x)",
        )
        fig_imp.update_traces(
            marker_color="#00CC96",
            texttemplate="R$ %{y:,.2f}",
            textposition="outside",
        )
        fig_imp.update_layout(
            paper_bgcolor="rgba(0,0,0,0)",
            plot_bgcolor="rgba(0,0,0,0)",
            font=dict(color="#E6EDF3", size=12),
            xaxis=dict(type="category", showgrid=False),
            yaxis=dict(
                title="Faturamento por Máquina (R$)",
                showgrid=True,
                gridcolor="#30363D",
            ),
            hovermode="x unified",
        )
        st.plotly_chart(fig_imp, use_container_width=True)
    else:
        st.info("Sem dados suficientes no filtro atual para gerar o gráfico por impressora.")
else:
    st.info("Sem dados suficientes no filtro atual para gerar o gráfico por impressora.")