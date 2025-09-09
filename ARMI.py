import streamlit as st
import sqlite3
import pandas as pd
from datetime import datetime
import json
import requests
from msal import ConfidentialClientApplication
import io
import openpyxl

# Configuração da página
st.set_page_config(
    page_title="Sistema ARMI",
    page_icon="📋",
    layout="wide",
    initial_sidebar_state="expanded"
)

# CSS customizado com as cores da empresa
st.markdown("""
<style>
    /* Variáveis CSS */
    :root {
        --primary-color: #F7931E;
        --secondary-color: #000000;
        --background-light: #FAFAFA;
        --text-dark: #333333;
        --border-color: #E0E0E0;
        --success-color: #4CAF50;
        --warning-color: #FF9800;
        --error-color: #F44336;
    }

    /* Estilo geral */
    .stApp {
        background-color: var(--background-light);
    }

    /* Header principal */
    .main-header {
        background: linear-gradient(135deg, var(--secondary-color) 0%, var(--primary-color) 100%);
        padding: 2rem;
        border-radius: 15px;
        margin-bottom: 2rem;
        box-shadow: 0 4px 20px rgba(0,0,0,0.1);
    }

    .main-header h1 {
        color: white;
        text-align: center;
        font-size: 2.5rem;
        font-weight: 700;
        margin: 0;
        text-shadow: 2px 2px 4px rgba(0,0,0,0.3);
    }

    .main-header p {
        color: white;
        text-align: center;
        font-size: 1.1rem;
        margin: 0.5rem 0 0 0;
        opacity: 0.9;
    }

    /* Cards de seção */
    .section-card {
        background: white;
        border-radius: 12px;
        padding: 1.5rem;
        margin: 1rem 0;
        box-shadow: 0 2px 10px rgba(0,0,0,0.08);
        border-left: 4px solid var(--primary-color);
        transition: transform 0.2s ease, box-shadow 0.2s ease;
    }

    .section-card:hover {
        transform: translateY(-2px);
        box-shadow: 0 4px 20px rgba(0,0,0,0.12);
    }

    .section-title {
        color: var(--secondary-color);
        font-size: 1.3rem;
        font-weight: 600;
        margin-bottom: 1rem;
        display: flex;
        align-items: center;
        gap: 0.5rem;
    }

    .section-title::before {
        content: "";
        width: 4px;
        height: 20px;
        background: var(--primary-color);
        border-radius: 2px;
    }

    /* Botões customizados */
    .stButton > button {
        background: linear-gradient(135deg, var(--primary-color) 0%, #FF8C00 100%);
        color: white;
        border: none;
        border-radius: 8px;
        padding: 0.6rem 1.5rem;
        font-weight: 600;
        transition: all 0.3s ease;
        box-shadow: 0 2px 8px rgba(247, 147, 30, 0.3);
    }

    .stButton > button:hover {
        transform: translateY(-1px);
        box-shadow: 0 4px 15px rgba(247, 147, 30, 0.4);
        background: linear-gradient(135deg, #FF8C00 0%, var(--primary-color) 100%);
    }

    /* Inputs customizados */
    .stTextInput > div > div > input,
    .stTextArea > div > div > textarea,
    .stSelectbox > div > div > select {
        border: 2px solid var(--border-color);
        border-radius: 8px;
        padding: 0.5rem;
        transition: border-color 0.3s ease;
    }

    .stTextInput > div > div > input:focus,
    .stTextArea > div > div > textarea:focus,
    .stSelectbox > div > div > select:focus {
        border-color: var(--primary-color);
        box-shadow: 0 0 0 3px rgba(247, 147, 30, 0.1);
    }

    /* Sidebar */
    .css-1d391kg {
        background: linear-gradient(180deg, var(--secondary-color) 0%, #333333 100%);
    }

    .css-1d391kg .css-1v0mbdj {
        color: white;
    }

    /* Métricas */
    .metric-card {
        background: white;
        border-radius: 10px;
        padding: 1rem;
        text-align: center;
        box-shadow: 0 2px 8px rgba(0,0,0,0.1);
        border-top: 3px solid var(--primary-color);
    }

    .metric-value {
        font-size: 2rem;
        font-weight: 700;
        color: var(--primary-color);
        margin: 0;
    }

    .metric-label {
        font-size: 0.9rem;
        color: var(--text-dark);
        margin: 0;
        text-transform: uppercase;
        letter-spacing: 0.5px;
    }

    /* Tabelas */
    .stDataFrame {
        border-radius: 10px;
        overflow: hidden;
        box-shadow: 0 2px 10px rgba(0,0,0,0.08);
    }

    /* Status badges */
    .status-badge {
        padding: 0.3rem 0.8rem;
        border-radius: 15px;
        font-size: 0.8rem;
        font-weight: 600;
        text-transform: uppercase;
        letter-spacing: 0.5px;
    }

    .status-ativo {
        background: rgba(76, 175, 80, 0.1);
        color: var(--success-color);
        border: 1px solid var(--success-color);
    }

    .status-inativo {
        background: rgba(158, 158, 158, 0.1);
        color: #9E9E9E;
        border: 1px solid #9E9E9E;
    }

    /* Alertas customizados */
    .custom-success {
        background: rgba(76, 175, 80, 0.1);
        border-left: 4px solid var(--success-color);
        padding: 1rem;
        border-radius: 5px;
        margin: 1rem 0;
    }

    .custom-warning {
        background: rgba(255, 152, 0, 0.1);
        border-left: 4px solid var(--warning-color);
        padding: 1rem;
        border-radius: 5px;
        margin: 1rem 0;
    }

    /* Animações */
    @keyframes fadeInUp {
        from {
            opacity: 0;
            transform: translateY(20px);
        }
        to {
            opacity: 1;
            transform: translateY(0);
        }
    }

    .fade-in-up {
        animation: fadeInUp 0.6s ease-out;
    }

    /* Responsividade */
    @media (max-width: 768px) {
        .main-header h1 {
            font-size: 2rem;
        }

        .section-card {
            padding: 1rem;
        }
    }
</style>
""", unsafe_allow_html=True)

# Configurações do Azure AD (carregadas do secrets.toml)
CLIENT_ID = st.secrets["sharepoint"]["client_id"]
CLIENT_SECRET = st.secrets["sharepoint"]["client_secret"]
TENANT_ID = st.secrets["sharepoint"]["tenant_id"]

# Função para carregar dados do SharePoint
@st.cache_data(ttl=300)  # Cache por 5 minutos
def carregar_funcionarios_sharepoint():
    """Carrega lista de funcionários do SharePoint"""
    try:
        with st.spinner('🔄 Conectando ao SharePoint...'):
            # Configurar autenticação
            app = ConfidentialClientApplication(
                CLIENT_ID,
                authority=f"https://login.microsoftonline.com/{TENANT_ID}",
                client_credential=CLIENT_SECRET,
            )

            # Obter token
            result = app.acquire_token_for_client(scopes=["https://graph.microsoft.com/.default"])

            if "access_token" in result:
                headers = {"Authorization": f"Bearer {result['access_token']}"}

                # Obter o site_id
                site_url = "https://graph.microsoft.com/v1.0/sites/rezendeenergia.sharepoint.com:/sites/Intranet"
                site_response = requests.get(site_url, headers=headers)

                if site_response.status_code == 200:
                    site_data = site_response.json()
                    site_id = site_data['id']

                    # Buscar o arquivo da base de colaboradores
                    search_url = f"https://graph.microsoft.com/v1.0/sites/{site_id}/drive/root/search(q='Base de Colaboradores - Rezende Energia')"
                    search_response = requests.get(search_url, headers=headers)

                    if search_response.status_code == 200:
                        search_data = search_response.json()
                        files_found = search_data.get('value', [])

                        for item in files_found:
                            if 'Base de Colaboradores - Rezende Energia' in item['name']:
                                # Baixar o arquivo
                                download_url = f"https://graph.microsoft.com/v1.0/sites/{site_id}/drive/items/{item['id']}/content"
                                download_response = requests.get(download_url, headers=headers)

                                if download_response.status_code == 200:
                                    # Ler o arquivo Excel
                                    df = pd.read_excel(io.BytesIO(download_response.content))

                                    # Extrair apenas as colunas necessárias (A = nome, I = cargo)
                                    funcionarios_data = []

                                    for index, row in df.iterrows():
                                        # Coluna A (índice 0) = Nome, Coluna I (índice 8) = Cargo
                                        nome = str(row.iloc[0]).strip() if pd.notna(row.iloc[0]) else ""
                                        cargo = str(row.iloc[8]).strip() if pd.notna(row.iloc[8]) and len(
                                            df.columns) > 8 else ""

                                        if nome and nome != "nan" and nome != "":
                                            funcionarios_data.append({
                                                'nome': nome,
                                                'cargo': cargo
                                            })

                                    return funcionarios_data

                    return []
                else:
                    st.error("Erro ao acessar o site do SharePoint")
                    return []
            else:
                st.error("Erro na autenticação do SharePoint")
                return []

    except Exception as e:
        st.error(f"Erro ao carregar dados do SharePoint: {str(e)}")
        return []


# Função para inicializar o banco de dados
def init_database():
    conn = sqlite3.connect('armi_system.db')
    cursor = conn.cursor()

    # Tabela principal ARMI
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS armi_profiles (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            nome_funcionario TEXT NOT NULL,
            cargo TEXT NOT NULL,
            departamento TEXT,
            data_criacao TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            data_atualizacao TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            status TEXT DEFAULT 'Ativo'
        )
    ''')

    # Tabela de atribuições
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS atribuicoes (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            armi_id INTEGER,
            numero INTEGER,
            descricao TEXT,
            FOREIGN KEY (armi_id) REFERENCES armi_profiles (id)
        )
    ''')

    # Tabela de rotinas
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS rotinas (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            armi_id INTEGER,
            tipo TEXT, -- 'diaria', 'semanal', 'mensal'
            horario_dia TEXT,
            descricao TEXT,
            FOREIGN KEY (armi_id) REFERENCES armi_profiles (id)
        )
    ''')

    # Tabela de metas
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS metas (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            armi_id INTEGER,
            tipo TEXT, -- 'organizacional', 'numerica'
            descricao TEXT,
            prazo TEXT,
            valor_meta TEXT,
            FOREIGN KEY (armi_id) REFERENCES armi_profiles (id)
        )
    ''')

    conn.commit()
    conn.close()


# Funções CRUD (mantidas as mesmas)
def criar_perfil_armi(nome, cargo, departamento):
    conn = sqlite3.connect('armi_system.db')
    cursor = conn.cursor()
    cursor.execute('''
        INSERT INTO armi_profiles (nome_funcionario, cargo, departamento)
        VALUES (?, ?, ?)
    ''', (nome, cargo, departamento))
    armi_id = cursor.lastrowid
    conn.commit()
    conn.close()
    return armi_id


def salvar_atribuicoes(armi_id, atribuicoes):
    conn = sqlite3.connect('armi_system.db')
    cursor = conn.cursor()

    # Limpar atribuições existentes
    cursor.execute('DELETE FROM atribuicoes WHERE armi_id = ?', (armi_id,))

    # Inserir novas atribuições
    for i, atribuicao in enumerate(atribuicoes, 1):
        if atribuicao.strip():
            cursor.execute('''
                INSERT INTO atribuicoes (armi_id, numero, descricao)
                VALUES (?, ?, ?)
            ''', (armi_id, i, atribuicao))

    conn.commit()
    conn.close()


def salvar_rotinas(armi_id, rotinas_data):
    conn = sqlite3.connect('armi_system.db')
    cursor = conn.cursor()

    # Limpar rotinas existentes
    cursor.execute('DELETE FROM rotinas WHERE armi_id = ?', (armi_id,))

    # Inserir novas rotinas
    for rotina in rotinas_data:
        if rotina['descricao'].strip():
            cursor.execute('''
                INSERT INTO rotinas (armi_id, tipo, horario_dia, descricao)
                VALUES (?, ?, ?, ?)
            ''', (armi_id, rotina['tipo'], rotina['horario_dia'], rotina['descricao']))

    conn.commit()
    conn.close()


def salvar_metas(armi_id, metas_data):
    conn = sqlite3.connect('armi_system.db')
    cursor = conn.cursor()

    # Limpar metas existentes
    cursor.execute('DELETE FROM metas WHERE armi_id = ?', (armi_id,))

    # Inserir novas metas
    for meta in metas_data:
        if meta['descricao'].strip():
            cursor.execute('''
                INSERT INTO metas (armi_id, tipo, descricao, prazo, valor_meta)
                VALUES (?, ?, ?, ?, ?)
            ''', (armi_id, meta['tipo'], meta['descricao'], meta['prazo'], meta['valor_meta']))

    conn.commit()
    conn.close()


def listar_perfis():
    conn = sqlite3.connect('armi_system.db')
    df = pd.read_sql_query('''
        SELECT id, nome_funcionario, cargo, departamento, 
               date(data_criacao) as data_criacao, status
        FROM armi_profiles 
        ORDER BY data_atualizacao DESC
    ''', conn)
    conn.close()
    return df


def carregar_perfil_completo(armi_id):
    conn = sqlite3.connect('armi_system.db')

    # Dados do perfil
    perfil = pd.read_sql_query('''
        SELECT * FROM armi_profiles WHERE id = ?
    ''', conn, params=(armi_id,))

    # Atribuições
    atribuicoes = pd.read_sql_query('''
        SELECT numero, descricao FROM atribuicoes 
        WHERE armi_id = ? ORDER BY numero
    ''', conn, params=(armi_id,))

    # Rotinas
    rotinas = pd.read_sql_query('''
        SELECT tipo, horario_dia, descricao FROM rotinas 
        WHERE armi_id = ?
    ''', conn, params=(armi_id,))

    # Metas
    metas = pd.read_sql_query('''
        SELECT tipo, descricao, prazo, valor_meta FROM metas 
        WHERE armi_id = ?
    ''', conn, params=(armi_id,))

    conn.close()
    return perfil, atribuicoes, rotinas, metas


def excluir_perfil(armi_id):
    conn = sqlite3.connect('armi_system.db')
    cursor = conn.cursor()

    # Excluir todos os dados relacionados
    cursor.execute('DELETE FROM atribuicoes WHERE armi_id = ?', (armi_id,))
    cursor.execute('DELETE FROM rotinas WHERE armi_id = ?', (armi_id,))
    cursor.execute('DELETE FROM metas WHERE armi_id = ?', (armi_id,))
    cursor.execute('DELETE FROM armi_profiles WHERE id = ?', (armi_id,))

    conn.commit()
    conn.close()


# Inicializar banco de dados
init_database()

# Header principal
st.markdown("""
<div class="main-header fade-in-up">
    <h1>🎯 Sistema ARMI</h1>
    <p>Atribuições, Rotinas, Metas e Indicadores</p>
</div>
""", unsafe_allow_html=True)

# Sidebar para navegação
with st.sidebar:
    st.markdown("### 🚀 Navegação")
    opcao = st.selectbox(
        "Selecione uma opção:",
        ["📊 Dashboard", "➕ Novo ARMI", "📋 Gerenciar ARMIs", "👁️ Visualizar ARMI"],
        key="navegacao"
    )

    # Botão para atualizar dados do SharePoint
    st.markdown("---")
    if st.button("🔄 Atualizar SharePoint", use_container_width=True):
        st.cache_data.clear()
        st.success("Cache limpo! Os dados serão atualizados na próxima consulta.")

# Dashboard
if opcao == "📊 Dashboard":
    st.markdown('<div class="fade-in-up">', unsafe_allow_html=True)

    # Métricas principais
    conn = sqlite3.connect('armi_system.db')
    total_perfis = pd.read_sql_query('SELECT COUNT(*) as total FROM armi_profiles', conn).iloc[0]['total']
    perfis_ativos = \
    pd.read_sql_query("SELECT COUNT(*) as total FROM armi_profiles WHERE status = 'Ativo'", conn).iloc[0]['total']
    total_atribuicoes = pd.read_sql_query('SELECT COUNT(*) as total FROM atribuicoes', conn).iloc[0]['total']
    total_rotinas = pd.read_sql_query('SELECT COUNT(*) as total FROM rotinas', conn).iloc[0]['total']
    conn.close()

    col1, col2, col3, col4 = st.columns(4)

    with col1:
        st.markdown(f"""
        <div class="metric-card">
            <p class="metric-value">{total_perfis}</p>
            <p class="metric-label">Total de Perfis</p>
        </div>
        """, unsafe_allow_html=True)

    with col2:
        st.markdown(f"""
        <div class="metric-card">
            <p class="metric-value">{perfis_ativos}</p>
            <p class="metric-label">Perfis Ativos</p>
        </div>
        """, unsafe_allow_html=True)

    with col3:
        st.markdown(f"""
        <div class="metric-card">
            <p class="metric-value">{total_atribuicoes}</p>
            <p class="metric-label">Atribuições</p>
        </div>
        """, unsafe_allow_html=True)

    with col4:
        st.markdown(f"""
        <div class="metric-card">
            <p class="metric-value">{total_rotinas}</p>
            <p class="metric-label">Rotinas</p>
        </div>
        """, unsafe_allow_html=True)

    st.markdown("</div>", unsafe_allow_html=True)

    # Lista de perfis recentes
    st.markdown("""
    <div class="section-card">
        <h3 class="section-title">📋 Perfis Recentes</h3>
    </div>
    """, unsafe_allow_html=True)

    df_perfis = listar_perfis()
    if not df_perfis.empty:
        # Adicionar badges de status
        def format_status(status):
            if status == 'Ativo':
                return f'<span class="status-badge status-ativo">{status}</span>'
            else:
                return f'<span class="status-badge status-inativo">{status}</span>'


        df_perfis['Status'] = df_perfis['status'].apply(format_status)
        df_display = df_perfis[['nome_funcionario', 'cargo', 'departamento', 'data_criacao', 'Status']].copy()
        df_display.columns = ['Nome', 'Cargo', 'Departamento', 'Data Criação', 'Status']

        st.markdown(df_display.to_html(escape=False, index=False), unsafe_allow_html=True)
    else:
        st.info("Nenhum perfil ARMI encontrado. Crie seu primeiro perfil!")

# Novo ARMI
elif opcao == "➕ Novo ARMI":
    st.markdown("""
    <div class="section-card fade-in-up">
        <h3 class="section-title">👤 Informações do Funcionário</h3>
    </div>
    """, unsafe_allow_html=True)

    # Carregar dados do SharePoint
    funcionarios_sharepoint = carregar_funcionarios_sharepoint()

    if funcionarios_sharepoint:
        st.success(f"✅ {len(funcionarios_sharepoint)} funcionários carregados do SharePoint!")

        # Opção de seleção do funcionário
        use_sharepoint = st.checkbox("📋 Selecionar funcionário da base do SharePoint", value=True)

        if use_sharepoint:
            # Criar lista para o selectbox
            funcionario_options = ["Selecione um funcionário..."] + [f"{func['nome']} - {func['cargo']}" for func in
                                                                     funcionarios_sharepoint]

            funcionario_selecionado = st.selectbox(
                "👤 Funcionário:",
                funcionario_options,
                key="funcionario_sharepoint"
            )

            if funcionario_selecionado != "Selecione um funcionário...":
                # Extrair dados do funcionário selecionado
                func_data = None
                for func in funcionarios_sharepoint:
                    if f"{func['nome']} - {func['cargo']}" == funcionario_selecionado:
                        func_data = func
                        break

                if func_data:
                    nome = func_data['nome']
                    cargo = func_data['cargo']

                    # Mostrar dados selecionados
                    col1, col2 = st.columns(2)
                    with col1:
                        st.text_input("📝 Nome do Funcionário", value=nome, disabled=True)
                    with col2:
                        st.text_input("💼 Cargo", value=cargo, disabled=True)

                    departamento = st.text_input("🏢 Departamento (opcional)",
                                                 placeholder="Ex: Tecnologia da Informação")
                else:
                    nome = ""
                    cargo = ""
                    departamento = ""
            else:
                nome = ""
                cargo = ""
                departamento = ""
        else:
            # Input manual
            col1, col2 = st.columns(2)
            with col1:
                nome = st.text_input("📝 Nome do Funcionário", placeholder="Digite o nome completo")
                cargo = st.text_input("💼 Cargo", placeholder="Ex: Analista de Sistemas")
            with col2:
                departamento = st.text_input("🏢 Departamento", placeholder="Ex: Tecnologia da Informação")
    else:
        # Fallback para input manual se não conseguir carregar do SharePoint
        st.warning("⚠️ Não foi possível carregar dados do SharePoint. Use o modo manual.")

        col1, col2 = st.columns(2)
        with col1:
            nome = st.text_input("📝 Nome do Funcionário", placeholder="Digite o nome completo")
            cargo = st.text_input("💼 Cargo", placeholder="Ex: Analista de Sistemas")
        with col2:
            departamento = st.text_input("🏢 Departamento", placeholder="Ex: Tecnologia da Informação")

    if nome and cargo:
        # Seção Atribuições
        st.markdown("""
        <div class="section-card">
            <h3 class="section-title">🎯 Principais Atribuições</h3>
        </div>
        """, unsafe_allow_html=True)

        atribuicoes = []
        for i in range(9):
            atribuicao = st.text_area(
                f"Atribuição {i + 1}:",
                key=f"atrib_{i}",
                placeholder=f"Descreva a {i + 1}ª principal atribuição...",
                height=80
            )
            atribuicoes.append(atribuicao)

        # Seção Rotinas
        st.markdown("""
        <div class="section-card">
            <h3 class="section-title">⏰ Principais Rotinas</h3>
            <p><em>Rotinas críticas que devem ser cumpridas em caso de ausência</em></p>
        </div>
        """, unsafe_allow_html=True)

        tab1, tab2, tab3 = st.tabs(["📅 Diárias", "📊 Semanais", "📆 Mensais"])

        rotinas_data = []

        with tab1:
            st.markdown("**Rotinas Diárias**")
            for i in range(8):
                col1, col2 = st.columns([1, 3])
                with col1:
                    horario = st.text_input(f"Horário {i + 1}:", key=f"hora_d_{i}", placeholder="Ex: 08:00 - 09:00")
                with col2:
                    descricao = st.text_area(f"Descrição {i + 1}:", key=f"desc_d_{i}", height=60)

                if horario or descricao:
                    rotinas_data.append({
                        'tipo': 'diaria',
                        'horario_dia': horario,
                        'descricao': descricao
                    })

        with tab2:
            st.markdown("**Rotinas Semanais**")
            for i in range(5):
                col1, col2 = st.columns([1, 3])
                with col1:
                    dia_hora = st.text_input(f"Dia/Hora {i + 1}:", key=f"dia_s_{i}", placeholder="Ex: Segunda 14:00")
                with col2:
                    descricao = st.text_area(f"Descrição {i + 1}:", key=f"desc_s_{i}", height=60)

                if dia_hora or descricao:
                    rotinas_data.append({
                        'tipo': 'semanal',
                        'horario_dia': dia_hora,
                        'descricao': descricao
                    })

        with tab3:
            st.markdown("**Rotinas Mensais**")
            for i in range(5):
                col1, col2 = st.columns([1, 3])
                with col1:
                    dia_hora = st.text_input(f"Dia/Hora {i + 1}:", key=f"dia_m_{i}", placeholder="Ex: Todo dia 5")
                with col2:
                    descricao = st.text_area(f"Descrição {i + 1}:", key=f"desc_m_{i}", height=60)

                if dia_hora or descricao:
                    rotinas_data.append({
                        'tipo': 'mensal',
                        'horario_dia': dia_hora,
                        'descricao': descricao
                    })

        # Seção Metas
        st.markdown("""
        <div class="section-card">
            <h3 class="section-title">🎯 Metas e Indicadores</h3>
        </div>
        """, unsafe_allow_html=True)

        col1, col2 = st.columns(2)

        metas_data = []

        with col1:
            st.markdown("**Metas Organizacionais**")
            for i in range(5):
                meta_org = st.text_area(f"Meta Organizacional {i + 1}:", key=f"meta_org_{i}", height=60)
                prazo_org = st.text_input(f"Prazo {i + 1}:", key=f"prazo_org_{i}", placeholder="Ex: Dezembro 2024")

                if meta_org:
                    metas_data.append({
                        'tipo': 'organizacional',
                        'descricao': meta_org,
                        'prazo': prazo_org,
                        'valor_meta': ''
                    })

        with col2:
            st.markdown("**Metas Numéricas**")
            for i in range(5):
                meta_num = st.text_area(f"Meta Numérica {i + 1}:", key=f"meta_num_{i}", height=60)
                valor_meta = st.text_input(f"Valor/Indicador {i + 1}:", key=f"valor_meta_{i}", placeholder="Ex: 95%")

                if meta_num:
                    metas_data.append({
                        'tipo': 'numerica',
                        'descricao': meta_num,
                        'prazo': '',
                        'valor_meta': valor_meta
                    })

        # Botão para salvar
        st.markdown("<br>", unsafe_allow_html=True)
        col1, col2, col3 = st.columns([1, 2, 1])
        with col2:
            if st.button("💾 Salvar Perfil ARMI", use_container_width=True):
                try:
                    # Criar perfil
                    armi_id = criar_perfil_armi(nome, cargo, departamento)

                    # Salvar atribuições
                    salvar_atribuicoes(armi_id, atribuicoes)

                    # Salvar rotinas
                    salvar_rotinas(armi_id, rotinas_data)

                    # Salvar metas
                    salvar_metas(armi_id, metas_data)

                    st.markdown("""
                    <div class="custom-success">
                        ✅ <strong>Perfil ARMI criado com sucesso!</strong><br>
                        Todas as informações foram salvas no banco de dados.
                    </div>
                    """, unsafe_allow_html=True)

                    st.balloons()

                except Exception as e:
                    st.error(f"Erro ao salvar: {str(e)}")

# Gerenciar ARMIs
elif opcao == "📋 Gerenciar ARMIs":
    st.markdown("""
    <div class="section-card fade-in-up">
        <h3 class="section-title">📋 Gerenciar Perfis ARMI</h3>
    </div>
    """, unsafe_allow_html=True)

    df_perfis = listar_perfis()

    if not df_perfis.empty:
        # Filtros
        col1, col2, col3 = st.columns(3)
        with col1:
            filtro_nome = st.text_input("🔍 Filtrar por Nome", placeholder="Digite o nome...")
        with col2:
            filtro_cargo = st.selectbox("💼 Filtrar por Cargo",
                                        ["Todos"] + list(df_perfis['cargo'].unique()))
        with col3:
            filtro_status = st.selectbox("📊 Filtrar por Status",
                                         ["Todos", "Ativo", "Inativo"])

        # Aplicar filtros
        df_filtrado = df_perfis.copy()

        if filtro_nome:
            df_filtrado = df_filtrado[df_filtrado['nome_funcionario'].str.contains(filtro_nome, case=False, na=False)]

        if filtro_cargo != "Todos":
            df_filtrado = df_filtrado[df_filtrado['cargo'] == filtro_cargo]

        if filtro_status != "Todos":
            df_filtrado = df_filtrado[df_filtrado['status'] == filtro_status]

        # Mostrar resultados
        st.markdown(f"**{len(df_filtrado)} perfil(s) encontrado(s)**")

        for _, perfil in df_filtrado.iterrows():
            with st.expander(f"👤 {perfil['nome_funcionario']} - {perfil['cargo']}", expanded=False):
                col1, col2, col3, col4 = st.columns(4)

                with col1:
                    st.markdown(f"**Departamento:** {perfil['departamento']}")
                with col2:
                    st.markdown(f"**Criado em:** {perfil['data_criacao']}")
                with col3:
                    status_color = "🟢" if perfil['status'] == 'Ativo' else "🔴"
                    st.markdown(f"**Status:** {status_color} {perfil['status']}")
                with col4:
                    col_edit, col_delete = st.columns(2)
                    with col_edit:
                        if st.button("✏️ Editar", key=f"edit_{perfil['id']}"):
                            st.session_state.perfil_edicao = perfil['id']
                    with col_delete:
                        if st.button("🗑️ Excluir", key=f"delete_{perfil['id']}"):
                            excluir_perfil(perfil['id'])
                            st.success("Perfil excluído com sucesso!")
                            st.rerun()
    else:
        st.info("Nenhum perfil ARMI encontrado.")

# Visualizar ARMI
elif opcao == "👁️ Visualizar ARMI":
    st.markdown("""
    <div class="section-card fade-in-up">
        <h3 class="section-title">👁️ Visualizar Perfil ARMI</h3>
    </div>
    """, unsafe_allow_html=True)

    df_perfis = listar_perfis()

    if not df_perfis.empty:
        # Seleção do perfil
        perfil_selecionado = st.selectbox(
            "Selecione um perfil para visualizar:",
            options=df_perfis['id'].tolist(),
            format_func=lambda
                x: f"{df_perfis[df_perfis['id'] == x]['nome_funcionario'].iloc[0]} - {df_perfis[df_perfis['id'] == x]['cargo'].iloc[0]}"
        )

        if perfil_selecionado:
            # Carregar dados completos do perfil
            perfil, atribuicoes, rotinas, metas = carregar_perfil_completo(perfil_selecionado)

            if not perfil.empty:
                dados_perfil = perfil.iloc[0]

                # Cabeçalho do perfil
                st.markdown(f"""
                <div class="section-card">
                    <div style="text-align: center; padding: 1rem;">
                        <h2 style="color: var(--secondary-color); margin: 0;">📋 ARMI - ATRIBUIÇÕES, ROTINAS, METAS E INDICADORES</h2>
                        <hr style="border: 1px solid var(--primary-color); width: 50%; margin: 1rem auto;">
                        <h3 style="color: var(--primary-color);">{dados_perfil['nome_funcionario']}</h3>
                        <p><strong>Cargo:</strong> {dados_perfil['cargo']} | <strong>Departamento:</strong> {dados_perfil['departamento']}</p>
                        <p><em>Criado em: {dados_perfil['data_criacao']}</em></p>
                    </div>
                </div>
                """, unsafe_allow_html=True)

                # Seção I - Principais Atribuições
                st.markdown("""
                <div class="section-card">
                    <h3 class="section-title">I - Principais Atribuições ARMI</h3>
                </div>
                """, unsafe_allow_html=True)

                if not atribuicoes.empty:
                    for _, atrib in atribuicoes.iterrows():
                        st.markdown(f"""
                        <div style="margin: 1rem 0; padding: 0.8rem; background: #f8f9fa; border-radius: 8px; border-left: 3px solid var(--primary-color);">
                            <strong>{atrib['numero']}.</strong> {atrib['descricao']}
                        </div>
                        """, unsafe_allow_html=True)
                else:
                    st.info("Nenhuma atribuição cadastrada para este perfil.")

                # Seção II - Principais Rotinas
                st.markdown("""
                <div class="section-card">
                    <h3 class="section-title">II - Principais Rotinas</h3>
                    <p><em>Rotinas que terão que ser cumpridas em caso de ausência</em></p>
                </div>
                """, unsafe_allow_html=True)

                if not rotinas.empty:
                    # Organizar rotinas por tipo
                    rotinas_diarias = rotinas[rotinas['tipo'] == 'diaria']
                    rotinas_semanais = rotinas[rotinas['tipo'] == 'semanal']
                    rotinas_mensais = rotinas[rotinas['tipo'] == 'mensal']

                    col1, col2, col3 = st.columns(3)

                    with col1:
                        st.markdown("**📅 Diárias**")
                        if not rotinas_diarias.empty:
                            for _, rotina in rotinas_diarias.iterrows():
                                st.markdown(f"""
                                <div style="margin: 0.5rem 0; padding: 0.5rem; background: white; border-radius: 5px; border: 1px solid #e0e0e0;">
                                    <strong>⏰ {rotina['horario_dia']}</strong><br>
                                    <small>{rotina['descricao']}</small>
                                </div>
                                """, unsafe_allow_html=True)
                        else:
                            st.info("Nenhuma rotina diária")

                    with col2:
                        st.markdown("**📊 Semanais**")
                        if not rotinas_semanais.empty:
                            for _, rotina in rotinas_semanais.iterrows():
                                st.markdown(f"""
                                <div style="margin: 0.5rem 0; padding: 0.5rem; background: white; border-radius: 5px; border: 1px solid #e0e0e0;">
                                    <strong>📅 {rotina['horario_dia']}</strong><br>
                                    <small>{rotina['descricao']}</small>
                                </div>
                                """, unsafe_allow_html=True)
                        else:
                            st.info("Nenhuma rotina semanal")

                    with col3:
                        st.markdown("**📆 Mensais**")
                        if not rotinas_mensais.empty:
                            for _, rotina in rotinas_mensais.iterrows():
                                st.markdown(f"""
                                <div style="margin: 0.5rem 0; padding: 0.5rem; background: white; border-radius: 5px; border: 1px solid #e0e0e0;">
                                    <strong>📆 {rotina['horario_dia']}</strong><br>
                                    <small>{rotina['descricao']}</small>
                                </div>
                                """, unsafe_allow_html=True)
                        else:
                            st.info("Nenhuma rotina mensal")
                else:
                    st.info("Nenhuma rotina cadastrada para este perfil.")

                # Seção III - Metas
                st.markdown("""
                <div class="section-card">
                    <h3 class="section-title">III - Metas</h3>
                </div>
                """, unsafe_allow_html=True)

                if not metas.empty:
                    # Organizar metas por tipo
                    metas_org = metas[metas['tipo'] == 'organizacional']
                    metas_num = metas[metas['tipo'] == 'numerica']

                    col1, col2 = st.columns(2)

                    with col1:
                        st.markdown("**🏢 Metas Organizacionais**")
                        if not metas_org.empty:
                            for _, meta in metas_org.iterrows():
                                prazo_info = f" | 📅 Prazo: {meta['prazo']}" if meta['prazo'] else ""
                                st.markdown(f"""
                                <div style="margin: 0.8rem 0; padding: 1rem; background: linear-gradient(135deg, #f8f9fa 0%, #e9ecef 100%); border-radius: 8px; border-left: 4px solid var(--primary-color);">
                                    <div style="font-weight: 600; color: var(--secondary-color);">{meta['descricao']}</div>
                                    {f'<small style="color: #666;">{prazo_info}</small>' if prazo_info else ''}
                                </div>
                                """, unsafe_allow_html=True)
                        else:
                            st.info("Nenhuma meta organizacional")

                    with col2:
                        st.markdown("**🎯 Metas Numéricas**")
                        if not metas_num.empty:
                            for _, meta in metas_num.iterrows():
                                valor_info = f" | 📊 Meta: {meta['valor_meta']}" if meta['valor_meta'] else ""
                                st.markdown(f"""
                                <div style="margin: 0.8rem 0; padding: 1rem; background: linear-gradient(135deg, #f8f9fa 0%, #e9ecef 100%); border-radius: 8px; border-left: 4px solid var(--primary-color);">
                                    <div style="font-weight: 600; color: var(--secondary-color);">{meta['descricao']}</div>
                                    {f'<small style="color: #666;">{valor_info}</small>' if valor_info else ''}
                                </div>
                                """, unsafe_allow_html=True)
                        else:
                            st.info("Nenhuma meta numérica")
                else:
                    st.info("Nenhuma meta cadastrada para este perfil.")

                # Seção de assinatura e data
                st.markdown(f"""
                <div class="section-card" style="margin-top: 2rem;">
                    <div style="display: flex; justify-content: space-between; align-items: center; padding: 1rem;">
                        <div style="border-bottom: 2px solid var(--secondary-color); width: 300px; text-align: center; padding-bottom: 0.5rem;">
                            <strong>Assinatura</strong>
                        </div>
                        <div style="border-bottom: 2px solid var(--secondary-color); width: 200px; text-align: center; padding-bottom: 0.5rem;">
                            <strong>Data: {datetime.now().strftime('%d/%m/%Y')}</strong>
                        </div>
                    </div>
                </div>
                """, unsafe_allow_html=True)

                # Botões de ação
                st.markdown("<br>", unsafe_allow_html=True)
                col1, col2, col3, col4 = st.columns(4)

                with col1:
                    if st.button("📄 Exportar PDF", use_container_width=True):
                        st.info("Funcionalidade de exportação em desenvolvimento...")

                with col2:
                    if st.button("📊 Relatório Excel", use_container_width=True):
                        # Criar dados para Excel
                        dados_excel = {
                            'Informações Gerais': {
                                'Nome': dados_perfil['nome_funcionario'],
                                'Cargo': dados_perfil['cargo'],
                                'Departamento': dados_perfil['departamento'],
                                'Data de Criação': dados_perfil['data_criacao']
                            }
                        }

                        st.success("Dados preparados para exportação!")
                        st.json(dados_excel)

                with col3:
                    if st.button("✏️ Editar Perfil", use_container_width=True):
                        st.session_state.perfil_edicao = perfil_selecionado
                        st.info("Redirecionando para edição...")

                with col4:
                    if st.button("🔄 Atualizar", use_container_width=True):
                        st.rerun()
    else:
        st.info("Nenhum perfil ARMI encontrado. Crie seu primeiro perfil!")

# Rodapé
st.markdown("<br><br>", unsafe_allow_html=True)
st.markdown("""
<div style="text-align: center; padding: 2rem; background: linear-gradient(135deg, var(--secondary-color) 0%, var(--primary-color) 100%); border-radius: 15px; margin-top: 3rem;">
    <p style="color: white; margin: 0; font-weight: 600;">🎯 Sistema ARMI - Gestão de Atribuições, Rotinas, Metas e Indicadores</p>
    <p style="color: rgba(255,255,255,0.8); margin: 0.5rem 0 0 0; font-size: 0.9rem;">Desenvolvido com ❤️ usando Streamlit e SQLite | Integrado ao SharePoint</p>
</div>
""", unsafe_allow_html=True)