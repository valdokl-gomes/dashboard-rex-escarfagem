"""
DASHBOARD REX ESCARFAGEM — Streamlit
=====================================
Como rodar:
  pip install streamlit pandas openpyxl plotly
  streamlit run dashboard_rex.py
"""

import streamlit as st
import pandas as pd
import plotly.graph_objects as go
import plotly.express as px
import warnings
warnings.filterwarnings('ignore')

# ── CONFIG DA PÁGINA ──────────────────────────────────────
st.set_page_config(
    page_title="Dashboard REX Escarfagem",
    page_icon="🔧",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ── TEMA VISUAL ───────────────────────────────────────────
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;600;700&family=JetBrains+Mono:wght@400;600&display=swap');

html, body, [class*="css"] { font-family: 'Inter', sans-serif; }

/* Fundo escuro industrial */
.stApp { background-color: #0d1117; color: #e6edf3; }

/* Sidebar */
[data-testid="stSidebar"] {
    background: linear-gradient(180deg, #161b22 0%, #0d1117 100%);
    border-right: 1px solid #21262d;
}
[data-testid="stSidebar"] * { color: #c9d1d9 !important; }

/* KPI cards */
.kpi-card {
    background: #161b22;
    border: 1px solid #21262d;
    border-radius: 10px;
    padding: 20px 24px;
    text-align: center;
    transition: border-color 0.2s;
}
.kpi-card:hover { border-color: #388bfd; }
.kpi-value {
    font-family: 'JetBrains Mono', monospace;
    font-size: 2.4rem;
    font-weight: 700;
    line-height: 1.1;
}
.kpi-label {
    font-size: 0.75rem;
    text-transform: uppercase;
    letter-spacing: 0.1em;
    color: #8b949e;
    margin-top: 6px;
}

/* Farol badge */
.badge-verde  { background:#1a4731; color:#3fb950; padding:3px 10px; border-radius:20px; font-size:0.78rem; font-weight:600; }
.badge-vermelho { background:#4d1b1b; color:#f85149; padding:3px 10px; border-radius:20px; font-size:0.78rem; font-weight:600; }
.badge-cinza  { background:#21262d; color:#8b949e; padding:3px 10px; border-radius:20px; font-size:0.78rem; font-weight:600; }

/* Cabeçalho do dash */
.dash-header {
    background: linear-gradient(90deg, #1a2332 0%, #161b22 100%);
    border: 1px solid #21262d;
    border-left: 4px solid #388bfd;
    border-radius: 8px;
    padding: 18px 24px;
    margin-bottom: 24px;
}
.dash-title { font-size: 1.5rem; font-weight: 700; color: #e6edf3; }
.dash-sub   { font-size: 0.85rem; color: #8b949e; margin-top: 4px; }

/* Seção */
.section-title {
    font-size: 0.8rem;
    text-transform: uppercase;
    letter-spacing: 0.12em;
    color: #388bfd;
    font-weight: 600;
    border-bottom: 1px solid #21262d;
    padding-bottom: 8px;
    margin-bottom: 16px;
}

/* Tabela */
[data-testid="stDataFrame"] { border: 1px solid #21262d; border-radius: 8px; }

/* Ocultar branding */
#MainMenu, footer, header { visibility: hidden; }
</style>
""", unsafe_allow_html=True)


# ═══════════════════════════════════════════════════════════
#  FUNÇÕES DE EXTRAÇÃO (reutiliza lógica do robô)
# ═══════════════════════════════════════════════════════════
@st.cache_data
def carregar_dados(arquivo):
    xl = pd.ExcelFile(arquivo)

    # ── Cabeçalho
    df_r = pd.read_excel(xl, sheet_name='Relatório', header=None)
    cab = {
        'atividade':      str(df_r.iloc[3, 3]).strip(),
        'contratada':     str(df_r.iloc[3, 10]).strip(),
        'pct_concluido':  float(df_r.iloc[6, 10] or 0),
        'atraso_h':       float(df_r.iloc[6, 11] or 0),
        'inicio_plan':    str(df_r.iloc[6, 2]).replace('\n', ' ').strip(),
        'termino_plan':   str(df_r.iloc[6, 4]).replace('\n', ' ').strip(),
        'inicio_real':    str(df_r.iloc[6, 8]).replace('\n', ' ').strip(),
        'termino_real':   str(df_r.iloc[6, 9]).replace('\n', ' ').strip(),
        'hxh':            float(df_r.iloc[6, 7] or 0),
        'duracao_h':      float(df_r.iloc[6, 6] or 0),
    }

    # ── Atividades (Reunião)
    df_at = pd.read_excel(xl, sheet_name='Reunião', header=1)
    df_at.columns = [str(c).strip() for c in df_at.columns]
    df_at = df_at[pd.to_numeric(df_at['ORDEM'], errors='coerce').notna()].copy()
    df_at['ORDEM']  = df_at['ORDEM'].astype(int).astype(str)
    df_at['VAR']    = pd.to_numeric(df_at['VAR'], errors='coerce').fillna(0)
    df_at['FAROL']  = pd.to_numeric(df_at['FAROL'], errors='coerce').fillna(0)
    df_at['INICIO'] = pd.to_datetime(df_at['INICIO'], errors='coerce')
    df_at['TERMINO']= pd.to_datetime(df_at['TERMINO'], errors='coerce')
    df_at['TENDÊNCIA'] = pd.to_datetime(df_at['TENDÊNCIA'], errors='coerce')
    df_at['Status'] = df_at['VAR'].apply(
        lambda v: '🟢 No Prazo' if v >= 0 else f'🔴 Atraso {int(abs(v))}h'
    )
    df_at = df_at.reset_index(drop=True)

    # ── HH
    df_hh = pd.read_excel(xl, sheet_name='HH', header=None)
    df_hh = df_hh.iloc[:, :6].copy()
    df_hh.columns = ['Servico','Qtd','Equipe','Horas_Prev','Pessoas','Total_HH']
    df_hh = df_hh[df_hh['Servico'].notna()]
    df_hh = df_hh[~df_hh['Servico'].astype(str).str.contains('#REF|SERVIÇOS ADICIONADOS', na=False)]
    df_hh = df_hh[pd.to_numeric(df_hh['Total_HH'], errors='coerce').notna()]
    df_hh['Total_HH'] = pd.to_numeric(df_hh['Total_HH'], errors='coerce').fillna(0)
    df_hh = df_hh[df_hh['Total_HH'] > 0].reset_index(drop=True)

    # ── Curva
    df_c   = pd.read_excel(xl, sheet_name='Dados da curva', header=None)
    datas  = df_c.iloc[2, 3:].dropna().values
    ev_r   = pd.to_numeric(df_c.iloc[4, 3:3+len(datas)].values, errors='coerce')
    ev_p   = pd.to_numeric(df_c.iloc[6, 3:3+len(datas)].values, errors='coerce')
    ganho  = pd.to_numeric(df_c.iloc[8, 3:3+len(datas)].values, errors='coerce')
    df_curva = pd.DataFrame({
        'Data':     pd.to_datetime(datas, errors='coerce'),
        'Real_%':   ev_r,
        'Plan_%':   ev_p,
        'Ganho_h':  ganho,
    }).dropna(subset=['Data','Real_%','Plan_%'])

    return cab, df_at, df_hh, df_curva


# ═══════════════════════════════════════════════════════════
#  SIDEBAR — UPLOAD E FILTROS
# ═══════════════════════════════════════════════════════════
with st.sidebar:
    st.markdown("### 🔧 REX Escarfagem")
    st.markdown("---")
    arquivo = st.file_uploader(
        "📂 Carregar relatório Excel",
        type=["xlsx"],
        help="Faça upload do arquivo _Report_Final_REX_..."
    )
    st.markdown("---")
    st.markdown("**Filtros**")

if arquivo is None:
    st.markdown("""
    <div style="text-align:center; padding:80px 0; color:#8b949e;">
        <div style="font-size:3rem">🔧</div>
        <div style="font-size:1.2rem; font-weight:600; margin-top:16px; color:#c9d1d9;">
            Dashboard REX Escarfagem
        </div>
        <div style="margin-top:8px;">
            Faça o upload do arquivo Excel na barra lateral para começar.
        </div>
    </div>
    """, unsafe_allow_html=True)
    st.stop()


# ── Carregar dados
cab, df_at, df_hh, df_curva = carregar_dados(arquivo)


# ── Filtro de status na sidebar
with st.sidebar:
    filtro_status = st.multiselect(
        "Status das atividades",
        options=df_at['Status'].unique().tolist(),
        default=df_at['Status'].unique().tolist(),
    )
    st.markdown("---")
    st.caption("Desenvolvido com Streamlit + Plotly")

df_at_filtrado = df_at[df_at['Status'].isin(filtro_status)]


# ═══════════════════════════════════════════════════════════
#  CABEÇALHO
# ═══════════════════════════════════════════════════════════
st.markdown(f"""
<div class="dash-header">
    <div class="dash-title">⚙️ {cab['atividade']}</div>
    <div class="dash-sub">
        Contratada: <strong>{cab['contratada']}</strong> &nbsp;·&nbsp;
        Planejado: {cab['inicio_plan']} → {cab['termino_plan']} &nbsp;·&nbsp;
        Real: {cab['inicio_real']} → {cab['termino_real']}
    </div>
</div>
""", unsafe_allow_html=True)


# ═══════════════════════════════════════════════════════════
#  KPIs
# ═══════════════════════════════════════════════════════════
st.markdown('<div class="section-title">Indicadores Gerais</div>', unsafe_allow_html=True)

total_at  = len(df_at)
em_atraso = len(df_at[df_at['VAR'] < 0])
no_prazo  = total_at - em_atraso
total_hh  = int(df_hh['Total_HH'].sum())
pct_txt   = f"{int(cab['pct_concluido']*100)}%" if cab['pct_concluido'] <= 1 else f"{int(cab['pct_concluido'])}%"
cor_atraso = "#f85149" if cab['atraso_h'] > 0 else "#3fb950"

k1, k2, k3, k4, k5 = st.columns(5)
kpis = [
    (k1, pct_txt,          "#3fb950", "% Concluído"),
    (k2, f"{int(cab['atraso_h'])}h", cor_atraso, "Atraso Total"),
    (k3, str(total_at),    "#388bfd", "Atividades"),
    (k4, str(em_atraso),   "#f85149" if em_atraso > 0 else "#3fb950", "Em Atraso"),
    (k5, f"{total_hh}",    "#d29922", "Total HH"),
]
for col, valor, cor, label in kpis:
    col.markdown(f"""
    <div class="kpi-card">
        <div class="kpi-value" style="color:{cor}">{valor}</div>
        <div class="kpi-label">{label}</div>
    </div>
    """, unsafe_allow_html=True)

st.markdown("<br>", unsafe_allow_html=True)


# ═══════════════════════════════════════════════════════════
#  GRÁFICOS — LINHA 1
# ═══════════════════════════════════════════════════════════
col_curva, col_farol = st.columns([3, 2])

# ── Curva de Avanço
with col_curva:
    st.markdown('<div class="section-title">Curva de Avanço — Real vs Planejado</div>', unsafe_allow_html=True)
    fig_curva = go.Figure()
    fig_curva.add_trace(go.Scatter(
        x=df_curva['Data'], y=df_curva['Plan_%']*100,
        name='Planejado', mode='lines+markers',
        line=dict(color='#388bfd', width=2, dash='dash'),
        marker=dict(size=6),
    ))
    fig_curva.add_trace(go.Scatter(
        x=df_curva['Data'], y=df_curva['Real_%']*100,
        name='Real', mode='lines+markers',
        line=dict(color='#3fb950', width=2.5),
        marker=dict(size=7),
        fill='tozeroy', fillcolor='rgba(63,185,80,0.07)',
    ))
    fig_curva.update_layout(
        paper_bgcolor='#161b22', plot_bgcolor='#161b22',
        font=dict(color='#c9d1d9', family='Inter'),
        legend=dict(bgcolor='#161b22', bordercolor='#21262d'),
        margin=dict(l=10, r=10, t=10, b=10),
        yaxis=dict(ticksuffix='%', gridcolor='#21262d', range=[0,105]),
        xaxis=dict(gridcolor='#21262d'),
        height=300,
    )
    st.plotly_chart(fig_curva, use_container_width=True)

# ── Farol de atividades
with col_farol:
    st.markdown('<div class="section-title">Farol de Atividades</div>', unsafe_allow_html=True)
    contagem = df_at['Status'].value_counts().reset_index()
    contagem.columns = ['Status', 'Qtd']
    cores_farol = {'🟢 No Prazo': '#3fb950', **{s: '#f85149' for s in contagem['Status'] if 'Atraso' in s}}
    fig_farol = px.bar(
        contagem, x='Qtd', y='Status', orientation='h',
        color='Status',
        color_discrete_map=cores_farol,
        text='Qtd',
    )
    fig_farol.update_traces(textposition='outside', textfont=dict(color='#c9d1d9'))
    fig_farol.update_layout(
        paper_bgcolor='#161b22', plot_bgcolor='#161b22',
        font=dict(color='#c9d1d9', family='Inter'),
        showlegend=False,
        margin=dict(l=10, r=30, t=10, b=10),
        xaxis=dict(gridcolor='#21262d'),
        yaxis=dict(gridcolor='#21262d'),
        height=300,
    )
    st.plotly_chart(fig_farol, use_container_width=True)


# ═══════════════════════════════════════════════════════════
#  GRÁFICOS — LINHA 2
# ═══════════════════════════════════════════════════════════
col_hh, col_ganho = st.columns([3, 2])

# ── Top HH por serviço
with col_hh:
    st.markdown('<div class="section-title">Top 10 Serviços por HH</div>', unsafe_allow_html=True)
    top_hh = df_hh.nlargest(10, 'Total_HH').copy()
    top_hh['Servico_curto'] = top_hh['Servico'].str[:45] + '…'
    fig_hh = px.bar(
        top_hh.sort_values('Total_HH'), x='Total_HH', y='Servico_curto',
        orientation='h', text='Total_HH',
        color='Total_HH',
        color_continuous_scale=[[0,'#1a2332'],[1,'#388bfd']],
    )
    fig_hh.update_traces(textposition='outside', textfont=dict(color='#c9d1d9'))
    fig_hh.update_layout(
        paper_bgcolor='#161b22', plot_bgcolor='#161b22',
        font=dict(color='#c9d1d9', family='Inter'),
        showlegend=False, coloraxis_showscale=False,
        margin=dict(l=10, r=40, t=10, b=10),
        xaxis=dict(title='HH', gridcolor='#21262d'),
        yaxis=dict(title=''),
        height=340,
    )
    st.plotly_chart(fig_hh, use_container_width=True)

# ── Ganho / Atraso ao longo do tempo
with col_ganho:
    st.markdown('<div class="section-title">Ganho / Atraso por Período (h)</div>', unsafe_allow_html=True)
    df_g = df_curva[df_curva['Ganho_h'].notna()].copy()
    cores_ganho = ['#f85149' if v < 0 else '#3fb950' for v in df_g['Ganho_h']]
    fig_ganho = go.Figure(go.Bar(
        x=df_g['Data'], y=df_g['Ganho_h'],
        marker_color=cores_ganho,
        text=df_g['Ganho_h'].apply(lambda x: f"{int(x)}h"),
        textposition='outside',
    ))
    fig_ganho.add_hline(y=0, line_color='#8b949e', line_width=1)
    fig_ganho.update_layout(
        paper_bgcolor='#161b22', plot_bgcolor='#161b22',
        font=dict(color='#c9d1d9', family='Inter'),
        margin=dict(l=10, r=10, t=10, b=10),
        yaxis=dict(title='horas', gridcolor='#21262d'),
        xaxis=dict(gridcolor='#21262d'),
        height=340,
    )
    st.plotly_chart(fig_ganho, use_container_width=True)


# ═══════════════════════════════════════════════════════════
#  TABELA DE ATIVIDADES
# ═══════════════════════════════════════════════════════════
st.markdown('<div class="section-title">Painel de Atividades</div>', unsafe_allow_html=True)

colunas_exibir = ['ORDEM','ATIVIDADE','INICIO','TERMINO','TENDÊNCIA','VAR','Status','COMENTÁRIOS']
colunas_ok     = [c for c in colunas_exibir if c in df_at_filtrado.columns]
df_exib = df_at_filtrado[colunas_ok].copy()

# Formatar datas
for col in ['INICIO','TERMINO','TENDÊNCIA']:
    if col in df_exib.columns:
        df_exib[col] = df_exib[col].dt.strftime('%d/%m/%Y %H:%M').fillna('-')

df_exib['VAR'] = df_exib['VAR'].apply(lambda x: f"{int(x)}h")

st.dataframe(
    df_exib.rename(columns={
        'ORDEM':'OS', 'ATIVIDADE':'Atividade',
        'INICIO':'Início Plan.', 'TERMINO':'Término Plan.',
        'TENDÊNCIA':'Tendência', 'VAR':'Variação',
        'COMENTÁRIOS':'Comentários',
    }),
    use_container_width=True,
    height=420,
    hide_index=True,
)

# ── Rodapé
st.markdown("""
<div style="text-align:center; color:#21262d; font-size:0.75rem; margin-top:32px; padding-top:16px; border-top:1px solid #21262d;">
    Dashboard REX Escarfagem · Gerência de Programação da Manutenção – Ipatinga
</div>
""", unsafe_allow_html=True)
