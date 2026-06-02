
import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
import plotly.graph_objects as go
from plotly.subplots import make_subplots
from collections import Counter
import re

# ═══════════════════════════════════════════════════════════════
# CONFIGURACIÓN DE PÁGINA
# ═══════════════════════════════════════════════════════════════
st.set_page_config(
    page_title="NPS Entrega e Instalación — LG España",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)

# ═══════════════════════════════════════════════════════════════
# CSS PERSONALIZADO (branding LG)
# ═══════════════════════════════════════════════════════════════
st.markdown("""
<style>
    .main-header {
        background: linear-gradient(135deg, #A50034 0%, #8B0020 100%);
        padding: 1.5rem 2rem;
        border-radius: 10px;
        margin-bottom: 1.5rem;
        color: white;
    }
    .main-header h1 { color: white; margin: 0; font-size: 2rem; }
    .main-header p { color: #FFcccc; margin: 0.3rem 0 0 0; font-size: 1rem; }
    .kpi-card {
        background: white;
        border-radius: 10px;
        padding: 1rem;
        box-shadow: 0 2px 8px rgba(0,0,0,0.08);
        text-align: center;
        border-top: 4px solid #A50034;
    }
    .kpi-value { font-size: 2.2rem; font-weight: 800; color: #A50034; }
    .kpi-label { font-size: 0.85rem; color: #666; margin-top: 0.2rem; }
    .stTabs [data-baseweb="tab-list"] { gap: 8px; }
    .stTabs [data-baseweb="tab"] {
        background-color: #f8f8f8;
        border-radius: 8px 8px 0 0;
        padding: 8px 20px;
        font-weight: 600;
    }
    .stTabs [aria-selected="true"] {
        background-color: #A50034 !important;
        color: white !important;
    }
    .insight-box {
        background: #FFF5F7;
        border-left: 4px solid #A50034;
        padding: 1rem;
        border-radius: 0 8px 8px 0;
        margin: 1rem 0;
    }
    .rec-high { background: #FFF0F0; border-left: 5px solid #A50034; padding: 1rem; border-radius: 0 8px 8px 0; margin: 0.8rem 0; }
    .rec-med { background: #FFF8EE; border-left: 5px solid #E87722; padding: 1rem; border-radius: 0 8px 8px 0; margin: 0.8rem 0; }
    .rec-low { background: #F0FFF0; border-left: 5px solid #2E8B57; padding: 1rem; border-radius: 0 8px 8px 0; margin: 0.8rem 0; }
</style>
""", unsafe_allow_html=True)

# ═══════════════════════════════════════════════════════════════
# COLORES LG
# ═══════════════════════════════════════════════════════════════
LG_RED = "#A50034"
LG_GREEN = "#2E8B57"
LG_ORANGE = "#E87722"
LG_BLUE = "#1A73E8"
LG_DARK = "#333333"

# ═══════════════════════════════════════════════════════════════
# CARGA DE DATOS
# ═══════════════════════════════════════════════════════════════
@st.cache_data
def load_data():
    df = pd.read_excel("Clean6-2-2026-PRD_ES_NPS_FORMFILLS.xlsx", engine="openpyxl")
    df['DATE'] = pd.to_datetime(df['DATE'], errors='coerce')
    df['Delivery_Service'] = pd.to_numeric(df['Delivery_Service'], errors='coerce')
    df['Carrier_Rating'] = pd.to_numeric(df['Carrier_Rating'], errors='coerce')
    df['On_Date'] = df['Did_Order_Deliver_On_Date'].astype(str).str.strip().str.upper()
    df['On_Date'] = df['On_Date'].replace({'SI':'Sí','NO':'No',"'--POR FAVOR ELIJA":'Sin dato','NAN':'Sin dato'})
    df['YearMonth'] = df['DATE'].dt.to_period('M').astype(str)
    df['Quarter'] = df['DATE'].dt.to_period('Q').astype(str)
    df['Score_Gap'] = df['Delivery_Service'] - df['Carrier_Rating']
    df['Comments_clean'] = df['Comments'].fillna('').astype(str)
    return df

df_raw = load_data()

# ═══════════════════════════════════════════════════════════════
# FUNCIONES AUXILIARES
# ═══════════════════════════════════════════════════════════════
def calc_nps(s):
    v = s.dropna()
    if len(v) == 0: return 0, 0, 0, 0, 0
    p = (v >= 9).sum(); d = (v <= 6).sum(); t = len(v)
    return round(((p - d) / t) * 100, 1), int(p), int(d), int(t - p - d), int(t)

def nps_category(score):
    if pd.isna(score): return 'N/A'
    if score >= 9: return 'Promotor'
    if score >= 7: return 'Pasivo'
    return 'Detractor'

# ═══════════════════════════════════════════════════════════════
# SIDEBAR — FILTROS
# ═══════════════════════════════════════════════════════════════
st.sidebar.image("https://upload.wikimedia.org/wikipedia/commons/thumb/b/bf/LG_logo_%282015%29.svg/200px-LG_logo_%282015%29.svg.png", width=120)
st.sidebar.markdown("---")
st.sidebar.header("🔧 Filtros")

date_min = df_raw['DATE'].min().date()
date_max = df_raw['DATE'].max().date()
date_range = st.sidebar.date_input("Rango de fechas", [date_min, date_max], min_value=date_min, max_value=date_max)

on_date_filter = st.sidebar.multiselect("Entrega en fecha", ['Sí', 'No', 'Sin dato'], default=['Sí', 'No', 'Sin dato'])

score_range = st.sidebar.slider("Rango Delivery Service", 0, 10, (0, 10))

# Apply filters
df = df_raw.copy()
if len(date_range) == 2:
    df = df[(df['DATE'].dt.date >= date_range[0]) & (df['DATE'].dt.date <= date_range[1])]
df = df[df['On_Date'].isin(on_date_filter)]
df = df[(df['Delivery_Service'] >= score_range[0]) & (df['Delivery_Service'] <= score_range[1])]

st.sidebar.markdown("---")
st.sidebar.metric("Respuestas filtradas", f"{len(df):,}")

# Download filtered data
csv = df.to_csv(index=False).encode('utf-8')
st.sidebar.download_button("⬇️ Descargar datos filtrados", csv, "nps_filtrado.csv", "text/csv")

# ═══════════════════════════════════════════════════════════════
# HEADER
# ═══════════════════════════════════════════════════════════════
st.markdown("""
<div class="main-header">
    <h1>📊 Análisis NPS — Servicio de Entrega e Instalación</h1>
    <p>LG Electronics Iberia — España | Febrero 2025 – Junio 2026</p>
</div>
""", unsafe_allow_html=True)

# ═══════════════════════════════════════════════════════════════
# KPI ROW
# ═══════════════════════════════════════════════════════════════
nps_val, prom, det, pas, total = calc_nps(df['Delivery_Service'])
on_date_pct = (df[df['On_Date'] == 'Sí'].shape[0] / df[df['On_Date'].isin(['Sí','No'])].shape[0] * 100) if df[df['On_Date'].isin(['Sí','No'])].shape[0] > 0 else 0

c1, c2, c3, c4, c5 = st.columns(5)
with c1:
    st.markdown(f'<div class="kpi-card"><div class="kpi-value">+{nps_val:.0f}</div><div class="kpi-label">NPS Score</div></div>', unsafe_allow_html=True)
with c2:
    st.markdown(f'<div class="kpi-card"><div class="kpi-value">{on_date_pct:.1f}%</div><div class="kpi-label">Entrega en Fecha</div></div>', unsafe_allow_html=True)
with c3:
    st.markdown(f'<div class="kpi-card"><div class="kpi-value" style="color:{LG_GREEN}">{prom/total*100:.1f}%</div><div class="kpi-label">Promotores (9-10)</div></div>', unsafe_allow_html=True)
with c4:
    st.markdown(f'<div class="kpi-card"><div class="kpi-value" style="color:{LG_ORANGE}">{det/total*100:.1f}%</div><div class="kpi-label">Detractores (0-6)</div></div>', unsafe_allow_html=True)
with c5:
    st.markdown(f'<div class="kpi-card"><div class="kpi-value" style="color:{LG_DARK}">{total:,}</div><div class="kpi-label">Respuestas Totales</div></div>', unsafe_allow_html=True)

st.markdown("<br>", unsafe_allow_html=True)

# ═══════════════════════════════════════════════════════════════
# TABS
# ═══════════════════════════════════════════════════════════════
tab1, tab2, tab3, tab4, tab5, tab6, tab7, tab8 = st.tabs([
    "📊 Resumen NPS", "📦 Entrega en Fecha", "📈 Tendencias",
    "🔗 Correlación", "💬 Comentarios", "🔴 Detractores",
    "🎯 Recomendaciones", "📋 KPIs Objetivo"
])

# ─────────────────────────────────────────────────────────────
# TAB 1: RESUMEN NPS
# ─────────────────────────────────────────────────────────────
with tab1:
    col1, col2 = st.columns(2)
    
    with col1:
        st.subheader("Distribución NPS")
        nps_cr, prom_cr, det_cr, pas_cr, tot_cr = calc_nps(df['Carrier_Rating'])
        fig1 = go.Figure()
        cats = ['Delivery Service', 'Carrier Rating']
        fig1.add_trace(go.Bar(name='Promotores (9-10)', x=cats, y=[prom/total*100, prom_cr/tot_cr*100], marker_color=LG_GREEN))
        fig1.add_trace(go.Bar(name='Pasivos (7-8)', x=cats, y=[pas/total*100, pas_cr/tot_cr*100], marker_color=LG_ORANGE))
        fig1.add_trace(go.Bar(name='Detractores (0-6)', x=cats, y=[det/total*100, det_cr/tot_cr*100], marker_color=LG_RED))
        fig1.update_layout(barmode='group', yaxis_title='% de respuestas', height=450,
                          legend=dict(orientation="h", yanchor="bottom", y=1.02))
        fig1.update_traces(texttemplate='%{y:.1f}%', textposition='outside')
        st.plotly_chart(fig1, use_container_width=True)
    
    with col2:
        st.subheader("Distribución de Puntuaciones")
        df['NPS_Cat'] = df['Delivery_Service'].apply(nps_category)
        score_counts = df['Delivery_Service'].value_counts().sort_index().reset_index()
        score_counts.columns = ['Puntuación', 'Cantidad']
        colors = [LG_RED if s <= 6 else LG_ORANGE if s <= 8 else LG_GREEN for s in score_counts['Puntuación']]
        fig2 = go.Figure(go.Bar(x=score_counts['Puntuación'], y=score_counts['Cantidad'],
                                marker_color=colors, text=score_counts['Cantidad'], textposition='outside'))
        fig2.update_layout(xaxis_title='Puntuación (0-10)', yaxis_title='Nº de respuestas', height=450,
                          xaxis=dict(dtick=1))
        st.plotly_chart(fig2, use_container_width=True)
    
    st.markdown(f"""
    <div class="insight-box">
        <b>💡 Insight:</b> Distribución fuertemente bimodal — el <b>56,3%</b> puntúa 10/10 pero hay un cluster significativo en 0/10 (4%).
        No existe ninguna puntuación 6 → posible salto en la escala del formulario. El Carrier Rating (+{nps_cr:.0f}) supera ligeramente
        al Delivery Service (+{nps_val:.0f}), indicando que el transportista individual suele ser mejor valorado que el servicio global.
    </div>
    """, unsafe_allow_html=True)


# ─────────────────────────────────────────────────────────────
# TAB 2: ENTREGA EN FECHA
# ─────────────────────────────────────────────────────────────
with tab2:
    col1, col2 = st.columns(2)
    
    with col1:
        st.subheader("NPS según Entrega en Fecha")
        si_data = df[df['On_Date'] == 'Sí']['Delivery_Service']
        no_data = df[df['On_Date'] == 'No']['Delivery_Service']
        nps_si = calc_nps(si_data)[0]
        nps_no = calc_nps(no_data)[0]
        
        fig3 = go.Figure()
        fig3.add_trace(go.Bar(x=['Sí en fecha', 'No en fecha'], y=[nps_si, nps_no],
                              marker_color=[LG_GREEN, LG_RED], text=[f'+{nps_si:.0f}', f'{nps_no:.0f}'],
                              textposition='outside', textfont=dict(size=20, color=[LG_DARK, LG_RED])))
        fig3.update_layout(yaxis_title='NPS Score', height=400, showlegend=False)
        fig3.add_hline(y=0, line_dash="dash", line_color="gray")
        st.plotly_chart(fig3, use_container_width=True)
    
    with col2:
        st.subheader("Media de Puntuaciones")
        avg_si_ds = si_data.mean() if len(si_data) > 0 else 0
        avg_no_ds = no_data.mean() if len(no_data) > 0 else 0
        avg_si_cr = df[df['On_Date'] == 'Sí']['Carrier_Rating'].mean()
        avg_no_cr = df[df['On_Date'] == 'No']['Carrier_Rating'].mean()
        
        fig4 = go.Figure()
        fig4.add_trace(go.Bar(name='Sí en fecha', x=['Delivery Service', 'Carrier Rating'],
                              y=[avg_si_ds, avg_si_cr], marker_color=LG_GREEN, text=[f'{avg_si_ds:.1f}', f'{avg_si_cr:.1f}'], textposition='outside'))
        fig4.add_trace(go.Bar(name='No en fecha', x=['Delivery Service', 'Carrier Rating'],
                              y=[avg_no_ds, avg_no_cr], marker_color=LG_RED, text=[f'{avg_no_ds:.1f}', f'{avg_no_cr:.1f}'], textposition='outside'))
        fig4.update_layout(barmode='group', yaxis_title='Puntuación media', height=400, yaxis_range=[0, 11])
        st.plotly_chart(fig4, use_container_width=True)
    
    st.error(f"""
    ⚠️ **GAP DE {abs(nps_si - nps_no):.0f} PUNTOS EN NPS**: de +{nps_si:.0f} (en fecha) a {nps_no:.0f} (fuera de fecha).
    GAP de {avg_si_ds - avg_no_ds:.1f} puntos en la media de satisfacción.
    **La puntualidad en la entrega es el factor determinante absoluto de la experiencia del cliente.**
    """)

    # Proportions
    col3, col4 = st.columns(2)
    with col3:
        on_date_counts = df[df['On_Date'].isin(['Sí','No'])]['On_Date'].value_counts()
        fig_pie = px.pie(values=on_date_counts.values, names=on_date_counts.index,
                        color_discrete_map={'Sí': LG_GREEN, 'No': LG_RED},
                        title="Proporción de entregas en fecha", hole=0.4)
        st.plotly_chart(fig_pie, use_container_width=True)


# ─────────────────────────────────────────────────────────────
# TAB 3: TENDENCIAS
# ─────────────────────────────────────────────────────────────
with tab3:
    st.subheader("Evolución Mensual: NPS y % Entrega en Fecha")
    months = sorted(df['YearMonth'].dropna().unique())
    month_stats = []
    for m in months:
        md = df[df['YearMonth'] == m]
        if len(md) < 5: continue
        nps_m = calc_nps(md['Delivery_Service'])[0]
        vo = md[md['On_Date'].isin(['Sí','No'])]
        od_pct = (vo['On_Date'] == 'Sí').sum() / len(vo) * 100 if len(vo) > 0 else 0
        month_stats.append({'Mes': m, 'NPS': nps_m, '% En Fecha': od_pct, 'n': len(md),
                           'Media DS': md['Delivery_Service'].mean(), 'Media CR': md['Carrier_Rating'].mean()})
    mdf = pd.DataFrame(month_stats)
    
    if len(mdf) > 0:
        fig5 = make_subplots(specs=[[{"secondary_y": True}]])
        fig5.add_trace(go.Scatter(x=mdf['Mes'], y=mdf['NPS'], mode='lines+markers', name='NPS',
                                  line=dict(color=LG_RED, width=3), marker=dict(size=8)), secondary_y=False)
        fig5.add_trace(go.Scatter(x=mdf['Mes'], y=mdf['% En Fecha'], mode='lines+markers', name='% En Fecha',
                                  line=dict(color=LG_BLUE, width=2, dash='dash'), marker=dict(size=6, symbol='square')), secondary_y=True)
        fig5.update_yaxes(title_text="NPS Score", range=[30, 85], secondary_y=False, color=LG_RED)
        fig5.update_yaxes(title_text="% Entrega en Fecha", range=[80, 100], secondary_y=True, color=LG_BLUE)
        fig5.update_layout(height=450, legend=dict(orientation="h", yanchor="bottom", y=1.02))
        st.plotly_chart(fig5, use_container_width=True)
    
    st.subheader("NPS por Trimestre")
    quarters = sorted(df['Quarter'].dropna().unique())
    q_stats = []
    for q in quarters:
        qd = df[df['Quarter'] == q]
        if len(qd) < 5: continue
        nps_q = calc_nps(qd['Delivery_Service'])[0]
        vo = qd[qd['On_Date'].isin(['Sí','No'])]
        od_pct = (vo['On_Date'] == 'Sí').sum() / len(vo) * 100 if len(vo) > 0 else 0
        q_stats.append({'Trimestre': q, 'NPS': nps_q, '% En Fecha': od_pct, 'n': len(qd)})
    qdf = pd.DataFrame(q_stats)
    
    if len(qdf) > 0:
        colors_q = [LG_GREEN if n >= 65 else LG_ORANGE if n >= 55 else LG_RED for n in qdf['NPS']]
        fig6 = go.Figure(go.Bar(x=qdf['Trimestre'], y=qdf['NPS'], marker_color=colors_q,
                                text=[f"NPS: +{n:.0f}<br>n={nn}<br>{od:.0f}%" for n, nn, od in zip(qdf['NPS'], qdf['n'], qdf['% En Fecha'])],
                                textposition='outside'))
        fig6.update_layout(yaxis_title='NPS Score', height=450, yaxis_range=[0, 95])
        st.plotly_chart(fig6, use_container_width=True)
    
    st.markdown("""
    <div class="insight-box">
        <b>💡 Insight:</b> El peor trimestre fue <b>Q3 2025</b> (julio-septiembre) con NPS +54, coincidiendo con la temporada de verano 
        donde la entrega en fecha bajó al 89%. El <b>Q4 2025</b> se recuperó a +68, posiblemente por refuerzos para Black Friday/Navidad.
    </div>
    """, unsafe_allow_html=True)


# ─────────────────────────────────────────────────────────────
# TAB 4: CORRELACIÓN
# ─────────────────────────────────────────────────────────────
with tab4:
    col1, col2 = st.columns([2, 1])
    
    with col1:
        st.subheader("Delivery Service vs Carrier Rating")
        vb = df[['Delivery_Service', 'Carrier_Rating']].dropna()
        jitter = 0.15
        plot_df = vb.copy()
        plot_df['DS_j'] = plot_df['Delivery_Service'] + np.random.uniform(-jitter, jitter, len(plot_df))
        plot_df['CR_j'] = plot_df['Carrier_Rating'] + np.random.uniform(-jitter, jitter, len(plot_df))
        
        fig7 = go.Figure()
        fig7.add_trace(go.Scatter(x=plot_df['DS_j'], y=plot_df['CR_j'], mode='markers',
                                  marker=dict(size=5, color=LG_RED, opacity=0.2), name='Respuestas'))
        fig7.add_trace(go.Scatter(x=[0, 10], y=[0, 10], mode='lines', line=dict(color='gray', dash='dash'), name='Línea de igualdad'))
        corr = vb['Delivery_Service'].corr(vb['Carrier_Rating'])
        fig7.update_layout(xaxis_title='Delivery Service', yaxis_title='Carrier Rating', height=500,
                          xaxis_range=[-0.5, 10.5], yaxis_range=[-0.5, 10.5],
                          annotations=[dict(x=2, y=9.5, text=f"<b>Correlación Pearson: {corr:.3f}</b>",
                                           showarrow=False, bgcolor="lightyellow", bordercolor="gray", borderpad=6, font=dict(size=14))])
        st.plotly_chart(fig7, use_container_width=True)
    
    with col2:
        st.subheader("Estadísticas")
        st.metric("Correlación Pearson", f"{corr:.3f}")
        
        gap = df['Score_Gap'].dropna()
        ds_gt = (gap > 0).sum(); ds_eq = (gap == 0).sum(); ds_lt = (gap < 0).sum()
        total_gap = len(gap)
        
        st.markdown(f"""
        **Diferencia DS - CR:**
        - Media: {gap.mean():.2f}
        - Misma nota: **{ds_eq}** ({ds_eq/total_gap*100:.1f}%)
        - DS > CR: **{ds_gt}** ({ds_gt/total_gap*100:.1f}%)
        - DS < CR: **{ds_lt}** ({ds_lt/total_gap*100:.1f}%)
        """)
        
        st.info("💡 **El cliente NO distingue entre LG y su transportista.** La marca del carrier ES la marca de LG en el momento de la entrega.")
        
        # Cross-analysis
        st.subheader("Discrepancias")
        h_l = len(df[(df['Delivery_Service'] >= 8) & (df['Carrier_Rating'] <= 5)])
        l_h = len(df[(df['Delivery_Service'] <= 5) & (df['Carrier_Rating'] >= 8)])
        b_l = len(df[(df['Delivery_Service'] <= 3) & (df['Carrier_Rating'] <= 3)])
        
        st.markdown(f"""
        | Perfil | Casos |
        |---|---|
        | DS alto + CR bajo | **{h_l}** |
        | DS bajo + CR alto | **{l_h}** |
        | Ambos bajos (≤3) | **{b_l}** |
        """)


# ─────────────────────────────────────────────────────────────
# TAB 5: COMENTARIOS
# ─────────────────────────────────────────────────────────────
with tab5:
    comments = df[df['Comments_clean'].str.len() > 3]['Comments_clean']
    st.markdown(f"**{len(comments)}** comentarios válidos de **{len(df)}** respuestas ({len(comments)/len(df)*100:.1f}%)")
    
    col1, col2 = st.columns(2)
    
    with col1:
        st.subheader("✅ Temas Positivos")
        ptd = {
            'Perfecto/Excelente': ['perfecto','perfect','excelente','excellent'],
            'Correcto': ['correcto','correcta'],
            'Rápido': ['pido','rapido','rapid','speedy'],
            'Amable/Educado': ['amable','educad','tico','atento','agradable'],
            'Profesional': ['profesional','professional'],
            'Puntual': ['puntual','hora prevista','en fecha','en tiempo'],
            'Buen servicio': ['buen servicio','gran servicio','servicio excelente'],
            'Recomendable': ['recomend','satisfech'],
        }
        pc = {t: sum(1 for c in comments if any(k in c.lower() for k in kw)) for t, kw in ptd.items()}
        pc_df = pd.DataFrame(sorted(pc.items(), key=lambda x: x[1], reverse=True), columns=['Tema', 'Menciones'])
        fig8 = px.bar(pc_df, y='Tema', x='Menciones', orientation='h', color_discrete_sequence=[LG_GREEN],
                      text='Menciones')
        fig8.update_layout(height=400, yaxis=dict(autorange="reversed"))
        st.plotly_chart(fig8, use_container_width=True)
    
    with col2:
        st.subheader("❌ Problemas Identificados")
        ntd = {
            'Retraso en entrega': ['retraso','tard','espera','no ha llegado','no he recibido','fuera de plazo','sigo esperando'],
            'Instalación no realizada': ['no instal','sin instal','no hizo instal','no realizaron','pendiente','did not install','solo entrega'],
            'Recogida no realizada': ['no recogi','no se llev','recoger la vieja','retirar'],
            'Daños producto': ['rayad','roto','golpe','destrozad','rota','damage'],
            'Servicio pésimo': ['simo','nefasto','desastre','horrible','vergonzoso','fatal'],
            'Falta comunicación': ['no contactan','no avis','sin previo aviso'],
            'Transportista descortés': ['mala leche','propina','chapuza','apurados'],
        }
        nc = {t: sum(1 for c in comments if any(k in c.lower() for k in kw)) for t, kw in ntd.items()}
        nc_df = pd.DataFrame(sorted(nc.items(), key=lambda x: x[1], reverse=True), columns=['Problema', 'Menciones'])
        fig9 = px.bar(nc_df, y='Problema', x='Menciones', orientation='h', color_discrete_sequence=[LG_RED],
                      text='Menciones')
        fig9.update_layout(height=400, yaxis=dict(autorange="reversed"))
        st.plotly_chart(fig9, use_container_width=True)
    
    # Word frequency
    st.subheader("📝 Frecuencia de Palabras")
    stop_words = {'de','la','el','en','y','a','un','una','los','las','del','al','lo','que','con','por','es','se','no','me','mi','ha','fue','han','como','muy','sin','le','ya','mas','pero','para','su','todo','ha','sido','he','dia','si','nan'}
    all_text = ' '.join(comments.str.lower())
    words = re.findall(r'\b[a-záéíóúñü]{3,}\b', all_text)
    filtered = [w for w in words if w not in stop_words]
    wf = Counter(filtered).most_common(20)
    wf_df = pd.DataFrame(wf, columns=['Palabra', 'Frecuencia'])
    fig_wf = px.bar(wf_df, x='Palabra', y='Frecuencia', color_discrete_sequence=[LG_BLUE], text='Frecuencia')
    fig_wf.update_layout(height=350)
    st.plotly_chart(fig_wf, use_container_width=True)
    
    # Sample comments
    with st.expander("📋 Ver comentarios (muestra filtrable)"):
        score_filter = st.select_slider("Filtrar por puntuación DS:", options=list(range(11)), value=(0, 10))
        sample = df[(df['Comments_clean'].str.len() > 3) & 
                    (df['Delivery_Service'] >= score_filter[0]) & 
                    (df['Delivery_Service'] <= score_filter[1])][['DATE','Delivery_Service','Carrier_Rating','On_Date','Comments_clean']].sort_values('DATE', ascending=False).head(50)
        st.dataframe(sample, use_container_width=True, height=400)


# ─────────────────────────────────────────────────────────────
# TAB 6: DETRACTORES
# ─────────────────────────────────────────────────────────────
with tab6:
    det_df = df[df['Delivery_Service'] <= 6]
    n_det = len(det_df)
    
    st.markdown(f"### 🔴 {n_det} detractores ({n_det/len(df)*100:.1f}% del total)")
    
    col1, col2 = st.columns(2)
    
    with col1:
        st.subheader("¿Entregado en fecha?")
        det_od = det_df[det_df['On_Date'].isin(['Sí','No'])]['On_Date'].value_counts()
        fig10 = px.pie(values=det_od.values, names=det_od.index, color=det_od.index,
                       color_discrete_map={'Sí': LG_ORANGE, 'No': LG_RED}, hole=0.4)
        fig10.update_traces(textinfo='label+percent', textfont_size=14)
        fig10.update_layout(height=350)
        st.plotly_chart(fig10, use_container_width=True)
    
    with col2:
        st.subheader("Distribución de puntuaciones")
        det_scores = det_df['Delivery_Service'].value_counts().sort_index().reset_index()
        det_scores.columns = ['Puntuación', 'Cantidad']
        fig11 = go.Figure(go.Bar(x=det_scores['Puntuación'], y=det_scores['Cantidad'],
                                 marker_color=LG_RED, text=det_scores['Cantidad'], textposition='outside'))
        fig11.update_layout(height=350, xaxis=dict(dtick=1), xaxis_title='Puntuación', yaxis_title='Nº respuestas')
        st.plotly_chart(fig11, use_container_width=True)
    
    st.warning(f"""
    ⚠️ **El {det_od.get('No',0)/(det_od.sum())*100:.0f}% de detractores NO recibieron en fecha** (vs ~9% global).
    Media Carrier Rating de detractores: **{det_df['Carrier_Rating'].mean():.1f}** (vs {df['Carrier_Rating'].mean():.1f} global)
    """)
    
    # Two profiles
    st.subheader("Dos Perfiles de Detractor")
    col3, col4 = st.columns(2)
    
    with col3:
        st.markdown("""
        <div class="rec-high">
            <h4>🔴 Perfil A: Detractor por RETRASO (55,6%)</h4>
            <ul>
                <li>NO recibieron en fecha</li>
                <li>Causa raíz: problema logístico puro</li>
                <li>Puntuaciones típicas: 0/10</li>
                <li><b>Verbatims:</b> "Sigo esperando la entrega", "2 meses esperando"</li>
                <li><b>Solución:</b> Mejora operativa logística + alertas proactivas</li>
            </ul>
        </div>
        """, unsafe_allow_html=True)
    
    with col4:
        st.markdown("""
        <div class="rec-med">
            <h4>🟠 Perfil B: Detractor por SERVICIO (44,4%)</h4>
            <ul>
                <li>SÍ recibieron en fecha</li>
                <li>Causa raíz: calidad del servicio in-situ</li>
                <li>Instalación no realizada, daños, recogida incumplida</li>
                <li><b>Verbatims:</b> "No realizaron la instalación", "Me rayaron el parquet"</li>
                <li><b>Solución:</b> Formación + checklist + evidencia fotográfica</li>
            </ul>
        </div>
        """, unsafe_allow_html=True)
    
    with st.expander("📋 Ver todos los comentarios de detractores"):
        det_comments = det_df[det_df['Comments_clean'].str.len() > 3][['DATE','Delivery_Service','Carrier_Rating','On_Date','Comments_clean']].sort_values('Delivery_Service')
        st.dataframe(det_comments, use_container_width=True, height=400)


# ─────────────────────────────────────────────────────────────
# TAB 7: RECOMENDACIONES
# ─────────────────────────────────────────────────────────────
with tab7:
    st.subheader("🔴 Prioridad ALTA — Impacto directo en NPS")
    
    st.markdown("""
    <div class="rec-high">
        <h4>1. Reducir entregas fuera de plazo al &lt;5%</h4>
        <p>Actual: 8,6% fuera de plazo → NPS -59,5 en este grupo</p>
        <ul>
            <li>Implementar alertas proactivas al cliente ante cualquier retraso previsto</li>
            <li>Dashboard en tiempo real de cumplimiento de plazos por zona y carrier</li>
            <li>Penalizaciones contractuales a transportistas reincidentes</li>
            <li><b>Impacto estimado: +8 a +12 puntos de NPS global</b></li>
        </ul>
    </div>
    
    <div class="rec-high">
        <h4>2. Auditar y estandarizar el servicio de instalación</h4>
        <p>Múltiples quejas de instalación no completada o deficiente</p>
        <ul>
            <li>Checklist obligatorio: conexión + prueba + recogida del viejo + limpieza</li>
            <li>Evidencia fotográfica post-instalación firmada por el cliente</li>
            <li>Separar pregunta de instalación en el formulario NPS</li>
            <li>Formación específica para equipos de instalación</li>
        </ul>
    </div>
    
    <div class="rec-high">
        <h4>3. Garantizar recogida del aparato antiguo</h4>
        <p>Promesas incumplidas generan máxima frustración</p>
        <ul>
            <li>Confirmar explícitamente en la orden de transporte</li>
            <li>Si no es posible, comunicar al cliente ANTES de la entrega</li>
            <li>Crear protocolo de verificación de servicio completado</li>
        </ul>
    </div>
    """, unsafe_allow_html=True)
    
    st.subheader("🟠 Prioridad MEDIA — Mejora continua")
    
    st.markdown("""
    <div class="rec-med">
        <h4>4. Reforzar comunicación pre-entrega</h4>
        <ul>
            <li>SMS/email con ventana horaria confirmada y tracking en tiempo real</li>
            <li>Reducir quejas de "no contactan antes de ir"</li>
        </ul>
    </div>
    
    <div class="rec-med">
        <h4>5. Mejorar embalaje y manipulación</h4>
        <ul>
            <li>Los daños generan detractores inmediatos → revisar embalaje de pantallas grandes</li>
            <li>Protocolo de inspección visual en entrega</li>
        </ul>
    </div>
    
    <div class="rec-med">
        <h4>6. Plan de contingencia para temporada alta</h4>
        <ul>
            <li>Julio-agosto y noviembre: reforzar flota y personal</li>
        </ul>
    </div>
    """, unsafe_allow_html=True)
    
    st.subheader("🟢 Seguimiento")
    
    st.markdown("""
    <div class="rec-low">
        <h4>7. Programa de recuperación de detractores</h4>
        <ul>
            <li>Contactar al 100% de DS ≤ 6 en menos de 48h</li>
            <li>Atención especial a pedidos sin entregar</li>
        </ul>
    </div>
    
    <div class="rec-low">
        <h4>8. Mejorar el formulario de encuesta</h4>
        <ul>
            <li>Añadir pregunta: "¿Se realizó la instalación?"</li>
            <li>Añadir pregunta: "¿Se retiró el aparato antiguo?"</li>
            <li>Revisar escala (no hay puntuación 6) y problemas técnicos reportados</li>
        </ul>
    </div>
    
    <div class="rec-low">
        <h4>9. Revisión periódica</h4>
        <ul>
            <li>Informe NPS mensual automatizado</li>
            <li>Reunión trimestral con partners logísticos</li>
        </ul>
    </div>
    """, unsafe_allow_html=True)


# ─────────────────────────────────────────────────────────────
# TAB 8: KPIs OBJETIVO
# ─────────────────────────────────────────────────────────────
with tab8:
    st.subheader("KPIs Propuestos para Seguimiento")
    
    kpi_table = pd.DataFrame({
        'KPI': ['NPS Delivery Service', '% Entrega en fecha', '% Detractores',
                '% Respuestas con comentario', 'Tiempo recuperación detractores', 'Tasa instalación completada'],
        'Valor Actual': [f'+{nps_val:.0f}', f'{on_date_pct:.1f}%', f'{det/total*100:.1f}%',
                        f'{len(comments)/len(df)*100:.1f}%', 'No medido', 'No medida'],
        'Objetivo': ['≥ +70', '≥ 95%', '< 7%', '≥ 50%', '< 48 horas', '≥ 98%'],
        'Plazo': ['6 meses', '3 meses', '6 meses', '3 meses', 'Inmediato', 'Nuevo KPI'],
        'Estado': ['🟡 En progreso', '🟡 Cercano', '🟡 En progreso', '🟡 En progreso', '🔴 Sin medir', '🔴 Sin medir']
    })
    
    st.dataframe(kpi_table, use_container_width=True, hide_index=True, height=280)
    
    # Visual comparison
    st.subheader("Actual vs Objetivo")
    kpi_comp = pd.DataFrame({
        'KPI': ['NPS', '% En Fecha', '% Detractores'],
        'Actual': [nps_val, on_date_pct, det/total*100],
        'Objetivo': [70, 95, 7]
    })
    
    fig_kpi = go.Figure()
    fig_kpi.add_trace(go.Bar(name='Actual', x=kpi_comp['KPI'], y=kpi_comp['Actual'],
                             marker_color=LG_RED, text=[f'{v:.1f}' for v in kpi_comp['Actual']], textposition='outside'))
    fig_kpi.add_trace(go.Bar(name='Objetivo', x=kpi_comp['KPI'], y=kpi_comp['Objetivo'],
                             marker_color=LG_GREEN, text=[f'{v:.0f}' for v in kpi_comp['Objetivo']], textposition='outside',
                             opacity=0.6))
    fig_kpi.update_layout(barmode='group', height=400, yaxis_title='Valor')
    st.plotly_chart(fig_kpi, use_container_width=True)
    
    st.info("💡 Se recomienda crear un dashboard automatizado que monitorice estos KPIs en tiempo real, con alertas cuando se desvíen de los objetivos.")

# ═══════════════════════════════════════════════════════════════
# FOOTER
# ═══════════════════════════════════════════════════════════════
st.markdown("---")
st.markdown(f"""
<div style="text-align:center; color:#999; font-size:0.85rem;">
    📊 Dashboard NPS — Servicio de Entrega e Instalación | LG Electronics Iberia | 
    {len(df_raw)} respuestas totales | Febrero 2025 – Junio 2026 | 
    Preparado por Equipo de Marketing Analytics
</div>
""", unsafe_allow_html=True)
