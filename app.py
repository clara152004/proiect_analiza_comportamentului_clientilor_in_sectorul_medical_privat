import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import sqlite3
from datetime import datetime
from io import BytesIO
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# CONFIGURARE PAGINA
st.set_page_config(
    page_title="MedAnalytics Pro | Gestiune Clinica",
    page_icon="🧬",
    layout="wide"
)

# CSS 
st.markdown("""
    <style>
    .stApp {
        background-color: #f8f9fa;
    }
    [data-testid="stSidebar"] {
        background-color: #1a2a3a;
    }
    [data-testid="stSidebar"] * {
        color: white !important;
    }
    .metric-card {
        background-color: white;
        padding: 25px;
        border-radius: 15px;
        box-shadow: 0 10px 25px rgba(0,0,0,0.05);
        border: 1px solid #edf2f7;
        margin-bottom: 20px;
    }
    .main-header {
        font-family: 'Inter', sans-serif;
        color: #1a202c;
        font-weight: 800;
        letter-spacing: -1px;
    }
    .stDataFrame { border-radius: 15px; }
    .block-container {
        padding-top: 2rem;
        padding-bottom: 2rem;
    }
    </style>
    """, unsafe_allow_html=True)


# INCARCARE DATE
@st.cache_data
def load_data():
    with sqlite3.connect('clinica_medicala.db') as conn:
        clienti = pd.read_sql_query('SELECT * FROM Clienti', conn)
        vizite = pd.read_sql_query('''
            SELECT v.*, s.denumire, s.cost_clinica, s.categorie, s.specialitate,
                   m.specialitate AS spec_medic
            FROM Vizite v
            JOIN Servicii s ON v.id_serviciu = s.id_serviciu
            LEFT JOIN Medici m ON v.id_medic = m.id_medic
        ''', conn)
        abonamente = pd.read_sql_query('SELECT * FROM Abonamente', conn)
        medici = pd.read_sql_query('SELECT * FROM Medici', conn)
        servicii = pd.read_sql_query('SELECT * FROM Servicii', conn)
    return clienti, vizite, abonamente, medici, servicii


def calculeaza_analiza(clienti, vizite, abonamente):
    consum_client = vizite.groupby('id_client').agg(
        cost_total=('cost_clinica', 'sum'),
        nr_vizite=('id_vizita', 'count')
    ).reset_index()

    df = (clienti
          .merge(abonamente, on='id_abonament', how='left')
          .merge(consum_client, on='id_client', how='left'))

    df[['cost_total', 'nr_vizite']] = df[['cost_total', 'nr_vizite']].fillna(0)
    df['profit_anual'] = (df['pret_lunar'] * 12) - df['cost_total']
    df['loss_ratio'] = df.apply(
        lambda r: (r['cost_total'] / (r['pret_lunar'] * 12)) * 100
        if r['pret_lunar'] > 0 else 0, axis=1
    )
    return df


# EXPORT IN EXCEL
def genereaza_excel_risc(df_risc: pd.DataFrame) -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "Raport Risc"

    # Stiluri
    header_font = Font(bold=True, color="FFFFFF", size=11)
    header_fill_red = PatternFill("solid", fgColor="C0392B")
    header_fill_orange = PatternFill("solid", fgColor="E67E22")
    center = Alignment(horizontal="center", vertical="center")
    thin = Side(style="thin", color="CCCCCC")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    # Titlu
    ws.merge_cells("A1:F1")
    ws["A1"] = f"Raport Management Risc Financiar — generat {datetime.now().strftime('%d.%m.%Y %H:%M')}"
    ws["A1"].font = Font(bold=True, size=14, color="1A2A3A")
    ws["A1"].alignment = center
    ws.row_dimensions[1].height = 30

    # Sumar
    ws["A3"] = "Total clienti la risc:"
    ws["B3"] = f"=COUNTA(A6:A{5 + len(df_risc)})"
    ws["A3"].font = Font(bold=True)

    ws["D3"] = "Pierdere totala (RON):"
    ws["E3"] = f"=SUMIF(F6:F{5 + len(df_risc)},\"<0\",F6:F{5 + len(df_risc)})"
    ws["D3"].font = Font(bold=True)
    ws["E3"].number_format = '#,##0.00 RON'

    # Header tabel
    headers = ["Nume", "Prenume", "Segment", "Loss Ratio (%)", "Nr. Vizite", "Profit Anual (RON)"]
    cols_risc = ["nume", "prenume", "segment", "loss_ratio", "nr_vizite", "profit_anual"]

    for col_idx, header in enumerate(headers, 1):
        cell = ws.cell(row=5, column=col_idx, value=header)
        cell.font = header_font
        cell.fill = header_fill_red
        cell.alignment = center
        cell.border = border

    # Date
    for row_idx, (_, row) in enumerate(df_risc.iterrows(), 6):
        for col_idx, col_name in enumerate(cols_risc, 1):
            cell = ws.cell(row=row_idx, column=col_idx, value=row[col_name])
            cell.border = border
            cell.alignment = Alignment(horizontal="center")

            # Coloram Loss Ratio
            if col_name == "loss_ratio":
                cell.number_format = '0.0"%"'
                if row["loss_ratio"] > 100:
                    cell.fill = PatternFill("solid", fgColor="FADBD8")
                    cell.font = Font(color="C0392B", bold=True)
                else:
                    cell.fill = PatternFill("solid", fgColor="FDEBD0")
                    cell.font = Font(color="E67E22", bold=True)

            if col_name == "profit_anual":
                cell.number_format = '#,##0.00'

            # Senior cu rosu
            if col_name == "segment" and row["segment"] == "Senior":
                cell.font = Font(color="C0392B", bold=True)

    # Largime coloane
    col_widths = [15, 15, 12, 16, 12, 20]
    for i, width in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = width

    # Sheet 2: Sumar pe segmente
    ws2 = wb.create_sheet("Sumar Segmente")
    ws2["A1"] = "Segment"
    ws2["B1"] = "Nr. Clienti la Risc"
    ws2["C1"] = "Loss Ratio Mediu (%)"
    ws2["D1"] = "Pierdere Totala (RON)"

    for cell in ws2[1]:
        cell.font = header_font
        cell.fill = header_fill_orange
        cell.alignment = center
        cell.border = border

    sumar = df_risc.groupby("segment").agg(
        nr=("id_client", "count"),
        loss_medio=("loss_ratio", "mean"),
        pierdere=("profit_anual", "sum")
    ).reset_index()

    for row_idx, (_, row) in enumerate(sumar.iterrows(), 2):
        ws2.cell(row=row_idx, column=1, value=row["segment"]).border = border
        ws2.cell(row=row_idx, column=2, value=row["nr"]).border = border
        c_loss = ws2.cell(row=row_idx, column=3, value=round(row["loss_medio"], 1))
        c_loss.number_format = '0.0"%"'
        c_loss.border = border
        c_pied = ws2.cell(row=row_idx, column=4, value=round(row["pierdere"], 2))
        c_pied.number_format = '#,##0.00'
        c_pied.border = border

    for col in ["A", "B", "C", "D"]:
        ws2.column_dimensions[col].width = 22

    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()


#  MAIN APP 
try:
    clienti, vizite, abonamente, medici, servicii = load_data()
    df_analiza = calculeaza_analiza(clienti, vizite, abonamente)

    # SIDEBAR 
    with st.sidebar:
        st.image("https://cdn-icons-png.flaticon.com/512/387/387561.png", width=80)
        st.markdown("<h2 style='color:white;'>MedAnalytics</h2>", unsafe_allow_html=True)
        st.divider()
        menu = st.radio("Navigare Sistem:", [
            "📊 Dashboard General",
            "👥 Analiza Clienti",
            "🏥 Analiza Specialitati",
            "⚠️ Management Risc",
            "📝 Inregistrare Pacient",
            "🩺 Vizita Medicala Noua"
        ])
        st.caption("Versiune Pro 2.1 — Licenta 2026")

    # 1. DASHBOARD GENERAL
    
    if menu == "📊 Dashboard General":
        st.markdown("<h1 class='main-header'>Consola de Management Financiar</h1>", unsafe_allow_html=True)

        venit_total = (df_analiza['pret_lunar'] * 12).sum()
        cost_medical_total = df_analiza['cost_total'].sum()
        marja_profit = ((venit_total - cost_medical_total) / venit_total * 100) if venit_total > 0 else 0
        numar_total = len(clienti)

        c1, c2, c3, c4 = st.columns(4)
        with c1:
            st.markdown(f"""
                <div class='metric-card'>
                    <p style='color:#6c757d;font-size:14px;margin-bottom:5px;'>Venit Anual Estimat</p>
                    <h2 style='color:#1a508b;margin:0;'>{venit_total:,.0f} <span style='font-size:16px;'>RON</span></h2>
                </div>""", unsafe_allow_html=True)
        with c2:
            st.markdown(f"""
                <div class='metric-card'>
                    <p style='color:#6c757d;font-size:14px;margin-bottom:5px;'>Costuri Medicale</p>
                    <h2 style='color:#1a508b;margin:0;'>{cost_medical_total:,.0f} <span style='font-size:16px;'>RON</span></h2>
                    <p style='color:#e74c3c;font-size:12px;margin:0;'>Actualizat Live</p>
                </div>""", unsafe_allow_html=True)
        with c3:
            culoare_marja = "#27ae60" if marja_profit >= 20 else "#e67e22"
            st.markdown(f"""
                <div class='metric-card'>
                    <p style='color:#6c757d;font-size:14px;margin-bottom:5px;'>Marja Profit Net</p>
                    <h2 style='color:{culoare_marja};margin:0;'>{marja_profit:.1f}%</h2>
                </div>""", unsafe_allow_html=True)
        with c4:
            st.markdown(f"""
                <div class='metric-card'>
                    <p style='color:#6c757d;font-size:14px;margin-bottom:5px;'>Pacienti Activi</p>
                    <h2 style='color:#1a508b;margin:0;'>{numar_total}</h2>
                </div>""", unsafe_allow_html=True)

        col_left, col_right = st.columns(2)
        with col_left:
            fig_sun = px.sunburst(
                df_analiza, path=['segment', 'tip'], values='profit_anual',
                color='profit_anual', color_continuous_scale='RdYlGn',
                title="Distributie Profit pe Segmente"
            )
            st.plotly_chart(fig_sun, use_container_width=True)
        with col_right:
            fig_bar = px.bar(
                df_analiza.groupby('tip')['profit_anual'].mean().reset_index(),
                x='tip', y='profit_anual', color='profit_anual',
                color_continuous_scale='Blues',
                title="Profit Mediu per Abonament"
            )
            st.plotly_chart(fig_bar, use_container_width=True)
         # GRAFIC EVOLUTIE IN TIMP 
        st.divider()
        st.markdown("#### 📈 Evolutia Costurilor Medicale în Timp")
 
        # Preparam datele: grupam vizitele pe luna
        vizite_timp = vizite.copy()
        vizite_timp['data_vizita'] = pd.to_datetime(vizite_timp['data_vizita'])
        vizite_timp['luna'] = vizite_timp['data_vizita'].dt.to_period('M').dt.to_timestamp()
 
        evolutie = vizite_timp.groupby(['luna', 'specialitate']).agg(
            cost_lunar=('cost_clinica', 'sum'),
            nr_vizite=('id_vizita', 'count')
        ).reset_index().sort_values('luna')
 
        evolutie_totala = vizite_timp.groupby('luna').agg(
            cost_lunar=('cost_clinica', 'sum')
        ).reset_index().sort_values('luna')
 
        col_t1, col_t2 = st.columns([3, 1])
 
        with col_t1:
            fig_line = px.line(
                evolutie, x='luna', y='cost_lunar',
                color='specialitate',
                title="Cost Lunar per Specialitate (ultimele 12 luni)",
                labels={"luna": "Luna", "cost_lunar": "Cost Total (RON)", "specialitate": "Specialitate"},
                markers=True
            )
            fig_line.update_layout(
                hovermode='x unified',
                legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1)
            )
            st.plotly_chart(fig_line, use_container_width=True)
 
        with col_t2:
            # Mini tabel cu totalul pe ultimele 3 luni
            ultimele_3 = evolutie_totala.tail(3).copy()
            ultimele_3['luna'] = ultimele_3['luna'].dt.strftime('%b %Y')
            ultimele_3.columns = ['Luna', 'Cost Total (RON)']
            st.markdown("**Ultimele 3 luni:**")
            st.dataframe(
                ultimele_3.style.format({'Cost Total (RON)': '{:,.0f}'}),
                use_container_width=True,
                hide_index=True
            )
            trend = evolutie_totala['cost_lunar'].iloc[-1] - evolutie_totala['cost_lunar'].iloc[-2]
            culoare_trend = "#e74c3c" if trend > 0 else "#27ae60"
            simbol = "▲" if trend > 0 else "▼"
            st.markdown(f"""
                <div style='background:white;padding:12px;border-radius:10px;text-align:center;border:1px solid #edf2f7;'>
                    <p style='color:#6c757d;font-size:12px;margin:0;'>Variatie luna curenta</p>
                    <h3 style='color:{culoare_trend};margin:5px 0;'>{simbol} {abs(trend):,.0f} RON</h3>
                </div>
            """, unsafe_allow_html=True)
    # 2. ANALIZA CLIENTI — filtre FUNCTIONALE

    elif menu == "👥 Analiza Clienti":
        st.markdown("<h1 class='main-header'>Comportamentul Pacientilor</h1>", unsafe_allow_html=True)

        with st.expander("🔍 Filtre avansate", expanded=True):
            col_f1, col_f2 = st.columns(2)
            with col_f1:
                segmente_selectate = st.multiselect(
                    "Filtreaza Segment:",
                    options=["Individual", "Corporate", "Senior"],
                    default=["Individual", "Corporate", "Senior"]
                )
            with col_f2:
                interval_varsta = st.slider("Interval Varsta:", 18, 90, (22, 80))

        # Aplicam filtrele efectiv pe date
        df_filtrat = df_analiza[
            (df_analiza['segment'].isin(segmente_selectate)) &
            (df_analiza['varsta'] >= interval_varsta[0]) &
            (df_analiza['varsta'] <= interval_varsta[1])
        ]

        st.info(f"📌 Se afiseaza **{len(df_filtrat)}** pacienti din {len(df_analiza)} total.")

        if df_filtrat.empty:
            st.warning("Niciun pacient nu corespunde filtrelor selectate.")
        else:
            try:
                fig_scat = px.scatter(
                    df_filtrat, x="varsta", y="cost_total",
                    color="segment", size="nr_vizite",
                    trendline="ols",
                    title="Analiza Predictiva: Corelatie Varsta – Consum Anual",
                    labels={"varsta": "Varsta Pacient (ani)", "cost_total": "Cost Total Servicii (RON)"}
                )
                st.plotly_chart(fig_scat, use_container_width=True)
            except Exception:
                fig_scat = px.scatter(
                    df_filtrat, x="varsta", y="cost_total",
                    color="segment", size="nr_vizite",
                    title="Analiza: Corelatie Varsta – Consum Anual",
                    labels={"varsta": "Varsta Pacient (ani)", "cost_total": "Cost Total Servicii (RON)"}
                )
                st.plotly_chart(fig_scat, use_container_width=True)

            st.dataframe(
                df_filtrat[['nume', 'prenume', 'segment', 'varsta', 'nr_vizite', 'cost_total', 'profit_anual']],
                use_container_width=True
            )

    # 3. ANALIZA SPECIALITATI — sectiune noua

    elif menu == "🏥 Analiza Specialitati":
        st.markdown("<h1 class='main-header'>Analiza pe Specialitati Medicale</h1>", unsafe_allow_html=True)

        # KPIs pe specialitate
        spec_stats = vizite.groupby('specialitate').agg(
            nr_vizite=('id_vizita', 'count'),
            cost_total=('cost_clinica', 'sum'),
            cost_mediu=('cost_clinica', 'mean'),
            nr_pacienti=('id_client', 'nunique')
        ).reset_index().sort_values('cost_total', ascending=False)

        # Carduri KPI - top 3 specialitati
        st.markdown("#### Top Specialitati dupa Cost Total Generat")
        cols_spec = st.columns(min(len(spec_stats), 5))
        for i, (_, row) in enumerate(spec_stats.iterrows()):
            if i >= 5:
                break
            with cols_spec[i]:
                st.markdown(f"""
                    <div class='metric-card' style='text-align:center;'>
                        <p style='color:#6c757d;font-size:13px;margin:0;'>{row['specialitate']}</p>
                        <h3 style='color:#1a508b;margin:5px 0;'>{row['cost_total']:,.0f} RON</h3>
                        <p style='color:#6c757d;font-size:12px;margin:0;'>{row['nr_vizite']} vizite · {row['nr_pacienti']} pacienti</p>
                    </div>""", unsafe_allow_html=True)

        st.divider()

        col_a, col_b = st.columns(2)

        with col_a:
            fig_treemap = px.treemap(
                spec_stats, path=['specialitate'], values='cost_total',
                color='cost_mediu', color_continuous_scale='Blues',
                title="Treemap: Volum Financiar pe Specialitate",
                labels={"cost_total": "Cost Total", "cost_mediu": "Cost Mediu Vizita"}
            )
            st.plotly_chart(fig_treemap, use_container_width=True)

        with col_b:
            fig_bubble = px.scatter(
                spec_stats, x='nr_pacienti', y='cost_mediu',
                size='nr_vizite', color='specialitate',
                title="Nr. Pacienti vs. Cost Mediu Vizita",
                labels={
                    "nr_pacienti": "Pacienti Unici",
                    "cost_mediu": "Cost Mediu Vizita (RON)",
                    "nr_vizite": "Nr. Vizite"
                },
                text='specialitate'
            )
            fig_bubble.update_traces(textposition='top center')
            st.plotly_chart(fig_bubble, use_container_width=True)

        # Distributie vizite pe specialitate si segment
        st.markdown("#### Distributia Vizitelor: Specialitate × Segment")
        vizite_cu_segment = vizite.merge(
            clienti[['id_client', 'segment']], on='id_client', how='left'
        )
        cross_tab = vizite_cu_segment.groupby(
            ['specialitate', 'segment']
        )['id_vizita'].count().reset_index(name='nr_vizite')

        fig_grouped = px.bar(
            cross_tab, x='specialitate', y='nr_vizite',
            color='segment', barmode='group',
            title="Vizite per Specialitate, grupate pe Segment Pacient",
            labels={"specialitate": "Specialitate", "nr_vizite": "Nr. Vizite"}
        )
        st.plotly_chart(fig_grouped, use_container_width=True)

        # Tabel detaliat
        st.markdown("#### Tabel Detaliat Specialitati")
        st.dataframe(
            spec_stats.rename(columns={
                'specialitate': 'Specialitate',
                'nr_vizite': 'Nr. Vizite',
                'cost_total': 'Cost Total (RON)',
                'cost_mediu': 'Cost Mediu Vizita (RON)',
                'nr_pacienti': 'Pacienti Unici'
            }).style.format({
                'Cost Total (RON)': '{:,.0f}',
                'Cost Mediu Vizita (RON)': '{:.1f}',
            }),
            use_container_width=True
        )

    # 4. MANAGEMENT RISC

    elif menu == "⚠️ Management Risc":
        st.markdown("<h1 class='main-header'>Identificare Riscuri Financiare</h1>", unsafe_allow_html=True)

        critici = df_analiza[df_analiza['loss_ratio'] > 100].copy()
        atentie = df_analiza[
            (df_analiza['loss_ratio'] > 80) & (df_analiza['loss_ratio'] <= 100)
        ].copy()
        riscuri_totale = pd.concat([critici, atentie]).sort_values('loss_ratio', ascending=False)

        nr_total_risc = len(riscuri_totale)
        pierdere_totala = critici['profit_anual'].sum() if not critici.empty else 0
        nivel_alerta = "RIDICAT" if nr_total_risc > 5 else "MODERAT"
        culoare_alerta = "#e74c3c" if nivel_alerta == "RIDICAT" else "#e67e22"

        r1, r2, r3 = st.columns(3)
        with r1:
            st.markdown(f"""
                <div class='metric-card'>
                    <h4>Total Clienti la Risc</h4>
                    <h2 style='color:#1a508b;'>{nr_total_risc}</h2>
                    <p style='font-size:12px;'>Critici: {len(critici)} | Atentie: {len(atentie)}</p>
                </div>""", unsafe_allow_html=True)
        with r2:
            st.markdown(f"""
                <div class='metric-card'>
                    <h4>Pierdere Reala</h4>
                    <h2 style='color:#e74c3c;'>{pierdere_totala:,.0f} RON</h2>
                    <p style='font-size:12px;'>Din clienti cu loss ratio > 100%</p>
                </div>""", unsafe_allow_html=True)
        with r3:
            st.markdown(f"""
                <div class='metric-card'>
                    <h4>Nivel Alerta</h4>
                    <h2 style='color:{culoare_alerta};'>{nivel_alerta}</h2>
                    <p style='font-size:12px;'>Bazat pe volum clienti la risc</p>
                </div>""", unsafe_allow_html=True)

        st.write("### 🔴 Lista Detaliata: Clienti sub Prag de Rentabilitate")

        if not riscuri_totale.empty:
            df_display = riscuri_totale[
                ['nume', 'prenume', 'segment', 'loss_ratio', 'nr_vizite', 'profit_anual']
            ].copy()
            df_display.columns = ['Nume', 'Prenume', 'Segment', 'Loss Ratio (%)', 'Nr. Vizite', 'Profit Anual (RON)']

            st.dataframe(
             df_display.style
             .format({'Loss Ratio (%)': '{:.1f}%', 'Profit Anual (RON)': '{:,.2f} RON'})
             .background_gradient(subset=['Loss Ratio (%)'], cmap='YlOrRd'),
             use_container_width=True
            )

            # EXPORT IN EXCEL
            st.markdown("---")
            st.markdown("### 📥 Export Raport")
            excel_bytes = genereaza_excel_risc(riscuri_totale)
            st.download_button(
                label="⬇️ Descarca Raport Risc (.xlsx)",
                data=excel_bytes,
                file_name=f"raport_risc_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
        else:
            st.success("✅ Nu au fost detectati clienti care sa depaseasca pragul de 80% loss ratio.")

        st.write("---")
        st.markdown("### 📊 Analiza pe Categorii de Risc")
        col_inf1, col_inf2 = st.columns(2)
        with col_inf1:
            st.info("**Risc de Segment:** Segmentul **Senior** genereaza cele mai multe alerte. Se recomanda revizuirea pretului abonamentului.")
        with col_inf2:
            st.warning("**Risc Operational:** Costul analizelor de laborator a crescut. Verificati daca furnizorii au marit tarifele.")

    # 5. INREGISTRARE PACIENT
    
    elif menu == "📝 Inregistrare Pacient":
        st.markdown("<h1 class='main-header'>Inregistrare Pacient Nou</h1>", unsafe_allow_html=True)
        st.info("💡 Completati datele de mai jos pentru a adauga un pacient nou in sistem.")

        with st.form("form_pacient"):
            col1, col2 = st.columns(2)
            with col1:
                nume = st.text_input("Nume *")
                varsta = st.number_input("Varsta", 18, 95, 30)
            with col2:
                prenume = st.text_input("Prenume *")
                segment = st.selectbox("Segment", ["Individual", "Corporate", "Senior"])

            submitted = st.form_submit_button("Salveaza Pacient", use_container_width=True)

            if submitted:
                # Validare input
                if not nume.strip() or not prenume.strip():
                    st.error("❌ Numele si prenumele sunt obligatorii.")
                else:
                    try:
                        ab_map = {"Individual": 1, "Corporate": 4, "Senior": 5}
                        with sqlite3.connect('clinica_medicala.db') as conn:
                            conn.execute("""
                                INSERT INTO Clienti (nume, prenume, varsta, segment, id_abonament, data_inscriere, activ)
                                VALUES (?, ?, ?, ?, ?, DATE('now'), 1)
                            """, (nume.strip(), prenume.strip(), varsta, segment, ab_map[segment]))
                            conn.commit()

                        st.cache_data.clear()
                        st.success(f"✅ Pacientul {prenume.strip()} {nume.strip()} a fost salvat!")
                    except Exception as e:
                        st.error(f"Eroare la salvare: {e}")

    # 6. VIZITA MEDICALA NOUA

    elif menu == "🩺 Vizita Medicala Noua":
        st.markdown("<h1 class='main-header'>Inregistrare Act Medical</h1>", unsafe_allow_html=True)

        with sqlite3.connect('clinica_medicala.db') as conn:
            df_p = pd.read_sql_query(
                "SELECT id_client, nume, prenume FROM Clienti WHERE activ = 1", conn
            )
            df_s = pd.read_sql_query(
                "SELECT id_serviciu, denumire, cost_clinica, specialitate FROM Servicii", conn
            )
            df_m = pd.read_sql_query("SELECT id_medic, nume, prenume, specialitate FROM Medici", conn)

        df_p['afisare_lista'] = (
            df_p['nume'] + " " + df_p['prenume'] +
            " (ID: " + df_p['id_client'].astype(str) + ")"
        )
        df_s['afisare_serviciu'] = (
            "[" + df_s['specialitate'] + "] " +
            df_s['denumire'] + " — " + df_s['cost_clinica'].astype(str) + " RON"
        )
        df_m['afisare_medic'] = (
            "Dr. " + df_m['nume'] + " " + df_m['prenume'] +
            " (" + df_m['specialitate'] + ")"
        )
        st.subheader("Detalii Vizita")
        pacient_sel = st.selectbox("Pacient:", df_p['afisare_lista'])
        serviciu_sel = st.selectbox("Serviciu Medical:", df_s['afisare_serviciu'])

            # Filtram automat medicii pe specialitatea serviciului ales
        spec_serviciu = df_s[df_s['afisare_serviciu'] == serviciu_sel]['specialitate'].values[0]
        medici_filtrati = df_m[df_m['specialitate'] == spec_serviciu]

        if medici_filtrati.empty:
            medici_filtrati = df_m

        medic_sel = st.selectbox("Medic curant:", medici_filtrati['afisare_medic'])
        with st.form("form_vizita"):
            data_v = st.date_input("Data Vizitei", value=datetime.now())

            id_client_final = int(df_p[df_p['afisare_lista'] == pacient_sel]['id_client'].values[0])
            id_serviciu_final = int(df_s[df_s['afisare_serviciu'] == serviciu_sel]['id_serviciu'].values[0])
            id_medic_final = int(df_m[df_m['afisare_medic'] == medic_sel]['id_medic'].values[0])
            cost_final = df_s[df_s['afisare_serviciu'] == serviciu_sel]['cost_clinica'].values[0]

            st.info(f"📋 **Confirmare:** Pacient ID {id_client_final} | Serviciu: {spec_serviciu} | Cost: **{cost_final} RON**")

            if st.form_submit_button("✅ Salveaza Vizita", use_container_width=True):
                try:
                    with sqlite3.connect('clinica_medicala.db') as conn:
                        conn.execute("""
                            INSERT INTO Vizite (id_client, id_serviciu, id_medic, data_vizita)
                            VALUES (?, ?, ?, ?)
                        """, (id_client_final, id_serviciu_final, id_medic_final, str(data_v)))
                        conn.commit()

                    st.cache_data.clear()
                    st.success(f"✅ Vizita salvata cu succes!")
                except Exception as e:
                    st.error(f"Eroare la salvare: {e}")
except FileNotFoundError:
    st.error("❌ Baza de date nu a fost gasita. Ruleaza mai intai `genereaza_db.py`.")
    st.code("python genereaza_db.py", language="bash")
except Exception as e:
    st.error(f"Eroare sistem: {e}")
    st.exception(e)
