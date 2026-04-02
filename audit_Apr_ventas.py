import streamlit as st
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
import io

# ─────────────────────────────────────────────
# PAGE CONFIG
# ─────────────────────────────────────────────
st.set_page_config(
    page_title="Auditoría Expresito · Carga vs QBooks",
    page_icon="📦",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ─────────────────────────────────────────────
# CUSTOM CSS
# ─────────────────────────────────────────────
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=DM+Mono:wght@400;500&family=Syne:wght@700;800&family=DM+Sans:wght@300;400;500&display=swap');

html, body, [class*="css"] {
    font-family: 'DM Sans', sans-serif;
}

/* Background */
.stApp {
    background: #0D1117;
    color: #E6EDF3;
}

/* Sidebar */
[data-testid="stSidebar"] {
    background: #161B22;
    border-right: 1px solid #21262D;
}

/* Header */
.audit-header {
    background: linear-gradient(135deg, #1C2B3A 0%, #0D1117 60%);
    border: 1px solid #21262D;
    border-radius: 12px;
    padding: 32px 36px;
    margin-bottom: 28px;
    position: relative;
    overflow: hidden;
}
.audit-header::before {
    content: '';
    position: absolute;
    top: -40px; right: -40px;
    width: 180px; height: 180px;
    background: radial-gradient(circle, rgba(88,166,255,0.12) 0%, transparent 70%);
    border-radius: 50%;
}
.audit-title {
    font-family: 'Syne', sans-serif;
    font-size: 2rem;
    font-weight: 800;
    color: #58A6FF;
    margin: 0 0 6px 0;
    letter-spacing: -0.5px;
}
.audit-subtitle {
    font-size: 0.9rem;
    color: #8B949E;
    font-weight: 300;
    margin: 0;
    font-family: 'DM Mono', monospace;
}

/* Metric cards */
.metric-grid {
    display: grid;
    grid-template-columns: repeat(4, 1fr);
    gap: 14px;
    margin: 20px 0;
}
.metric-card {
    background: #161B22;
    border: 1px solid #21262D;
    border-radius: 10px;
    padding: 18px 20px;
    position: relative;
}
.metric-card.warn { border-color: #D29922; }
.metric-card.error { border-color: #F85149; }
.metric-card.ok { border-color: #3FB950; }
.metric-card.info { border-color: #58A6FF; }
.metric-label {
    font-family: 'DM Mono', monospace;
    font-size: 0.7rem;
    color: #8B949E;
    text-transform: uppercase;
    letter-spacing: 0.08em;
    margin-bottom: 8px;
}
.metric-value {
    font-family: 'Syne', sans-serif;
    font-size: 2rem;
    font-weight: 700;
    line-height: 1;
}
.metric-value.warn { color: #E3B341; }
.metric-value.error { color: #F85149; }
.metric-value.ok { color: #3FB950; }
.metric-value.info { color: #58A6FF; }
.metric-desc { font-size: 0.78rem; color: #6E7681; margin-top: 6px; }

/* Section headers */
.section-title {
    font-family: 'Syne', sans-serif;
    font-size: 1.1rem;
    font-weight: 700;
    color: #E6EDF3;
    border-left: 3px solid #58A6FF;
    padding-left: 12px;
    margin: 28px 0 14px 0;
}

/* Upload zone */
.upload-label {
    font-family: 'DM Mono', monospace;
    font-size: 0.75rem;
    color: #58A6FF;
    text-transform: uppercase;
    letter-spacing: 0.1em;
    margin-bottom: 6px;
}

/* Status badge */
.badge {
    display: inline-block;
    padding: 3px 10px;
    border-radius: 20px;
    font-size: 0.72rem;
    font-family: 'DM Mono', monospace;
    font-weight: 500;
}
.badge-ok { background: rgba(63,185,80,0.15); color: #3FB950; border: 1px solid rgba(63,185,80,0.3); }
.badge-warn { background: rgba(210,153,34,0.15); color: #E3B341; border: 1px solid rgba(210,153,34,0.3); }
.badge-error { background: rgba(248,81,73,0.15); color: #F85149; border: 1px solid rgba(248,81,73,0.3); }

/* Dataframe styling */
[data-testid="stDataFrame"] {
    border: 1px solid #21262D;
    border-radius: 8px;
    overflow: hidden;
}

/* Buttons */
.stButton > button {
    background: #1F6FEB;
    color: white;
    border: none;
    border-radius: 8px;
    font-family: 'DM Sans', sans-serif;
    font-weight: 500;
    padding: 10px 28px;
    font-size: 0.95rem;
    transition: background 0.2s;
}
.stButton > button:hover {
    background: #388BFD;
    color: white;
}

/* Download button */
.stDownloadButton > button {
    background: #238636;
    color: white;
    border: none;
    border-radius: 8px;
    font-family: 'DM Sans', sans-serif;
    font-weight: 500;
    width: 100%;
}
.stDownloadButton > button:hover {
    background: #2EA043;
    color: white;
}

/* Info/warning boxes */
.stAlert {
    border-radius: 8px;
}

/* Tabs */
.stTabs [data-baseweb="tab-list"] {
    background: #161B22;
    border-radius: 8px;
    padding: 4px;
    gap: 4px;
    border: 1px solid #21262D;
}
.stTabs [data-baseweb="tab"] {
    font-family: 'DM Mono', monospace;
    font-size: 0.8rem;
    border-radius: 6px;
    color: #8B949E;
}
.stTabs [aria-selected="true"] {
    background: #21262D !important;
    color: #58A6FF !important;
}
</style>
""", unsafe_allow_html=True)


# ─────────────────────────────────────────────
# HEADER
# ─────────────────────────────────────────────
st.markdown("""
<div class="audit-header">
    <p class="audit-title">📦 Auditoría Expresito</p>
    <p class="audit-subtitle">ecarga → quickbooks · reconciliación de guías y montos</p>
</div>
""", unsafe_allow_html=True)


# ─────────────────────────────────────────────
# SIDEBAR — FILE UPLOAD
# ─────────────────────────────────────────────
with st.sidebar:
    st.markdown("### 📂 Cargar Archivos")
    st.markdown("Sube los tres archivos requeridos para ejecutar la auditoría.")
    st.divider()

    st.markdown('<p class="upload-label">1 · Datos Ecarga</p>', unsafe_allow_html=True)
    file_ecarga = st.file_uploader(
        "Audit_datos_ecarga.xlsx",
        type=["xlsx"],
        key="ecarga",
        label_visibility="collapsed"
    )

    st.markdown('<p class="upload-label">2 · Datos Qbooks</p>', unsafe_allow_html=True)
    file_qbooks = st.file_uploader(
        "Audit_datos_qbooks.xlsx",
        type=["xlsx"],
        key="qbooks",
        label_visibility="collapsed"
    )

    st.markdown('<p class="upload-label">3 · Tabla de Agencias (Join)</p>', unsafe_allow_html=True)
    file_join = st.file_uploader(
        "Audit_join.xlsx",
        type=["xlsx"],
        key="join",
        label_visibility="collapsed"
    )

    st.divider()

    all_uploaded = file_ecarga and file_qbooks and file_join
    if all_uploaded:
        st.markdown('<span class="badge badge-ok">✓ Todos los archivos cargados</span>', unsafe_allow_html=True)
    else:
        missing = []
        if not file_ecarga: missing.append("Ecarga")
        if not file_qbooks: missing.append("Qbooks")
        if not file_join:   missing.append("Join")
        st.markdown(f'<span class="badge badge-warn">Pendiente: {", ".join(missing)}</span>', unsafe_allow_html=True)

    st.divider()
    run_btn = st.button("▶ Ejecutar Auditoría", disabled=not all_uploaded, use_container_width=True)


# ─────────────────────────────────────────────
# PROCESSING FUNCTIONS
# ─────────────────────────────────────────────
def process_data(f_ecarga, f_qbooks, f_join):
    ecarga = pd.read_excel(f_ecarga)
    qbooks = pd.read_excel(f_qbooks, sheet_name=None)
    join_all = pd.read_excel(f_join, sheet_name=None)

    # Pick the right sheet from qbooks (skip empty ones)
    qb_raw = None
    for name, sdf in qbooks.items():
        if not sdf.empty and len(sdf.columns) > 5:
            qb_raw = sdf.copy()
            break
    if qb_raw is None:
        st.error("No se encontró una hoja válida en el archivo Qbooks.")
        return None

    # Pick join sheet
    join_df = list(join_all.values())[0]

    # ── ECARGA PREP ──────────────────────────
    df = ecarga.dropna(subset=['Guias']).copy()
    df['Total'] = pd.to_numeric(df['Total'], errors='coerce')
    df['F expresito Carga'] = pd.to_numeric(df['F expresito Carga'], errors='coerce')
    df['agencia'] = df['Guias'].str[3:8]
    df['guia_qb'] = df['Guias'].str[-10:]

    # Join lookup
    age_col = join_df.columns[0]
    tipo_col = join_df.columns[1]
    join_df['Age_str'] = join_df[age_col].astype(str).str.zfill(5)
    age_to_tipo = dict(zip(join_df['Age_str'], join_df[tipo_col]))
    df['tipo'] = df['agencia'].map(age_to_tipo).fillna('ERROR')
    df['suma_total'] = df.apply(
        lambda r: r['Total'] if r['tipo'] == 'Propia'
        else (r['F expresito Carga'] if r['tipo'] == 'Agencia' else None),
        axis=1
    )

    # ── QBOOKS PREP ──────────────────────────
    num_col = 'Num'
    debit_col = 'Debit'
    # Normalize column names (case-insensitive)
    col_map = {c.lower(): c for c in qb_raw.columns}
    num_col   = col_map.get('num', num_col)
    debit_col = col_map.get('debit', debit_col)

    qb = qb_raw[qb_raw[num_col].notna()].copy()
    qb[num_col]   = qb[num_col].astype(str).str.strip()
    qb[debit_col] = pd.to_numeric(qb[debit_col], errors='coerce')

    # ── AUDITORÍAS ───────────────────────────
    qb_nums    = set(qb[num_col].tolist())
    ecarga_set = set(df['guia_qb'].astype(str).str.strip())

    audit1 = df[~df['guia_qb'].astype(str).str.strip().isin(qb_nums)].copy()

    qb_filtered = qb[~qb[num_col].str.contains(r'[A-Za-z]', regex=True)].copy()
    audit2 = qb_filtered[~qb_filtered[num_col].isin(ecarga_set)].copy()

    merged = df.merge(qb[[num_col, debit_col]], left_on='guia_qb', right_on=num_col, how='inner')
    merged['diferencia']     = merged['suma_total'] - merged[debit_col]
    merged['diferencia_abs'] = merged['diferencia'].abs()
    audit3 = merged[merged['diferencia_abs'] > 0.01].copy()

    return {
        'ecarga_original_rows': len(ecarga),
        'ecarga_dropped': len(ecarga) - len(df),
        'ecarga_processed': len(df),
        'tipo_propia': int((df['tipo'] == 'Propia').sum()),
        'tipo_agencia': int((df['tipo'] == 'Agencia').sum()),
        'tipo_error': int((df['tipo'] == 'ERROR').sum()),
        'qb_rows': len(qb),
        'matched': len(merged),
        'df': df,
        'qb': qb,
        'audit1': audit1,
        'audit2': audit2,
        'audit3': audit3,
        'num_col': num_col,
        'debit_col': debit_col,
    }


def build_excel(results):
    wb = openpyxl.Workbook()
    HEADER_FILL  = PatternFill('solid', start_color='1F4E79')
    SUBHEADER_FILL = PatternFill('solid', start_color='2E75B6')
    ALT_FILL     = PatternFill('solid', start_color='D6E4F0')
    SUMMARY_FILL = PatternFill('solid', start_color='E2EFDA')
    ERROR_FILL   = PatternFill('solid', start_color='FFE0CC')
    WARN_FILL    = PatternFill('solid', start_color='FFF2CC')

    def subheader(cell):
        cell.font  = Font(name='Arial', bold=True, color='FFFFFF', size=10)
        cell.fill  = SUBHEADER_FILL
        cell.alignment = Alignment(horizontal='center', vertical='center')

    def auto_width(ws):
        for col in ws.columns:
            ltr = get_column_letter(col[0].column)
            mx  = max((len(str(c.value)) for c in col if c.value), default=8)
            ws.column_dimensions[ltr].width = min(mx + 3, 42)

    def write_df(ws, df, title, subtitle=''):
        ws.append([title])
        c = ws.cell(row=ws.max_row, column=1)
        c.font = Font(name='Arial', bold=True, size=13, color='1F4E79')
        ws.row_dimensions[ws.max_row].height = 22
        if subtitle:
            ws.append([subtitle])
            ws.cell(row=ws.max_row, column=1).font = Font(name='Arial', italic=True, size=10, color='595959')
        ws.append([])
        headers = df.columns.tolist()
        ws.append(headers)
        for i, h in enumerate(headers, 1):
            subheader(ws.cell(row=ws.max_row, column=i))
        ws.row_dimensions[ws.max_row].height = 18
        for _, row in df.iterrows():
            ws.append(row.tolist())
            rn = ws.max_row
            fill = ALT_FILL if rn % 2 == 0 else None
            for ci in range(1, len(headers)+1):
                cell = ws.cell(row=rn, column=ci)
                cell.font = Font(name='Arial', size=10)
                if fill: cell.fill = fill
                cell.alignment = Alignment(horizontal='left')

    # RESUMEN
    ws0 = wb.active
    ws0.title = 'RESUMEN'
    ws0.column_dimensions['A'].width = 42
    ws0.column_dimensions['B'].width = 18
    ws0.column_dimensions['C'].width = 32
    ws0.append(['REPORTE DE AUDITORÍA — EXPRESITO CARGA vs QUICKBOOKS'])
    tc = ws0['A1']
    tc.font  = Font(name='Arial', bold=True, size=14, color='FFFFFF')
    tc.fill  = HEADER_FILL
    tc.alignment = Alignment(horizontal='left', vertical='center')
    ws0.merge_cells('A1:C1')
    ws0.row_dimensions[1].height = 28
    ws0.append([])

    rows = [
        ['PREPARACIÓN DE DATOS', '', ''],
        ['Filas originales en ecarga', results['ecarga_original_rows'], ''],
        ['Filas eliminadas (Guias vacías)', results['ecarga_dropped'], ''],
        ['Filas procesadas', results['ecarga_processed'], ''],
        ['Filas en Qbooks (con Num)', results['qb_rows'], ''],
        ['', '', ''],
        ['DISTRIBUCIÓN POR TIPO', '', ''],
        ['Guías tipo Propia',   results['tipo_propia'],   ''],
        ['Guías tipo Agencia',  results['tipo_agencia'],  ''],
        ['Guías sin coincidencia (ERROR)', results['tipo_error'], ''],
        ['', '', ''],
        ['RESULTADOS DE AUDITORÍAS', '', ''],
        ['Auditoría 1 — Ecarga NO en Qbooks',          len(results['audit1']), '⚠️ Guías faltantes en Qbooks'],
        ['Auditoría 2 — Qbooks NO en Ecarga',          len(results['audit2']), '⚠️ Guías faltantes en Ecarga'],
        ['Auditoría 3 — Diferencias de valor (>$0.01)',len(results['audit3']), '⚠️ Montos inconsistentes'],
        ['Guías coincidentes totales', results['matched'], '✅ Encontradas en ambos sistemas'],
    ]
    sections = {'PREPARACIÓN DE DATOS', 'DISTRIBUCIÓN POR TIPO', 'RESULTADOS DE AUDITORÍAS'}
    for row in rows:
        ws0.append(row)
        rn = ws0.max_row
        if row[0] in sections:
            for ci in range(1, 4):
                c = ws0.cell(row=rn, column=ci)
                c.font = Font(name='Arial', bold=True, color='FFFFFF', size=10)
                c.fill = SUBHEADER_FILL
        elif row[0]:
            for ci in range(1, 4):
                c = ws0.cell(row=rn, column=ci)
                c.font = Font(name='Arial', size=10)
                c.alignment = Alignment(horizontal='left' if ci != 2 else 'center')
            val = row[1]
            if isinstance(val, int) and val > 0:
                if 'Auditoría' in row[0] or 'ERROR' in row[0] or 'eliminadas' in row[0]:
                    ws0.cell(row=rn, column=2).fill = WARN_FILL if val < 10 else ERROR_FILL
                else:
                    ws0.cell(row=rn, column=2).fill = SUMMARY_FILL
            ws0.row_dimensions[rn].height = 16

    # AUDIT 1
    ws1 = wb.create_sheet('Auditoría 1 - Ecarga→Qbooks')
    a1 = results['audit1']
    cols1 = [c for c in ['guia_qb','Guias','agencia','tipo','suma_total','Fecha','Remitente','Destinatario'] if c in a1.columns]
    write_df(ws1, a1[cols1], 'AUDITORÍA 1: Guías en Ecarga que NO están en Qbooks', f'Total: {len(a1)} guías')
    auto_width(ws1)

    # AUDIT 2
    ws2 = wb.create_sheet('Auditoría 2 - Qbooks→Ecarga')
    a2 = results['audit2']
    num_col   = results['num_col']
    debit_col = results['debit_col']
    cols2 = [c for c in [num_col, 'Type', 'Date', 'Name', 'Memo', debit_col] if c in a2.columns]
    write_df(ws2, a2[cols2], 'AUDITORÍA 2: Guías en Qbooks que NO están en Ecarga', f'Total: {len(a2)} guías')
    auto_width(ws2)

    # AUDIT 3
    ws3 = wb.create_sheet('Auditoría 3 - Diferencias')
    a3 = results['audit3'][['guia_qb','tipo','suma_total', debit_col,'diferencia']].copy()
    a3 = a3.rename(columns={'suma_total': 'valor_ecarga', debit_col: 'valor_qbooks', 'diferencia': 'diferencia ($)'})
    write_df(ws3, a3, 'AUDITORÍA 3: Diferencias de Valor', f'Total inconsistencias (±$0.01): {len(a3)}')
    header_data_start = 5
    for i, (_, row) in enumerate(a3.iterrows(), header_data_start):
        diff = abs(row.get('diferencia ($)', 0) or 0)
        fill = ERROR_FILL if diff > 10 else (WARN_FILL if diff > 1 else None)
        if fill:
            for ci in range(1, len(a3.columns)+1):
                ws3.cell(row=i, column=ci).fill = fill
    auto_width(ws3)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.read()


# ─────────────────────────────────────────────
# MAIN — RUN AUDIT
# ─────────────────────────────────────────────
if not all_uploaded:
    st.markdown("""
    <div style="text-align:center; padding: 60px 20px; color: #6E7681;">
        <div style="font-size:3rem; margin-bottom:16px;">📂</div>
        <div style="font-family:'Syne',sans-serif; font-size:1.2rem; color:#8B949E; margin-bottom:8px;">
            Sube los 3 archivos para comenzar
        </div>
        <div style="font-family:'DM Mono',monospace; font-size:0.78rem; color:#6E7681;">
            Usa el panel lateral izquierdo para cargar<br>
            Audit_datos_ecarga · Audit_datos_qbooks · Audit_join
        </div>
    </div>
    """, unsafe_allow_html=True)

elif run_btn or 'results' in st.session_state:

    if run_btn:
        with st.spinner("Procesando auditoría..."):
            results = process_data(file_ecarga, file_qbooks, file_join)
        if results:
            st.session_state['results'] = results

    results = st.session_state.get('results')
    if not results:
        st.stop()

    a1, a2, a3 = results['audit1'], results['audit2'], results['audit3']

    # ── METRIC CARDS ────────────────────────
    st.markdown(f"""
    <div class="metric-grid">
        <div class="metric-card info">
            <div class="metric-label">Guías procesadas</div>
            <div class="metric-value info">{results['ecarga_processed']:,}</div>
            <div class="metric-desc">{results['ecarga_dropped']} filas eliminadas</div>
        </div>
        <div class="metric-card {'error' if len(a1) > 0 else 'ok'}">
            <div class="metric-label">Auditoría 1</div>
            <div class="metric-value {'error' if len(a1) > 0 else 'ok'}">{len(a1)}</div>
            <div class="metric-desc">Ecarga NO en Qbooks</div>
        </div>
        <div class="metric-card {'warn' if len(a2) > 0 else 'ok'}">
            <div class="metric-label">Auditoría 2</div>
            <div class="metric-value {'warn' if len(a2) > 0 else 'ok'}">{len(a2)}</div>
            <div class="metric-desc">Qbooks NO en Ecarga</div>
        </div>
        <div class="metric-card {'error' if len(a3) > 20 else 'warn' if len(a3) > 0 else 'ok'}">
            <div class="metric-label">Auditoría 3</div>
            <div class="metric-value {'error' if len(a3) > 20 else 'warn' if len(a3) > 0 else 'ok'}">{len(a3)}</div>
            <div class="metric-desc">Diferencias de valor</div>
        </div>
    </div>
    """, unsafe_allow_html=True)

    # ── TIPO DISTRIBUTION ───────────────────
    col1, col2, col3 = st.columns(3)
    with col1:
        st.metric("🏢 Tipo Propia", f"{results['tipo_propia']:,}")
    with col2:
        st.metric("🤝 Tipo Agencia", f"{results['tipo_agencia']:,}")
    with col3:
        err = results['tipo_error']
        st.metric("⚠️ Sin coincidencia (ERROR)", str(err), delta=f"-{err} guías sin tipo" if err else "OK", delta_color="inverse")

    st.divider()

    # ── TABS ────────────────────────────────
    tab1, tab2, tab3 = st.tabs([
        f"🔴 Auditoría 1 · {len(a1)} guías",
        f"🟡 Auditoría 2 · {len(a2)} guías",
        f"🟠 Auditoría 3 · {len(a3)} diferencias",
    ])

    with tab1:
        st.markdown('<div class="section-title">Guías en Ecarga que NO están en Qbooks</div>', unsafe_allow_html=True)
        if len(a1) == 0:
            st.success("✅ No se encontraron guías faltantes. Ambos sistemas están sincronizados.")
        else:
            cols_show = [c for c in ['guia_qb','Guias','agencia','tipo','suma_total','Fecha','Remitente','Destinatario'] if c in a1.columns]
            st.dataframe(a1[cols_show], use_container_width=True, hide_index=True)

    with tab2:
        st.markdown('<div class="section-title">Guías en Qbooks que NO están en Ecarga</div>', unsafe_allow_html=True)
        st.caption("Se excluyen automáticamente filas con letras en el número de guía.")
        if len(a2) == 0:
            st.success("✅ No se encontraron guías faltantes.")
        else:
            num_col = results['num_col']
            debit_col = results['debit_col']
            cols_show = [c for c in [num_col, 'Type', 'Date', 'Name', 'Memo', debit_col] if c in a2.columns]
            st.dataframe(a2[cols_show], use_container_width=True, hide_index=True)

    with tab3:
        st.markdown('<div class="section-title">Diferencias de Monto entre Ecarga y Qbooks</div>', unsafe_allow_html=True)
        st.caption("Tolerancia aplicada: ±$0.01. Solo se muestran guías que superan este umbral.")
        if len(a3) == 0:
            st.success("✅ No se encontraron diferencias de monto.")
        else:
            debit_col = results['debit_col']
            a3_show = a3[['guia_qb','tipo','suma_total', debit_col,'diferencia']].copy()
            a3_show = a3_show.rename(columns={
                'suma_total': 'Valor Ecarga ($)',
                debit_col:   'Valor Qbooks ($)',
                'diferencia': 'Diferencia ($)'
            })
            # Highlight large differences
            def highlight_diff(val):
                if isinstance(val, float):
                    if abs(val) > 10:   return 'color: #F85149; font-weight:bold'
                    elif abs(val) > 1:  return 'color: #E3B341'
                return ''
            styled = a3_show.style.applymap(highlight_diff, subset=['Diferencia ($)'])
            st.dataframe(styled, use_container_width=True, hide_index=True)

            total_diff = a3_show['Diferencia ($)'].sum()
            st.markdown(f"**Diferencia total acumulada:** `${total_diff:,.2f}`")

    st.divider()

    # ── DOWNLOAD ────────────────────────────
    st.markdown('<div class="section-title">📤 Exportar Resultados</div>', unsafe_allow_html=True)
    excel_bytes = build_excel(results)
    st.download_button(
        label="⬇️ Descargar Reporte Excel Completo",
        data=excel_bytes,
        file_name="Auditoria_Expresito_Resultado.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
    st.caption("El archivo incluye 4 hojas: Resumen · Auditoría 1 · Auditoría 2 · Auditoría 3")
