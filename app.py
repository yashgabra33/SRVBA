"""Streamlit frontend for Bench Exception Report Tool."""
from __future__ import annotations

import io
from datetime import datetime, date

import pandas as pd
import plotly.graph_objects as go
import streamlit as st

from bench_utils import (
    EMP_ID,
    EMP_NAME,
    RM_COL,
    RES_END_DATE,
    CONFIRM_DATE,
    EXCEPTION_COLORS,
    normalize_dataframe,
    filter_by_date,
    detect_exceptions,
    build_excel_report,
    extract_delta_from_detail,
)

# ──────────────────────────────────────────────────────────────────────────────
# Page config
# ──────────────────────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="Bench Exception Report",
    page_icon="",
    layout="wide",
)

# ──────────────────────────────────────────────────────────────────────────────
# Custom CSS — dark navy + amber accent, clean utilitarian feel
# ──────────────────────────────────────────────────────────────────────────────
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=IBM+Plex+Mono:wght@400;600&family=IBM+Plex+Sans:wght@300;400;600;700&display=swap');

html, body, [class*="css"] {
    font-family: 'IBM Plex Sans', sans-serif;
}

/* Page background */
.stApp {
    background-color: #0f1117;
    color: #e8eaf0;
}

/* Sidebar */
section[data-testid="stSidebar"] {
    background-color: #1a1d27;
    border-right: 1px solid #2d3148;
}
section[data-testid="stSidebar"] * {
    color: #c8cce0 !important;
}

/* KPI cards */
.kpi-grid { display: flex; gap: 12px; flex-wrap: wrap; margin: 12px 0 20px; }
.kpi-card {
    background: #1a1d27;
    border: 1px solid #2d3148;
    border-radius: 8px;
    padding: 16px 20px;
    flex: 1; min-width: 140px;
    border-left: 3px solid #f59e0b;
}
.kpi-card.danger  { border-left-color: #ef4444; }
.kpi-card.success { border-left-color: #10b981; }
.kpi-card.info    { border-left-color: #3b82f6; }
.kpi-card.warn    { border-left-color: #f59e0b; }

.kpi-label { font-size: 10px; color: #8b92b8; text-transform: uppercase;
             letter-spacing: 1.2px; font-family: 'IBM Plex Mono', monospace; margin-bottom: 6px; }
.kpi-value { font-size: 32px; font-weight: 700; color: #f0f2ff;
             font-family: 'IBM Plex Mono', monospace; }
.kpi-sub   { font-size: 11px; color: #6b7280; margin-top: 4px; }

/* Section headers */
.section-header {
    font-family: 'IBM Plex Mono', monospace;
    font-size: 11px;
    letter-spacing: 2px;
    text-transform: uppercase;
    color: #f59e0b;
    margin: 24px 0 12px;
    padding-bottom: 6px;
    border-bottom: 1px solid #2d3148;
}

/* Badge pills */
.badge {
    display: inline-block;
    font-size: 10px;
    font-family: 'IBM Plex Mono', monospace;
    padding: 2px 8px;
    border-radius: 3px;
    font-weight: 600;
    letter-spacing: 0.5px;
}
.badge-extra    { background: #3d3200; color: #fbbf24; border: 1px solid #f59e0b; }
.badge-sudden   { background: #3b0a0a; color: #fca5a5; border: 1px solid #ef4444; }
.badge-status   { background: #0a2e1a; color: #6ee7b7; border: 1px solid #10b981; }
.badge-rm       { background: #0a1c3b; color: #93c5fd; border: 1px solid #3b82f6; }

/* Alert box */
.alert-box {
    background: #1a1d27;
    border: 1px solid #2d3148;
    border-radius: 6px;
    padding: 10px 14px;
    font-size: 12px;
    color: #8b92b8;
    margin-bottom: 14px;
    font-family: 'IBM Plex Mono', monospace;
}
.alert-box.warn  { border-left: 3px solid #f59e0b; }
.alert-box.error { border-left: 3px solid #ef4444; }
.alert-box.ok    { border-left: 3px solid #10b981; }

/* Tab styling */
button[data-baseweb="tab"] {
    font-family: 'IBM Plex Mono', monospace !important;
    font-size: 11px !important;
    letter-spacing: 1px !important;
}

/* Dataframe */
.stDataFrame { border: 1px solid #2d3148 !important; border-radius: 6px; }

/* Download button */
.stDownloadButton > button {
    background: #f59e0b !important;
    color: #0f1117 !important;
    font-family: 'IBM Plex Mono', monospace !important;
    font-weight: 700 !important;
    border: none !important;
    border-radius: 4px !important;
    font-size: 12px !important;
    letter-spacing: 0.5px !important;
}
.stDownloadButton > button:hover {
    background: #d97706 !important;
}

/* Primary button */
.stButton > button[kind="primary"] {
    background: #f59e0b !important;
    color: #0f1117 !important;
    font-family: 'IBM Plex Mono', monospace !important;
    font-weight: 700 !important;
    border: none !important;
    font-size: 12px !important;
    letter-spacing: 0.5px !important;
}

/* Info/success/error boxes */
.stAlert { border-radius: 6px !important; }

/* Plotly chart backgrounds */
.js-plotly-plot .plotly .main-svg {
    background: transparent !important;
}

/* Hide streamlit branding */
#MainMenu { visibility: hidden; }
footer    { visibility: hidden; }
</style>
""", unsafe_allow_html=True)


# The core reconciliation pipeline is provided by bench_utils.


# ──────────────────────────────────────────────────────────────────────────────
# Chart helpers
# ──────────────────────────────────────────────────────────────────────────────
PLOTLY_DARK = dict(
    paper_bgcolor='rgba(0,0,0,0)',
    plot_bgcolor='rgba(0,0,0,0)',
    font=dict(family='IBM Plex Mono', color='#c8cce0', size=11),
    title_font=dict(family='IBM Plex Mono', color='#f0f2ff', size=13),
    xaxis=dict(gridcolor='#2d3148', linecolor='#2d3148', tickfont=dict(color='#8b92b8')),
    yaxis=dict(gridcolor='#2d3148', linecolor='#2d3148', tickfont=dict(color='#8b92b8')),
    margin=dict(l=10, r=10, t=40, b=10),
)

def chart_exception_breakdown(df: pd.DataFrame) -> go.Figure:
    counts = df['Exception Type'].value_counts().reset_index()
    counts.columns = ['Type', 'Count']
    colors = [EXCEPTION_COLORS.get(t, '#6b7280') for t in counts['Type']]
    fig = go.Figure(go.Bar(
        x=counts['Type'], y=counts['Count'],
        marker_color=colors,
        text=counts['Count'], textposition='outside',
        textfont=dict(family='IBM Plex Mono', size=13, color='#f0f2ff'),
    ))
    fig.update_layout(
        title='Exception Type Breakdown',
        xaxis_title=None, yaxis_title='Count',
        height=300, showlegend=False, **PLOTLY_DARK,
    )
    return fig


def chart_exception_pie(df: pd.DataFrame) -> go.Figure:
    counts = df['Exception Type'].value_counts().reset_index()
    counts.columns = ['Type', 'Count']
    colors = [EXCEPTION_COLORS.get(t, '#6b7280') for t in counts['Type']]
    fig = go.Figure(go.Pie(
        labels=counts['Type'], values=counts['Count'],
        marker=dict(colors=colors, line=dict(color='#0f1117', width=2)),
        hole=0.45,
        textfont=dict(family='IBM Plex Mono', size=10),
    ))
    fig.update_layout(
        title='Distribution', height=300,
        paper_bgcolor='rgba(0,0,0,0)',
        font=dict(family='IBM Plex Mono', color='#c8cce0', size=11),
        margin=dict(l=10, r=10, t=40, b=10),
        legend=dict(font=dict(color='#c8cce0', size=10)),
    )
    return fig


def chart_employees_by_exception(df: pd.DataFrame) -> go.Figure:
    emp_counts = (
        df.groupby('Exception Type')[EMP_ID].nunique().reset_index()
        .rename(columns={EMP_ID: 'Unique Employees'})
    )
    colors = [EXCEPTION_COLORS.get(t, '#6b7280') for t in emp_counts['Exception Type']]
    fig = go.Figure(go.Bar(
        y=emp_counts['Exception Type'], x=emp_counts['Unique Employees'],
        orientation='h',
        marker_color=colors,
        text=emp_counts['Unique Employees'], textposition='outside',
        textfont=dict(family='IBM Plex Mono', size=12, color='#f0f2ff'),
    ))
    fig.update_layout(
        title='Unique Employees Affected per Exception Type',
        xaxis_title='Employees', yaxis_title=None,
        height=280, showlegend=False, **PLOTLY_DARK,
    )
    return fig


def chart_sudden_release_delta(df: pd.DataFrame) -> go.Figure | None:
    sr = df[df['Exception Type'] == 'SUDDEN_RELEASE'].copy()
    if sr.empty:
        return None
    # Extract delta from details string
    import re
    def extract_delta(detail: str):
        m = re.search(r'= (\d+) days', detail)
        return int(m.group(1)) if m else None
    sr['Delta (days)'] = sr['Details'].apply(extract_delta)
    sr = sr.dropna(subset=['Delta (days)'])
    if sr.empty:
        return None
    fig = go.Figure(go.Histogram(
        x=sr['Delta (days)'], nbinsx=10,
        marker_color='#ef4444',
        marker_line=dict(color='#0f1117', width=1),
    ))
    fig.add_vline(x=30, line_dash='dash', line_color='#f59e0b',
                  annotation_text='30-day threshold', annotation_font_color='#f59e0b')
    fig.update_layout(
        title='Sudden Release: Days from Confirm to End Date',
        xaxis_title='Days', yaxis_title='Count',
        height=260, **PLOTLY_DARK,
    )
    return fig


# ──────────────────────────────────────────────────────────────────────────────
# Sidebar — file upload + controls
# ──────────────────────────────────────────────────────────────────────────────
with st.sidebar:
    st.markdown("""
    <div style="font-family:'IBM Plex Mono',monospace; font-size:18px; font-weight:700;
                color:#f59e0b; margin-bottom:4px; letter-spacing:1px;">
        BENCH EXCEPTION REPORT
    </div>
    <div style="font-size:10px; color:#6b7280; letter-spacing:1.5px;
                text-transform:uppercase; margin-bottom:20px;">
        Reconciliation Tool
    </div>
    """, unsafe_allow_html=True)

    st.divider()
    st.markdown('<div class="section-header">01 · Upload Files</div>', unsafe_allow_html=True)

    local_file = st.file_uploader(
        "Local Repo (.xlsx)", type=["xlsx", "xls"],
        help="Your local bench repository Excel file",
    )
    master_file = st.file_uploader(
        "Master Bench (.xlsx)", type=["xlsx", "xls"],
        help="Overall / master bench Excel file",
    )

    st.divider()
    st.markdown('<div class="section-header">02 · Set Parameters</div>', unsafe_allow_html=True)

    target_date = st.date_input(
        "Resource End Date Filter",
        value=date.today(),
        help="Employees with Resource End Date ≤ this date are included",
    )

    st.divider()
    ready = bool(local_file and master_file)
    run_btn = st.button(
        "▶  RUN CHECKS",
        type="primary",
        use_container_width=True,
        disabled=not ready,
    )
    if not ready:
        st.caption("Upload both files above to enable.")

    st.divider()
    st.markdown("""
    <div style="font-size:10px; color:#6b7280; line-height:1.7; font-family:'IBM Plex Mono',monospace;">
        <b style="color:#f59e0b">EXTRA_IN_MASTER</b><br>
        In master but not local<br><br>
        <b style="color:#ef4444">SUDDEN_RELEASE</b><br>
        End − Confirm &lt; 30 days<br><br>
        <b style="color:#10b981">STATUS_MISMATCH</b><br>
        Release Status differs<br><br>
        <b style="color:#3b82f6">RM_STATUS_MISMATCH</b><br>
        RM Status differs
    </div>
    """, unsafe_allow_html=True)


# ──────────────────────────────────────────────────────────────────────────────
# Pipeline execution
# ──────────────────────────────────────────────────────────────────────────────
if run_btn and local_file and master_file:
    with st.spinner("Loading and checking data…"):
        try:
            local_df  = normalize_dataframe(pd.read_excel(local_file,  dtype={EMP_ID: str}))
            master_df = normalize_dataframe(pd.read_excel(master_file, dtype={EMP_ID: str}))

            local_filt  = filter_by_date(local_df,  target_date)
            master_filt = filter_by_date(master_df, target_date)

            result_df = detect_exceptions(local_filt, master_filt)

            excel_bytes = build_excel_report(result_df, target_date)

            st.session_state['result']       = result_df
            st.session_state['excel_bytes']  = excel_bytes
            st.session_state['local_rows']   = len(local_filt)
            st.session_state['master_rows']  = len(master_filt)
            st.session_state['target_date']  = str(target_date)
            st.session_state['run_complete'] = True

        except Exception as exc:
            st.error(f"Pipeline failed: {exc}")
            st.exception(exc)
            st.session_state['run_complete'] = False


# ──────────────────────────────────────────────────────────────────────────────
# Landing screen
# ──────────────────────────────────────────────────────────────────────────────
if not st.session_state.get('run_complete'):
    st.markdown("""
    <div style="padding: 48px 0 24px;">
        <div style="font-family:'IBM Plex Mono',monospace; font-size:36px; font-weight:700;
                    color:#f59e0b; letter-spacing:2px; margin-bottom:8px;">
            BENCH EXCEPTION REPORT
        </div>
        <div style="font-size:14px; color:#8b92b8; max-width:560px; line-height:1.7;">
            Upload your <b style="color:#e8eaf0">Local Repo</b> and
            <b style="color:#e8eaf0">Master Bench</b> Excel files, set a Resource End Date,
            and run the reconciliation pipeline. Results appear here with interactive charts
            and a downloadable Excel report.
        </div>
    </div>
    """, unsafe_allow_html=True)

    col1, col2 = st.columns(2)
    with col1:
        st.markdown("""
        <div class="section-header">What gets checked</div>
        <div style="font-size:13px; color:#8b92b8; line-height:2;">
            <span style="color:#f59e0b">■</span> EXTRA_IN_MASTER — presence discrepancy<br>
            <span style="color:#ef4444">■</span> SUDDEN_RELEASE — short-notice exits<br>
            <span style="color:#10b981">■</span> STATUS_MISMATCH — release status delta<br>
            <span style="color:#3b82f6">■</span> RM_STATUS_MISMATCH — RM status delta
        </div>
        """, unsafe_allow_html=True)
    with col2:
        st.markdown("""
        <div class="section-header">Outputs</div>
        <div style="font-size:13px; color:#8b92b8; line-height:2;">
            ■ Interactive exception dashboard<br>
            ■ Filterable exception table<br>
            ■ Downloadable formatted Excel report<br>
            ■ Charts: breakdown, distribution, delta histogram
        </div>
        """, unsafe_allow_html=True)
    st.stop()


# ──────────────────────────────────────────────────────────────────────────────
# Dashboard (post-run)
# ──────────────────────────────────────────────────────────────────────────────
result_df   = st.session_state['result']
excel_bytes = st.session_state['excel_bytes']
target_date = st.session_state['target_date']
local_rows  = st.session_state['local_rows']
master_rows = st.session_state['master_rows']

# ── Header ───────────────────────────────────────────────────────────────────
hdr_l, hdr_r = st.columns([6, 2])
with hdr_l:
    st.markdown(f"""
    <div style="font-family:'IBM Plex Mono',monospace; font-size:24px; font-weight:700;
                color:#f59e0b; letter-spacing:1px;">
        BENCH EXCEPTION REPORT
    </div>
    <div style="font-size:11px; color:#6b7280; font-family:'IBM Plex Mono',monospace;
                letter-spacing:0.5px; margin-top:4px;">
        Resource End Date filter: {target_date} &nbsp;·&nbsp;
        Local: {local_rows} rows &nbsp;·&nbsp; Master: {master_rows} rows
    </div>
    """, unsafe_allow_html=True)

with hdr_r:
    fname = f"bench_exceptions_{target_date.replace('-','')}.xlsx"
    st.download_button(
        label="⬇  DOWNLOAD EXCEL",
        data=excel_bytes,
        file_name=fname,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        use_container_width=True,
    )

# Status banner
if result_df.empty:
    st.markdown('<div class="alert-box ok">✓ No exceptions found — all records reconcile cleanly.</div>',
                unsafe_allow_html=True)
else:
    critical = len(result_df[result_df['Exception Type'] == 'SUDDEN_RELEASE'])
    msg = f'⚠ {len(result_df)} exception(s) detected'
    if critical:
        msg += f' — including {critical} SUDDEN_RELEASE flag(s) requiring immediate review'
    cls = 'error' if critical else 'warn'
    st.markdown(f'<div class="alert-box {cls}">{msg}</div>', unsafe_allow_html=True)

st.divider()

# ── KPI cards ────────────────────────────────────────────────────────────────
counts = result_df['Exception Type'].value_counts().to_dict() if not result_df.empty else {}
total_affected = result_df[EMP_ID].nunique() if not result_df.empty else 0

kpis = [
    ('Total Exceptions',    len(result_df),                           'all types',            'warn'),
    ('Employees Affected',  total_affected,                           'unique Empl IDs',      'info'),
    ('EXTRA IN MASTER',     counts.get('EXTRA_IN_MASTER', 0),         'presence mismatch',    'warn'),
    ('SUDDEN RELEASE',      counts.get('SUDDEN_RELEASE', 0),          '<30 day notice',       'danger'),
    ('STATUS MISMATCH',     counts.get('STATUS_MISMATCH', 0),         'release status',       'success'),
    ('RM STATUS MISMATCH',  counts.get('RM_STATUS_MISMATCH', 0),      'RM status',            'info'),
]

st.markdown('<div class="kpi-grid">' + ''.join(
    f'<div class="kpi-card {cls}"><div class="kpi-label">{lbl}</div>'
    f'<div class="kpi-value">{val}</div><div class="kpi-sub">{note}</div></div>'
    for lbl, val, note, cls in kpis
) + '</div>', unsafe_allow_html=True)

st.divider()

# ── Tabs ─────────────────────────────────────────────────────────────────────
tab_labels = [" Overview", " Exception Table", "⚡ Sudden Release", " Audit Log"]
tabs = st.tabs(tab_labels)


# ── Tab 0: Overview ──────────────────────────────────────────────────────────
with tabs[0]:
    if result_df.empty:
        st.success("✅ No exceptions detected — nothing to visualise.")
    else:
        c1, c2 = st.columns(2)
        with c1:
            st.plotly_chart(chart_exception_breakdown(result_df), use_container_width=True, key="chart_exception_breakdown")
        with c2:
            st.plotly_chart(chart_exception_pie(result_df), use_container_width=True, key="chart_exception_pie")

        st.plotly_chart(chart_employees_by_exception(result_df), use_container_width=True, key="chart_employees_by_exception")

        sr_fig = chart_sudden_release_delta(result_df)
        if sr_fig:
            st.plotly_chart(sr_fig, use_container_width=True, key="chart_sudden_release_delta_tab0")


# ── Tab 1: Exception Table ───────────────────────────────────────────────────
with tabs[1]:
    col1, col2 = st.columns([3, 1])
    with col1:
        search = st.text_input(" Search", placeholder="Employee ID, name, or keyword…")
    with col2:
        exc_filter = st.multiselect(
            "Exception Type",
            options=list(EXCEPTION_COLORS.keys()),
            default=list(EXCEPTION_COLORS.keys()),
        )

    view = result_df.copy()
    if exc_filter:
        view = view[view['Exception Type'].isin(exc_filter)]
    if search:
        mask = view.apply(lambda col: col.astype(str).str.contains(search, case=False, na=False)).any(axis=1)
        view = view[mask]

    st.caption(f"Showing {len(view)} of {len(result_df)} exception(s)")

    # Color-code the Exception Type column
    def _style_row(row):
        color_map = {
            'EXTRA_IN_MASTER':   'background-color:#2a2100; color:#fbbf24',
            'SUDDEN_RELEASE':    'background-color:#2a0a0a; color:#fca5a5',
            'STATUS_MISMATCH':   'background-color:#0a2010; color:#6ee7b7',
            'RM_STATUS_MISMATCH':'background-color:#0a1530; color:#93c5fd',
        }
        exc = row.get('Exception Type', '')
        style = color_map.get(exc, '')
        return [style] * len(row)

    if not view.empty:
        st.dataframe(view.style.apply(_style_row, axis=1), use_container_width=True, height=480)
    else:
        st.info("No exceptions match your filters.")

    # CSV download of filtered view
    csv_buf = io.BytesIO()
    view.to_csv(csv_buf, index=False)
    csv_buf.seek(0)
    st.download_button(
        "⬇ Download filtered view as CSV",
        data=csv_buf.getvalue(),
        file_name="exceptions_filtered.csv",
        mime="text/csv",
    )


# ── Tab 2: Sudden Release deep-dive ─────────────────────────────────────────
with tabs[2]:
    sr_df = result_df[result_df['Exception Type'] == 'SUDDEN_RELEASE'].copy()
    if sr_df.empty:
        st.success("✅ No SUDDEN_RELEASE exceptions detected.")
    else:
        st.markdown(f"""
        <div class="alert-box error">
            ⚡ {len(sr_df)} employee(s) flagged for sudden release —
            Resource End Date is less than 30 days after Confirm Release Date.
            Immediate RM review recommended.
        </div>
        """, unsafe_allow_html=True)

        import re
        def extract_delta(detail: str):
            m = re.search(r'= (\d+) days', str(detail))
            return int(m.group(1)) if m else None

        sr_df['Days Notice'] = sr_df['Details'].apply(extract_delta)

        col1, col2, col3 = st.columns(3)
        col1.metric("Flagged Employees", len(sr_df))
        col2.metric("Min Days Notice",   int(sr_df['Days Notice'].min()) if not sr_df['Days Notice'].isna().all() else 'N/A')
        col3.metric("Avg Days Notice",   f"{sr_df['Days Notice'].mean():.1f}" if not sr_df['Days Notice'].isna().all() else 'N/A')

        fig = chart_sudden_release_delta(result_df)
        if fig:
            st.plotly_chart(fig, use_container_width=True, key="chart_sudden_release_delta_tab2")

        st.dataframe(sr_df[[EMP_ID, EMP_NAME, 'Days Notice', 'Details']], use_container_width=True)


# ── Tab 3: Audit log ─────────────────────────────────────────────────────────
with tabs[3]:
    st.markdown('<div class="section-header">Run Summary</div>', unsafe_allow_html=True)
    run_meta = {
        'Run Timestamp':          datetime.now().strftime('%Y-%m-%d %H:%M UTC'),
        'Resource End Date Filter': target_date,
        'Local Repo Rows':        local_rows,
        'Master Bench Rows':      master_rows,
        'Total Exceptions':       len(result_df),
        'Employees Affected':     result_df[EMP_ID].nunique() if not result_df.empty else 0,
        'EXTRA_IN_MASTER':        counts.get('EXTRA_IN_MASTER', 0),
        'SUDDEN_RELEASE':         counts.get('SUDDEN_RELEASE', 0),
        'STATUS_MISMATCH':        counts.get('STATUS_MISMATCH', 0),
        'RM_STATUS_MISMATCH':     counts.get('RM_STATUS_MISMATCH', 0),
    }
    st.table(pd.DataFrame.from_dict(run_meta, orient='index', columns=['Value']))

    st.divider()
    st.markdown('<div class="section-header">Exception Legend</div>', unsafe_allow_html=True)
    legend = pd.DataFrame([
        {'Type': 'EXTRA_IN_MASTER',    'Description': 'Employee+RM combo in master but missing from local repo'},
        {'Type': 'SUDDEN_RELEASE',     'Description': 'Resource End Date − Confirm Release Date < 30 days'},
        {'Type': 'STATUS_MISMATCH',    'Description': 'Release Status differs between master and local'},
        {'Type': 'RM_STATUS_MISMATCH', 'Description': 'RM Status differs between master and local'},
    ])
    st.dataframe(legend, use_container_width=True, hide_index=True)

    st.divider()
    st.markdown('<div class="section-header">Download Report</div>', unsafe_allow_html=True)
    fname = f"bench_exceptions_{target_date.replace('-','')}.xlsx"
    st.download_button(
        label="⬇  DOWNLOAD FORMATTED EXCEL REPORT",
        data=excel_bytes,
        file_name=fname,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        use_container_width=True,
    )