"""
streamlit_app.py
----------------
Web UI for the Add Migrate Column tool.

Run locally:
    py -m streamlit run streamlit_app.py

Share with team:
    Anyone on the same network can open  http://<your-ip>:8501
"""

import streamlit as st
import tempfile
import os
import sys
import io
import re
from contextlib import redirect_stdout

# ── Import the core logic ─────────────────────────────────────────────────────
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from add_migrate_column import process_file   # noqa: E402


# ── Page config ───────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="Migrate Column Builder",
    page_icon="📊",
    layout="centered",
    initial_sidebar_state="collapsed",
)

# ── Custom CSS ────────────────────────────────────────────────────────────────
st.markdown("""
<style>
/* ── Fonts & base ── */
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap');
html, body, [class*="css"] { font-family: 'Inter', sans-serif; }

/* ── Hide Streamlit chrome ── */
#MainMenu, footer, header { visibility: hidden; }
.block-container { padding-top: 2rem; padding-bottom: 2rem; max-width: 780px; }

/* ── Top banner ── */
.banner {
    background: linear-gradient(135deg, #1e3a5f 0%, #2563eb 100%);
    border-radius: 12px;
    padding: 28px 32px;
    margin-bottom: 28px;
    display: flex;
    align-items: center;
    gap: 20px;
}
.banner-icon {
    font-size: 2.4rem;
    line-height: 1;
    flex-shrink: 0;
}
.banner-title { color: #ffffff; font-size: 1.5rem; font-weight: 700; margin: 0; }
.banner-sub   { color: #93c5fd; font-size: 0.875rem; margin: 4px 0 0; }

/* ── Upload zone ── */
[data-testid="stFileUploader"] {
    border: 2px dashed #2563eb !important;
    border-radius: 10px;
    background: #0d1f38;
    padding: 8px;
}
[data-testid="stFileUploader"]:hover {
    border-color: #60a5fa !important;
    background: #0f2647;
}

/* ── Process button ── */
div[data-testid="stButton"] > button {
    background: #2563eb;
    color: #ffffff;
    border: none;
    border-radius: 8px;
    font-size: 1rem;
    font-weight: 600;
    padding: 0.6rem 2.2rem;
    transition: background 0.15s;
    width: 100%;
}
div[data-testid="stButton"] > button:hover {
    background: #1d4ed8;
    border: none;
}
div[data-testid="stButton"] > button:disabled {
    background: #374151;
    color: #9ca3af;
}

/* ── Download button ── */
div[data-testid="stDownloadButton"] > button {
    background: #16a34a !important;
    color: #ffffff !important;
    border: none !important;
    border-radius: 8px !important;
    font-size: 1rem !important;
    font-weight: 600 !important;
    padding: 0.6rem 2.2rem !important;
    width: 100% !important;
}
div[data-testid="stDownloadButton"] > button:hover {
    background: #15803d !important;
}

/* ── Sheet result rows ── */
.sheet-row {
    display: flex;
    align-items: center;
    gap: 12px;
    padding: 7px 14px;
    border-radius: 6px;
    margin-bottom: 3px;
    font-size: 0.83rem;
    font-family: 'Cascadia Code', 'Consolas', monospace;
}
.sheet-ok      { background: #052e16; color: #86efac; }
.sheet-removed { background: #1c1c1c; color: #6b7280; }
.sheet-skipped { background: #1c1400; color: #fbbf24; }
.sheet-icon    { font-size: 0.9rem; flex-shrink: 0; }
.sheet-name    { flex: 1; }
.sheet-detail  { color: #6b7280; font-size: 0.78rem; }

/* ── Info card ── */
.info-card {
    background: #0d1f38;
    border: 1px solid #1e3a5f;
    border-left: 4px solid #2563eb;
    border-radius: 8px;
    padding: 16px 20px;
    font-size: 0.855rem;
    color: #93c5fd;
    line-height: 1.8;
}

/* ── Metric cards ── */
div[data-testid="metric-container"] {
    background: #161b22;
    border: 1px solid #30363d;
    border-radius: 10px;
    padding: 14px 18px;
}
div[data-testid="metric-container"] label { color: #8b949e !important; }
div[data-testid="metric-container"] div[data-testid="stMetricValue"] {
    color: #e6edf3 !important;
    font-size: 1.6rem !important;
    font-weight: 700 !important;
}
</style>
""", unsafe_allow_html=True)


# ── Banner ────────────────────────────────────────────────────────────────────
st.markdown("""
<div class="banner">
  <div class="banner-icon">📊</div>
  <div>
    <p class="banner-title">Migrate Column Builder</p>
    <p class="banner-sub">
      Upload any migration Excel file &mdash; get back a ready-to-send
      <em>_for_customer.xlsx</em> with Yes/No Migrate dropdowns on every sheet.
    </p>
  </div>
</div>
""", unsafe_allow_html=True)


# ── How it works ──────────────────────────────────────────────────────────────
with st.expander("How it works", expanded=False):
    st.markdown("""
    **What this tool does to your Excel file:**
    - Adds a **Migrate** column (Yes / No dropdown) as the first column on every data sheet
    - Defaults every row to **Yes** — the customer unticks what they don't want
    - Removes sheets that have no data rows
    - Skips sheets that already have a Migrate column
    - Adds a **Summary** sheet with live COUNTIF totals (updates as the customer edits)
    - Saves the result as `<filename>_for_customer.xlsx`
    """)


# ── File upload ───────────────────────────────────────────────────────────────
st.markdown("#### Upload Excel File")
uploaded = st.file_uploader(
    label="Drop your .xlsx file here or click to browse",
    type=["xlsx"],
    label_visibility="collapsed",
)

# ── Output filename override ──────────────────────────────────────────────────
if uploaded:
    stem = os.path.splitext(uploaded.name)[0]
    default_out = stem + "_for_customer.xlsx"

    col1, col2 = st.columns([3, 1])
    with col1:
        out_name = st.text_input(
            "Output filename",
            value=default_out,
            help="You can rename the output file before downloading.",
        )
    with col2:
        st.markdown("<div style='height:28px'></div>", unsafe_allow_html=True)
        run = st.button("Process File", use_container_width=True)
else:
    run = False
    out_name = ""

# ── Process ───────────────────────────────────────────────────────────────────
if run and uploaded:
    stem = os.path.splitext(uploaded.name)[0]

    with tempfile.TemporaryDirectory() as tmpdir:
        input_path  = os.path.join(tmpdir, uploaded.name)
        output_path = os.path.join(tmpdir, out_name or (stem + "_for_customer.xlsx"))

        # Write upload to disk
        with open(input_path, "wb") as f:
            f.write(uploaded.getvalue())

        # Run the core logic, capture all print() output
        log_buf = io.StringIO()
        error_msg = None
        with st.spinner("Processing…"):
            try:
                with redirect_stdout(log_buf):
                    process_file(input_path, output_path)
            except Exception as ex:
                error_msg = str(ex)

        # Read result bytes while temp dir still exists
        result_bytes = None
        if not error_msg and os.path.exists(output_path):
            with open(output_path, "rb") as f:
                result_bytes = f.read()

    # ── Parse log output ──────────────────────────────────────────────────────
    log_text = log_buf.getvalue()
    sheets = []
    summary_count = 0

    for line in log_text.splitlines():
        m_ok  = re.match(r"\s+\[(.+?)\] Migrate column added\s*\(header row \d+, (\d+) data rows?\)", line)
        m_rem = re.match(r"\s+\[(.+?)\] No data rows", line)
        m_ski = re.match(r"\s+\[(.+?)\] Already has Migrate column", line)
        m_sum = re.match(r"\s+\[Summary\] sheet built \((\d+) tables?\)", line)

        if m_ok:
            sheets.append(("ok", m_ok.group(1), f"{m_ok.group(2)} rows"))
        elif m_rem:
            sheets.append(("removed", m_rem.group(1), "removed — no data"))
        elif m_ski:
            sheets.append(("skipped", m_ski.group(1), "already has Migrate column"))
        elif m_sum:
            summary_count = int(m_sum.group(1))

    ok_n  = sum(1 for k, *_ in sheets if k == "ok")
    rem_n = sum(1 for k, *_ in sheets if k == "removed")
    ski_n = sum(1 for k, *_ in sheets if k == "skipped")

    st.markdown("---")

    # ── Error ──────────────────────────────────────────────────────────────────
    if error_msg:
        st.error(f"**Processing failed:** {error_msg}")
        with st.expander("Full log"):
            st.code(log_text)

    # ── Success ────────────────────────────────────────────────────────────────
    else:
        # Metrics row
        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Sheets Updated",  ok_n)
        c2.metric("Sheets Removed",  rem_n)
        c3.metric("Sheets Skipped",  ski_n)
        c4.metric("Summary Tables",  summary_count)

        st.markdown("<div style='height:16px'></div>", unsafe_allow_html=True)

        # Download button
        st.download_button(
            label=f"⬇  Download  {out_name or stem + '_for_customer.xlsx'}",
            data=result_bytes,
            file_name=out_name or (stem + "_for_customer.xlsx"),
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )

        st.markdown("<div style='height:20px'></div>", unsafe_allow_html=True)

        # Per-sheet results
        st.markdown("#### Sheet Results")
        icon_map  = {"ok": "✓", "removed": "−", "skipped": "⟳"}
        class_map = {"ok": "sheet-ok", "removed": "sheet-removed", "skipped": "sheet-skipped"}

        rows_html = ""
        for kind, name, detail in sheets:
            icon   = icon_map.get(kind, "?")
            cls    = class_map.get(kind, "")
            rows_html += (
                f'<div class="sheet-row {cls}">'
                f'<span class="sheet-icon">{icon}</span>'
                f'<span class="sheet-name">{name}</span>'
                f'<span class="sheet-detail">{detail}</span>'
                f'</div>'
            )
        st.markdown(rows_html, unsafe_allow_html=True)

        with st.expander("Full processing log"):
            st.code(log_text, language=None)


# ── Footer ────────────────────────────────────────────────────────────────────
st.markdown("<div style='height:32px'></div>", unsafe_allow_html=True)
st.markdown(
    "<p style='text-align:center;color:#4b5563;font-size:0.78rem;'>"
    "Migrate Column Builder &nbsp;·&nbsp; "
    "Upload &rarr; Process &rarr; Download &nbsp;·&nbsp; "
    "Works with any .xlsx migration file"
    "</p>",
    unsafe_allow_html=True,
)
