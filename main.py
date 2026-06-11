"""
main.py — TDS 194Q Reconciliation Tool
Liquid-Glass UI · Streamlit
"""

import pandas as pd
import streamlit as st

from utils import (
    build_name_fallback_map,
    compute_194q,
    export_to_excel_openpyxl,
    harmonise_keys,
    read_26q,
    read_books,
    read_purchase,
)

# ─────────────────────────────────────────────
# Page config
# ─────────────────────────────────────────────
st.set_page_config(
    page_title="TDS 194Q Reconciliation",
    layout="wide",
    initial_sidebar_state="collapsed",
)

# ─────────────────────────────────────────────
# Liquid-Glass CSS
# ─────────────────────────────────────────────
st.markdown(
    """
<style>
@import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@300;400;500;600;700;800&family=Inter:wght@300;400;500;600&display=swap');

/* ── Root palette ── */
:root {
  --bg:            #eef2f7;
  --primary:       #1F4E79;
  --primary-light: #2C6FAC;
  --secondary:     #5D8AA8;
  --success:       #16a34a;
  --warning:       #d97706;
  --danger:        #dc2626;
  --text:          #1e293b;
  --muted:         #64748b;
  --glass-bg:      rgba(255,255,255,0.58);
  --glass-heavy:   rgba(255,255,255,0.74);
  --glass-border:  rgba(255,255,255,0.50);
  --glass-shine:   rgba(255,255,255,0.72);
  --glass-blur:    22px;
  --glass-blur-h:  38px;
  --shadow:        0 8px 32px rgba(0,0,0,0.09);
  --shadow-lg:     0 16px 48px rgba(0,0,0,0.13);
  --radius:        18px;
  --font-display:  'Plus Jakarta Sans', system-ui, sans-serif;
  --font-body:     'Inter', system-ui, sans-serif;
}

/* ── Global resets ── */
html, body, [class*="css"] {
  font-family: var(--font-body);
  -webkit-font-smoothing: antialiased;
}

/* Mesh gradient background */
.stApp {
  background:
    radial-gradient(ellipse at 12% 18%, #AEC6CF 0%, transparent 48%),
    radial-gradient(ellipse at 88% 22%, #1F4E79 0%, transparent 42%),
    radial-gradient(ellipse at 50% 82%, #85B1C1 0%, transparent 48%),
    radial-gradient(ellipse at 18% 72%, #5D8AA8 0%, transparent 38%),
    radial-gradient(ellipse at 82% 78%, #D4E4EA 0%, transparent 34%),
    #eef2f7;
  background-attachment: fixed;
  min-height: 100vh;
}

/* ── Glass surface ── */
.glass {
  background: var(--glass-bg);
  backdrop-filter: blur(var(--glass-blur));
  -webkit-backdrop-filter: blur(var(--glass-blur));
  border: 1px solid var(--glass-border);
  box-shadow: var(--shadow), inset 0 1px 0 var(--glass-shine);
  border-radius: var(--radius);
}
.glass-heavy {
  background: var(--glass-heavy);
  backdrop-filter: blur(var(--glass-blur-h));
  -webkit-backdrop-filter: blur(var(--glass-blur-h));
  border: 1px solid var(--glass-border);
  box-shadow: var(--shadow-lg),
    inset 0 1px 0 var(--glass-shine),
    inset 1px 0 0 rgba(255,255,255,0.3);
  border-radius: var(--radius);
}

/* ── Shine border pseudo ── */
.shine-border { position: relative; }
.shine-border::before {
  content: '';
  position: absolute; inset: 0;
  border-radius: inherit;
  padding: 1px;
  background: linear-gradient(135deg,
    rgba(255,255,255,0.85),
    rgba(255,255,255,0.10),
    rgba(255,255,255,0.35));
  -webkit-mask: linear-gradient(#fff 0 0) content-box, linear-gradient(#fff 0 0);
  mask: linear-gradient(#fff 0 0) content-box, linear-gradient(#fff 0 0);
  -webkit-mask-composite: xor;
  mask-composite: exclude;
  pointer-events: none;
}

/* ── Streamlit component overrides ── */
/* Hide hamburger / footer */
#MainMenu, footer { visibility: hidden; }

/* File uploader */
[data-testid="stFileUploader"] {
  background: var(--glass-bg) !important;
  backdrop-filter: blur(var(--glass-blur));
  border: 1.5px dashed rgba(31,78,121,0.30) !important;
  border-radius: var(--radius) !important;
  box-shadow: var(--shadow);
  padding: 1rem !important;
  transition: border-color 0.25s, box-shadow 0.25s;
}
[data-testid="stFileUploader"]:hover {
  border-color: rgba(31,78,121,0.55) !important;
  box-shadow: 0 8px 28px rgba(31,78,121,0.15);
}
[data-testid="stFileUploaderDropzoneInstructions"] {
  font-family: var(--font-display) !important;
  color: var(--muted) !important;
}

/* Metric cards */
[data-testid="stMetric"] {
  background: var(--glass-heavy);
  backdrop-filter: blur(var(--glass-blur-h));
  border: 1px solid var(--glass-border);
  box-shadow: var(--shadow-lg);
  border-radius: var(--radius);
  padding: 1.1rem 1.4rem !important;
}
[data-testid="stMetricLabel"] {
  font-family: var(--font-display) !important;
  font-size: 0.72rem !important;
  font-weight: 600 !important;
  text-transform: uppercase;
  letter-spacing: 0.05em;
  color: var(--muted) !important;
}
[data-testid="stMetricValue"] {
  font-family: var(--font-display) !important;
  font-size: 1.5rem !important;
  font-weight: 800 !important;
  color: var(--primary) !important;
}
[data-testid="stMetricDelta"] {
  font-family: var(--font-display) !important;
  font-size: 0.78rem !important;
}

/* Tab bar */
[data-baseweb="tab-list"] {
  background: rgba(255,255,255,0.38) !important;
  backdrop-filter: blur(16px);
  border-radius: 14px !important;
  padding: 5px 6px !important;
  gap: 2px !important;
  border: 1px solid rgba(255,255,255,0.45) !important;
  box-shadow: 0 4px 18px rgba(0,0,0,0.07) !important;
}
[data-baseweb="tab"] {
  background: transparent !important;
  border-radius: 10px !important;
  font-family: var(--font-display) !important;
  font-size: 0.82rem !important;
  font-weight: 600 !important;
  color: var(--muted) !important;
  padding: 6px 16px !important;
  transition: all 0.22s !important;
}
[aria-selected="true"][data-baseweb="tab"] {
  background: var(--primary) !important;
  color: #fff !important;
  box-shadow: 0 4px 14px rgba(31,78,121,0.32) !important;
}
[data-baseweb="tab-highlight"] { display: none !important; }
[data-baseweb="tab-border"]    { display: none !important; }

/* Dataframe */
[data-testid="stDataFrame"] > div {
  background: var(--glass-bg) !important;
  backdrop-filter: blur(var(--glass-blur));
  border-radius: var(--radius) !important;
  border: 1px solid var(--glass-border) !important;
  box-shadow: var(--shadow) !important;
  overflow: hidden;
}

/* Download button */
[data-testid="stDownloadButton"] > button {
  background: var(--primary) !important;
  color: #fff !important;
  border: none !important;
  border-radius: 12px !important;
  font-family: var(--font-display) !important;
  font-weight: 700 !important;
  font-size: 0.85rem !important;
  padding: 0.55rem 1.4rem !important;
  box-shadow: 0 6px 22px rgba(31,78,121,0.35) !important;
  transition: transform 0.15s, box-shadow 0.15s !important;
}
[data-testid="stDownloadButton"] > button:hover {
  transform: translateY(-2px) scale(1.02) !important;
  box-shadow: 0 10px 30px rgba(31,78,121,0.42) !important;
}

/* Alert boxes */
[data-testid="stAlert"] {
  border-radius: var(--radius) !important;
  backdrop-filter: blur(var(--glass-blur));
  border: 1px solid rgba(255,255,255,0.4) !important;
}

/* Expander */
[data-testid="stExpander"] {
  background: var(--glass-bg) !important;
  backdrop-filter: blur(var(--glass-blur));
  border-radius: var(--radius) !important;
  border: 1px solid var(--glass-border) !important;
  box-shadow: var(--shadow) !important;
}

/* Scrollbar */
::-webkit-scrollbar { width:5px; height:5px; }
::-webkit-scrollbar-track { background:transparent; }
::-webkit-scrollbar-thumb { background:rgba(0,0,0,0.14); border-radius:3px; }
::-webkit-scrollbar-thumb:hover { background:rgba(0,0,0,0.24); }

/* ── Custom component classes ── */
.page-header {
  background: var(--glass-heavy);
  backdrop-filter: blur(var(--glass-blur-h));
  border: 1px solid var(--glass-border);
  box-shadow: var(--shadow-lg), inset 0 1px 0 var(--glass-shine);
  border-radius: var(--radius);
  padding: 1.4rem 2rem;
  margin-bottom: 1.2rem;
  display: flex;
  align-items: center;
  gap: 1rem;
}
.page-header .logo {
  width: 46px; height: 46px;
  background: var(--primary);
  border-radius: 12px;
  display: flex; align-items: center; justify-content: center;
  flex-shrink: 0;
  box-shadow: 0 4px 16px rgba(31,78,121,0.38);
}
.page-header h1 {
  font-family: var(--font-display);
  font-size: 1.25rem;
  font-weight: 800;
  color: var(--text);
  margin: 0;
  line-height: 1.2;
}
.page-header p {
  font-family: var(--font-body);
  font-size: 0.78rem;
  color: var(--muted);
  margin: 0.15rem 0 0 0;
}

.upload-card {
  background: var(--glass-bg);
  backdrop-filter: blur(var(--glass-blur));
  border: 1.5px dashed rgba(31,78,121,0.25);
  border-radius: var(--radius);
  box-shadow: var(--shadow);
  padding: 1.1rem 1.4rem;
  transition: border-color 0.25s;
}
.upload-card:hover { border-color: rgba(31,78,121,0.45); }

.upload-label {
  font-family: var(--font-display);
  font-weight: 700;
  font-size: 0.85rem;
  color: var(--primary);
  margin-bottom: 0.35rem;
  display: flex; align-items: center; gap: 0.45rem;
}

.section-header {
  font-family: var(--font-display);
  font-weight: 800;
  font-size: 1rem;
  color: var(--text);
  margin: 1rem 0 0.5rem 0;
  letter-spacing: -0.01em;
}

.status-pill {
  display: inline-block;
  padding: 2px 10px;
  border-radius: 20px;
  font-size: 0.72rem;
  font-weight: 700;
  font-family: var(--font-display);
}
.pill-ok     { background: rgba(22,163,74,0.12);  color: var(--success); }
.pill-warn   { background: rgba(217,119,6,0.12);  color: var(--warning); }
.pill-danger { background: rgba(220,38,38,0.12);  color: var(--danger);  }

.info-banner {
  background: rgba(93,138,168,0.12);
  border: 1px solid rgba(93,138,168,0.28);
  border-radius: 12px;
  padding: 0.75rem 1rem;
  font-size: 0.82rem;
  color: var(--muted);
  font-family: var(--font-body);
  margin-bottom: 0.6rem;
}
</style>
""",
    unsafe_allow_html=True,
)


# ─────────────────────────────────────────────
# Header
# ─────────────────────────────────────────────
st.markdown(
    """
<div class="page-header">
  <div class="logo">
    <svg width="24" height="24" viewBox="0 0 24 24" fill="none">
      <rect x="3" y="5"  width="18" height="2"  rx="1" fill="white"/>
      <rect x="3" y="11" width="12" height="2"  rx="1" fill="white" opacity="0.8"/>
      <rect x="3" y="17" width="18" height="2"  rx="1" fill="white"/>
      <circle cx="19" cy="17" r="4" fill="#16a34a" stroke="white" stroke-width="1.5"/>
      <path d="M17 17l1.5 1.5L21 15" stroke="white" stroke-width="1.2" stroke-linecap="round"/>
    </svg>
  </div>
  <div>
    <h1>TDS 194Q Reconciliation</h1>
    <p>Purchase Register &nbsp;·&nbsp; Books TDS Ledger &nbsp;·&nbsp; 26Q Deduction Register</p>
  </div>
</div>
""",
    unsafe_allow_html=True,
)

# ─────────────────────────────────────────────
# File uploads
# ─────────────────────────────────────────────
col1, col2, col3 = st.columns(3)
with col1:
    st.markdown(
        '<div class="upload-label">📥 Purchase Register <span style="font-weight:400;color:#64748b">(GST excl.)</span></div>',
        unsafe_allow_html=True,
    )
    purchase_file = st.file_uploader(
        "purchase_file", type=["xlsx", "xls"], label_visibility="collapsed", key="pu"
    )
with col2:
    st.markdown(
        '<div class="upload-label">📒 Books TDS Ledger <span style="font-weight:400;color:#64748b">(194Q a/c)</span></div>',
        unsafe_allow_html=True,
    )
    books_file = st.file_uploader(
        "books_file", type=["xlsx", "xls"], label_visibility="collapsed", key="bk"
    )
with col3:
    st.markdown(
        '<div class="upload-label">🧾 Deduction Register <span style="font-weight:400;color:#64748b">(26Q data)</span></div>',
        unsafe_allow_html=True,
    )
    tds_file = st.file_uploader(
        "tds_file", type=["xlsx", "xls"], label_visibility="collapsed", key="td"
    )

# ─────────────────────────────────────────────
# Processing
# ─────────────────────────────────────────────
if purchase_file and books_file and tds_file:
    try:
        with st.spinner("🔄 Parsing and reconciling…"):
            # ── Read raw dataframes ──
            purchase_raw = pd.read_excel(purchase_file)
            books_raw    = pd.read_excel(books_file)
            tds_raw      = pd.read_excel(tds_file)

            purchase = read_purchase(purchase_raw)
            books    = read_books(books_raw)
            tds26q   = read_26q(tds_raw)

            # ── 194Q computation ──
            purchase_summary = compute_194q(purchase)

            # ── Aggregate before key harmonisation ──
            books_sum = books.groupby("match_key", as_index=False).agg(
                tds_books=("tds_books", "sum"),
                party_norm_books=("party_norm", "first"),
                party_canon_books=("party_canon", "first"),
                pan_norm_books=("pan_norm", "first"),
            )
            tds26q_sum = tds26q.groupby("match_key", as_index=False).agg(
                gross_26q=("gross_26q", "sum"),
                tds_26q=("tds_26q", "sum"),
                party_norm_26q=("party_norm", "first"),
                party_canon_26q=("party_canon", "first"),
                pan_norm_26q=("pan_norm", "first"),
            )

            # ── Key harmonisation (fuzzy names + PAN bridge) ──
            purchase_summary, books_sum, tds26q_sum = harmonise_keys(
                purchase_summary, books_sum, tds26q_sum
            )

            # ── Re-aggregate after harmonisation (merges split groups) ──
            purchase_summary = purchase_summary.groupby("match_key", as_index=False).agg(
                total_purchase=("total_purchase", "sum"),
                liable_amount=("liable_amount", "sum"),
                tds_required=("tds_required", "sum"),
                party_norm=("party_norm", "first"),
                party_canon=("party_canon", "first"),
                pan_norm=("pan_norm", "first"),
            )
            books_sum = books_sum.groupby("match_key", as_index=False).agg(
                tds_books=("tds_books", "sum"),
                party_norm_books=("party_norm_books", "first"),
                party_canon_books=("party_canon_books", "first"),
                pan_norm_books=("pan_norm_books", "first"),
            )
            tds26q_sum = tds26q_sum.groupby("match_key", as_index=False).agg(
                gross_26q=("gross_26q", "sum"),
                tds_26q=("tds_26q", "sum"),
                party_norm_26q=("party_norm_26q", "first"),
                party_canon_26q=("party_canon_26q", "first"),
                pan_norm_26q=("pan_norm_26q", "first"),
            )

            # ── Three-way merge ──
            final = (
                purchase_summary.merge(books_sum,   on="match_key", how="outer")
                                .merge(tds26q_sum, on="match_key", how="outer")
                                .fillna(0)
            )

            # ── Resolve display party / PAN (coalesce across sources) ──
            def _coalesce_str(*cols):
                out = pd.Series([""] * len(final))
                for col in cols:
                    mask = out.astype(str).str.strip() == ""
                    if col in final.columns:
                        out = out.where(~mask, final[col].replace(0, "").astype(str).str.strip())
                return out

            final["party_display"] = _coalesce_str(
                "party_norm", "party_norm_books", "party_norm_26q"
            )
            final["pan_display"] = _coalesce_str(
                "pan_norm", "pan_norm_books", "pan_norm_26q"
            )

            # ── Ensure numeric ──
            for c in ["total_purchase", "liable_amount", "tds_required",
                      "tds_books", "gross_26q", "tds_26q"]:
                if c not in final.columns:
                    final[c] = 0
                final[c] = pd.to_numeric(final[c], errors="coerce").fillna(0)

            # ── Shortage columns (negative = under-deducted) ──
            final["short_books"] = final["tds_books"]  - final["tds_required"]
            final["short_26q"]   = final["tds_26q"]    - final["tds_required"]

            # ── Status flags ──
            def _status_books(row):
                diff = row["short_books"]
                if row["tds_required"] == 0:
                    return "N/A"
                if diff < -1:
                    return "⚠️ Short"
                if diff > 1:
                    return "✅ Excess"
                return "✅ OK"

            def _status_26q(row):
                diff = row["short_26q"]
                if row["tds_required"] == 0:
                    return "N/A"
                if diff < -1:
                    return "⚠️ Short"
                if diff > 1:
                    return "✅ Excess"
                return "✅ OK"

            final["status_books"] = final.apply(_status_books, axis=1)
            final["status_26q"]   = final.apply(_status_26q, axis=1)

        # ─────────────────────────────────────────
        # Quick-totals metrics bar
        # ─────────────────────────────────────────
        st.markdown('<div class="section-header">📊 Quick Totals</div>', unsafe_allow_html=True)
        m1, m2, m3, m4, m5 = st.columns(5)

        total_purchase_all = final["total_purchase"].sum()
        total_req          = final["tds_required"].sum()
        total_books        = final["tds_books"].sum()
        total_26q          = final["tds_26q"].sum()
        parties_liable     = int((final["tds_required"] > 0).sum())

        m1.metric("Total Purchases",     f"₹{total_purchase_all:,.0f}")
        m2.metric("TDS Required (194Q)", f"₹{total_req:,.0f}")
        m3.metric("TDS in Books",        f"₹{total_books:,.0f}",
                  delta=f"₹{total_books - total_req:,.0f}")
        m4.metric("TDS per 26Q",         f"₹{total_26q:,.0f}",
                  delta=f"₹{total_26q - total_req:,.0f}")
        m5.metric("Parties Liable",      str(parties_liable))

        # ─────────────────────────────────────────
        # Alerts summary
        # ─────────────────────────────────────────
        short_books_count = (final["short_books"] < -1).sum()
        short_26q_count   = (final["short_26q"]   < -1).sum()

        if short_books_count > 0 or short_26q_count > 0:
            alert_parts = []
            if short_books_count > 0:
                alert_parts.append(f"**{short_books_count}** parties with short deduction in Books")
            if short_26q_count > 0:
                alert_parts.append(f"**{short_26q_count}** parties with short deduction in 26Q")
            st.warning("⚠️  " + "  ·  ".join(alert_parts))
        else:
            st.success("✅  All parties with liability show adequate TDS deduction in both Books and 26Q.")

        # ─────────────────────────────────────────
        # Result tabs
        # ─────────────────────────────────────────
        st.markdown('<div class="section-header">📋 Detailed Results</div>', unsafe_allow_html=True)

        tab1, tab2, tab3, tab4, tab5 = st.tabs([
            "📘 Purchase Summary",
            "🧮 194Q Computation",
            "📒 Books vs Required",
            "🧾 26Q vs Required",
            "🚨 Final Reconciliation",
        ])

        def _fmt(df: pd.DataFrame) -> pd.DataFrame:
            """Format numeric columns as integers for display."""
            out = df.copy()
            for col in out.select_dtypes(include="number").columns:
                out[col] = out[col].apply(lambda x: f"{x:,.0f}" if x != 0 else "–")
            return out

        with tab1:
            st.markdown(
                '<div class="info-banner">All purchase transactions grouped by party/PAN. '
                'Credit notes (negative amounts) are netted within the same party.</div>',
                unsafe_allow_html=True,
            )
            disp = purchase_summary[[
                "match_key", "party_norm", "pan_norm",
                "total_purchase", "liable_amount", "tds_required",
            ]].rename(columns={
                "match_key": "Key", "party_norm": "Party", "pan_norm": "PAN",
                "total_purchase": "Total Purchase (₹)", "liable_amount": "Liable Amt (₹)",
                "tds_required": "TDS Required (₹)",
            })
            st.dataframe(_fmt(disp), use_container_width=True, height=450)

        with tab2:
            st.markdown(
                '<div class="info-banner">Only parties whose aggregate purchases exceed ₹50 lakh '
                '(threshold u/s 194Q). TDS = 0.1% of amount above ₹50 lakh.</div>',
                unsafe_allow_html=True,
            )
            liable = purchase_summary[purchase_summary["liable_amount"] > 0][[
                "match_key", "party_norm", "pan_norm",
                "total_purchase", "liable_amount", "tds_required",
            ]].rename(columns={
                "match_key": "Key", "party_norm": "Party", "pan_norm": "PAN",
                "total_purchase": "Total Purchase (₹)", "liable_amount": "Liable Amt (₹)",
                "tds_required": "TDS Required (₹)",
            })
            st.dataframe(_fmt(liable), use_container_width=True, height=420)

        with tab3:
            st.markdown(
                '<div class="info-banner">'
                '<b>short_books</b> = TDS in Books − TDS Required. '
                'Negative (🔴) = under-deducted; positive (🟢) = excess.</div>',
                unsafe_allow_html=True,
            )
            books_view = final[[
                "match_key", "party_display", "pan_display",
                "tds_required", "tds_books", "short_books", "status_books",
            ]].rename(columns={
                "match_key": "Key", "party_display": "Party", "pan_display": "PAN",
                "tds_required": "TDS Reqd (₹)", "tds_books": "TDS Books (₹)",
                "short_books": "Difference (₹)", "status_books": "Status",
            })
            st.dataframe(_fmt(books_view), use_container_width=True, height=450)

        with tab4:
            st.markdown(
                '<div class="info-banner">'
                '<b>short_26q</b> = TDS per 26Q − TDS Required. '
                'Gross amount from deduction register is shown for cross-check.</div>',
                unsafe_allow_html=True,
            )
            tds_view = final[[
                "match_key", "party_display", "pan_display",
                "gross_26q", "tds_required", "tds_26q", "short_26q", "status_26q",
            ]].rename(columns={
                "match_key": "Key", "party_display": "Party", "pan_display": "PAN",
                "gross_26q": "Gross 26Q (₹)", "tds_required": "TDS Reqd (₹)",
                "tds_26q": "TDS 26Q (₹)", "short_26q": "Difference (₹)", "status_26q": "Status",
            })
            st.dataframe(_fmt(tds_view), use_container_width=True, height=450)

        with tab5:
            st.markdown(
                '<div class="info-banner">'
                'Full three-way reconciliation. Parties with no purchase data but TDS in '
                'Books/26Q are also listed (match_key starts with "NAME::" if PAN is absent).</div>',
                unsafe_allow_html=True,
            )
            display_cols = [
                "match_key", "party_display", "pan_display",
                "total_purchase", "liable_amount", "tds_required",
                "tds_books", "short_books", "status_books",
                "gross_26q", "tds_26q", "short_26q", "status_26q",
            ]
            final_view = final[display_cols].rename(columns={
                "match_key": "Key", "party_display": "Party", "pan_display": "PAN",
                "total_purchase": "Purchase (₹)", "liable_amount": "Liable (₹)",
                "tds_required": "TDS Reqd (₹)",
                "tds_books": "Books TDS (₹)", "short_books": "Books Δ (₹)", "status_books": "Books Status",
                "gross_26q": "26Q Gross (₹)", "tds_26q": "26Q TDS (₹)",
                "short_26q": "26Q Δ (₹)", "status_26q": "26Q Status",
            })
            st.dataframe(_fmt(final_view), use_container_width=True, height=500)

        # ─────────────────────────────────────────
        # Data quality notes (expandable)
        # ─────────────────────────────────────────
        with st.expander("🔍 Data Quality & Matching Notes", expanded=False):
            # Parties in 26Q / Books not found in Purchase Register
            missing_in_purchase = set(final[final["total_purchase"] == 0]["party_display"].tolist())
            missing_in_books    = set(final[final["tds_books"] == 0]["party_display"].tolist())
            missing_in_26q      = set(final[final["tds_26q"] == 0]["party_display"].tolist())

            parties_in_26q_only = missing_in_purchase & ~missing_in_26q
            parties_in_books_only = missing_in_purchase & ~missing_in_books

            # Unmatched NAME:: keys (no PAN found)
            name_key_rows = final[final["match_key"].astype(str).str.startswith("NAME::")]

            col_a, col_b = st.columns(2)
            with col_a:
                st.markdown("**Parties matched by NAME only (no PAN)**")
                if len(name_key_rows) == 0:
                    st.success("None — all parties matched by PAN.")
                else:
                    st.dataframe(
                        name_key_rows[["match_key", "party_display"]].rename(
                            columns={"match_key": "Name Key", "party_display": "Party"}
                        ),
                        use_container_width=True,
                        height=220,
                    )
            with col_b:
                st.markdown("**Parties in 26Q with no Purchase Register entry**")
                no_purchase = final[
                    (final["tds_26q"] > 0) & (final["total_purchase"] == 0)
                ][["match_key", "party_display", "tds_26q"]].rename(
                    columns={"match_key": "Key", "party_display": "Party", "tds_26q": "26Q TDS (₹)"}
                )
                if len(no_purchase) == 0:
                    st.success("None.")
                else:
                    st.dataframe(no_purchase, use_container_width=True, height=220)

        # ─────────────────────────────────────────
        # Excel export
        # ─────────────────────────────────────────
        st.markdown("---")
        excel_file = export_to_excel_openpyxl({
            "Purchase Summary": purchase_summary[[
                "match_key", "party_norm", "pan_norm",
                "total_purchase", "liable_amount", "tds_required",
            ]],
            "194Q Computation": purchase_summary[purchase_summary["liable_amount"] > 0][[
                "match_key", "party_norm", "pan_norm",
                "total_purchase", "liable_amount", "tds_required",
            ]],
            "Books vs Required": final[[
                "match_key", "party_display", "pan_display",
                "tds_required", "tds_books", "short_books", "status_books",
            ]],
            "26Q vs Required": final[[
                "match_key", "party_display", "pan_display",
                "gross_26q", "tds_required", "tds_26q", "short_26q", "status_26q",
            ]],
            "Final Reconciliation": final[[
                "match_key", "party_display", "pan_display",
                "total_purchase", "liable_amount", "tds_required",
                "tds_books", "short_books", "status_books",
                "gross_26q", "tds_26q", "short_26q", "status_26q",
            ]],
        })

        st.download_button(
            "⬇️  Download Formatted Excel Reconciliation",
            data=excel_file,
            file_name="194Q_Reconciliation.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    except Exception as exc:
        st.error(f"**Processing failed:** {exc}")
        with st.expander("🐛 Full traceback"):
            import traceback
            st.code(traceback.format_exc())

else:
    # Upload prompt
    st.markdown(
        """
<div class="info-banner" style="font-size:0.9rem; padding:1rem 1.4rem;">
  <b>How to use:</b>&nbsp; Upload all three files above to run the reconciliation.
  The tool will automatically detect column headers, normalize party names,
  match across sheets by PAN (primary) or canonical party name (fallback),
  and compute TDS liability under Section 194Q for FY 2025-26.
</div>
""",
        unsafe_allow_html=True,
    )

    with st.expander("ℹ️  What each file should contain"):
        st.markdown("""
**1. Purchase Register** — transaction-level purchases (GST exclusive).
- Required columns: Party/Vendor name, Amount/Taxable value
- Optional: PAN, Date, Ledger

**2. Books TDS Ledger (194Q)** — TDS amounts already booked in accounts.
- Required columns: Party/Particulars, TDS amount column (name should include "194Q" or "TDS")
- Optional: PAN

**3. Deduction Register (26Q)** — data from quarterly TDS return filing.
- Required columns: Party name, PAN, TDS Amount
- Optional: Gross Amount, Section (non-194Q rows are automatically excluded)

**Matching logic:**
- Primary: PAN (10-char alphanumeric; invalid PANs are discarded before matching)
- Secondary: Canonical party name after stripping legal suffixes (Pvt, Ltd, etc.) and branch names
- Non-vendor ledger entries (bank accounts, GST clearing, etc.) are auto-filtered out
""")
