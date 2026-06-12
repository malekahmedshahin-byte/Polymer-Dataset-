"""
Polymer Auto Dataset Builder
Author: Abdul Malek
Version: 1.0

Dependencies:
    pip install streamlit pandas requests rdkit openpyxl pillow

Run:
    streamlit run polymer_dataset_builder.py
"""

import streamlit as st
import pandas as pd
import requests
import json
import base64
import io
import os
from datetime import datetime

# ── RDKit ──────────────────────────────────────────────────────────────────────
try:
    from rdkit import Chem
    from rdkit.Chem import AllChem, Draw
    from rdkit.Chem.Draw import rdMolDraw2D
    RDKIT_OK = True
except ImportError:
    RDKIT_OK = False

# ── Constants ──────────────────────────────────────────────────────────────────
DATASET_FILE = "polymer_dataset.xlsx"
FP_BITS = 2048
FP_COLS = [f"FP_{i}" for i in range(FP_BITS)]
PUBCHEM_CID_URL = "https://pubchem.ncbi.nlm.nih.gov/rest/pug/compound/name/{}/cids/JSON"
PUBCHEM_SMILES_URL = "https://pubchem.ncbi.nlm.nih.gov/rest/pug/compound/cid/{}/property/CanonicalSMILES/JSON"

# ── Page config ────────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="Polymer Auto Dataset Builder",
    page_icon="🧬",
    layout="wide",
    initial_sidebar_state="collapsed"
)

# ── CSS ────────────────────────────────────────────────────────────────────────
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700&family=JetBrains+Mono:wght@400;500&display=swap');

:root {
    --bg-base:    #0A0F1E;
    --bg-card:    #111827;
    --bg-input:   #1A2340;
    --accent:     #00D4FF;
    --accent2:    #7C3AED;
    --success:    #10B981;
    --warning:    #F59E0B;
    --danger:     #EF4444;
    --text-1:     #F1F5F9;
    --text-2:     #94A3B8;
    --text-3:     #475569;
    --border:     #1E2D45;
}

html, body, .main, .block-container {
    background-color: var(--bg-base) !important;
    color: var(--text-1) !important;
    font-family: 'Inter', sans-serif !important;
}

.block-container { padding: 2rem 3rem !important; max-width: 1400px !important; }

/* Hero header */
.hero {
    background: linear-gradient(135deg, #0A0F1E 0%, #0D1B35 50%, #0A0F1E 100%);
    border: 1px solid var(--border);
    border-radius: 16px;
    padding: 2.5rem 3rem;
    margin-bottom: 2rem;
    position: relative;
    overflow: hidden;
}
.hero::before {
    content: '';
    position: absolute;
    inset: 0;
    background: radial-gradient(ellipse at 20% 50%, rgba(0,212,255,0.06) 0%, transparent 60%),
                radial-gradient(ellipse at 80% 20%, rgba(124,58,237,0.06) 0%, transparent 50%);
    pointer-events: none;
}
.hero-title {
    font-size: 2.2rem; font-weight: 700; letter-spacing: -0.03em;
    background: linear-gradient(135deg, #F1F5F9 0%, #00D4FF 100%);
    -webkit-background-clip: text; -webkit-text-fill-color: transparent;
    margin: 0 0 0.4rem;
}
.hero-sub { color: var(--text-2); font-size: 1rem; font-weight: 400; margin: 0; }
.hero-badge {
    display: inline-block; background: rgba(0,212,255,0.1); color: var(--accent);
    border: 1px solid rgba(0,212,255,0.3); border-radius: 20px;
    padding: 0.25rem 0.85rem; font-size: 0.75rem; font-weight: 600;
    letter-spacing: 0.08em; text-transform: uppercase; margin-bottom: 1rem;
}

/* Cards */
.panel {
    background: var(--bg-card);
    border: 1px solid var(--border);
    border-radius: 12px;
    padding: 1.5rem;
    margin-bottom: 1.25rem;
}
.panel-title {
    font-size: 0.7rem; font-weight: 600; color: var(--accent);
    letter-spacing: 0.12em; text-transform: uppercase;
    margin: 0 0 1.1rem; padding-bottom: 0.7rem;
    border-bottom: 1px solid var(--border);
}

/* Streamlit widget overrides */
.stTextInput > div > div > input,
.stTextArea > div > div > textarea {
    background: var(--bg-input) !important;
    color: var(--text-1) !important;
    border: 1px solid var(--border) !important;
    border-radius: 8px !important;
    font-family: 'Inter', sans-serif !important;
    font-size: 0.9rem !important;
}
.stTextInput > div > div > input:focus,
.stTextArea > div > div > textarea:focus {
    border-color: var(--accent) !important;
    box-shadow: 0 0 0 2px rgba(0,212,255,0.15) !important;
}
label { color: var(--text-2) !important; font-size: 0.85rem !important; font-weight: 500 !important; }

/* Buttons */
.stButton > button {
    background: linear-gradient(135deg, var(--accent), #0099CC) !important;
    color: #0A0F1E !important; font-weight: 700 !important;
    border: none !important; border-radius: 8px !important;
    padding: 0.6rem 1.6rem !important; font-size: 0.9rem !important;
    transition: all 0.2s !important; letter-spacing: 0.02em !important;
}
.stButton > button:hover { opacity: 0.88 !important; transform: translateY(-1px) !important; }
.stButton > button:active { transform: translateY(0) !important; }

/* Download button */
.stDownloadButton > button {
    background: var(--bg-input) !important;
    color: var(--accent) !important; font-weight: 600 !important;
    border: 1px solid var(--accent) !important;
    border-radius: 8px !important;
}
.stDownloadButton > button:hover { background: rgba(0,212,255,0.1) !important; }

/* Alerts */
.msg-success {
    background: rgba(16,185,129,0.1); border: 1px solid rgba(16,185,129,0.3);
    color: #6EE7B7; border-radius: 8px; padding: 0.85rem 1.1rem;
    font-size: 0.88rem; margin: 0.5rem 0;
}
.msg-warning {
    background: rgba(245,158,11,0.1); border: 1px solid rgba(245,158,11,0.3);
    color: #FCD34D; border-radius: 8px; padding: 0.85rem 1.1rem;
    font-size: 0.88rem; margin: 0.5rem 0;
}
.msg-error {
    background: rgba(239,68,68,0.1); border: 1px solid rgba(239,68,68,0.3);
    color: #FCA5A5; border-radius: 8px; padding: 0.85rem 1.1rem;
    font-size: 0.88rem; margin: 0.5rem 0;
}
.msg-info {
    background: rgba(0,212,255,0.08); border: 1px solid rgba(0,212,255,0.2);
    color: var(--accent); border-radius: 8px; padding: 0.85rem 1.1rem;
    font-size: 0.88rem; margin: 0.5rem 0;
}

/* Stats row */
.stat-grid { display: flex; gap: 1rem; margin-bottom: 1.5rem; flex-wrap: wrap; }
.stat-box {
    flex: 1; min-width: 120px;
    background: var(--bg-card); border: 1px solid var(--border);
    border-radius: 10px; padding: 1.1rem 1.2rem;
    text-align: center;
}
.stat-num { font-size: 1.9rem; font-weight: 700; color: var(--accent); line-height: 1; }
.stat-lbl { font-size: 0.72rem; color: var(--text-3); text-transform: uppercase; letter-spacing: 0.1em; margin-top: 0.3rem; }

/* FP preview */
.fp-preview {
    font-family: 'JetBrains Mono', monospace;
    font-size: 0.65rem; color: var(--text-3);
    background: var(--bg-input); border-radius: 6px;
    padding: 0.5rem 0.75rem; word-break: break-all;
    border: 1px solid var(--border); max-height: 60px; overflow: hidden;
}

/* Table */
.stDataFrame { border-radius: 8px !important; overflow: hidden !important; }
[data-testid="stDataFrameResizable"] {
    background: var(--bg-card) !important;
    border: 1px solid var(--border) !important;
    border-radius: 10px !important;
}

/* Divider */
hr { border-color: var(--border) !important; margin: 1.5rem 0 !important; }

/* Tabs */
.stTabs [data-baseweb="tab-list"] { background: var(--bg-card) !important; border-radius: 10px !important; padding: 0.3rem !important; gap: 0.2rem !important; }
.stTabs [data-baseweb="tab"] { color: var(--text-2) !important; border-radius: 7px !important; font-size: 0.85rem !important; font-weight: 500 !important; }
.stTabs [aria-selected="true"] { background: var(--bg-input) !important; color: var(--accent) !important; }

/* Molecule image border */
.mol-img { border: 1px solid var(--border); border-radius: 10px; background: #fff; display: inline-block; }

/* Scrollbar */
::-webkit-scrollbar { width: 6px; height: 6px; }
::-webkit-scrollbar-track { background: var(--bg-base); }
::-webkit-scrollbar-thumb { background: var(--border); border-radius: 3px; }
::-webkit-scrollbar-thumb:hover { background: var(--text-3); }
</style>
""", unsafe_allow_html=True)

# ── Cache layer ────────────────────────────────────────────────────────────────
if "smiles_cache" not in st.session_state:
    st.session_state.smiles_cache = {}   # {name_lower: smiles or None}

# ── Helper functions ───────────────────────────────────────────────────────────

def pubchem_get_smiles(name: str) -> str | None:
    """Fetch canonical SMILES from PubChem. Returns None on failure."""
    key = name.strip().lower()
    if key in st.session_state.smiles_cache:
        return st.session_state.smiles_cache[key]
    try:
        r1 = requests.get(PUBCHEM_CID_URL.format(requests.utils.quote(name)), timeout=10)
        if r1.status_code != 200:
            st.session_state.smiles_cache[key] = None
            return None
        cids = r1.json().get("IdentifierList", {}).get("CID", [])
        if not cids:
            st.session_state.smiles_cache[key] = None
            return None
        r2 = requests.get(PUBCHEM_SMILES_URL.format(cids[0]), timeout=10)
        if r2.status_code != 200:
            st.session_state.smiles_cache[key] = None
            return None
        smiles = r2.json()["PropertyTable"]["Properties"][0]["CanonicalSMILES"]
        st.session_state.smiles_cache[key] = smiles
        return smiles
    except Exception:
        st.session_state.smiles_cache[key] = None
        return None


def compute_fingerprint(smiles: str) -> list[int] | None:
    """Return 2048-bit Morgan fingerprint as list of ints, or None on failure."""
    if not RDKIT_OK:
        return None
    try:
        mol = Chem.MolFromSmiles(smiles)
        if mol is None:
            return None
        fp = AllChem.GetMorganFingerprintAsBitVect(mol, radius=2, nBits=FP_BITS)
        return list(fp)
    except Exception:
        return None


def mol_to_base64_png(smiles: str, size: int = 300) -> str | None:
    """Render molecule to base64 PNG."""
    if not RDKIT_OK:
        return None
    try:
        mol = Chem.MolFromSmiles(smiles)
        if mol is None:
            return None
        drawer = rdMolDraw2D.MolDraw2DSVG(size, size)
        drawer.drawOptions().addStereoAnnotation = True
        drawer.DrawMolecule(mol)
        drawer.FinishDrawing()
        svg = drawer.GetDrawingText()
        # Convert SVG → PNG via PIL
        from PIL import Image
        import cairosvg
        png_bytes = cairosvg.svg2png(bytestring=svg.encode())
        b64 = base64.b64encode(png_bytes).decode()
        return b64
    except Exception:
        # Fallback: use RDKit's built-in PNG drawer
        try:
            mol = Chem.MolFromSmiles(smiles)
            img = Draw.MolToImage(mol, size=(size, size))
            buf = io.BytesIO()
            img.save(buf, format="PNG")
            return base64.b64encode(buf.getvalue()).decode()
        except Exception:
            return None


def load_dataset() -> pd.DataFrame:
    """Load existing dataset or return empty DataFrame with correct columns."""
    base_cols = ["polymer_name", "smiles", "image_b64", "timestamp"]
    all_cols = base_cols + FP_COLS
    if os.path.exists(DATASET_FILE):
        try:
            df = pd.read_excel(DATASET_FILE, engine="openpyxl")
            # Ensure all FP columns exist
            for c in FP_COLS:
                if c not in df.columns:
                    df[c] = None
            return df
        except Exception:
            pass
    return pd.DataFrame(columns=all_cols)


def save_dataset(df: pd.DataFrame):
    """Persist dataset to Excel."""
    df.to_excel(DATASET_FILE, index=False, engine="openpyxl")


def build_row(name: str, smiles: str, fp: list[int] | None) -> dict:
    """Assemble a dataset row dict."""
    img_b64 = mol_to_base64_png(smiles) or ""
    row = {
        "polymer_name": name.strip(),
        "smiles": smiles,
        "image_b64": img_b64,
        "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }
    if fp:
        for i, bit in enumerate(fp):
            row[f"FP_{i}"] = bit
    else:
        for i in range(FP_BITS):
            row[f"FP_{i}"] = None
    return row


def process_single(name: str, manual_smiles: str, df: pd.DataFrame):
    """Process one polymer name. Returns (updated_df, status_msg, msg_type)."""
    name = name.strip()
    if not name:
        return df, "Empty name — skipped.", "warning"

    # Duplicate check
    if not df.empty and name.lower() in df["polymer_name"].str.lower().values:
        return df, f'**{name}** already exists in dataset. Use "Update" option to overwrite.', "warning"

    # SMILES resolution
    smiles = manual_smiles.strip() if manual_smiles.strip() else pubchem_get_smiles(name)
    if not smiles:
        return df, f'**{name}**: SMILES not found on PubChem. Enter SMILES manually.', "error"

    # Fingerprint
    fp = compute_fingerprint(smiles)
    if not RDKIT_OK:
        return df, "⚠ RDKit not installed — fingerprint generation skipped.", "warning"
    if fp is None:
        return df, f'**{name}**: Invalid SMILES — RDKit could not parse molecule.', "error"

    row = build_row(name, smiles, fp)
    new_df = pd.concat([df, pd.DataFrame([row])], ignore_index=True)
    save_dataset(new_df)
    return new_df, f'**{name}** added successfully. SMILES: `{smiles[:60]}...`' if len(smiles) > 60 else f'**{name}** added successfully. SMILES: `{smiles}`', "success"


def process_batch(names_str: str, df: pd.DataFrame):
    """Process comma-separated names. Returns (updated_df, results list)."""
    names = [n.strip() for n in names_str.split(",") if n.strip()]
    results = []
    for name in names:
        df, msg, mtype = process_single(name, "", df)
        results.append((name, msg, mtype))
    return df, results


def df_to_csv_bytes(df: pd.DataFrame) -> bytes:
    display_df = df.drop(columns=["image_b64"], errors="ignore")
    return display_df.to_csv(index=False).encode("utf-8")


def df_to_excel_bytes(df: pd.DataFrame) -> bytes:
    display_df = df.drop(columns=["image_b64"], errors="ignore")
    buf = io.BytesIO()
    display_df.to_excel(buf, index=False, engine="openpyxl")
    return buf.getvalue()

# ── Session state init ─────────────────────────────────────────────────────────
if "df" not in st.session_state:
    st.session_state.df = load_dataset()
if "last_result" not in st.session_state:
    st.session_state.last_result = None   # (smiles, fp, img_b64, name)

# ── HERO ───────────────────────────────────────────────────────────────────────
st.markdown("""
<div class="hero">
  <div class="hero-badge">Cheminformatics · RDKit · PubChem</div>
  <h1 class="hero-title">Polymer Auto Dataset Builder</h1>
  <p class="hero-sub">Enter a polymer name → auto-fetch SMILES → compute Morgan fingerprint → persist to dataset</p>
</div>
""", unsafe_allow_html=True)

# ── Stats row ──────────────────────────────────────────────────────────────────
df = st.session_state.df
n_total = len(df)
n_fp = int(df[FP_COLS[0]].notna().sum()) if not df.empty and FP_COLS[0] in df.columns else 0
n_smiles = int(df["smiles"].notna().sum()) if not df.empty else 0

st.markdown(f"""
<div class="stat-grid">
  <div class="stat-box"><div class="stat-num">{n_total}</div><div class="stat-lbl">Total Entries</div></div>
  <div class="stat-box"><div class="stat-num">{n_smiles}</div><div class="stat-lbl">SMILES Found</div></div>
  <div class="stat-box"><div class="stat-num">{n_fp}</div><div class="stat-lbl">Fingerprints</div></div>
  <div class="stat-box"><div class="stat-num">2048</div><div class="stat-lbl">Fingerprint Bits</div></div>
  <div class="stat-box"><div class="stat-num">{"✓" if RDKIT_OK else "✗"}</div><div class="stat-lbl">RDKit Status</div></div>
</div>
""", unsafe_allow_html=True)

if not RDKIT_OK:
    st.markdown('<div class="msg-error">⚠ RDKit not installed. Run: <code>pip install rdkit</code></div>', unsafe_allow_html=True)

# ── Main tabs ──────────────────────────────────────────────────────────────────
tab1, tab2, tab3 = st.tabs(["➕  Add Entry", "📋  Dataset", "📥  Export"])

# ─── TAB 1: ADD ENTRY ──────────────────────────────────────────────────────────
with tab1:
    col_left, col_right = st.columns([1, 1], gap="large")

    with col_left:
        st.markdown('<div class="panel"><div class="panel-title">Single Entry</div>', unsafe_allow_html=True)

        poly_name = st.text_input("Polymer Name", placeholder="e.g. polystyrene, polyethylene, nylon-6", key="single_name")
        manual_smiles_input = st.text_input(
            "Manual SMILES (optional — only if PubChem fails)",
            placeholder="e.g. C(C)(C)(C)c1ccccc1",
            key="manual_smiles"
        )

        update_mode = st.checkbox("Overwrite if duplicate exists", value=False)

        if st.button("⚡ Generate & Add", key="btn_single"):
            if not poly_name.strip():
                st.markdown('<div class="msg-warning">Enter a polymer name.</div>', unsafe_allow_html=True)
            else:
                with st.spinner("Fetching SMILES & computing fingerprint…"):
                    # Handle overwrite
                    working_df = st.session_state.df.copy()
                    if update_mode and not working_df.empty:
                        working_df = working_df[working_df["polymer_name"].str.lower() != poly_name.strip().lower()]

                    new_df, msg, mtype = process_single(poly_name, manual_smiles_input, working_df)
                    st.session_state.df = new_df

                    # Store last result for display
                    if mtype == "success" and not new_df.empty:
                        last_row = new_df[new_df["polymer_name"].str.lower() == poly_name.strip().lower()]
                        if not last_row.empty:
                            r = last_row.iloc[-1]
                            st.session_state.last_result = {
                                "name": r["polymer_name"],
                                "smiles": r["smiles"],
                                "img_b64": r.get("image_b64", ""),
                                "fp_preview": "".join(str(r.get(f"FP_{i}", 0)) for i in range(min(256, FP_BITS)))
                            }

                    cls = {"success": "msg-success", "warning": "msg-warning", "error": "msg-error"}.get(mtype, "msg-info")
                    st.markdown(f'<div class="{cls}">{msg}</div>', unsafe_allow_html=True)

        st.markdown('</div>', unsafe_allow_html=True)

        # ── Batch input ──
        st.markdown('<div class="panel"><div class="panel-title">Batch Input</div>', unsafe_allow_html=True)
        batch_input = st.text_area(
            "Comma-separated polymer names",
            placeholder="polypropylene, polyvinyl chloride, polyethylene terephthalate, nylon-66",
            height=90, key="batch_names"
        )
        if st.button("🔄 Run Batch", key="btn_batch"):
            if not batch_input.strip():
                st.markdown('<div class="msg-warning">Enter at least one polymer name.</div>', unsafe_allow_html=True)
            else:
                with st.spinner("Processing batch…"):
                    new_df, results = process_batch(batch_input, st.session_state.df)
                    st.session_state.df = new_df
                    for _, msg, mtype in results:
                        cls = {"success": "msg-success", "warning": "msg-warning", "error": "msg-error"}.get(mtype, "msg-info")
                        st.markdown(f'<div class="{cls}">{msg}</div>', unsafe_allow_html=True)
        st.markdown('</div>', unsafe_allow_html=True)

    with col_right:
        st.markdown('<div class="panel"><div class="panel-title">Result Preview</div>', unsafe_allow_html=True)
        lr = st.session_state.last_result
        if lr:
            st.markdown(f"**{lr['name']}**")
            st.markdown(f'<div style="color:#94A3B8;font-size:0.8rem;word-break:break-all;margin-bottom:0.75rem;">{lr["smiles"]}</div>', unsafe_allow_html=True)
            if lr.get("img_b64"):
                st.markdown(
                    f'<div class="mol-img"><img src="data:image/png;base64,{lr["img_b64"]}" width="280"/></div>',
                    unsafe_allow_html=True
                )
            if lr.get("fp_preview"):
                st.markdown(
                    f'<div style="margin-top:0.9rem;color:#94A3B8;font-size:0.72rem;font-weight:500;text-transform:uppercase;letter-spacing:0.1em;">Morgan Fingerprint (first 256 bits)</div>'
                    f'<div class="fp-preview">{lr["fp_preview"]}</div>',
                    unsafe_allow_html=True
                )
        else:
            st.markdown('<div style="color:#475569;font-size:0.9rem;padding:2rem 0;text-align:center;">Add an entry to see the molecular structure and fingerprint preview here.</div>', unsafe_allow_html=True)
        st.markdown('</div>', unsafe_allow_html=True)

# ─── TAB 2: DATASET ────────────────────────────────────────────────────────────
with tab2:
    df = st.session_state.df
    if df.empty:
        st.markdown('<div class="msg-info">Dataset is empty. Add entries in the "Add Entry" tab.</div>', unsafe_allow_html=True)
    else:
        # Display without FP columns and image (too wide)
        display_cols = ["polymer_name", "smiles", "timestamp"] + FP_COLS[:10]
        show_df = df[[c for c in display_cols if c in df.columns]].copy()
        fp_label = " (showing FP_0…FP_9 only)"
        st.markdown(f'<div style="color:#94A3B8;font-size:0.8rem;margin-bottom:0.6rem;">Showing {len(df)} entries — FP columns truncated{fp_label}</div>', unsafe_allow_html=True)
        st.dataframe(show_df, use_container_width=True, height=420)

        # Delete entry
        st.markdown("---")
        st.markdown('<div style="color:#94A3B8;font-size:0.85rem;font-weight:600;margin-bottom:0.5rem;">Remove Entry</div>', unsafe_allow_html=True)
        del_name = st.selectbox("Select entry to delete", options=[""] + list(df["polymer_name"].values), key="del_select")
        if st.button("🗑 Delete Selected", key="btn_delete"):
            if del_name:
                st.session_state.df = df[df["polymer_name"] != del_name].reset_index(drop=True)
                save_dataset(st.session_state.df)
                st.markdown(f'<div class="msg-success">Deleted **{del_name}**.</div>', unsafe_allow_html=True)
                st.rerun()

# ─── TAB 3: EXPORT ─────────────────────────────────────────────────────────────
with tab3:
    df = st.session_state.df
    st.markdown('<div class="panel"><div class="panel-title">Export Dataset</div>', unsafe_allow_html=True)

    if df.empty:
        st.markdown('<div class="msg-info">No data to export yet.</div>', unsafe_allow_html=True)
    else:
        c1, c2 = st.columns(2)
        with c1:
            st.download_button(
                label="⬇ Download as Excel (.xlsx)",
                data=df_to_excel_bytes(df),
                file_name="polymer_dataset.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key="dl_xlsx"
            )
            st.markdown('<div style="color:#475569;font-size:0.78rem;margin-top:0.4rem;">Includes all FP columns (FP_0…FP_2047). Image column excluded.</div>', unsafe_allow_html=True)
        with c2:
            st.download_button(
                label="⬇ Download as CSV",
                data=df_to_csv_bytes(df),
                file_name="polymer_dataset.csv",
                mime="text/csv",
                key="dl_csv"
            )
            st.markdown('<div style="color:#475569;font-size:0.78rem;margin-top:0.4rem;">UTF-8 encoded. Compatible with pandas, Excel, and most ML frameworks.</div>', unsafe_allow_html=True)

    st.markdown('</div>', unsafe_allow_html=True)

    # Schema reference
    st.markdown('<div class="panel"><div class="panel-title">Dataset Schema</div>', unsafe_allow_html=True)
    schema = pd.DataFrame([
        {"Column": "polymer_name", "Type": "string", "Description": "Polymer common name"},
        {"Column": "smiles", "Type": "string", "Description": "Canonical SMILES from PubChem"},
        {"Column": "image_b64", "Type": "string", "Description": "Base64-encoded PNG of molecular structure"},
        {"Column": "timestamp", "Type": "datetime", "Description": "Entry creation timestamp"},
        {"Column": "FP_0 … FP_2047", "Type": "int (0/1)", "Description": "Morgan fingerprint bits (radius=2, 2048-bit)"},
    ])
    st.dataframe(schema, use_container_width=True, hide_index=True)
    st.markdown('</div>', unsafe_allow_html=True)
