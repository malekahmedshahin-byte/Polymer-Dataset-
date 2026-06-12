"""
Polymer Auto Dataset Builder
Author: Abdul Malek
Version: 2.0 — Fixed: PubChem headers, RDKit typing, image renderer, batch

Install:
    pip install streamlit pandas requests rdkit openpyxl Pillow

Run:
    streamlit run polymer_dataset_builder.py
"""

# ── stdlib ─────────────────────────────────────────────────────────────────────
import base64
import io
import os
from datetime import datetime
from typing import Dict, List, Optional, Tuple

# ── third-party ────────────────────────────────────────────────────────────────
import pandas as pd
import requests
import streamlit as st

# ── RDKit  (Python 3.8+ safe — NO union type hints) ───────────────────────────
RDKIT_OK   = False
RDKIT_ERR  = ""
try:
    from rdkit import Chem
    from rdkit.Chem import AllChem, Draw
    RDKIT_OK = True
except ImportError as _e:
    RDKIT_ERR = str(_e)

# ── Constants ──────────────────────────────────────────────────────────────────
DATASET_FILE = "polymer_dataset.xlsx"
FP_BITS      = 2048
FP_COLS      = [f"FP_{i}" for i in range(FP_BITS)]

# PubChem endpoints
_PC_CID    = "https://pubchem.ncbi.nlm.nih.gov/rest/pug/compound/name/{name}/cids/JSON"
_PC_SMILES = "https://pubchem.ncbi.nlm.nih.gov/rest/pug/compound/cid/{cid}/property/CanonicalSMILES/JSON"

# FIXED: PubChem blocks default Python UA → send browser-like UA
_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept": "application/json",
}

# ── Page config ────────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="Polymer Auto Dataset Builder",
    page_icon="🧬",
    layout="wide",
    initial_sidebar_state="collapsed",
)

# ── CSS ────────────────────────────────────────────────────────────────────────
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700&family=JetBrains+Mono:wght@400;500&display=swap');

:root{
  --bg:#0A0F1E;--card:#111827;--inp:#1A2340;
  --acc:#00D4FF;--ok:#10B981;--warn:#F59E0B;--err:#EF4444;
  --t1:#F1F5F9;--t2:#94A3B8;--t3:#475569;--bdr:#1E2D45;
}
html,body,.main,.block-container{background:var(--bg)!important;color:var(--t1)!important;font-family:'Inter',sans-serif!important;}
.block-container{padding:2rem 3rem!important;max-width:1400px!important;}

.hero{background:linear-gradient(135deg,#0A0F1E,#0D1B35,#0A0F1E);
  border:1px solid var(--bdr);border-radius:16px;padding:2.2rem 2.8rem;margin-bottom:1.8rem;
  position:relative;overflow:hidden;}
.hero::before{content:'';position:absolute;inset:0;
  background:radial-gradient(ellipse at 15% 50%,rgba(0,212,255,.07) 0%,transparent 55%),
             radial-gradient(ellipse at 85% 20%,rgba(124,58,237,.06) 0%,transparent 50%);}
.hero-badge{display:inline-block;background:rgba(0,212,255,.1);color:var(--acc);
  border:1px solid rgba(0,212,255,.3);border-radius:20px;
  padding:.22rem .8rem;font-size:.72rem;font-weight:600;letter-spacing:.09em;
  text-transform:uppercase;margin-bottom:.8rem;}
.hero-title{font-size:2rem;font-weight:700;letter-spacing:-.03em;
  background:linear-gradient(135deg,#F1F5F9,#00D4FF);
  -webkit-background-clip:text;-webkit-text-fill-color:transparent;margin:0 0 .35rem;}
.hero-sub{color:var(--t2);font-size:.92rem;margin:0;}

.panel{background:var(--card);border:1px solid var(--bdr);border-radius:12px;padding:1.4rem;margin-bottom:1.2rem;}
.ptitle{font-size:.68rem;font-weight:600;color:var(--acc);letter-spacing:.12em;
  text-transform:uppercase;margin:0 0 1rem;padding-bottom:.65rem;border-bottom:1px solid var(--bdr);}

.stat-grid{display:flex;gap:.9rem;margin-bottom:1.5rem;flex-wrap:wrap;}
.stat-box{flex:1;min-width:110px;background:var(--card);border:1px solid var(--bdr);
  border-radius:10px;padding:1rem 1.1rem;text-align:center;}
.stat-num{font-size:1.75rem;font-weight:700;color:var(--acc);line-height:1;}
.stat-lbl{font-size:.68rem;color:var(--t3);text-transform:uppercase;letter-spacing:.1em;margin-top:.28rem;}

.stTextInput>div>div>input,.stTextArea>div>div>textarea{
  background:var(--inp)!important;color:var(--t1)!important;
  border:1px solid var(--bdr)!important;border-radius:8px!important;
  font-family:'Inter',sans-serif!important;font-size:.9rem!important;}
.stTextInput>div>div>input:focus,.stTextArea>div>div>textarea:focus{
  border-color:var(--acc)!important;box-shadow:0 0 0 2px rgba(0,212,255,.15)!important;}
label{color:var(--t2)!important;font-size:.84rem!important;font-weight:500!important;}

.stButton>button{background:linear-gradient(135deg,var(--acc),#0099CC)!important;
  color:#0A0F1E!important;font-weight:700!important;border:none!important;
  border-radius:8px!important;padding:.58rem 1.5rem!important;font-size:.88rem!important;
  transition:all .2s!important;}
.stButton>button:hover{opacity:.86!important;transform:translateY(-1px)!important;}
.stDownloadButton>button{background:var(--inp)!important;color:var(--acc)!important;
  font-weight:600!important;border:1px solid var(--acc)!important;border-radius:8px!important;}
.stDownloadButton>button:hover{background:rgba(0,212,255,.1)!important;}

.msg-ok  {background:rgba(16,185,129,.1);border:1px solid rgba(16,185,129,.3);
  color:#6EE7B7;border-radius:8px;padding:.8rem 1rem;font-size:.86rem;margin:.45rem 0;}
.msg-warn{background:rgba(245,158,11,.1);border:1px solid rgba(245,158,11,.3);
  color:#FCD34D;border-radius:8px;padding:.8rem 1rem;font-size:.86rem;margin:.45rem 0;}
.msg-err {background:rgba(239,68,68,.1);border:1px solid rgba(239,68,68,.3);
  color:#FCA5A5;border-radius:8px;padding:.8rem 1rem;font-size:.86rem;margin:.45rem 0;}
.msg-info{background:rgba(0,212,255,.08);border:1px solid rgba(0,212,255,.2);
  color:var(--acc);border-radius:8px;padding:.8rem 1rem;font-size:.86rem;margin:.45rem 0;}

.fp-box{font-family:'JetBrains Mono',monospace;font-size:.62rem;color:var(--t3);
  background:var(--inp);border-radius:6px;padding:.45rem .7rem;word-break:break-all;
  border:1px solid var(--bdr);max-height:56px;overflow:hidden;}
.mol-wrap{border:1px solid var(--bdr);border-radius:10px;background:#fff;
  display:inline-block;padding:4px;}

.stTabs [data-baseweb="tab-list"]{background:var(--card)!important;border-radius:10px!important;padding:.28rem!important;}
.stTabs [data-baseweb="tab"]{color:var(--t2)!important;border-radius:7px!important;font-size:.84rem!important;font-weight:500!important;}
.stTabs [aria-selected="true"]{background:var(--inp)!important;color:var(--acc)!important;}

hr{border-color:var(--bdr)!important;margin:1.3rem 0!important;}
::-webkit-scrollbar{width:5px;height:5px;}
::-webkit-scrollbar-track{background:var(--bg);}
::-webkit-scrollbar-thumb{background:var(--bdr);border-radius:3px;}
</style>
""", unsafe_allow_html=True)

# ── Session state ──────────────────────────────────────────────────────────────
if "smiles_cache" not in st.session_state:
    st.session_state.smiles_cache: Dict[str, Optional[str]] = {}
if "df" not in st.session_state:
    st.session_state.df = None          # loaded lazily below
if "last" not in st.session_state:
    st.session_state.last = None

# ── Core functions ─────────────────────────────────────────────────────────────

def pubchem_get_smiles(name: str) -> Tuple[Optional[str], str]:
    """
    Returns (smiles_or_None, error_message).
    FIXED: sends browser User-Agent; returns descriptive error string.
    """
    key = name.strip().lower()
    if key in st.session_state.smiles_cache:
        cached = st.session_state.smiles_cache[key]
        return (cached, "") if cached else (None, f"'{name}' not found (cached)")

    try:
        url1 = _PC_CID.format(name=requests.utils.quote(name.strip()))
        r1 = requests.get(url1, headers=_HEADERS, timeout=12)
        if r1.status_code == 404:
            st.session_state.smiles_cache[key] = None
            return None, f"'{name}' not found on PubChem (404)"
        if r1.status_code != 200:
            return None, f"PubChem CID lookup failed (HTTP {r1.status_code})"

        data1 = r1.json()
        cids = data1.get("IdentifierList", {}).get("CID", [])
        if not cids:
            st.session_state.smiles_cache[key] = None
            return None, f"No CID found for '{name}'"

        url2 = _PC_SMILES.format(cid=cids[0])
        r2 = requests.get(url2, headers=_HEADERS, timeout=12)
        if r2.status_code != 200:
            return None, f"PubChem SMILES lookup failed (HTTP {r2.status_code})"

        smiles = r2.json()["PropertyTable"]["Properties"][0]["CanonicalSMILES"]
        st.session_state.smiles_cache[key] = smiles
        return smiles, ""

    except requests.exceptions.ConnectionError:
        return None, "Network error — check internet connection"
    except requests.exceptions.Timeout:
        return None, "PubChem request timed out — try again"
    except Exception as exc:
        return None, f"Unexpected error: {exc}"


def compute_fingerprint(smiles: str) -> Optional[List[int]]:
    """Morgan fingerprint, 2048-bit. Returns None if RDKit unavailable."""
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


def mol_to_b64_png(smiles: str, size: int = 280) -> str:
    """
    FIXED: direct RDKit PNG — no cairosvg dependency.
    Returns base64 string or empty string on failure.
    """
    if not RDKIT_OK:
        return ""
    try:
        mol = Chem.MolFromSmiles(smiles)
        if mol is None:
            return ""
        img = Draw.MolToImage(mol, size=(size, size))
        buf = io.BytesIO()
        img.save(buf, format="PNG")
        return base64.b64encode(buf.getvalue()).decode("utf-8")
    except Exception:
        return ""


def load_dataset() -> pd.DataFrame:
    base_cols = ["polymer_name", "smiles", "image_b64", "timestamp"]
    all_cols  = base_cols + FP_COLS
    if os.path.exists(DATASET_FILE):
        try:
            df = pd.read_excel(DATASET_FILE, engine="openpyxl")
            for c in FP_COLS:
                if c not in df.columns:
                    df[c] = None
            return df
        except Exception:
            pass
    return pd.DataFrame(columns=all_cols)


def save_dataset(df: pd.DataFrame) -> None:
    df.to_excel(DATASET_FILE, index=False, engine="openpyxl")


def build_row(name: str, smiles: str, fp: Optional[List[int]]) -> dict:
    row: dict = {
        "polymer_name": name.strip(),
        "smiles":       smiles,
        "image_b64":    mol_to_b64_png(smiles),
        "timestamp":    datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }
    for i in range(FP_BITS):
        row[f"FP_{i}"] = fp[i] if fp else None
    return row


def add_entry(
    name: str,
    manual_smiles: str,
    df: pd.DataFrame,
    overwrite: bool = False,
) -> Tuple[pd.DataFrame, str, str]:
    """
    Returns (updated_df, message, level)
    level: 'ok' | 'warn' | 'err'
    """
    name = name.strip()
    if not name:
        return df, "Empty name — skipped.", "warn"

    # Duplicate check
    is_dup = (not df.empty) and (name.lower() in df["polymer_name"].str.lower().values)
    if is_dup and not overwrite:
        return df, f"**{name}** already in dataset. Enable 'Overwrite' to replace it.", "warn"
    if is_dup and overwrite:
        df = df[df["polymer_name"].str.lower() != name.lower()].copy()

    # Resolve SMILES
    if manual_smiles.strip():
        smiles, err = manual_smiles.strip(), ""
    else:
        smiles, err = pubchem_get_smiles(name)

    if not smiles:
        return df, f"**{name}**: {err}  →  Enter SMILES manually.", "err"

    # Fingerprint
    fp = compute_fingerprint(smiles)
    if not RDKIT_OK:
        return df, f"**{name}**: RDKit not installed — `pip install rdkit`", "err"
    if fp is None:
        return df, f"**{name}**: RDKit could not parse SMILES: `{smiles[:60]}`", "err"

    row    = build_row(name, smiles, fp)
    new_df = pd.concat([df, pd.DataFrame([row])], ignore_index=True)
    save_dataset(new_df)

    preview = smiles if len(smiles) <= 55 else smiles[:55] + "…"
    return new_df, f"**{name}** added ✓  SMILES: `{preview}`", "ok"


def batch_add(
    raw: str,
    df: pd.DataFrame,
) -> Tuple[pd.DataFrame, List[Tuple[str, str, str]]]:
    names   = [n.strip() for n in raw.replace("\n", ",").split(",") if n.strip()]
    results = []
    for name in names:
        df, msg, lvl = add_entry(name, "", df, overwrite=False)
        results.append((name, msg, lvl))
    return df, results


def to_excel_bytes(df: pd.DataFrame) -> bytes:
    out = df.drop(columns=["image_b64"], errors="ignore")
    buf = io.BytesIO()
    out.to_excel(buf, index=False, engine="openpyxl")
    return buf.getvalue()


def to_csv_bytes(df: pd.DataFrame) -> bytes:
    out = df.drop(columns=["image_b64"], errors="ignore")
    return out.to_csv(index=False).encode("utf-8")


# ── Load dataset ───────────────────────────────────────────────────────────────
if st.session_state.df is None:
    st.session_state.df = load_dataset()

df = st.session_state.df

# ── HERO ───────────────────────────────────────────────────────────────────────
st.markdown("""
<div class="hero">
  <div class="hero-badge">Cheminformatics · RDKit · PubChem REST API</div>
  <h1 class="hero-title">Polymer Auto Dataset Builder</h1>
  <p class="hero-sub">
    Enter a polymer name → auto-fetch SMILES from PubChem → compute 2048-bit Morgan fingerprint → persist to Excel
  </p>
</div>
""", unsafe_allow_html=True)

# ── Stats ──────────────────────────────────────────────────────────────────────
n_total  = len(df)
n_smiles = int(df["smiles"].notna().sum())              if not df.empty else 0
n_fp     = int(df[FP_COLS[0]].notna().sum())            if (not df.empty and FP_COLS[0] in df.columns) else 0
rdkit_icon = "✓" if RDKIT_OK else "✗"

st.markdown(f"""
<div class="stat-grid">
  <div class="stat-box"><div class="stat-num">{n_total}</div><div class="stat-lbl">Entries</div></div>
  <div class="stat-box"><div class="stat-num">{n_smiles}</div><div class="stat-lbl">SMILES</div></div>
  <div class="stat-box"><div class="stat-num">{n_fp}</div><div class="stat-lbl">Fingerprints</div></div>
  <div class="stat-box"><div class="stat-num">2048</div><div class="stat-lbl">FP Bits</div></div>
  <div class="stat-box"><div class="stat-num">{rdkit_icon}</div><div class="stat-lbl">RDKit</div></div>
</div>
""", unsafe_allow_html=True)

if not RDKIT_OK:
    st.markdown(
        f'<div class="msg-err">⚠ RDKit not found ({RDKIT_ERR}). '
        'Install: <code>pip install rdkit</code> — or via conda: '
        '<code>conda install -c conda-forge rdkit</code></div>',
        unsafe_allow_html=True,
    )

# ── Tabs ───────────────────────────────────────────────────────────────────────
tab1, tab2, tab3 = st.tabs(["➕  Add Entry", "📋  Dataset", "📥  Export"])

# ─────────────────────────────────────────────────────────────────────────────
# TAB 1 — Add Entry
# ─────────────────────────────────────────────────────────────────────────────
with tab1:
    col_l, col_r = st.columns([1, 1], gap="large")

    # ── Left: inputs ──────────────────────────────────────────────────────────
    with col_l:

        # Single entry
        st.markdown('<div class="panel"><div class="ptitle">Single Entry</div>', unsafe_allow_html=True)
        poly_name     = st.text_input("Polymer Name", placeholder="e.g. polystyrene", key="s_name")
        man_smiles    = st.text_input("Manual SMILES (leave blank to auto-fetch)", placeholder="e.g. CCO", key="s_smiles")
        overwrite_chk = st.checkbox("Overwrite if duplicate", value=False, key="s_overwrite")

        if st.button("⚡ Generate & Add", key="btn_single"):
            if not poly_name.strip():
                st.markdown('<div class="msg-warn">Enter a polymer name first.</div>', unsafe_allow_html=True)
            else:
                with st.spinner("Fetching SMILES and computing fingerprint…"):
                    new_df, msg, lvl = add_entry(
                        poly_name, man_smiles, st.session_state.df, overwrite=overwrite_chk
                    )
                    st.session_state.df = new_df
                    df = new_df

                    # Store preview
                    if lvl == "ok":
                        mask = new_df["polymer_name"].str.lower() == poly_name.strip().lower()
                        if mask.any():
                            r = new_df[mask].iloc[-1]
                            fp_str = "".join(
                                str(int(r.get(f"FP_{i}", 0) or 0)) for i in range(min(200, FP_BITS))
                            )
                            st.session_state.last = {
                                "name":   r["polymer_name"],
                                "smiles": r["smiles"],
                                "img":    r.get("image_b64", ""),
                                "fp":     fp_str,
                            }

                    cls = {"ok": "msg-ok", "warn": "msg-warn", "err": "msg-err"}.get(lvl, "msg-info")
                    st.markdown(f'<div class="{cls}">{msg}</div>', unsafe_allow_html=True)

        st.markdown('</div>', unsafe_allow_html=True)

        # Batch entry
        st.markdown('<div class="panel"><div class="ptitle">Batch Input</div>', unsafe_allow_html=True)
        batch_raw = st.text_area(
            "Polymer names (comma-separated or one per line)",
            placeholder="polypropylene, polyethylene, nylon-6, polyvinyl chloride",
            height=100, key="b_raw",
        )

        if st.button("🔄 Run Batch", key="btn_batch"):
            if not batch_raw.strip():
                st.markdown('<div class="msg-warn">Enter at least one polymer name.</div>', unsafe_allow_html=True)
            else:
                prog = st.progress(0, text="Starting…")
                names_list = [n.strip() for n in batch_raw.replace("\n", ",").split(",") if n.strip()]
                working_df = st.session_state.df.copy()
                results    = []

                for idx, name in enumerate(names_list):
                    prog.progress((idx + 1) / len(names_list), text=f"Processing {name}…")
                    working_df, msg, lvl = add_entry(name, "", working_df, overwrite=False)
                    results.append((name, msg, lvl))

                st.session_state.df = working_df
                df = working_df
                prog.empty()

                for _, msg, lvl in results:
                    cls = {"ok": "msg-ok", "warn": "msg-warn", "err": "msg-err"}.get(lvl, "msg-info")
                    st.markdown(f'<div class="{cls}">{msg}</div>', unsafe_allow_html=True)

        st.markdown('</div>', unsafe_allow_html=True)

    # ── Right: preview ────────────────────────────────────────────────────────
    with col_r:
        st.markdown('<div class="panel"><div class="ptitle">Result Preview</div>', unsafe_allow_html=True)
        lr = st.session_state.last
        if lr:
            st.markdown(f'<div style="font-weight:600;font-size:1.05rem;margin-bottom:.4rem;">{lr["name"]}</div>', unsafe_allow_html=True)
            st.markdown(f'<div style="color:#94A3B8;font-size:.78rem;word-break:break-all;margin-bottom:.9rem;">{lr["smiles"]}</div>', unsafe_allow_html=True)
            if lr.get("img"):
                st.markdown(
                    f'<div class="mol-wrap"><img src="data:image/png;base64,{lr["img"]}" width="270"/></div>',
                    unsafe_allow_html=True,
                )
            if lr.get("fp"):
                st.markdown(
                    '<div style="margin-top:.85rem;color:#94A3B8;font-size:.7rem;font-weight:600;'
                    'text-transform:uppercase;letter-spacing:.1em;">Morgan FP — first 200 bits</div>'
                    f'<div class="fp-box">{lr["fp"]}</div>',
                    unsafe_allow_html=True,
                )
        else:
            st.markdown(
                '<div style="color:#475569;font-size:.88rem;padding:2.5rem 0;text-align:center;">'
                'Molecular structure and fingerprint preview will appear here after adding an entry.'
                '</div>',
                unsafe_allow_html=True,
            )
        st.markdown('</div>', unsafe_allow_html=True)


# ─────────────────────────────────────────────────────────────────────────────
# TAB 2 — Dataset
# ─────────────────────────────────────────────────────────────────────────────
with tab2:
    df = st.session_state.df
    if df.empty:
        st.markdown('<div class="msg-info">Dataset is empty — add entries in the "Add Entry" tab.</div>', unsafe_allow_html=True)
    else:
        show_cols = ["polymer_name", "smiles", "timestamp"] + FP_COLS[:10]
        show_df   = df[[c for c in show_cols if c in df.columns]]
        st.markdown(
            f'<div style="color:#94A3B8;font-size:.78rem;margin-bottom:.5rem;">'
            f'{len(df)} entries · FP columns truncated to FP_0…FP_9 for display</div>',
            unsafe_allow_html=True,
        )
        st.dataframe(show_df, use_container_width=True, height=420)

        st.markdown("---")
        st.markdown('<div style="color:#94A3B8;font-size:.84rem;font-weight:600;margin-bottom:.5rem;">Remove Entry</div>', unsafe_allow_html=True)
        options  = [""] + list(df["polymer_name"].values)
        del_name = st.selectbox("Select entry to delete", options=options, key="del_sel")
        if st.button("🗑 Delete", key="btn_del"):
            if del_name:
                st.session_state.df = df[df["polymer_name"] != del_name].reset_index(drop=True)
                save_dataset(st.session_state.df)
                st.markdown(f'<div class="msg-ok">Deleted <b>{del_name}</b>.</div>', unsafe_allow_html=True)
                st.rerun()


# ─────────────────────────────────────────────────────────────────────────────
# TAB 3 — Export
# ─────────────────────────────────────────────────────────────────────────────
with tab3:
    df = st.session_state.df
    st.markdown('<div class="panel"><div class="ptitle">Export Dataset</div>', unsafe_allow_html=True)

    if df.empty:
        st.markdown('<div class="msg-info">No data to export yet.</div>', unsafe_allow_html=True)
    else:
        c1, c2 = st.columns(2)
        with c1:
            st.download_button(
                label="⬇ Download Excel (.xlsx)",
                data=to_excel_bytes(df),
                file_name="polymer_dataset.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
            st.markdown('<div style="color:#475569;font-size:.76rem;margin-top:.35rem;">All FP_0…FP_2047 columns included. Image column excluded.</div>', unsafe_allow_html=True)
        with c2:
            st.download_button(
                label="⬇ Download CSV",
                data=to_csv_bytes(df),
                file_name="polymer_dataset.csv",
                mime="text/csv",
            )
            st.markdown('<div style="color:#475569;font-size:.76rem;margin-top:.35rem;">UTF-8 · compatible with pandas, scikit-learn, Excel.</div>', unsafe_allow_html=True)
    st.markdown('</div>', unsafe_allow_html=True)

    # Schema
    st.markdown('<div class="panel"><div class="ptitle">Column Schema</div>', unsafe_allow_html=True)
    schema_df = pd.DataFrame([
        {"Column": "polymer_name",    "Type": "str",      "Description": "Polymer common name"},
        {"Column": "smiles",          "Type": "str",      "Description": "Canonical SMILES (PubChem)"},
        {"Column": "image_b64",       "Type": "str",      "Description": "Base64 PNG of molecular structure"},
        {"Column": "timestamp",       "Type": "datetime", "Description": "Entry creation time"},
        {"Column": "FP_0 … FP_2047", "Type": "int 0/1",  "Description": "Morgan fingerprint bits (radius=2)"},
    ])
    st.dataframe(schema_df, use_container_width=True, hide_index=True)
    st.markdown('</div>', unsafe_allow_html=True)
