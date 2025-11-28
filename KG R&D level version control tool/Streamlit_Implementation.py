# Streamlit_Implementation.py
import streamlit as st
import pandas as pd
import re
import traceback

st.set_page_config(page_title="Parts Lookup", layout="wide", initial_sidebar_state="collapsed")

# -------------------------
# Import backend modules (defensive)
# -------------------------
backend_import_error = None
auth_import_error = None

try:
    from Backend_Sharepoint import get_all_backend_workbooks
except Exception:
    backend_import_error = traceback.format_exc()
    get_all_backend_workbooks = None

try:
    import Login_Access_Control as auth
except Exception:
    auth_import_error = traceback.format_exc()
    auth = None

if backend_import_error:
    st.error("Error importing Backend_Sharepoint")
    st.code(backend_import_error)

if auth_import_error:
    st.error("Error importing Login_Access_Control")
    st.code(auth_import_error)

if backend_import_error or auth_import_error:
    st.stop()

# -------------------------
# Dark theme + original "previous" styling (primary green gradient)
# -------------------------
PRIMARY = "#188D63"
ACCENT = "#0C6B45"
BG_DARK = "#071814"   # deep green/teal black
CARD_DARK = "#0b2f26"
TEXT_LIGHT = "#E8F6F0"

st.markdown(
    f"""
    <style>
    /* App background + text */
    .stApp, .main, .block-container {{
        background: {BG_DARK} !important;
        color: {TEXT_LIGHT} !important;
    }}

    /* Centered login card (dark) */
    .login-card {{
      background: {CARD_DARK};
      padding: 18px;
      border-radius: 10px;
      box-shadow: 0 4px 18px rgba(0,0,0,0.6);
      max-width: 480px;
      margin: 16px auto;
      color: {TEXT_LIGHT};
    }}
    .login-title {{
      font-size: 18px;
      margin-bottom: 8px;
      color: {PRIMARY};
      font-weight: 600;
    }}

    /* Compact text inputs: dark background, light text */
    div.stTextInput>div>div>input, div.stTextInput>div>input {{
      padding: 8px 10px !important;
      height: 34px !important;
      font-size: 14px !important;
      border-radius: 8px !important;
      background: #08221a !important;
      color: {TEXT_LIGHT} !important;
      border: 1px solid rgba(255,255,255,0.06) !important;
    }}
    div.stTextInput>div>div>input:focus, div.stTextInput>div>input:focus {{
      outline: none !important;
      box-shadow: 0 0 0 4px rgba(24,141,99,0.12) !important;
      border-color: {PRIMARY} !important;
    }}

    /* Buttons: green gradient like previous version */
    .stButton>button, div.stButton>button {{
      background: linear-gradient(90deg, {PRIMARY}, {ACCENT}) !important;
      color: white !important;
      border: none !important;
      padding: 8px 14px !important;
      height: 36px !important;
      font-size: 14px !important;
      border-radius: 8px !important;
      box-shadow: 0 6px 20px rgba(12,107,69,0.18) !important;
    }}
    .stButton>button:hover, div.stButton>button:hover {{
      transform: translateY(-1px);
      filter: brightness(1.03);
    }}
    .stButton>button:focus, div.stButton>button:focus {{
      outline: none !important;
      box-shadow: 0 0 0 5px rgba(24,141,99,0.12) !important;
    }}

    /* Make download button match (download buttons use separate class) */
    .stDownloadButton>button {{
      background: linear-gradient(90deg, {PRIMARY}, {ACCENT}) !important;
      color: white !important;
      border: none !important;
      box-shadow: 0 6px 20px rgba(12,107,69,0.18) !important;
      padding: 8px 12px !important;
      border-radius: 8px !important;
    }}

    /* Table header style to match dark theme */
    .stDataFrame thead th {{
        background: rgba(12,107,69,0.12) !important;
        color: {TEXT_LIGHT} !important;
    }}

    /* Small screens responsive */
    @media (max-width: 600px) {{
      .login-card {{ margin: 10px; padding: 12px; }}
      .stButton>button {{ width: 100% !important; box-sizing: border-box; }}
    }}
    </style>
    """,
    unsafe_allow_html=True,
)

# -------------------------
# Helpers: sheet->model handling + search (keeps prior modifications)
# -------------------------
def infer_make_model_from_filename(filename: str):
    base = filename.rsplit(".", 1)[0]
    tokens = re.split(r"[^A-Za-z0-9]+", base)
    tokens = [t for t in tokens if t]
    make = tokens[0] if len(tokens) >= 1 else ""
    model = tokens[1] if len(tokens) >= 2 else ""
    return make, model


def search_partcode_in_workbooks(workbooks: dict, partcode: str) -> pd.DataFrame:
    """
    Search all workbooks, return combined DataFrame with 'model' column
    (derived from sheet name). Remove source_file/inferred_* cols.
    """
    matches = []
    q = str(partcode).lower().strip()

    for fname, sheets in (workbooks or {}).items():
        for sheetname, df in (sheets or {}).items():
            if df is None or df.empty:
                continue

            mask_any = pd.Series(False, index=df.index)
            for col in df.columns:
                try:
                    s = df[col].astype(str).str.lower()
                    mask_col = s.str.contains(q, na=False)
                except Exception:
                    mask_col = pd.Series(False, index=df.index)
                mask_any |= mask_col

            if mask_any.any():
                found = df.loc[mask_any].copy()
                # keep sheet name for later rename to model
                found["sheet"] = sheetname
                matches.append(found)

    combined = pd.concat(matches, ignore_index=True) if matches else pd.DataFrame()
    if combined.empty:
        return combined

    # Rename sheet -> model
    if "sheet" in combined.columns:
        combined = combined.rename(columns={"sheet": "model"})

    # Remove any unwanted columns if present
    for col in ("source_file", "inferred_make", "inferred_model"):
        if col in combined.columns:
            combined = combined.drop(columns=[col])

    # Reorder: place model after serial-like column
    cols = list(combined.columns)
    serial_idx = None
    for i, c in enumerate(cols):
        lc = str(c).lower()
        if "serial" in lc or lc in ("sno", "sr_no", "srno", "sr") or "serial number" in lc:
            serial_idx = i
            break

    if "model" in cols:
        cols.remove("model")
        if serial_idx is not None:
            insert_at = serial_idx + 1
            if insert_at > len(cols):
                insert_at = len(cols)
            cols.insert(insert_at, "model")
        else:
            cols.insert(0, "model")

    # ensure final columns exist
    cols = [c for c in cols if c in combined.columns]
    combined = combined.loc[:, cols]

    return combined


# -------------------------
# Session state (login)
# -------------------------
if "logged_in" not in st.session_state:
    st.session_state.logged_in = False
if "username" not in st.session_state:
    st.session_state.username = None

# -------------------------
# Login UI (restored previous dark look)
# -------------------------
def show_login():
    st.markdown('<div class="login-card">', unsafe_allow_html=True)
    st.markdown('<div class="login-title">🔒 Sign in to Parts Lookup</div>', unsafe_allow_html=True)

    with st.form("login"):
        user = st.text_input("Username", placeholder="username")
        pwd = st.text_input("Password", type="password", placeholder="password")
        cols = st.columns([1, 1])
        submit = cols[0].form_submit_button("Sign In")
        reset = cols[1].form_submit_button("Reset")

        if reset:
            st.session_state.pop("logged_in", None)
            st.session_state.pop("username", None)
            st.rerun()

        if submit:
            try:
                users_df = auth.load_users_local()
                res = auth.authenticate(user, pwd, users_df)
                if res["success"]:
                    st.session_state.logged_in = True
                    st.session_state.username = user
                    st.rerun()
                else:
                    st.error(res["message"])
            except Exception as e:
                st.error(f"Login failed: {e}")

    st.markdown("</div>", unsafe_allow_html=True)


# -------------------------
# Main app behavior
# -------------------------
if not st.session_state.logged_in:
    show_login()
    st.stop()

st.success(f"Logged in as {st.session_state.username}")
if st.button("Sign Out"):
    st.session_state.logged_in = False
    st.session_state.username = None
    st.rerun()

# Load workbooks (defensive)
with st.spinner("Loading backend Excel files..."):
    try:
        workbooks = get_all_backend_workbooks()
    except Exception as e:
        st.error(f"Failed to load workbooks: {e}")
        workbooks = {}

st.header("🔍 Part Search")
query = st.text_input("Enter part code:")

if st.button("Search"):
    if not query:
        st.warning("Enter something to search")
    else:
        df = search_partcode_in_workbooks(workbooks, query)
        if df.empty:
            st.info("No matches found")
        else:
            st.success(f"Found {len(df)} matches")
            st.dataframe(df)
            csv = df.to_csv(index=False).encode("utf-8")
            st.download_button("Download CSV", csv, "results.csv", "text/csv")
