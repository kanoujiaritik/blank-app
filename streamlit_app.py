from io import BytesIO
import json
from pathlib import Path
import re
import warnings

from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
import pandas as pd
import streamlit as st

warnings.filterwarnings("ignore")

# ─────────────────────────────────────────────
# CONFIG & PATHS
# ─────────────────────────────────────────────
APP_DIR = Path(__file__).resolve().parent
CRITERIA_FILE = APP_DIR / "filter_criteria.json"
LOGO_PATH = Path(r"C:\Users\kari01\Pictures\sms logo.png")

# Optional: set a default network/local master workbook path so users don't even have to upload
DEFAULT_WORKBOOK_PATH = r""  # e.g. r"\\server\share\Reference_List.xlsx"

CONTINENTS = {
    "Africa": ["Algeria", "Egypt", "South Africa", "Zimbabwe"],
    "America": [
        "Canada", "Chile", "Mexico", "Trinidad",
        "USA", "Venezuela", "Argentina", "Brasil",
    ],
    "Asia": [
        "Korea", "Malaysia", "North Korea", "PR China", "Taiwan",
        "Thailand", "Turkey", "India", "Indonesia", "Iran", "Japan",
    ],
    "Europe": [
        "Germany", "Great Britain", "GUS", "Italy", "Luxembourg", "Netherland",
        "Norway", "Poland", "Portugal", "Russia", "Ukraine", "Romania",
        "Serbia", "Slovakia", "Slovenia", "Spain", "Austria", "Belarus",
        "Belgium", "Bosnia Herzegovina", "Bulgaria", "Czech Republic",
        "Denmark", "France", "Finland", "Sweden", "Switzerland",
    ],
    "Oceania": ["Australia", "New Zealand"],
}

st.set_page_config(
    page_title="SMS group | Reference List Filter",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ─────────────────────────────────────────────
# SMS GROUP BRAND STYLING
# ─────────────────────────────────────────────
st.markdown(
    """
    <style>
      .stApp { background-color: #EAEFF4; color: #0d0c0c; }
      section[data-testid="stSidebar"] { background-color: #E1E8EF; }
      .sms-header {
        background-color: #E1E8EF;
        padding: 14px 20px;
        border-radius: 10px;
        border: 1px solid #C9D4DF;
        margin-bottom: 16px;
        display: flex;
        justify-content: space-between;
        align-items: center;
      }
      .sms-title {
        color: #0D3F66;
        font-size: 20px;
        font-weight: 700;
        margin: 0;
      }
      div.stButton > button[kind="primary"] {
        background-color: #0D3F66;
        border-color: #0D3F66;
        color: #FFFFFF;
        font-weight: 700;
      }
      div.stButton > button[kind="primary"]:hover {
        background-color: #15588E;
        border-color: #15588E;
      }
    </style>
    """,
    unsafe_allow_html=True,
)


# ─────────────────────────────────────────────
# SAVED CRITERIA HELPERS
# ─────────────────────────────────────────────
def load_saved_criteria():
    if CRITERIA_FILE.exists():
        try:
            return json.loads(CRITERIA_FILE.read_text(encoding="utf-8"))
        except Exception:
            pass
    return []


def save_to_file(criteria_list):
    APP_DIR.mkdir(parents=True, exist_ok=True)
    CRITERIA_FILE.write_text(json.dumps(criteria_list, indent=4), encoding="utf-8")


# ─────────────────────────────────────────────
# EXCEL LOADING & COLUMN LOOKUP
# ─────────────────────────────────────────────
def make_unique_columns(cols):
    seen = {}
    unique = []
    for c in cols:
        name = str(c).strip().replace("\n", " ")
        if "Unnamed" in name:
            name = ""
        if name in seen:
            seen[name] += 1
            unique.append(f"{name} ({seen[name]})" if name else f"Column ({seen[name]})")
        else:
            seen[name] = 1
            unique.append(name)
    return unique


def find_column_in_df(df, keywords):
    if df is None or df.empty:
        return None
    if isinstance(keywords, str):
        keywords = [keywords]

    # 1. Exact match priority
    for kw in keywords:
        for c in df.columns:
            if c and kw.lower() == str(c).strip().lower():
                return c

    # 2. Substring match
    for kw in keywords:
        for c in df.columns:
            if c and kw.lower() in str(c).strip().lower():
                return c
    return None


@st.cache_data(show_spinner="Reading Master List...")
def load_excel_bytes(file_bytes: bytes):
    bio = BytesIO(file_bytes)
    sheet_name = "Master List"
    try:
        df_sample = pd.read_excel(bio, sheet_name=sheet_name, header=None, nrows=50)
    except Exception:
        sheet_name = 0
        bio.seek(0)
        df_sample = pd.read_excel(bio, sheet_name=sheet_name, header=None, nrows=50)

    header_row_idx = 0
    max_score = -1
    for i, row in df_sample.iterrows():
        str_count = 0
        for val in row.dropna():
            if isinstance(val, str):
                s = val.strip()
                if not s.replace(".", "", 1).replace("-", "", 1).isdigit():
                    str_count += 1
        if str_count > max_score:
            max_score = str_count
            header_row_idx = i

    bio.seek(0)
    df = pd.read_excel(bio, sheet_name=sheet_name, header=header_row_idx)
    df.columns = make_unique_columns(df.columns)
    return df, header_row_idx + 1


def get_dropdown_options(df):
    def safe_unique_list(keywords):
        col = find_column_in_df(df, keywords)
        if col:
            vals = df[col].dropna().astype(str).str.strip().unique().tolist()
            return sorted([v for v in vals if v and v.lower() != "nan"])
        return []

    products = [""] + safe_unique_list(["product"])
    constructions = [""] + safe_unique_list(
        ["construction type", "construction", "modernization", "revamp"]
    )

    fac_defaults = ["VTD", "VOD", "LF", "RH", "EAF", "BOF"]
    fac_col = find_column_in_df(df, ["facility type", "facility", "furnace"])
    fac_options = set()
    if fac_col:
        for val in df[fac_col].dropna().astype(str).unique():
            val_str = val.strip()
            if val_str and val_str.lower() != "nan":
                fac_options.add(val_str)
                for d in fac_defaults:
                    if re.search(r"\b" + re.escape(d) + r"\b", val_str, re.IGNORECASE):
                        fac_options.add(d)

    facilities = [""] + sorted(fac_options)
    return facilities, products, constructions


# ─────────────────────────────────────────────
# FILTERING LOGIC
# ─────────────────────────────────────────────
def get_filtered_df(df_global, state):
    if df_global is None or df_global.empty:
        return pd.DataFrame()

    df = df_global.copy()

    # Country Filter
    selected_countries = [x.strip().lower() for x in state["countries"] if x.strip()]
    if selected_countries:
        col_country = find_column_in_df(df, ["country", "land"])
        if col_country:
            df = df[
                df[col_country].astype(str).str.strip().str.lower().isin(selected_countries)
            ]

    # Year Range
    y1, y2 = state["year_from"].strip(), state["year_to"].strip()
    if y1 or y2:
        col_year = find_column_in_df(df, ["year", "jahr", "contract", "date"])
        if col_year:
            if y1:
                try:
                    s_num = pd.to_numeric(df[col_year], errors="coerce")
                    df = df[s_num >= float(y1)]
                except ValueError:
                    pass
            if y2:
                try:
                    s_num = pd.to_numeric(df[col_year], errors="coerce")
                    df = df[s_num <= float(y2)]
                except ValueError:
                    pass

    # Tons Range
    s1, s2 = state["tons_from"].strip(), state["tons_to"].strip()
    if s1 or s2:
        col_ton = find_column_in_df(
            df, ["ton", "size", "größe", "capacity", "cap", "t/h", "t/a"]
        )
        if col_ton:
            if s1:
                try:
                    s_num = pd.to_numeric(df[col_ton], errors="coerce")
                    df = df[s_num >= float(s1)]
                except ValueError:
                    pass
            if s2:
                try:
                    s_num = pd.to_numeric(df[col_ton], errors="coerce")
                    df = df[s_num <= float(s2)]
                except ValueError:
                    pass

    # Keyword Filters
    text_filters = [
        (state["facility_type"], ["facility type", "facility", "furnace"]),
        (state["product"], ["product"]),
        (
            state["new_mod"],
            ["construction type", "construction", "modernization", "revamp"],
        ),
    ]
    for val, keywords in text_filters:
        val = val.strip()
        if val:
            col = find_column_in_df(df, keywords)
            if col:
                df = df[df[col].astype(str).str.contains(val, case=False, na=False)]

    # Custom Dynamic Filters
    for cf in state["custom_filters"]:
        c_name = cf["col"].strip()
        op = cf["op"].strip()
        val = cf["val"].strip()
        if c_name and c_name in df.columns and val:
            try:
                col_series = df[c_name].astype(str)
                if op == "Equals":
                    df = df[col_series.str.strip().str.lower() == val.lower()]
                elif op == "Not Equals":
                    df = df[col_series.str.strip().str.lower() != val.lower()]
                elif op == "Contains":
                    df = df[col_series.str.contains(val, case=False, na=False)]
                elif op == "Starts With":
                    df = df[col_series.str.lower().str.startswith(val.lower())]
                elif op in [">", "<", ">=", "<="]:
                    num_series = pd.to_numeric(df[c_name], errors="coerce")
                    val_num = float(val)
                    if op == ">":
                        df = df[num_series > val_num]
                    elif op == "<":
                        df = df[num_series < val_num]
                    elif op == ">=":
                        df = df[num_series >= val_num]
                    elif op == "<=":
                        df = df[num_series <= val_num]
            except Exception:
                pass

    return df


# ─────────────────────────────────────────────
# EXCEL EXPORT GENERATOR
# ─────────────────────────────────────────────
def build_styled_excel_bytes(df: pd.DataFrame, original_bytes: bytes | None = None) -> bytes:
    df_export = df.iloc[:, : min(26, len(df.columns))].copy()
    out = BytesIO()

    if original_bytes:
        out.write(original_bytes)
        out.seek(0)
        writer_kwargs = {"engine": "openpyxl", "mode": "a", "if_sheet_exists": "replace"}
    else:
        writer_kwargs = {"engine": "openpyxl", "mode": "w"}

    with pd.ExcelWriter(out, **writer_kwargs) as writer:
        df_export.to_excel(writer, sheet_name="Filtered Data", index=False)
        ws = writer.sheets["Filtered Data"]

        header_fill = PatternFill("solid", fgColor="0C63B4")
        alt_fill = PatternFill("solid", fgColor="F2F5F8")
        white_fill = PatternFill("solid", fgColor="FFFFFF")
        border_side = Side(style="thin", color="A0A0A0")
        thin_border = Border(
            left=border_side, right=border_side, top=border_side, bottom=border_side
        )

        for cell in ws[1]:
            if cell.value and ("Unnamed" in str(cell.value) or str(cell.value).startswith("Column (")):
                cell.value = ""
            cell.fill = header_fill
            cell.font = Font(bold=True, size=10, color="FFFFFF")
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = thin_border

        for i, row in enumerate(ws.iter_rows(min_row=2), start=2):
            fill = alt_fill if i % 2 == 0 else white_fill
            for cell in row:
                cell.fill = fill
                cell.font = Font(size=10)
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.border = thin_border

        for col in ws.columns:
            max_len = 0
            for cell in col:
                try:
                    if cell.value:
                        max_len = max(max_len, len(str(cell.value)))
                except Exception:
                    pass
            ws.column_dimensions[col[0].column_letter].width = min(max_len + 3, 30)

    return out.getvalue()


# ─────────────────────────────────────────────
# SESSION STATE INITIALIZATION
# ─────────────────────────────────────────────
defaults = {
    "facility_type": "",
    "countries": [],
    "year_from": "",
    "year_to": "",
    "tons_from": "",
    "tons_to": "",
    "product": "",
    "new_mod": "",
    "custom_filters": [{"col": "", "op": "Contains", "val": ""}],
}
for k, v in defaults.items():
    if k not in st.session_state:
        st.session_state[k] = v


def clear_all_filters():
    st.session_state["facility_type"] = ""
    st.session_state["countries"] = []
    st.session_state["year_from"] = ""
    st.session_state["year_to"] = ""
    st.session_state["tons_from"] = ""
    st.session_state["tons_to"] = ""
    st.session_state["product"] = ""
    st.session_state["new_mod"] = ""
    st.session_state["custom_filters"] = [{"col": "", "op": "Contains", "val": ""}]


# ─────────────────────────────────────────────
# HEADER BAR
# ─────────────────────────────────────────────
h_col1, h_col2 = st.columns([4, 1])
with h_col1:
    st.markdown(
        '<div class="sms-header"><span class="sms-title">SMS group — REFERENCE LIST FILTER</span></div>',
        unsafe_allow_html=True,
    )
with h_col2:
    if LOGO_PATH.exists():
        st.image(str(LOGO_PATH), width=150)

# ─────────────────────────────────────────────
# SIDEBAR CONTROLS
# ─────────────────────────────────────────────
with st.sidebar:
    st.subheader("1. Data Source")
    uploaded_file = st.file_uploader(
        "Upload Master Workbook (.xlsx / .xlsm / .xls)",
        type=["xlsx", "xlsm", "xls"],
    )

    server_path_input = st.text_input(
        "Or load directly from path on host PC/Network:",
        value=DEFAULT_WORKBOOK_PATH,
        placeholder=r"C:\RefListWebApp\Master_List.xlsx",
    )

    df_global = None
    raw_excel_bytes = None
    source_filename = "Filtered_Reference_List.xlsx"

    if uploaded_file is not None:
        raw_excel_bytes = uploaded_file.getvalue()
        source_filename = uploaded_file.name
        df_global, header_row_num = load_excel_bytes(raw_excel_bytes)
        st.success(f"Loaded: {source_filename} (Header row: {header_row_num})")
    elif server_path_input.strip():
        p = Path(server_path_input.strip())
        if p.exists() and p.is_file():
            raw_excel_bytes = p.read_bytes()
            source_filename = p.name
            df_global, header_row_num = load_excel_bytes(raw_excel_bytes)
            st.success(f"Loaded: {source_filename} (Header row: {header_row_num})")
        else:
            st.error("Path not found.")

    if df_global is not None:
        facilities, products, constructions = get_dropdown_options(df_global)
        valid_cols = [c for c in df_global.columns if c]
    else:
        facilities, products, constructions = [""], [""], [""]
        valid_cols = []

    st.divider()
    st.subheader("2. Filters")

    st.selectbox(
        "Facility Type / Furnace",
        options=facilities
        if st.session_state["facility_type"] in facilities
        else [st.session_state["facility_type"]] + facilities,
        key="facility_type",
    )

    with st.expander(
        f"Countries ({len(st.session_state['countries'])} selected)", expanded=False
    ):
        q_cols = st.columns(3)
        for idx, cont_name in enumerate(
            ["Africa", "America", "Asia", "Europe", "Oceania", "All"]
        ):
            if q_cols[idx % 3].button(cont_name, key=f"cont_{cont_name}", width="stretch"):
                target = (
                    [c for clist in CONTINENTS.values() for c in clist]
                    if cont_name == "All"
                    else CONTINENTS[cont_name]
                )
                current = set(st.session_state["countries"])
                if set(target).issubset(current):
                    st.session_state["countries"] = sorted(current - set(target))
                else:
                    st.session_state["countries"] = sorted(current | set(target))
                st.rerun()

        all_countries = sorted([c for clist in CONTINENTS.values() for c in clist])
        st.multiselect(
            "Selected Countries",
            options=all_countries,
            key="countries",
        )

    st.caption("Year of Order / Contract")
    y_col1, y_col2 = st.columns(2)
    y_col1.text_input("From", key="year_from", placeholder="e.g. 2015")
    y_col2.text_input("To", key="year_to", placeholder="e.g. 2026")

    st.caption("Size / Tons / Capacity")
    t_col1, t_col2 = st.columns(2)
    t_col1.text_input("Min", key="tons_from", placeholder="Min")
    t_col2.text_input("Max", key="tons_to", placeholder="Max")

    st.selectbox(
        "Product (etc.)",
        options=products
        if st.session_state["product"] in products
        else [st.session_state["product"]] + products,
        key="product",
    )

    st.selectbox(
        "Construction Type",
        options=constructions
        if st.session_state["new_mod"] in constructions
        else [st.session_state["new_mod"]] + constructions,
        key="new_mod",
    )

    st.divider()
    st.subheader("3. Dynamic Custom Filters")
    ops = ["Contains", "Equals", ">", "<", ">=", "<=", "Not Equals", "Starts With"]
    to_remove = None
    for i, cf in enumerate(st.session_state["custom_filters"]):
        c1, c2, c3, c4 = st.columns([3, 2.5, 2.5, 1])
        col_opts = [""] + valid_cols
        if cf["col"] and cf["col"] not in col_opts:
            col_opts.append(cf["col"])
        cf["col"] = c1.selectbox(
            "Col",
            col_opts,
            index=col_opts.index(cf["col"]),
            key=f"cf_col_{i}",
            label_visibility="collapsed",
        )
        cf["op"] = c2.selectbox(
            "Op",
            ops,
            index=ops.index(cf["op"]) if cf["op"] in ops else 0,
            key=f"cf_op_{i}",
            label_visibility="collapsed",
        )
        cf["val"] = c3.text_input(
            "Val",
            value=cf["val"],
            placeholder="Value",
            key=f"cf_val_{i}",
            label_visibility="collapsed",
        )
        if c4.button("✕", key=f"cf_del_{i}"):
            to_remove = i

    if to_remove is not None:
        st.session_state["custom_filters"].pop(to_remove)
        st.rerun()

    if st.button("+ Add Custom Filter", width="stretch"):
        st.session_state["custom_filters"].append({"col": "", "op": "Contains", "val": ""})
        st.rerun()

    st.divider()
    st.subheader("4. Saved Selection Criteria")
    saved_list = load_saved_criteria()
    saved_names = [c["name"] for c in saved_list]
    selected_saved = st.selectbox("Existing Criteria", options=[""] + saved_names)
    new_criteria_name = st.text_input("Criteria Name (to save)", value=selected_saved)

    b1, b2, b3 = st.columns(3)
    if b1.button("Save", width="stretch"):
        name = new_criteria_name.strip()
        if not name:
            st.warning("Enter a name first.")
        else:
            updated = [c for c in saved_list if c["name"] != name]
            updated.append(
                {
                    "name": name,
                    "filters": {
                        "facility_type_var": st.session_state["facility_type"],
                        "country_type_var": ",".join(st.session_state["countries"]),
                        "year_from_var": st.session_state["year_from"],
                        "year_to_var": st.session_state["year_to"],
                        "tons_from_var": st.session_state["tons_from"],
                        "tons_to_var": st.session_state["tons_to"],
                        "product_var": st.session_state["product"],
                        "new_mod_var": st.session_state["new_mod"],
                    },
                    "custom_filters": st.session_state["custom_filters"],
                }
            )
            save_to_file(updated)
            st.success(f"Saved '{name}'.")
            st.rerun()

    if b2.button("Fetch", width="stretch"):
        match = next((c for c in saved_list if c["name"] == selected_saved), None)
        if not match:
            st.warning("Select a saved criteria first.")
        else:
            f = match.get("filters", {})
            st.session_state["facility_type"] = f.get("facility_type_var", "")
            c_str = f.get("country_type_var", "")
            st.session_state["countries"] = [x.strip() for x in c_str.split(",") if x.strip()]
            st.session_state["year_from"] = f.get("year_from_var", "")
            st.session_state["year_to"] = f.get("year_to_var", "")
            st.session_state["tons_from"] = f.get("tons_from_var", "")
            st.session_state["tons_to"] = f.get("tons_to_var", "")
            st.session_state["product"] = f.get("product_var", "")
            st.session_state["new_mod"] = f.get("new_mod_var", "")
            st.session_state["custom_filters"] = match.get("custom_filters") or [
                {"col": "", "op": "Contains", "val": ""}
            ]
            st.rerun()

    if b3.button("Delete", width="stretch"):
        if selected_saved:
            updated = [c for c in saved_list if c["name"] != selected_saved]
            save_to_file(updated)
            clear_all_filters()
            st.rerun()

    st.divider()
    st.button("Clear All Filters", on_click=clear_all_filters, width="stretch")


# ─────────────────────────────────────────────
# MAIN AREA: LIVE PREVIEW & EXCEL EXPORT
# ─────────────────────────────────────────────
if df_global is None:
    st.info(
        "Upload your Master List Excel workbook in the left sidebar "
        "(or configure DEFAULT_WORKBOOK_PATH) to begin."
    )
else:
    filter_state = {
        "facility_type": st.session_state["facility_type"],
        "countries": st.session_state["countries"],
        "year_from": st.session_state["year_from"],
        "year_to": st.session_state["year_to"],
        "tons_from": st.session_state["tons_from"],
        "tons_to": st.session_state["tons_to"],
        "product": st.session_state["product"],
        "new_mod": st.session_state["new_mod"],
        "custom_filters": st.session_state["custom_filters"],
    }

    has_any_filter = bool(
        filter_state["facility_type"]
        or filter_state["countries"]
        or filter_state["year_from"]
        or filter_state["year_to"]
        or filter_state["tons_from"]
        or filter_state["tons_to"]
        or filter_state["product"]
        or filter_state["new_mod"]
        or any(cf["col"] and cf["val"] for cf in filter_state["custom_filters"])
    )

    if not has_any_filter:
        st.info(
            f"Workbook loaded ({len(df_global):,} total rows). "
            "Select any filter on the left to preview and export."
        )
    else:
        filtered_df = get_filtered_df(df_global, filter_state)

        top_bar1, top_bar2, top_bar3 = st.columns([2, 2, 2])
        top_bar1.metric("Matching Records", f"{len(filtered_df):,}")

        if not filtered_df.empty:
            standalone_bytes = build_styled_excel_bytes(filtered_df, original_bytes=None)
            top_bar2.download_button(
                label="Export Filtered Sheet (.xlsx)",
                data=standalone_bytes,
                file_name=f"Filtered_{Path(source_filename).stem}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                width="stretch",
            )

            appended_bytes = build_styled_excel_bytes(
                filtered_df, original_bytes=raw_excel_bytes
            )
            top_bar3.download_button(
                label="Export Full Workbook + Filtered Tab (.xlsx)",
                data=appended_bytes,
                file_name=f"Report_{Path(source_filename).stem}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                width="stretch",
            )

            st.subheader("Live Preview (first 26 columns)")
            preview_df = filtered_df.iloc[:, : min(26, len(filtered_df.columns))]
            st.dataframe(preview_df, width="stretch", height=620)
        else:
            st.warning("No records match the selected criteria.")
