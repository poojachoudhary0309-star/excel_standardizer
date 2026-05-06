import streamlit as st
import pandas as pd
import io
import zipfile
from typing import Any
from datetime import datetime
from pathlib import Path

st.set_page_config(page_title="Batch Excel Standardizer", page_icon="📊", layout="wide")


@st.cache_data
def load_excel_file(file_bytes, file_name):
    excel_file = pd.ExcelFile(io.BytesIO(file_bytes))
    return excel_file.sheet_names


@st.cache_data
def parse_sheet(file_bytes, sheet_name):
    return pd.read_excel(io.BytesIO(file_bytes), sheet_name=sheet_name)


UNIT_CONVERSIONS = {
    ("kg", "lbs"):      lambda x: x * 2.20462,
    ("lbs", "kg"):      lambda x: x * 0.453592,
    ("kg", "tonnes"):   lambda x: x / 1000,
    ("tonnes", "kg"):   lambda x: x * 1000,
    ("°C", "°F"):       lambda x: x * 9 / 5 + 32,
    ("°F", "°C"):       lambda x: (x - 32) * 5 / 9,
    ("km", "miles"):    lambda x: x * 0.621371,
    ("miles", "km"):    lambda x: x * 1.60934,
    ("m", "ft"):        lambda x: x * 3.28084,
    ("ft", "m"):        lambda x: x * 0.3048,
    ("INR", "USD"):     lambda x: x / 83,
    ("USD", "INR"):     lambda x: x * 83,
    ("EUR", "USD"):     lambda x: x * 1.08,
    ("USD", "EUR"):     lambda x: x / 1.08,
    ("liters", "gal"):  lambda x: x * 0.264172,
    ("gal", "liters"):  lambda x: x * 3.78541,
    ("cm", "inches"):   lambda x: x / 2.54,
    ("inches", "cm"):   lambda x: x * 2.54,
}

UNIT_OPTIONS = sorted(set(u for pair in UNIT_CONVERSIONS for u in pair))

# ── Cleaning operations registry ─────────────────────────────────────────────

CLEAN_OPERATIONS = {
    "Strip $ sign":                lambda s: s.astype(str).str.replace(r"\$", "", regex=True),
    "Strip £ sign":                lambda s: s.astype(str).str.replace("£",  "", regex=False),
    "Strip € sign":                lambda s: s.astype(str).str.replace("€",  "", regex=False),
    "Strip ₹ sign":                lambda s: s.astype(str).str.replace("₹",  "", regex=False),
    "Strip ALL currency signs":    lambda s: s.astype(str).str.replace(r"[$£€₹¥₩]", "", regex=True),
    "Remove commas":               lambda s: s.astype(str).str.replace(",", "", regex=False),
    "Remove % sign":               lambda s: s.astype(str).str.replace("%", "", regex=False),
    "Strip whitespace":            lambda s: s.astype(str).str.strip(),
    "Remove extra spaces":         lambda s: s.astype(str).str.replace(r"\s+", " ", regex=True).str.strip(),
    "Uppercase":                   lambda s: s.astype(str).str.upper(),
    "Lowercase":                   lambda s: s.astype(str).str.lower(),
    "Title case":                  lambda s: s.astype(str).str.title(),
    "Remove special chars":        lambda s: s.astype(str).str.replace(r"[^a-zA-Z0-9\s\.\-\_]", "", regex=True),
    "Convert to number":           lambda s: pd.to_numeric(s.astype(str).str.replace(r"[$£€₹,\s%]", "", regex=True), errors="coerce"),
    "Convert to integer":          lambda s: pd.to_numeric(s.astype(str).str.replace(r"[$£€₹,\s%]", "", regex=True), errors="coerce").astype("Int64"),
    "Remove leading zeros":        lambda s: s.astype(str).str.lstrip("0").replace("", "0"),
    "Normalize date (DD/MM/YYYY)": lambda s: pd.to_datetime(s, dayfirst=True, errors="coerce").dt.strftime("%d/%m/%Y"),
    "Normalize date (YYYY-MM-DD)": lambda s: pd.to_datetime(s, errors="coerce").dt.strftime("%Y-%m-%d"),
}

CLEAN_OP_LABELS = list(CLEAN_OPERATIONS.keys())



# ── Rule application ──────────────────────────────────────────────────────────

def merge_rules(base: dict, shared: dict) -> dict:
    """Merge a shared rule set into a per-sheet rule set. Shared rules run first."""
    merged = {}
    merged["drop"]             = list(dict.fromkeys(shared.get("drop", []) + base.get("drop", [])))
    merged["rename"]           = {**shared.get("rename", {}), **base.get("rename", {})}
    merged["unit_conversions"] = shared.get("unit_conversions", []) + base.get("unit_conversions", [])
    merged["computed_cols"]    = shared.get("computed_cols", []) + base.get("computed_cols", [])
    merged["clean_columns"]    = shared.get("clean_columns", []) + base.get("clean_columns", [])
    # reorder: prefer per-sheet if set, else shared
    merged["reorder"]          = base.get("reorder") or shared.get("reorder", [])
    return merged


def apply_rules(df: pd.DataFrame, rules: dict) -> tuple[pd.DataFrame, list[str]]:
    log = []

    drop_cols = [c for c in rules.get("drop", []) if c in df.columns]
    if drop_cols:
        df = df.drop(columns=drop_cols)
        log.append(f"✅ Dropped columns: {', '.join(drop_cols)}")

    for rule in rules.get("unit_conversions", []):
        col, from_unit, to_unit = rule["col"], rule["from"], rule["to"]
        if col not in df.columns:
            log.append(f"⚠️ '{col}' not found, skipping unit conversion")
            continue
        fn = UNIT_CONVERSIONS.get((from_unit, to_unit))
        if fn is None:
            log.append(f"⚠️ No conversion defined for {from_unit}→{to_unit}")
            continue
        try:
            df[col] = fn(pd.to_numeric(df[col], errors="coerce"))
            log.append(f"✅ Converted '{col}' ({from_unit}→{to_unit})")
        except Exception as e:
            log.append(f"❌ Error converting '{col}': {e}")

    renames = {k: v for k, v in rules.get("rename", {}).items() if k in df.columns and v.strip()}
    if renames:
        df = df.rename(columns=renames)
        log.append(f"✅ Renamed: {', '.join(f'{k}→{v}' for k, v in renames.items())}")

    for rule in rules.get("computed_cols", []):
        name, expr = rule["name"], rule["expr"]
        if not name.strip() or not expr.strip():
            continue
        try:
            df[name] = df.eval(expr)
            log.append(f"✅ Added '{name}' = {expr}")
        except Exception as e:
            log.append(f"❌ Error computing '{name}': {e}")

    for rule in rules.get("clean_columns", []):
        col, ops = rule["col"], rule["ops"]
        if col not in df.columns:
            log.append(f"⚠️ '{col}' not found, skipping clean")
            continue
        for op in ops:
            fn = CLEAN_OPERATIONS.get(op)
            if fn is None:
                continue
            try:
                df[col] = fn(df[col])
                log.append(f"✅ Clean '{col}': {op}")
            except Exception as e:
                log.append(f"❌ Error cleaning '{col}' ({op}): {e}")

    reorder = rules.get("reorder", [])
    valid = [c for c in reorder if c in df.columns]
    rest = [c for c in df.columns if c not in valid]
    if valid:
        df = df[valid + rest]
        log.append("✅ Reordered columns")

    return df, log


def to_excel_bytes(sheets_dict: dict[str, pd.DataFrame]) -> bytes:
    buf = io.BytesIO()
    writer = pd.ExcelWriter(buf, engine="openpyxl")
    try:
        for sheet_name, df in sheets_dict.items():
            df.to_excel(writer, sheet_name=sheet_name, index=False)
    finally:
        writer.close()
    return buf.getvalue()


# ── Rule builder UI ───────────────────────────────────────────────────────────

def rule_builder(df: pd.DataFrame, unique_id: str, col_hint: list[str] = None) -> dict:
    """
    Render rule configuration widgets. col_hint allows passing a known column list
    when no real df is available (e.g. for shared rule sets with no reference sheet).
    """
    cols = col_hint if col_hint is not None else list(df.columns)
    rules = {}

    if df is not None:
        st.markdown(f"**Preview** — {len(df)} rows × {len(cols)} columns")
        st.dataframe(df.head(3), use_container_width=True)
        st.markdown("---")

    st.subheader("1. Drop columns")
    rules["drop"] = st.multiselect("Select columns to remove", cols, key=f"drop_{unique_id}")

    st.subheader("2. Rename columns")
    rename_map = {}
    remaining = [c for c in cols if c not in rules["drop"]]
    cols_to_rename = st.multiselect("Pick columns to rename", remaining, key=f"rename_pick_{unique_id}")
    for col in cols_to_rename:
        new_name = st.text_input(f"New name for **{col}**", key=f"rename_{unique_id}_{col}", placeholder=col)
        if new_name.strip():
            rename_map[col] = new_name.strip()
    rules["rename"] = rename_map

    st.subheader("3. Unit conversions")
    num_conversions = st.number_input("Number of conversions", 0, 10, 0, key=f"n_unit_{unique_id}")
    unit_rules = []
    numeric_cols = [c for c in remaining if df is not None and pd.api.types.is_numeric_dtype(df[c])]
    available_cols = numeric_cols or remaining or cols
    for i in range(int(num_conversions)):
        c1, c2, c3 = st.columns(3)
        col = c1.selectbox("Column", available_cols, key=f"ucol_{unique_id}_{i}")
        from_u = c2.selectbox("From unit", UNIT_OPTIONS, key=f"ufrom_{unique_id}_{i}")
        to_u = c3.selectbox("To unit", UNIT_OPTIONS, key=f"uto_{unique_id}_{i}", index=1)
        unit_rules.append({"col": col, "from": from_u, "to": to_u})
    rules["unit_conversions"] = unit_rules

    st.subheader("4. Add computed columns")
    num_computed = st.number_input("Number of computed columns", 0, 10, 0, key=f"n_comp_{unique_id}")
    computed = []
    for i in range(int(num_computed)):
        c1, c2 = st.columns([1, 2])
        name = c1.text_input("New column name", key=f"cname_{unique_id}_{i}", placeholder="e.g. total_price")
        expr = c2.text_input("Formula (pandas eval)", key=f"cexpr_{unique_id}_{i}", placeholder="e.g. price * quantity")
        if name.strip() and expr.strip():
            computed.append({"name": name.strip(), "expr": expr.strip()})
    rules["computed_cols"] = computed

    st.subheader("5. Clean column values")
    st.caption("Apply text/number cleaning operations to specific columns. Operations run in the order listed.")
    num_cleans = st.number_input("Number of columns to clean", 0, 20, 0, key=f"n_clean_{unique_id}")
    clean_rules = []
    for i in range(int(num_cleans)):
        c1, c2 = st.columns([1, 2])
        clean_col = c1.selectbox("Column", cols, key=f"clean_col_{unique_id}_{i}")
        selected_ops = c2.multiselect(
            "Operations (applied in order)",
            CLEAN_OP_LABELS,
            key=f"clean_ops_{unique_id}_{i}",
            placeholder="e.g. Strip $ sign, Remove commas, Convert to number"
        )
        if clean_col and selected_ops:
            # Show a live preview if df is available
            if df is not None and clean_col in df.columns:
                try:
                    preview_series = df[clean_col].head(3).copy()
                    for op in selected_ops:
                        fn = CLEAN_OPERATIONS.get(op)
                        if fn:
                            preview_series = fn(preview_series)
                    before = df[clean_col].head(3).tolist()
                    after  = preview_series.tolist()
                    preview_rows = " | ".join(f"`{b}` → `{a}`" for b, a in zip(before, after))
                    st.caption(f"Preview: {preview_rows}")
                except Exception:
                    pass
            clean_rules.append({"col": clean_col, "ops": selected_ops})
    rules["clean_columns"] = clean_rules

    st.subheader("6. Reorder columns (optional)")
    after_drop = [c for c in cols if c not in rules["drop"]]
    after_rename = [rules["rename"].get(c, c) for c in after_drop]
    computed_names = [r["name"] for r in rules.get("computed_cols", [])]
    all_final = after_rename + computed_names
    reorder = st.multiselect(
        "Select columns in desired order (leave empty to keep current order)",
        all_final, key=f"reorder_{unique_id}"
    )
    rules["reorder"] = reorder
    return rules


# ─────────────────────────────────────────────────────────────────────────────
# App
# ─────────────────────────────────────────────────────────────────────────────

st.title("📊 Batch Excel Standardizer")
st.caption("Upload multiple Excel files, configure rules per file/sheet, and optionally share a rule set across selected sheets.")

uploaded_files = st.file_uploader(
    "Upload Excel files (.xlsx / .xls)", type=["xlsx", "xls"], accept_multiple_files=True
)

if not uploaded_files:
    st.info("Upload one or more Excel files to get started.")
    st.stop()

st.success(f"Loaded **{len(uploaded_files)} file(s)**")

# Read bytes once upfront
all_file_bytes = {}
all_sheet_names = {}
for f in uploaded_files:
    b = f.read()
    all_file_bytes[f.name] = b
    all_sheet_names[f.name] = load_excel_file(b, f.name)


# ── Section 1: Shared rule sets ───────────────────────────────────────────────

with st.expander("🔗 Shared Rule Sets — apply one rule set to selected sheets across files", expanded=False):
    st.caption(
        "Define a named rule set here, then pick which sheets (across any file) it should apply to. "
        "Shared rules run **before** per-sheet rules. You can create multiple shared rule sets."
    )

    # Initialise shared rule sets in session state
    if "shared_rule_sets" not in st.session_state:
        st.session_state["shared_rule_sets"] = {}   # { rule_set_name: {"targets": [...], "rules": {...}} }

    # Add a new shared rule set
    new_rs_name = st.text_input("New rule set name", placeholder="e.g. Common cleanup", key="new_rs_name")
    if st.button("➕ Create rule set", key="create_rs"):
        name = new_rs_name.strip()
        if name and name not in st.session_state["shared_rule_sets"]:
            st.session_state["shared_rule_sets"][name] = {"targets": [], "rules": {}}
            st.rerun()
        elif not name:
            st.warning("Enter a name first.")
        else:
            st.warning(f'"{name}" already exists.')

    if not st.session_state["shared_rule_sets"]:
        st.info("No shared rule sets yet. Create one above.")
    else:
        # Build a flat list of all (file, sheet) pairs for the target picker
        all_sheet_targets = [
            f"{fname} → {sheet}"
            for fname, sheets in all_sheet_names.items()
            for sheet in sheets
        ]

        for rs_name, rs_data in list(st.session_state["shared_rule_sets"].items()):
            st.markdown(f"---")
            col_title, col_del = st.columns([6, 1])
            col_title.markdown(f"#### 📌 {rs_name}")
            if col_del.button("🗑 Delete", key=f"del_rs_{rs_name}"):
                del st.session_state["shared_rule_sets"][rs_name]
                st.rerun()

            # Target sheet picker
            st.markdown("**Apply to sheets:**")
            selected_targets = st.multiselect(
                "Select `file → sheet` pairs",
                options=all_sheet_targets,
                default=[t for t in rs_data.get("targets", []) if t in all_sheet_targets],
                key=f"rs_targets_{rs_name}",
                help="This rule set will be merged into the rules for every sheet you select here."
            )
            st.session_state["shared_rule_sets"][rs_name]["targets"] = selected_targets

            # Show a summary badge of selected targets
            if selected_targets:
                badges = "  ".join(f"`{t}`" for t in selected_targets)
                st.markdown(f"Applying to: {badges}")
            else:
                st.caption("No sheets selected — rule set inactive.")

            # Build a combined column hint from all targeted sheets
            col_hint = []
            for target in selected_targets:
                fname, sname = target.split(" → ", 1)
                try:
                    df_hint = parse_sheet(all_file_bytes[fname], sname)
                    for c in df_hint.columns:
                        if c not in col_hint:
                            col_hint.append(c)
                except Exception:
                    pass

            # Rule builder for this shared rule set
            with st.container():
                rs_rules = rule_builder(
                    df=None,
                    unique_id=f"shared_{rs_name}",
                    col_hint=col_hint if col_hint else ["(no columns — select targets first)"]
                )
                st.session_state["shared_rule_sets"][rs_name]["rules"] = rs_rules


# ── Section 2: Per-file rules ─────────────────────────────────────────────────

st.markdown("---")
st.subheader("Per-file rules")

file_data: dict[str, Any] = {}
file_tabs = st.tabs([f.name for f in uploaded_files])

for idx, (uploaded_file, tab) in enumerate(zip(uploaded_files, file_tabs)):
    fname = uploaded_file.name
    file_bytes = all_file_bytes[fname]
    sheet_names = all_sheet_names[fname]

    # Check which shared rule sets target sheets in this file — show as info
    active_shared = {
        rs_name: [t.split(" → ", 1)[1] for t in rs["targets"] if t.startswith(f"{fname} → ")]
        for rs_name, rs in st.session_state.get("shared_rule_sets", {}).items()
    }
    active_shared = {k: v for k, v in active_shared.items() if v}

    with tab:
        st.subheader(f"📄 {fname}")
        st.caption(f"{len(sheet_names)} sheet(s): {', '.join(sheet_names)}")

        if active_shared:
            shared_info = ", ".join(
                f"**{rs}** → {', '.join(sheets)}" for rs, sheets in active_shared.items()
            )
            st.info(f"🔗 Shared rules active on this file: {shared_info}")

        file_data[fname] = {"file_bytes": file_bytes, "sheets": sheet_names, "rules": {}}

        apply_to_all = st.checkbox(
            "Apply same rules to all sheets in this file",
            value=len(sheet_names) == 1,
            key=f"apply_all_{idx}"
        )
        st.divider()

        if apply_to_all:
            sample_df = parse_sheet(file_bytes, sheet_names[0])
            rules = rule_builder(sample_df, f"file_{idx}_all")
            for sheet in sheet_names:
                file_data[fname]["rules"][sheet] = rules
        else:
            sheet_tabs = st.tabs(sheet_names)
            for sheet_idx, (sheet_name, sheet_tab) in enumerate(zip(sheet_names, sheet_tabs)):
                with sheet_tab:
                    # Badge if a shared rule set targets this sheet
                    targeting_rs = [
                        rs_name for rs_name, rs in st.session_state.get("shared_rule_sets", {}).items()
                        if f"{fname} → {sheet_name}" in rs["targets"]
                    ]
                    if targeting_rs:
                        st.info(f"🔗 Shared rule set(s) also applied here: {', '.join(targeting_rs)}")

                    df = parse_sheet(file_bytes, sheet_name)
                    rules = rule_builder(df, f"file_{idx}_sheet_{sheet_idx}")
                    file_data[fname]["rules"][sheet_name] = rules


# ── Section 3: Process ────────────────────────────────────────────────────────

st.markdown("---")
st.subheader("▶ Run Batch Standardization")

if st.button("Process All Files & Download", type="primary", use_container_width=True):
    output_data = {}
    shared_rule_sets = st.session_state.get("shared_rule_sets", {})

    with st.spinner("Processing files..."):
        for fname, file_info in file_data.items():
            file_bytes = file_info["file_bytes"]
            sheet_names = file_info["sheets"]
            rules_map = file_info["rules"]
            output_sheets = {}
            all_logs = []

            for sheet_name in sheet_names:
                df = parse_sheet(file_bytes, sheet_name).copy()
                per_sheet_rules = rules_map.get(sheet_name, {})

                # Collect all shared rule sets that target this sheet, merge in order
                effective_rules = per_sheet_rules
                for rs_name, rs in shared_rule_sets.items():
                    if f"{fname} → {sheet_name}" in rs["targets"]:
                        effective_rules = merge_rules(effective_rules, rs["rules"])
                        all_logs.append(f"  🔗 Applying shared rule set: **{rs_name}**")

                result_df, log = apply_rules(df, effective_rules)
                output_sheets[sheet_name] = result_df

                all_logs.append(f"**Sheet: {sheet_name}**")
                all_logs.extend(log if log else ["✓ No rules applied"])
                all_logs.append("")

            output_data[fname] = {"sheets": output_sheets, "logs": all_logs}

    # Processing log
    with st.expander("📋 Processing Log", expanded=True):
        for fname, data in output_data.items():
            st.markdown(f"### {fname}")
            for line in data["logs"]:
                st.markdown(line)
            st.divider()

    # Downloads
    col1, col2 = st.columns(2)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")

    with col1:
        st.subheader("📥 Download Individual Files")
        for fname, data in output_data.items():
            excel_bytes = to_excel_bytes(data["sheets"])
            base_name = Path(fname).stem
            st.download_button(
                label=f"⬇️ {fname}",
                data=excel_bytes,
                file_name=f"{base_name}_standardized_{timestamp}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key=f"download_{fname}"
            )

    with col2:
        st.subheader("📦 Download All as ZIP")
        zip_buffer = io.BytesIO()
        with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zf:
            for fname, data in output_data.items():
                excel_bytes = to_excel_bytes(data["sheets"])
                base_name = Path(fname).stem
                zf.writestr(f"{base_name}_standardized_{timestamp}.xlsx", excel_bytes)
        zip_buffer.seek(0)
        st.download_button(
            label="⬇️ Download All Files (ZIP)",
            data=zip_buffer.getvalue(),
            file_name=f"standardized_files_{timestamp}.zip",
            mime="application/zip"
        )
