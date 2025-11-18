import streamlit as st
import pandas as pd
import numpy as np
import requests
import re
from io import BytesIO
from datetime import datetime
from difflib import SequenceMatcher

st.set_page_config(layout="wide")
st.title("📊 Survey Data Formatter & Validator — Final (Runtime Matching)")

# -----------------------
# Configuration
# -----------------------
SURVEY_API_URL = "https://app.birdeye.com/resources/v1/survey/new/64520?source=designer"
API_TIMEOUT = 15
FUZZY_WORD_OVERLAP_THRESHOLD = 0.45  # 0-1 word overlap threshold (tune if needed)
SEQUENCE_MATCHER_THRESHOLD = 0.65   # fallback similarity threshold

# -----------------------
# Helper functions
# -----------------------
def clean_text_cell(v):
    """Trim and remove surrounding quotes, compress whitespace — only for strings."""
    if isinstance(v, str):
        v = v.strip().replace('"', '')
        v = re.sub(r'\s+', ' ', v)
        return v
    return v

def normalize_for_exact(s):
    """Normalization for exact matching (lower + trim)."""
    if s is None:
        return ""
    return str(s).strip().lower()

def normalize_for_token_match(s):
    """Normalization removing punctuation and collapsing spaces for token/containment matching."""
    if s is None:
        return ""
    s = str(s).strip().lower()
    s = re.sub(r'[\(\)\[\]\{\}\"\'`]', '', s)  # remove brackets/quotes
    s = re.sub(r'[.,;:?/\\]', ' ', s)          # replace punctuation with space
    s = re.sub(r'\s+', ' ', s)                 # collapse spaces
    return s.strip()

def word_overlap_score(a, b):
    """Simple word-overlap ratio score (symmetric)."""
    if not a or not b:
        return 0.0
    a_set = set(a.split())
    b_set = set(b.split())
    inter = a_set & b_set
    score = len(inter) / max(len(a_set), 1)
    return score

def sequence_similarity(a, b):
    """SequenceMatcher ratio (fallback)."""
    return SequenceMatcher(None, a, b).ratio()

def parse_checkbox_cell(value):
    """Split checkbox/multi-select string into parts (commas/semicolon/pipe)."""
    if not isinstance(value, str):
        return []
    parts = re.split(r'\s*[;,|]\s*', value)
    parts = [p.strip() for p in parts if p and p.strip() != ""]
    return parts

def format_date_cell(dt):
    """Format date-like values to mm/dd/YYYY, otherwise return string."""
    if pd.isna(dt) or str(dt).strip() == "":
        return ""
    if isinstance(dt, (pd.Timestamp, datetime)):
        return pd.to_datetime(dt).strftime("%m/%d/%Y")
    s = str(dt).strip().replace('"', '')
    formats = [
        "%m/%d/%Y %H:%M", "%m-%d-%Y %H:%M", "%Y/%m/%d %H:%M",
        "%d-%m-%Y %H:%M", "%Y.%m.%d", "%m/%d/%Y", "%m-%d-%Y",
        "%Y/%m/%d", "%Y-%m-%d"
    ]
    for fmt in formats:
        try:
            return datetime.strptime(s, fmt).strftime("%m/%d/%Y")
        except ValueError:
            continue
    parsed = pd.to_datetime(s, errors='coerce')
    if pd.notna(parsed):
        return parsed.strftime("%m/%d/%Y")
    return s

# -----------------------
# Upload file
# -----------------------
uploaded_file = st.file_uploader("Upload your Excel file (.xlsx)", type=["xlsx"])

if "proceed" not in st.session_state:
    st.session_state.proceed = False

if not uploaded_file:
    st.info("Upload an Excel (.xlsx) file to begin.")
    st.stop()

# Read uploaded file
try:
    df = pd.read_excel(uploaded_file)
except Exception as e:
    st.error(f"Failed to read uploaded file: {e}")
    st.stop()

# Header cleanup
df.columns = [c.strip() if isinstance(c, str) else c for c in df.columns]

# Rename first column if 'Location'
first_col = df.columns[0]
if isinstance(first_col, str) and first_col.strip().lower() == "location":
    st.warning("⚠️ First column name is 'Location'. Renaming to 'BusinessNumber'.")
    df.rename(columns={df.columns[0]: "BusinessNumber"}, inplace=True)

# Duplicate column check
dup_cols = df.columns[df.columns.duplicated()].tolist()
if dup_cols:
    st.error(f"❌ Duplicate columns found: {dup_cols}")
    st.stop()

# Clean textual cells (preserve numeric/date types)
df = df.applymap(clean_text_cell)

# Format Response Date if present
if "Response Date" in df.columns:
    df["Response Date"] = df["Response Date"].apply(format_date_cell)

# Validate Overall Score
if "Overall Score" in df.columns:
    overall_issues = []
    if df["Overall Score"].isnull().any():
        overall_issues.append("Null values present")
    if not pd.to_numeric(df["Overall Score"], errors="coerce").between(0, 10).all():
        overall_issues.append("Scores outside 0–10 range or invalid")
    if overall_issues and not st.session_state.proceed:
        st.warning(f"⚠️ Issues found in 'Overall Score': {', '.join(overall_issues)}")
        if st.button("⚡ Proceed with Formatting Anyway"):
            st.session_state.proceed = True
            st.rerun()
        st.stop()

# -----------------------
# Fetch API structure
# -----------------------
st.info("Fetching survey structure from API... (this may take a few seconds)")

api_questions_choices_upper = {}  # key (upper question) -> set of UPPER choices (fast lookup)
api_questions_choices_raw = {}    # key (upper question) -> list of raw API choices (canonical)
api_questions_type = {}           # key -> question type
api_questions_norm_map = {}       # key -> dict normalized_token -> raw API choice

try:
    resp = requests.get(SURVEY_API_URL, headers={"Accept": "application/json"}, timeout=API_TIMEOUT)
    if resp.status_code == 200:
        data = resp.json()
        # parse pages/questions
        for page in data.get("pages", []):
            for q in page.get("questions", []):
                q_type = (q.get("type") or "").strip().lower()
                # matrix rows
                if "rows" in q and q["rows"]:
                    for row in q["rows"]:
                        row_title = row.get("title", "").strip()
                        if not row_title:
                            continue
                        key = row_title.upper()
                        raw_choices = [c.get("title", "").strip() for c in row.get("choices", [])]
                        api_questions_choices_raw[key] = raw_choices
                        api_questions_choices_upper[key] = set([rc.upper() for rc in raw_choices])
                        api_questions_type[key] = q_type
                        # normalized map (token/punctuation-insensitive) -> canonical raw
                        norm_map = {}
                        for rc in raw_choices:
                            norm_map[normalize_for_token_match(rc)] = rc
                        api_questions_norm_map[key] = norm_map
                else:
                    q_title = q.get("title", "").strip()
                    if not q_title:
                        continue
                    key = q_title.upper()
                    raw_choices = [c.get("title", "").strip() for c in q.get("choices", [])]
                    api_questions_choices_raw[key] = raw_choices
                    api_questions_choices_upper[key] = set([rc.upper() for rc in raw_choices])
                    api_questions_type[key] = q_type
                    norm_map = {}
                    for rc in raw_choices:
                        norm_map[normalize_for_token_match(rc)] = rc
                    api_questions_norm_map[key] = norm_map
    else:
        st.error(f"❌ API error: {resp.status_code}")
        st.stop()
except Exception as e:
    st.error(f"❌ Failed to fetch API: {e}")
    st.stop()

st.success("Survey structure fetched from API.")

# -----------------------
# Prepare ignore list
# -----------------------
ignore_fields = {
    "BUSINESSNUMBER", "NAME", "TRANSACTION DATE", "RESPONSE DATE", "EMAIL",
    "OVERALL SCORE", "ASSISTED BY", "ASSISTED BY (EMAIL)",
    "ASSISTED BY (PHONE)", "COMPLETION STATUS"
}

# -----------------------
# Correction logic (runtime matching)
# -----------------------
st.info("Running dynamic matching & correction...")

df_corrected = df.copy()
choice_mismatch = []   # list of dicts: Question, Type, Mismatched Choices
question_mismatch = []
mismatched_cols = set()

for col in df_corrected.columns:
    col_upper = col.strip().upper()
    if col_upper in ignore_fields:
        continue

    if col_upper not in api_questions_choices_raw:
        question_mismatch.append(col)
        mismatched_cols.add(col)
        continue

    qtype = api_questions_type.get(col_upper, "")
    api_raw_choices = api_questions_choices_raw.get(col_upper, [])
    api_upper_set = api_questions_choices_upper.get(col_upper, set())
    api_norm_map = api_questions_norm_map.get(col_upper, {})  # normalized -> raw canonical

    # if no choices (free text), skip
    if not api_raw_choices:
        continue

    mismatches_here = set()
    corrected_values = []

    for cell in df_corrected[col]:
        # Keep blanks as blanks
        if pd.isna(cell) or str(cell).strip() == "":
            corrected_values.append("")
            continue

        cell_text = str(cell).strip()

        # Multi-select / checkbox handling
        if qtype in ["checkbox", "multiple", "multiselect"]:
            parts = parse_checkbox_cell(cell_text)
            new_parts = []
            for p in parts:
                if p.strip() == "":
                    continue
                p_upper = p.strip().upper()
                p_norm_token = normalize_for_token_match(p)

                # Level-1: direct uppercase match to API choice (fast)
                if p_upper in api_upper_set:
                    # find raw canonical
                    # find index where upper matches
                    # small loop is fine
                    matched_raw = None
                    for raw in api_raw_choices:
                        if raw.upper() == p_upper:
                            matched_raw = raw
                            break
                    if matched_raw:
                        new_parts.append(matched_raw)
                        continue

                # Level-2: normalized token exact match (punctuation-insensitive)
                if p_norm_token in api_norm_map:
                    new_parts.append(api_norm_map[p_norm_token])
                    continue

                # Level-3: containment (api token inside cell or vice versa)
                contained = None
                for api_norm, api_raw in api_norm_map.items():
                    if api_norm in p_norm_token or p_norm_token in api_norm:
                        contained = api_raw
                        break
                if contained:
                    new_parts.append(contained)
                    continue

                # Level-4: word overlap fuzzy
                best_score = 0.0
                best_choice = None
                for api_norm, api_raw in api_norm_map.items():
                    score = word_overlap_score(p_norm_token, api_norm)
                    if score > best_score:
                        best_score = score
                        best_choice = api_raw
                if best_score >= FUZZY_WORD_OVERLAP_THRESHOLD:
                    new_parts.append(best_choice)
                    continue

                # Level-5: sequence similarity fallback
                best_seq = 0.0
                best_raw = None
                for api_raw in api_raw_choices:
                    seq = sequence_similarity(p.lower().strip(), api_raw.lower().strip())
                    if seq > best_seq:
                        best_seq = seq
                        best_raw = api_raw
                if best_seq >= SEQUENCE_MATCHER_THRESHOLD:
                    new_parts.append(best_raw)
                    continue

                # No match -> keep original and record mismatch (skip purely blank)
                if p.strip() != "":
                    mismatches_here.add(p)
                new_parts.append(p)

            corrected_values.append(",".join(new_parts))
            continue

        # Single-choice / radio / dropdown / matrix row
        # Level-1: exact uppercase match
        if cell_text.upper() in api_upper_set:
            # find raw
            matched_raw = None
            for raw in api_raw_choices:
                if raw.upper() == cell_text.upper():
                    matched_raw = raw
                    break
            if matched_raw:
                corrected_values.append(matched_raw)
                continue

        # Level-2: normalized token exact match
        cell_norm = normalize_for_token_match(cell_text)
        if cell_norm in api_norm_map:
            corrected_values.append(api_norm_map[cell_norm])
            continue

        # Level-3: containment
        contained_choice = None
        for api_norm, api_raw in api_norm_map.items():
            if api_norm in cell_norm or cell_norm in api_norm:
                contained_choice = api_raw
                break
        if contained_choice:
            corrected_values.append(contained_choice)
            continue

        # Level-4: word overlap fuzzy
        best_score = 0.0
        best_choice = None
        for api_norm, api_raw in api_norm_map.items():
            score = word_overlap_score(cell_norm, api_norm)
            if score > best_score:
                best_score = score
                best_choice = api_raw
        if best_score >= FUZZY_WORD_OVERLAP_THRESHOLD:
            corrected_values.append(best_choice)
            continue

        # Level-5: sequence similarity fallback
        best_seq = 0.0
        best_raw = None
        for api_raw in api_raw_choices:
            seq = sequence_similarity(cell_text.lower().strip(), api_raw.lower().strip())
            if seq > best_seq:
                best_seq = seq
                best_raw = api_raw
        if best_seq >= SEQUENCE_MATCHER_THRESHOLD:
            corrected_values.append(best_raw)
            continue

        # No match: keep original and record mismatch (skip blanks)
        if cell_text.strip() != "":
            mismatches_here.add(cell_text)
        corrected_values.append(cell_text)

    # Assign corrected column back
    df_corrected[col] = corrected_values

    if mismatches_here:
        # exclude blanks from mismatch listing
        cleaned_mismatches = sorted([m for m in mismatches_here if str(m).strip() != ""])
        if cleaned_mismatches:
            choice_mismatch.append({
                "Question": col,
                "Type": qtype,
                "Mismatched Choices": cleaned_mismatches
            })
            mismatched_cols.add(col)

# -----------------------
# Reporting & downloads
# -----------------------
st.subheader("Summary")

if question_mismatch:
    st.warning("⚠️ These columns were not found in API:")
    st.write(question_mismatch)
else:
    st.success("All relevant columns found in API or were ignored.")

if choice_mismatch:
    st.warning("⚠️ Some values could not be matched and are reported below:")
    st.dataframe(pd.DataFrame(choice_mismatch))
else:
    st.success("All choice values matched or were corrected per API (no mismatches).")

# Distinct values (sample)
distinct_map = {col: list(pd.Series(df_corrected[col].values).dropna().astype(str).unique()) for col in df_corrected.columns}
st.subheader("Distinct values (after correction) — sample per column")
st.write({k: (v[:20] if len(v) > 20 else v) for k, v in distinct_map.items()})

# BusinessNumber distinct list
if "BusinessNumber" in df_corrected.columns:
    business_ids = sorted([x for x in df_corrected["BusinessNumber"].astype(str).dropna().unique() if x not in ["", "nan"]])
    st.subheader("Distinct BusinessNumber IDs")
    st.write(business_ids)

# Produce Excel outputs (formatted + mismatch)
with st.spinner("⏳ Generating formatted Excel and reports..."):
    out = BytesIO()
    with pd.ExcelWriter(out, engine="xlsxwriter") as writer:
        df_to_write = df_corrected.fillna("").copy()
        df_to_write.to_excel(writer, index=False, sheet_name="FormattedData")

        workbook = writer.book
        worksheet = writer.sheets["FormattedData"]
        red_fmt = workbook.add_format({'bg_color': '#FFC7CE'})

        # highlight columns with mismatches
        for i, c in enumerate(df_to_write.columns):
            if c in mismatched_cols:
                worksheet.set_column(i, i, 20, red_fmt)
            else:
                worksheet.set_column(i, i, 20)

        if question_mismatch:
            pd.DataFrame({"Question_Not_Matching": question_mismatch}).to_excel(writer, sheet_name="Question_Mismatch", index=False)
        if choice_mismatch:
            pd.DataFrame(choice_mismatch).to_excel(writer, sheet_name="Choice_Mismatch", index=False)

    out.seek(0)

st.success("✅ Formatting complete — download below")

st.download_button(
    "📥 Download Formatted Excel (with corrections)",
    data=out.getvalue(),
    file_name="Formatted_Survey_Data_Corrected.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
)

if choice_mismatch or question_mismatch:
    out2 = BytesIO()
    with pd.ExcelWriter(out2, engine="xlsxwriter") as writer2:
        if choice_mismatch:
            pd.DataFrame(choice_mismatch).to_excel(writer2, sheet_name="Choice_Mismatch", index=False)
        if question_mismatch:
            pd.DataFrame({"Question_Not_Matching": question_mismatch}).to_excel(writer2, sheet_name="Question_Mismatch", index=False)
    out2.seek(0)
    st.download_button(
        "📥 Download Mismatch Report",
        data=out2.getvalue(),
        file_name="Mismatch_Report.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
else:
    st.info("No mismatch report — all corrected or matched.")
