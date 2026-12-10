# -*- coding: utf-8 -*-
"""Streamlit version of AcceptedTerm-organized (logic unchanged)."""

import io
import os
import re
import tempfile

import gdown
import pandas as pd
import streamlit as st

# ============================================================
# CONFIG
# ============================================================
CONFIG = {
    "value_column": "ValueName",
    "id_column": "ValueID",
    "accepted_terms_column": "Accepted Terms",
    "output_file": "result.xlsx",
}

# Google Drive file (share it as "Anyone with the link can view").
# Put either the full link or just the file ID here, or in .streamlit/secrets.toml as
# "ACC_TERMS_DRIVE": "https://docs.google.com/spreadsheets/d/1W4oA3BtsmWdNhSQOLceCFAfUiKE9BW1_/export?format=xlsx",
# ACC_TERMS_DRIVE = "https://docs.google.com/spreadsheets/d/1keZu2_raDtDaOW2sHUnu1p5YDQXYiXWb/edit?usp=sharing"
ACC_TERMS_DRIVE = "https://docs.google.com/spreadsheets/d/1keZu2_raDtDaOW2sHUnu1p5YDQXYiXWb/edit?usp=sharing"
DEFAULT_ACC_TERMS_DRIVE = ""


# ============================================================
# LOADER
# ============================================================
def extract_drive_id(link_or_id: str) -> str:
    link_or_id = (link_or_id or "").strip()
    m = re.search(r"/d/([a-zA-Z0-9_-]+)", link_or_id) or re.search(
        r"[?&]id=([a-zA-Z0-9_-]+)", link_or_id
    )
    return m.group(1) if m else link_or_id

def make_template(columns, sample_rows) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        pd.DataFrame(sample_rows, columns=columns).to_excel(
            writer, sheet_name="Sheet1", index=False
        )
    return buf.getvalue()


INPUT_TEMPLATE = make_template(
    ["ValueID", "ValueName", "DataDefinition", "AcceptedFeatureName", "CountRows"],
    [
        [1, "Red", "Color", "Color", 1],
        [2, "Red, Blue; Green", "Color", "Color", 3],
        [3, "Steel (SS304)", "Material", "Material", 1],
    ],
)

ACC_TERMS_TEMPLATE = make_template(
    [CONFIG["accepted_terms_column"]],
    [["Red"], ["Blue"], ["Green"]],
)
# @st.cache_data(show_spinner="Downloading accepted terms from Drive...")
# def download_acc_terms_from_drive(link_or_id: str) -> bytes:
#     file_id = extract_drive_id(link_or_id)
#     with tempfile.TemporaryDirectory() as tmp:
#         out = os.path.join(tmp, "acc_terms.xlsx")
#         gdown.download(id=file_id, output=out, quiet=True)
#         if not os.path.exists(out):
#             raise RuntimeError(
#                 "Could not download the file. Check the link and that sharing is "
#                 "set to 'Anyone with the link'."
#             )
#         with open(out, "rb") as f:
#             return f.read()
import requests

@st.cache_data(show_spinner="Downloading accepted terms from Drive...")
def download_acc_terms_from_drive(link_or_id: str) -> bytes:
    file_id = extract_drive_id(link_or_id)
    data = None

    # 1) uploaded .xlsx file in Drive
    with tempfile.TemporaryDirectory() as tmp:
        out = os.path.join(tmp, "acc_terms.xlsx")
        try:
            gdown.download(id=file_id, output=out, quiet=True)
        except Exception:
            pass
        if os.path.exists(out):
            with open(out, "rb") as f:
                data = f.read()

    # 2) native Google Sheet -> export as xlsx
    if not data or not data.startswith(b"PK"):
        r = requests.get(
            f"https://docs.google.com/spreadsheets/d/{file_id}/export?format=xlsx",
            timeout=60,
        )
        if r.ok and r.content.startswith(b"PK"):
            data = r.content

    if not data or not data.startswith(b"PK"):
        raise RuntimeError(
            "Could not download a valid .xlsx. Make sure sharing is set to "
            "'Anyone with the link' (Viewer)."
        )
    return data

def load_data(input_file, acc_terms_file, acc_column):
    acc_df = pd.read_excel(acc_terms_file)

    acc_terms_set = set(
        acc_df[acc_column].fillna("").astype(str).str.strip()
    )
    acc_terms_set_Lower = set(
        acc_df[acc_column].fillna("").astype(str).str.strip().str.lower()
    )

    df = pd.read_excel(input_file)

    return df, acc_terms_set, acc_terms_set_Lower


# ============================================================
# UTILS
# ============================================================
def preprocess_identifier(value: str):
    """
    Extract identifiers inside parentheses
    while preserving exact format spacing.

    Returns:
        actual_string
        identifier
        format_string
    """

    if not value:
        return "", "", ""

    original = str(value)

    identifiers = []
    format_parts = []
    actual_parts = []

    pattern = r"\([^()]*\)"

    last_end = 0

    for match in re.finditer(pattern, original):

        start, end = match.span()

        # TEXT BEFORE IDENTIFIER
        text_part = original[last_end:start]

        if text_part:

            actual_parts.append(text_part)

            stripped = text_part.strip()

            if stripped:

                leading_spaces = len(text_part) - len(text_part.lstrip(" "))
                trailing_spaces = len(text_part) - len(text_part.rstrip(" "))

                if leading_spaces:
                    format_parts.append(" " * leading_spaces)

                format_parts.append("T")

                if trailing_spaces:
                    format_parts.append(" " * trailing_spaces)

        # IDENTIFIER
        identifier_text = match.group(0)[1:-1]

        identifiers.append(identifier_text)

        leading_spaces = len(identifier_text) - len(identifier_text.lstrip(" "))
        trailing_spaces = len(identifier_text) - len(identifier_text.rstrip(" "))
        format_parts.append(
            "(" + (" " * leading_spaces) + "I" + (" " * trailing_spaces) + ")"
        )

        last_end = end

    # REMAINING TEXT
    remaining = original[last_end:]

    if remaining:

        actual_parts.append(remaining)

        stripped = remaining.strip()

        if stripped:

            leading_spaces = len(remaining) - len(remaining.lstrip(" "))
            trailing_spaces = len(remaining) - len(remaining.rstrip(" "))

            if leading_spaces:
                format_parts.append(" " * leading_spaces)

            format_parts.append("T")

            if trailing_spaces:
                format_parts.append(" " * trailing_spaces)

    # CLEAN ACTUAL STRING
    actual_string = "".join(actual_parts)
    actual_string = re.sub(pattern, "", actual_string)
    actual_string = re.sub(r"\s+", " ", actual_string).strip()

    # FINAL FORMAT
    format_string = "".join(format_parts)
    format_string = format_string.strip()

    identifier_string = ", ".join(
        x.strip() for x in identifiers if x.strip()
    )

    return actual_string, identifier_string, format_string


def protect_identifiers(text):

    placeholders = {}
    counter = 0

    # Protect any (...) NOT at beginning
    pattern = r'(?<!^)\([^()]*\)'

    def replacer(match):

        nonlocal counter

        original = match.group(0)

        key = f"__ID_{counter}__"

        placeholders[key] = original

        counter += 1

        return key

    protected_text = re.sub(pattern, replacer, text)

    return protected_text, placeholders


def restore_identifiers(text, placeholders):

    for key, value in placeholders.items():
        text = text.replace(key, value)

    return text


# ---------------- FLAGS ----------------
def has_identifier(val: str):
    """
    Identifier = parentheses exist
    BUT value does NOT start with '('
    """

    if not val:
        return "No"

    val = val.strip()

    if val.startswith("("):
        return "No"

    return "Yes" if re.search(r"\([^()]*\)", val) else "No"


def starts_with_parenthesis(val: str):
    """
    YES only if FIRST character is '('
    """

    if not val:
        return "No"

    return "Yes" if val.lstrip().startswith("(") else "No"


def have_one_parenthesis(val: str):
    if not val:
        return "No"

    s = val.lstrip()
    return "Yes" if "(" in s and ")" not in s else "No"


# ---------------- SPLIT GROUPS ----------------
def split_groups(value: str):

    if not value:
        return []

    protected_value, placeholders = protect_identifiers(value)

    groups = [
        restore_identifiers(g.strip(), placeholders)
        for g in re.split(r";\s*", protected_value)
        if g.strip()
    ]

    return groups


# ---------------- SPLIT VALUES ----------------
def split_values(group: str):

    if not group:
        return []

    protected_group, placeholders = protect_identifiers(group)

    values = [
        restore_identifiers(v.strip(), placeholders)
        for v in re.split(r",\s*", protected_group)
        if v.strip()
    ]

    return values


# ---------------- VALUE PARTS ----------------
def extract_value_parts(val: str):

    val = val.strip()

    num_match = re.search(r"-?\d+\.?\d*", val)

    number = num_match.group() if num_match else ""

    unit = re.sub(r"-?\d+\.?\d*", "", val).strip()

    return number, unit


def remove_after_x(text: str):
    if not text:
        return text
    return re.split(r"\s+x", text)[0].strip()


def has_trailing_space(value: str):
    """Detect normal trailing spaces."""
    if not isinstance(value, str):
        return "No"

    return "Yes" if value.endswith(" ") else "No"


def has_nbsp(value: str):
    """Detect non-breaking spaces (\\u00A0)."""
    if not isinstance(value, str):
        return "No"

    return "Yes" if "\u00A0" in value else "No"


def has_capitalization_difference(value: str, acc_terms_set, acc_terms_set_lower):
    """Detect capitalization-only differences."""

    if not isinstance(value, str):
        return "No"

    value_original = value.strip()

    value_clean = value_original.lower()

    # exists logically
    if value_clean in acc_terms_set_lower:

        # exact match exists
        if value_original in acc_terms_set:
            return "No"

        return "Yes"

    return "No"


# ============================================================
# RULES
# ============================================================
class RuleEngine:

    def __init__(self, acc_terms_set):

        # original
        self.acc_terms_set = set(
            x.strip()
            for x in acc_terms_set
        )

        # lowercase cache
        self.acc_terms_set_lower = set(
            x.lower()
            for x in self.acc_terms_set
        )

    def classify(self, val: str):

        val_original = val.strip()

        val_clean = val_original.lower()

        # accepted term
        if val_clean in self.acc_terms_set_lower:
            return "Accepted", "^"

        return "Free Text", "@"


# ============================================================
# MODELS
# ============================================================
class ParsedValue:

    def __init__(self, value_id, original, actual_string, identifier, format_string,
                 parsed, value_type, pattern, starts_with_parenthesis="No",
                 has_trailing_space="No", has_nbsp="No",
                 capitalization_difference="No", have_one_parenthesis_flag="No"):
        self.value_id = value_id
        self.original = original

        self.actual_string = actual_string
        self.identifier = f"({identifier})"
        self.format = format_string

        self.parsed = parsed
        self.type = value_type
        self.pattern = pattern

        self.starts_with_parenthesis = starts_with_parenthesis
        self.has_trailing_space = has_trailing_space
        self.has_nbsp = has_nbsp
        self.capitalization_difference = capitalization_difference
        self.have_one_parenthesis_flag = have_one_parenthesis_flag


class PatternResult:
    def __init__(self, value_id, original, pattern, detailed_type, detailed_type_new, value_type):
        self.value_id = value_id
        self.original = original
        self.pattern = pattern
        self.detailed_type = detailed_type
        self.detailed_type_new = detailed_type_new
        self.value_type = value_type


class ControllerResult:
    def __init__(self, value_id, detailed_type, attr_name, feature_code,
                 detailed_type_new, attr_name_new, feature_code_new):
        self.value_id = value_id
        self.detailed_type = detailed_type
        self.attr_name = attr_name
        self.feature_code = feature_code
        self.detailed_type_new = detailed_type_new
        self.attr_name_new__s = attr_name_new
        self.feature_code_new = feature_code_new


# ============================================================
# PROCESSOR
# ============================================================
class ValueProcessor:

    def __init__(self, acc_terms_set, config):
        self.rule_engine = RuleEngine(acc_terms_set)
        self.config = config

    # ---------------- MAIN PIPELINE ----------------
    def process_row(self, row):

        value_col = self.config["value_column"]
        id_col = self.config["id_column"]

        original_value = str(row[value_col]) if row[value_col] else ""

        # PREPROCESS IDENTIFIER
        actual_string, identifier_value, format_string = preprocess_identifier(original_value)
        has_identifier_value = (isinstance(identifier_value, str) and identifier_value.strip() != "")

        value_id = row[id_col]
        data_def = row.get("DataDefinition", "")
        accepted_feature = row.get("AcceptedFeatureName", "")
        part_count = row.get("CountRows", "")

        expanded = []
        controller = []

        groups = split_groups(actual_string)

        full_symbols = []
        total_accepted = 0
        total_free = 0
        free_positions = []
        temp_values = []
        position_counter = 1

        # FLATTEN ALL VALUES (GLOBAL LOGIC)
        value_type = "Free Text"

        for group in groups:
            values = split_values(group)

            for val in values:

                identifier_flag = has_identifier(val)

                starts_with_flag = starts_with_parenthesis(val)
                have_one_parenthesis_flag = have_one_parenthesis(val)

                trailing_space_flag = has_trailing_space(original_value)

                nbsp_flag = has_nbsp(original_value)

                capitalization_flag = has_capitalization_difference(
                    val,
                    self.rule_engine.acc_terms_set,
                    self.rule_engine.acc_terms_set_lower
                )

                value_type, symbol = self.rule_engine.classify(val)
                if value_type == "Accepted":
                    total_accepted += 1
                else:
                    total_free += 1
                    free_positions.append(position_counter)

                full_symbols.append(symbol)

                temp_values.append((val, value_type, identifier_flag, starts_with_flag,
                                    trailing_space_flag, nbsp_flag, actual_string,
                                    identifier_value, format_string, capitalization_flag,
                                    have_one_parenthesis_flag))

                if has_identifier_value:
                    pass  # identifier row intentionally skipped (as in original)

                position_counter += 1

        total = total_accepted + total_free
        feature_prefix = "M0" if total == 1 else "M1"

        # PATTERN STRING
        pattern_string = ", ".join(full_symbols)

        for (val, value_type, identifier_flag, starts_with_flag, trailing_space_flag,
             nbsp_flag, actual_string, identifier_value, format_string,
             capitalization_flag, have_one_parenthesis_flag) in temp_values:
            expanded.append(
                ParsedValue(
                    value_id,
                    original_value,
                    actual_string,
                    identifier_value,
                    format_string,
                    val,
                    value_type,
                    pattern_string,
                    starts_with_flag,
                    trailing_space_flag,
                    nbsp_flag,
                    capitalization_flag,
                    have_one_parenthesis_flag
                )
            )

        # DETAILED VALUE TYPE
        if total == 1 and has_identifier_value:
            if total_accepted == total:
                detailed_type = f"Single String [1][0] x{total}"
            else:
                detailed_type = f"Single String [0][1] x{total}"
            detailed_type_new = f"Single String [1][0] x{total}"
        elif total_accepted == total and total != 1:
            detailed_type = f"Multiple (Single String) [1][0] x{total}"
            detailed_type_new = f"Multiple (Single String [1][0]) x{total}"
        elif total_accepted == total and total == 1:
            detailed_type = f"Single String [1][0] x{total}"
            detailed_type_new = f"Single String [1][0] x{total}"
        elif total_free == total and total == 1:
            detailed_type = f"Single String [0][1] x{total}"
            detailed_type_new = f"Single String [1][0] x{total}"
        elif total_free == total:
            detailed_type = f"Multiple (Single String) [0][1] x{total}"
            detailed_type_new = f"Multiple (Single String [1][0]) x{total}"
        else:
            free_pos = ",".join(map(str, free_positions))
            detailed_type = (
                f"Mixed (AcceptedTerm, free text {free_pos}) "
                f"[{total_accepted}][{total_free}] x{total}"
            )
            detailed_type_new = (
                f"Multiple (Single String [1][0]) x{total}"
            )

        # CONTROLLER BUILDING
        controller = self.build_controller(
            value_id,
            total_accepted,
            total_free,
            total,
            detailed_type,
            detailed_type_new,
        )
        pattern = PatternResult(
            value_id,
            original_value,
            pattern_string,
            detailed_type,
            detailed_type_new,
            value_type
        )
        pattern_str = pattern.pattern
        detailed_type = pattern.detailed_type
        detailed_type_new = pattern.detailed_type_new

        parsed_values = [x.parsed for x in expanded]

        # COMBINED TABLE
        all_combined = []

        combined_values = [
            item for item in temp_values
            if item[1] != "Identifier"
        ]

        for idx, (val, value_type, identifier_flag, starts_with_flag, trailing_space_flag,
                  nbsp_flag, actual_string, identifier_value, format_string,
                  capitalization_flag, have_one_parenthesis_flag) in enumerate(combined_values, start=1):

            # Dynamic prefix per position
            if total == 1:
                feature_prefix = "M0"
                attr_name_new = f"Main string - P0/M0"
                feature_code_new = f"{feature_prefix}-ST-P0"
            else:
                feature_prefix = f"M{idx}"
                attr_name_new = f"Main string - P{idx}/M0"
                feature_code_new = f"{feature_prefix}-ST-P{idx}"

            if value_type == "Accepted":
                attr_name = f"Accepted-Term P{idx}"
                feature_code = f"{feature_prefix}-AT-P{idx}"
            else:
                attr_name = f"FreeText P{idx}"
                feature_code = f"{feature_prefix}-FT-P{idx}"

            try:
                num, unit = extract_value_parts(val)
            except:
                num, unit = "", ""

            attribute_value = original_value if total == 1 and has_identifier_value else val
            combined_identifier_flag = "Yes" if has_identifier_value else identifier_flag

            combined_row = {
                "ValueID": value_id,
                "AcceptedValue": original_value,
                "AttributeValue": attribute_value,
                "AttributeName": attr_name,
                "Pattern": pattern_string,
                "AttributeName_new": attr_name_new,
                "FeatureCode_new": feature_code_new,
                "DetailedValueTypeNew": detailed_type_new,
                "AbsolutePattern": pattern_string,
                "DataDefinition": data_def,
                "AcceptedFeatureName": accepted_feature,
                "PartCount": part_count,
                "Identifier": combined_identifier_flag,
                "StartsWithParenthesis": starts_with_flag
            }

            all_combined.append(combined_row)

        return expanded, pattern, controller, all_combined

    # ---------------- CONTROLLER ----------------
    def build_controller(self, value_id, accepted_count, free_count, total,
                         detailed_type, detailed_type_new):

        results = []

        is_single = total == 1

        idx = 1

        # Accepted Terms
        for i in range(1, accepted_count + 1):

            prefix = "M0" if is_single else f"M{idx}"

            results.append(
                ControllerResult(
                    value_id,
                    detailed_type,
                    f"Accepted-Term P{i}",
                    f"{prefix}-AT-P{i}",
                    detailed_type_new,
                    "Main string - P0/M0" if is_single else f"Main string - P{i}/M{idx}",
                    f"{prefix}-ST-P0" if is_single else f"{prefix}-ST-P{i}"
                )
            )

            idx += 0 if is_single else 1

        # Free Text
        for i in range(1, free_count + 1):

            prefix = "M0" if is_single else f"M{idx}"

            results.append(
                ControllerResult(
                    value_id,
                    detailed_type,
                    f"FreeText P{i}",
                    f"{prefix}-FT-P{i}",
                    detailed_type_new,
                    "Main string - P0/M0" if is_single else f"Main string - P{i}/M{idx}",
                    f"{prefix}-ST-P0" if is_single else f"{prefix}-ST-P{i}"
                )
            )

            idx += 0 if is_single else 1

        return results


# ============================================================
# WRITER  (returns bytes instead of writing to disk)
# ============================================================
def build_output(expanded, patterns, controller, combined) -> bytes:

    expanded_df = pd.DataFrame([vars(x) for x in expanded])
    unique_values_df = expanded_df.drop_duplicates(subset=["parsed"])

    pattern_df = pd.DataFrame([
        {
            "Pattern": x.pattern,
            "AbsolutePattern": x.pattern,
            "ValueType": remove_after_x(x.detailed_type_new),
            "DetailedValueTypeNew": x.detailed_type_new,
        }
        for x in patterns
    ])

    controller_df = pd.DataFrame([vars(x) for x in controller])

    combined_df = pd.DataFrame(combined)

    f_combined_df = combined_df[
        [
            "DataDefinition",
            "AcceptedFeatureName",
            "PartCount",
            "ValueID",
            "AcceptedValue",
            "DetailedValueTypeNew",
            "Pattern",
            "AttributeName_new",
            "FeatureCode_new",
            "AttributeValue",
        ]
    ]
    f_combined_df = f_combined_df.drop_duplicates()

    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        expanded_df.to_excel(writer, sheet_name="String table", index=False)
        pattern_df.to_excel(writer, sheet_name="Pattern", index=False)
        controller_df.to_excel(writer, sheet_name="Controller", index=False)
        combined_df.to_excel(writer, sheet_name="Combined", index=False)
        f_combined_df.to_excel(writer, sheet_name="F_Combined", index=False)
        unique_values_df.to_excel(writer, sheet_name="Unique Values", index=False)

    return buffer.getvalue()


# ============================================================
# MAIN PIPELINE
# ============================================================
def run_pipeline(input_file, acc_terms_file, progress=None):

    df, acc_terms_set, acc_terms_set_lower = load_data(
        input_file,
        acc_terms_file,
        CONFIG["accepted_terms_column"]
    )

    processor = ValueProcessor(acc_terms_set, CONFIG)

    all_expanded = []
    all_patterns = []
    all_controller = []
    all_combined = []

    seen_patterns = set()

    n = len(df)
    for i, (_, row) in enumerate(df.iterrows()):

        if progress is not None and (i % 50 == 0 or i == n - 1):
            progress.progress((i + 1) / max(n, 1))

        if not str(row[CONFIG["value_column"]]).strip():
            continue

        expanded, pattern, controller, combined = processor.process_row(row)

        all_expanded.extend(expanded)
        all_controller.extend(controller)
        all_combined.extend(combined)

        key = (pattern.pattern, pattern.detailed_type, pattern.detailed_type_new)
        if key not in seen_patterns:
            seen_patterns.add(key)
            all_patterns.append(pattern)

    return build_output(all_expanded, all_patterns, all_controller, all_combined)


# ============================================================
# STREAMLIT UI
# ============================================================
st.set_page_config(page_title="Accepted Term Processor", page_icon="📊", layout="centered")
st.title("📊 Accepted Term Processor")

# # ---- Accepted terms source ----
st.download_button(
    "📄 Download accepted terms template",
    data=ACC_TERMS_TEMPLATE,
    file_name="accepted_terms_template.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
)
# st.subheader("1. Accepted terms file")
# source = st.radio("Source", ["Google Drive", "Upload"], horizontal=True)

# acc_terms_bytes = None
# if source == "Google Drive":
#     drive_link = st.text_input("Drive link or file ID", value=ACC_TERMS_DRIVE)
#     if drive_link:
#         try:
#             acc_terms_bytes = download_acc_terms_from_drive(drive_link)
#             st.success("Accepted terms loaded from Drive.")
#         except Exception as e:
#             st.error(str(e))
# else:
#     up = st.file_uploader("Accepted terms (.xlsx)", type=["xlsx", "xls"], key="acc")
#     if up:
#         acc_terms_bytes = up.getvalue()
st.subheader("1. Accepted terms file")
source = st.radio("Source", ["Google Drive", "Upload"], horizontal=True)

acc_terms_bytes = None
if source == "Google Drive":
    with st.expander("Change Drive link"):
        drive_link = st.text_input("Drive link or file ID", value=ACC_TERMS_DRIVE)

    if drive_link:
        try:
            acc_terms_bytes = download_acc_terms_from_drive(drive_link)
            st.success("Accepted terms loaded from Drive.")
        except Exception as e:
            st.error(str(e))
else:
    up = st.file_uploader("Accepted terms (.xlsx)", type=["xlsx", "xls"], key="acc")
    if up:
        acc_terms_bytes = up.getvalue()
# ---- Input file ----
st.subheader("2. Input file")
# input_upload = st.file_uploader("Backlog string file (.xlsx)", type=["xlsx", "xls"], key="inp")
# st.subheader("2. Input file")
st.download_button(
    "📄 Download input template",
    data=INPUT_TEMPLATE,
    file_name="input_template.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
)
input_upload = st.file_uploader("Backlog string file (.xlsx)", type=["xlsx", "xls"], key="inp")

# ---- Run ----
st.subheader("3. Run")
if st.button("Process", type="primary", disabled=not (acc_terms_bytes and input_upload)):
    try:
        bar = st.progress(0.0)
        with st.spinner("Processing..."):
            result_bytes = run_pipeline(
                io.BytesIO(input_upload.getvalue()),
                io.BytesIO(acc_terms_bytes),
                progress=bar,
            )
        st.session_state["result"] = result_bytes
        st.success("✅ Done!")
    except KeyError as e:
        st.error(f"Missing column in one of the files: {e}")
    except Exception as e:
        st.exception(e)

if "result" in st.session_state:
    st.download_button(
        "⬇️ Download result.xlsx",
        data=st.session_state["result"],
        file_name=CONFIG["output_file"],
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
