# -*- coding: utf-8 -*-
"""
Railway Survey Consolidation Engine (Streamlit App - V8.5)
"""

import io
import math
import zipfile
from pathlib import Path

import numpy as np
import pandas as pd
import streamlit as st
from docx import Document

# ============================================================
# Page Configuration & Header
# ============================================================
st.set_page_config(
    page_title="Railway Survey Consolidation Engine",
    page_icon="🚆",
    layout="wide",
)

st.title("🚆 Railway Survey Consolidation Engine (V8.5)")
st.markdown(
    """
    This tool automatically cleans, interpolates design values, matches layouts, 
    and aligns output metrics into a standardized Excel format (`TCM data paste area`) 
    with **2 blank rows** above the column header.

    **Supported File Formats:**
    1. **Sydney Trains Survey Sheets:** TCM (Track Control Marks) & FSheets (Curve geometry / design profiles) in `.docx` or `.xlsx`
    2. **ARTC M-Sheets (Track Information):** Excel workbooks (`.xlsx`) containing Track Design, Centres, and Offset metrics
    3. **UGL AR Sheets:** Excel workbooks (`.xlsx`) containing `'TCM- Design'` Offset and `'Location - KMs'` metrage
    """
)

st.divider()

# ============================================================
# Helpers & Configurations
# ============================================================
def clean_track_name(track: str) -> str:
    track = track.replace("Sydney Platform No5 Road Platform", "Sydney Plat 5 Rd")
    track = track.replace("Sydney Platform No6 Road Platform", "Sydney Plat 6 Rd")
    return track.strip()


def get_track_name(text: str) -> str:
    if "For " not in text:
        return text
    return text.split("For ")[1].split(" (Basecode")[0]


def robust_find_column(headers_upper, primary_keywords, secondary_keywords):
    for idx, h in enumerate(headers_upper):
        if any(p in h for p in primary_keywords) and "ERROR" not in h:
            return idx
    for idx, h in enumerate(headers_upper):
        if any(s in h for s in secondary_keywords) and "ERROR" not in h:
            return idx
    for idx, h in enumerate(headers_upper):
        if any(p in h for p in primary_keywords):
            return idx
    return None


STANDARD_COLUMNS = [
    "Survey Mark Number", "Point Number", "Mark Type", "Reduced Level",
    "Description", "Metrage", "Offset", "Lift", "Super", "Centres",
    "Track", "Job Reference", "Comments", "Images"
]

FEATURE_KEYWORDS = ["TP", "TRS", "CTRS", "CTP", "Ea", "Bend"]


def process_uploaded_files(uploaded_files, ascending: bool = True):
    logs = []
    tcm_dfs = {}
    fsheet_dfs = {}
    msheet_flags = {}
    track_source_filenames = {}

    for uploaded_file in uploaded_files:
        filename = uploaded_file.name
        file_bytes = uploaded_file.getvalue()
        file_ext = Path(filename).suffix.lower()
        logs.append(f"Processing: {filename} ({file_ext})")

        if file_ext == ".xlsx":
            xls = pd.ExcelFile(io.BytesIO(file_bytes))
            for sheet in xls.sheet_names:
                try:
                    raw = pd.read_excel(io.BytesIO(file_bytes), sheet_name=sheet, header=None, dtype=str).fillna("")

                    # Look for tiered header rows (typically at Row 11 and 12, or indices 11 & 12)
                    combined_headers = []
                    if len(raw) > 12:
                        row11 = [str(x).strip() for x in raw.iloc[11]]
                        row12 = [str(x).strip() for x in raw.iloc[12]]

                        current_parent = ""
                        for p_val, c_val in zip(row11, row12):
                            if p_val:
                                current_parent = p_val
                            combined_val = (
                                f"{current_parent} - {c_val}"
                                if current_parent and c_val
                                else (p_val or c_val or "")
                            )
                            combined_headers.append(combined_val.strip())

                    text_blob = " ".join(raw.astype(str).values.flatten()) + " " + " ".join(combined_headers)
                    text_upper = text_blob.upper()

                    is_ugl_ar = (
                        "TCM- DESIGN" in text_upper
                        or "LOCATION - KMS" in text_upper
                        or "TCM - DESIGN" in text_upper
                    )
                    is_msheet = "M SHEETS" in text_upper or "TRACK:" in text_upper

                    if is_ugl_ar:
                        logs.append(f"  Detected UGL AR-Sheet format in sheet '{sheet}'")
                        track_name = ""
                        for r in range(min(len(raw), 15)):
                            for c in range(len(raw.columns)):
                                val = str(raw.iat[r, c]).strip().upper()
                                if "TRACK:" in val or "LINE:" in val:
                                    if c + 1 < len(raw.columns):
                                        track_name = str(raw.iat[r, c + 1]).strip()
                                        break
                                elif len(val) > 0 and (val.startswith("TRW") or "MAIN" in val or "LINE" in val) and c == 0:
                                    track_name = val
                            if track_name:
                                break

                        track = clean_track_name(track_name) if track_name else sheet
                        msheet_flags[track] = True
                        track_source_filenames[track] = filename

                        headers_upper = [h.upper() for h in combined_headers]
                        logs.append(f"  -> Extracted combined tiered headers: {combined_headers[:10]}...")

                        col_mapping = {}
                        for idx, h in enumerate(headers_upper):
                            if "FRAME - POINT" in h:
                                col_mapping["Mark Type"] = idx
                            elif "TCM - MARK" in h or "TCM - OHWS" in h or ("MARK" in h and "TCM" in h):
                                col_mapping["Survey Mark Number"] = idx
                                if "Mark Type" not in col_mapping:
                                    col_mapping["Mark Type"] = idx
                            elif "LOCATION - KMS" in h or "LOCATION - KM" in h:
                                col_mapping["Metrage"] = idx
                            elif "TCM - DESIGN" in h or "TCM - OFFSET" in h or "TCM - DES" in h:
                                col_mapping["Offset"] = idx
                            elif "SUPERELEVATION - DESIGN" in h or "SUPER - DESIGN" in h or "SUPERELEVATION - DES" in h:
                                col_mapping["Super"] = idx
                            elif "CENTRES - DESIGN" in h or "CENTRES - DES" in h or "TRACK CENTRES" in h:
                                col_mapping["Centres"] = idx
                            elif "TCM - SIDE" in h and "Side_Col" not in col_mapping:
                                col_mapping["Side_Col"] = idx

                        # Fallback mapping
                        for idx, h in enumerate(headers_upper):
                            if "Metrage" not in col_mapping and ("KMS" in h or "KM" in h):
                                col_mapping["Metrage"] = idx
                            if "Offset" not in col_mapping and "OFFSET" in h:
                                col_mapping["Offset"] = idx
                            if "Super" not in col_mapping and "SUPER" in h:
                                col_mapping["Super"] = idx
                            if "Centres" not in col_mapping and "CENTRES" in h:
                                col_mapping["Centres"] = idx
                            if "Survey Mark Number" not in col_mapping and "MARK" in h:
                                col_mapping["Survey Mark Number"] = idx
                            if "Mark Type" not in col_mapping and "POINT" in h:
                                col_mapping["Mark Type"] = idx

                        logs.append(f"  -> Target Column Mapping: {col_mapping}")

                        data_rows = raw.iloc[13:].copy()
                        parsed_df = pd.DataFrame()

                        std_cols_to_parse = ["Survey Mark Number", "Mark Type", "Metrage", "Super", "Centres", "Offset"]
                        if "Side_Col" in col_mapping:
                            std_cols_to_parse.append("Side_Col")

                        for std_col in std_cols_to_parse:
                            if std_col == "Side_Col":
                                parsed_df["Side_Col"] = data_rows.iloc[:, col_mapping["Side_Col"]]
                            elif std_col in col_mapping:
                                parsed_df[std_col] = data_rows.iloc[:, col_mapping[std_col]]
                            else:
                                parsed_df[std_col] = np.nan

                        parsed_df["Metrage"] = pd.to_numeric(parsed_df["Metrage"], errors="coerce") * 1000.0
                        parsed_df = parsed_df.dropna(subset=["Metrage"])
                        parsed_df["Track"] = track

                        for col in ["Super", "Centres", "Offset"]:
                            if col in parsed_df.columns:
                                cleaned_series = parsed_df[col].astype(str).str.strip()
                                cleaned_series = cleaned_series.replace({"?": "0", "": "0", "NaN": "0", "nan": "0"})
                                num_vals = pd.to_numeric(cleaned_series, errors="coerce").fillna(0)
                                if col == "Super":
                                    parsed_df[col] = num_vals.round()
                                elif col == "Offset":
                                    scaled_val = num_vals / 1000.0
                                    if "Side_Col" in parsed_df.columns:
                                        sides = parsed_df["Side_Col"].astype(str).str.strip().str.upper()
                                        parsed_df[col] = np.where(sides == "D", -abs(scaled_val), abs(scaled_val))
                                    else:
                                        parsed_df[col] = scaled_val
                                else:
                                    parsed_df[col] = num_vals

                        if "Side_Col" in parsed_df.columns:
                            parsed_df = parsed_df.drop(columns=["Side_Col"])

                        tcm_dfs[track] = parsed_df
                        logs.append(
                            f"  Loaded UGL AR-Sheet for Track '{track}': {len(parsed_df)} rows (Offsets scaled /1000 and signed by Side)"
                        )
                        continue

                    if is_msheet:
                        logs.append(f"  Detected M-Sheet format in sheet '{sheet}'")
                        track_name = ""
                        for r in range(min(len(raw), 15)):
                            for c in range(len(raw.columns)):
                                val = str(raw.iat[r, c]).strip().upper()
                                if "TRACK:" in val:
                                    if c + 1 < len(raw.columns):
                                        track_name = str(raw.iat[r, c + 1]).strip()
                                        break
                            if track_name:
                                break

                        track = clean_track_name(track_name) if track_name else sheet
                        msheet_flags[track] = True
                        track_source_filenames[track] = filename

                        header_row = None
                        for r in range(len(raw)):
                            row_vals_upper = [str(x).strip().upper() for x in raw.iloc[r]]
                            if any("METRAGE" in val for val in row_vals_upper) and any(
                                "MARK" in val or "OHWS" in val for val in row_vals_upper
                            ):
                                header_row = r
                                break

                        if header_row is None:
                            logs.append(f"  Could not find header row for M-Sheet in sheet {sheet}")
                            continue

                        headers = [str(x).strip() for x in raw.iloc[header_row]]
                        headers_upper = [h.upper() for h in headers]

                        col_mapping = {}
                        for idx, h in enumerate(headers_upper):
                            if "MARK" in h or "OHWS" in h:
                                col_mapping["Survey Mark Number"] = idx
                                col_mapping["Mark Type"] = idx
                            elif "METRAGE" in h:
                                col_mapping["Metrage"] = idx

                        super_idx = robust_find_column(
                            headers_upper,
                            ["EA SUPER DESIGN", "SUPER DESIGN", "EA SUPER 1ST", "SUPER 1ST", "SUPER FINAL"],
                            ["SUPER", "EA SUPER"],
                        )
                        if super_idx is not None:
                            col_mapping["Super"] = super_idx

                        centres_idx = robust_find_column(
                            headers_upper,
                            ["CTR'S DESIGN", "CENTRES DESIGN", "CTR'S 1ST", "CENTRES 1ST", "CTR'S FINAL"],
                            ["CTR'S", "CENTRES"],
                        )
                        if centres_idx is not None:
                            col_mapping["Centres"] = centres_idx

                        offset_idx = robust_find_column(
                            headers_upper,
                            [
                                "TCM TO NEAR RAIL DESIGN",
                                "TCM TO NEAR LOW RAIL",
                                "TAP TO NEAR RAIL DESIGN",
                                "TAP TO NEAR",
                                "TCM TO NEAR RAIL 1ST",
                                "TCM TO NEAR RAIL FINAL",
                            ],
                            ["TCM TO NEAR", "TAP TO NEAR", "TAP", "OFFSET"],
                        )
                        if offset_idx is not None:
                            col_mapping["Offset"] = offset_idx

                        data_rows = raw.iloc[header_row + 2 :].copy()
                        parsed_df = pd.DataFrame()
                        for std_col in ["Survey Mark Number", "Mark Type", "Metrage", "Super", "Centres", "Offset"]:
                            if std_col in col_mapping:
                                parsed_df[std_col] = data_rows.iloc[:, col_mapping[std_col]]
                            else:
                                parsed_df[std_col] = np.nan

                        parsed_df["Metrage"] = pd.to_numeric(parsed_df["Metrage"], errors="coerce")
                        parsed_df = parsed_df.dropna(subset=["Metrage"])
                        parsed_df["Track"] = track

                        for col in ["Super", "Centres", "Offset"]:
                            if col in parsed_df.columns:
                                cleaned_series = parsed_df[col].astype(str).str.strip()
                                cleaned_series = cleaned_series.replace({"?": "0", "": "0", "NaN": "0", "nan": "0"})
                                num_vals = pd.to_numeric(cleaned_series, errors="coerce").fillna(0)
                                if col == "Super":
                                    parsed_df[col] = num_vals.round()
                                else:
                                    parsed_df[col] = num_vals

                        tcm_dfs[track] = parsed_df
                        logs.append(f"  Loaded M-Sheet for Track '{track}': {len(parsed_df)} rows")
                        continue

                    tcm_score = sum(
                        k in text_upper for k in ["SURVEY MARK NUMBER", "POINT NUMBER", "REDUCED LEVEL", "METRAGE"]
                    )
                    fs_score = sum(k in text_upper for k in ["SUPER RAMP", "RADIUS", "LOCATION KM", "TP", "TRS"])

                    if tcm_score >= 3:
                        sheet_type = "TCM"
                    elif fs_score >= 3:
                        sheet_type = "FSHEET"
                    else:
                        continue

                    title = None
                    for r in range(min(len(raw), 20)):
                        for c in range(min(len(raw.columns), 10)):
                            val = str(raw.iat[r, c]).strip()
                            if val.startswith("Track Control Marks For") or val.startswith("FSheet For"):
                                title = val
                                break
                        if title:
                            break

                    track = clean_track_name(get_track_name(title)) if title else sheet
                    track_source_filenames[track] = filename

                    if sheet_type == "TCM":
                        header_row = None
                        for r in range(len(raw)):
                            row_vals = [str(v).strip() for v in raw.iloc[r]]
                            if "Survey Mark Number" in row_vals and "Metrage" in row_vals:
                                header_row = r
                                break
                        if header_row is None:
                            continue

                        headers = list(raw.iloc[header_row])
                        unique_headers = []
                        seen = {}
                        for col in headers:
                            col = str(col).strip()
                            if col not in seen:
                                seen[col] = 1
                                unique_headers.append(col)
                            else:
                                seen[col] += 1
                                unique_headers.append(f"{col}_{seen[col]}")

                        data = raw.iloc[header_row + 1 :].copy()
                        data.columns = unique_headers
                        data = data.reset_index(drop=True)

                        if "Metrage" in data.columns:
                            data["Metrage"] = pd.to_numeric(data["Metrage"], errors="coerce")
                        if "Super" in data.columns:
                            data["Super"] = pd.to_numeric(data["Super"], errors="coerce")

                        tcm_dfs[track] = data
                        logs.append(f"  Loaded TCM for Track '{track}': {len(data)} rows")

                    elif sheet_type == "FSHEET":
                        header_row = None
                        for r in range(len(raw)):
                            row_vals = [str(v).strip() for v in raw.iloc[r]]
                            if "Super" in row_vals and "KM" in row_vals:
                                header_row = r
                                break
                        if header_row is None:
                            continue

                        headers = list(raw.iloc[header_row])
                        unique_headers = []
                        seen = {}
                        for col in headers:
                            col = str(col).strip()
                            if col not in seen:
                                seen[col] = 1
                                unique_headers.append(col)
                            else:
                                seen[col] += 1
                                unique_headers.append(f"{col}_{seen[col]}")

                        data = raw.iloc[header_row + 2 :].copy()
                        data.columns = unique_headers
                        data.columns = ["Feature" if str(col).strip() == "" else col for col in data.columns]
                        data = data.reset_index(drop=True)

                        fsheet_dfs[track] = data
                        logs.append(f"  Loaded FSheet for Track '{track}': {len(data)} rows")
                except Exception as ex:
                    logs.append(f"  Error reading sheet {sheet}: {ex}")

        elif file_ext == ".docx":
            doc = Document(io.BytesIO(file_bytes))
            tcm_sections = {}
            fsheet_tables = {}

            for i, table in enumerate(doc.tables):
                try:
                    heading = table.cell(0, 0).text.strip()
                except Exception:
                    continue

                if heading.startswith("Track Control Marks For"):
                    track = clean_track_name(get_track_name(heading))
                    track_source_filenames[track] = filename
                    if i + 1 < len(doc.tables):
                        parent_table = doc.tables[i + 1]
                        for row in parent_table.rows:
                            for cell in row.cells:
                                for nested in cell.tables:
                                    rows = []
                                    for r in nested.rows:
                                        rows.append([c.text.replace("\n", " ").strip() for c in r.cells])
                                    tcm_sections.setdefault(track, []).append(rows)

                elif heading.startswith("FSheet For"):
                    track = clean_track_name(get_track_name(heading))
                    track_source_filenames[track] = filename
                    if i + 1 < len(doc.tables):
                        ftable = doc.tables[i + 1]
                        rows = []
                        for r in ftable.rows:
                            rows.append([c.text.replace("\n", " ").strip() for c in r.cells])
                        fsheet_tables[track] = rows

            for track, sections in tcm_sections.items():
                merged = []
                first = True
                for section in sections:
                    if first:
                        merged.extend(section)
                        first = False
                    else:
                        merged.extend(section[4:])
                if merged:
                    headers = merged[1]
                    data = merged[4:]
                    df = pd.DataFrame(data, columns=headers)
                    if "Metrage" in df.columns:
                        df["Metrage"] = pd.to_numeric(df["Metrage"], errors="coerce")
                    if "Super" in df.columns:
                        df["Super"] = pd.to_numeric(df["Super"], errors="coerce")
                    tcm_dfs[track] = df
                    logs.append(f"  Loaded TCM from DOCX for Track '{track}': {len(df)} rows")

            for track, rows in fsheet_tables.items():
                try:
                    headers = rows[0]
                    unique_headers = []
                    seen = {}
                    for col in headers:
                        if col not in seen:
                            seen[col] = 1
                            unique_headers.append(col)
                        else:
                            seen[col] += 1
                            unique_headers.append(f"{col}_{seen[col]}")
                    data = rows[4:]
                    df = pd.DataFrame(data, columns=unique_headers)
                    fsheet_dfs[track] = df
                    logs.append(f"  Loaded FSheet from DOCX for Track '{track}': {len(df)} rows")
                except Exception as ex:
                    logs.append(f"  Error processing FSheet for '{track}': {ex}")

    # ============================================================
    # Process Tracks and Generate Individual Outputs in Memory
    # ============================================================
    logs.append("\n" + "=" * 60)
    logs.append("PROCESSING AND EXPORTING CONSOLIDATED TRACK FILES")
    logs.append("=" * 60)

    all_tracks = sorted(set(tcm_dfs.keys()) | set(fsheet_dfs.keys()))
    outputs = {}  # track_output_file -> {"bytes": bytes, "df": DataFrame, "track": str}

    for idx, track in enumerate(all_tracks):
        logs.append(f"\nProcessing Track: {track}")
        is_msheet_source = msheet_flags.get(track, False)

        if track in tcm_dfs:
            tcm_df = tcm_dfs[track].copy()
        else:
            tcm_df = pd.DataFrame(columns=STANDARD_COLUMNS)

        if "Super" in tcm_df.columns:
            tcm_df["Super"] = pd.to_numeric(tcm_df["Super"], errors="coerce")

        # Sydney Trains documents (TCM and/or FSheet, excluding ARTC M-Sheets & UGL AR-Sheets)
        if not is_msheet_source:
            if track in fsheet_dfs:
                fsheet_df = fsheet_dfs[track].copy()
                if "Super" in fsheet_df.columns:
                    fsheet_df["Super"] = pd.to_numeric(fsheet_df["Super"], errors="coerce").round()

                km_columns = [c for c in fsheet_df.columns if str(c).startswith("KM")]
                if len(km_columns) == 0:
                    combined = tcm_df
                else:
                    km_col = km_columns[0]
                    fsheet_df[km_col] = pd.to_numeric(fsheet_df[km_col], errors="coerce")
                    fsheet_filtered = fsheet_df[fsheet_df["Super"].notna()].copy()

                    feature_col = "Feature" if "Feature" in fsheet_df.columns else None
                    if feature_col is None:
                        for col in fsheet_df.columns:
                            if fsheet_filtered[col].astype(str).str.strip().isin(FEATURE_KEYWORDS).any():
                                feature_col = col
                                break

                    base_columns = list(tcm_df.columns) if len(tcm_df.columns) > 0 else STANDARD_COLUMNS
                    mapped_rows = pd.DataFrame(columns=base_columns)
                    mapped_rows["Super"] = fsheet_filtered["Super"]
                    mapped_rows["Metrage"] = (fsheet_filtered[km_col] * 1000).round(3)
                    mapped_rows["Mark Type"] = (
                        fsheet_filtered[feature_col].fillna("").astype(str).str.strip() if feature_col else ""
                    )

                    transition_rows = []
                    for i in range(len(fsheet_filtered) - 1):
                        try:
                            curr = fsheet_filtered.iloc[i]
                            nxt = fsheet_filtered.iloc[i + 1]
                            start_m = float(curr[km_col]) * 1000.0
                            end_m = float(nxt[km_col]) * 1000.0
                            start_s = float(curr["Super"])
                            end_s = float(nxt["Super"])
                            if start_s == end_s or end_m <= start_m:
                                continue

                            # Strict next even 5m multiple after start_m (e.g., 293567 -> 293570)
                            next_interval = (math.floor(start_m / 5.0) + 1) * 5.0
                            while next_interval < end_m - 1e-6:
                                proportion = (next_interval - start_m) / (end_m - start_m)
                                new_super = round(start_s + ((end_s - start_s) * proportion))
                                row = {c: np.nan for c in base_columns}
                                row["Metrage"] = round(next_interval, 3)
                                row["Super"] = new_super
                                row["Mark Type"] = ""
                                transition_rows.append(row)
                                next_interval += 5.0
                        except Exception:
                            pass

                    interp_df = pd.DataFrame(transition_rows)
                    combined = pd.concat([tcm_df, mapped_rows, interp_df], ignore_index=True)
            else:
                combined = tcm_df

            # Clean & sort Sydney Trains points chronologically before gap-filling
            combined["Metrage"] = pd.to_numeric(combined["Metrage"], errors="coerce").round(3)
            combined = combined.dropna(subset=["Metrage"])
            if "Super" in combined.columns:
                combined["Super"] = pd.to_numeric(combined["Super"], errors="coerce")
            combined = combined.sort_values(by="Metrage", ascending=True)
            combined = combined.drop_duplicates(subset=["Metrage"], keep="first").reset_index(drop=True)

            # Fill missing points across consecutive marks:
            # - If cross level (Super) is changing between marks: insert a row every even 5m
            #   with linearly interpolated Super design (e.g., 293567 -> 293570, 293575, ...)
            # - If cross level is constant and gap > 20m: insert a row every even 20m
            filler_rows = []
            rows = combined.to_dict(orient="records")
            for j in range(len(rows) - 1):
                current = rows[j]
                nxt = rows[j + 1]
                try:
                    start_m = float(current["Metrage"])
                    end_m = float(nxt["Metrage"])
                except (ValueError, TypeError):
                    continue

                if end_m <= start_m:
                    continue

                gap = end_m - start_m
                s1 = current.get("Super", np.nan)
                s2 = nxt.get("Super", np.nan)
                s1_valid = pd.notna(s1)
                s2_valid = pd.notna(s2)

                super_changing = s1_valid and s2_valid and (float(s1) != float(s2))

                if super_changing:
                    start_s = float(s1)
                    end_s = float(s2)
                    # First even 5m mark strictly greater than start_m (e.g., 293567 -> 293570)
                    next_5 = (math.floor(start_m / 5.0) + 1) * 5.0
                    while next_5 < end_m - 1e-6:
                        proportion = (next_5 - start_m) / (end_m - start_m)
                        new_super = round(start_s + ((end_s - start_s) * proportion))
                        row = {c: np.nan for c in combined.columns}
                        row["Metrage"] = round(next_5, 3)
                        row["Super"] = new_super
                        row["Mark Type"] = ""
                        filler_rows.append(row)
                        next_5 += 5.0
                elif gap > 20.0:
                    # Constant cross level with gap > 20m: insert even 20m intervals
                    next_20 = (math.floor(start_m / 20.0) + 1) * 20.0
                    while next_20 < end_m - 1e-6:
                        row = {c: np.nan for c in combined.columns}
                        row["Metrage"] = round(next_20, 3)
                        row["Super"] = round(float(s1)) if s1_valid else np.nan
                        row["Mark Type"] = ""
                        filler_rows.append(row)
                        next_20 += 20.0

            if filler_rows:
                filler_df = pd.DataFrame(filler_rows)
                combined = pd.concat([combined, filler_df], ignore_index=True)
                combined["Metrage"] = pd.to_numeric(combined["Metrage"], errors="coerce").round(3)
                combined = combined.sort_values(by="Metrage", ascending=True)
                combined = combined.drop_duplicates(subset=["Metrage"], keep="first").reset_index(drop=True)
                logs.append(f"  Inserted {len(filler_rows)} interpolated / gap-fill rows (5m super transitions & >20m gaps)")

            if "Super" in combined.columns:
                combined["Super"] = pd.to_numeric(combined["Super"], errors="coerce").fillna(0).round()
        else:
            combined = tcm_df
            if "Super" in combined.columns:
                combined["Super"] = pd.to_numeric(combined["Super"], errors="coerce").fillna(0).round()

        if "Metrage" in combined.columns:
            combined["Metrage"] = pd.to_numeric(combined["Metrage"], errors="coerce")
            combined = combined.sort_values(by="Metrage", ascending=ascending)

        for col in STANDARD_COLUMNS:
            if col not in combined.columns:
                combined[col] = np.nan

        combined = combined[
            [c for c in STANDARD_COLUMNS if c in combined.columns]
            + [c for c in combined.columns if c not in STANDARD_COLUMNS]
        ]

        # Resolve original source filename
        source_file = track_source_filenames.get(track, "")
        if source_file:
            base_name = Path(source_file).stem
            track_output_file = f"{base_name} Track Meas Data.xlsx"
        else:
            if not track or str(track).strip() == "":
                clean_name = f"Unnamed_Track_{idx + 1}"
            else:
                clean_name = str(track).replace("/", "_").replace("\\", "_").strip()
            track_output_file = f"{clean_name} Track Meas Data.xlsx"

        # Avoid duplicate filenames if multiple tracks came from the same workbook
        if track_output_file in outputs:
            safe_track = str(track).replace("/", "_").replace("\\", "_").strip()
            track_output_file = f"{Path(track_output_file).stem} - {safe_track}.xlsx"

        excel_buffer = io.BytesIO()
        with pd.ExcelWriter(excel_buffer, engine="openpyxl") as writer:
            combined.to_excel(
                writer,
                sheet_name="TCM data paste area",
                index=False,
                header=True,
                startrow=2,
            )
        excel_buffer.seek(0)

        outputs[track_output_file] = {
            "bytes": excel_buffer.getvalue(),
            "df": combined,
            "track": track,
        }
        logs.append(f"  Generated output: {track_output_file} ({len(combined)} rows)")

    return outputs, logs


# ============================================================
# Streamlit User Interface
# ============================================================
col1, col2 = st.columns([3, 1])

with col1:
    uploaded_files = st.file_uploader(
        "Upload Railway Survey Files (.docx / .xlsx)",
        type=["docx", "xlsx"],
        accept_multiple_files=True,
    )

with col2:
    sort_choice = st.radio(
        "Metrage Sort Order",
        options=["Ascending", "Descending"],
        index=0,
    )
    ascending_order = sort_choice == "Ascending"

if uploaded_files:
    if st.button("🚀 Process Survey Files", type="primary"):
        with st.spinner("Consolidating survey data..."):
            outputs, logs = process_uploaded_files(uploaded_files, ascending=ascending_order)
            st.session_state["outputs"] = outputs
            st.session_state["logs"] = logs

if "outputs" in st.session_state:
    outputs = st.session_state["outputs"]
    logs = st.session_state["logs"]

    if outputs:
        st.success(f"Successfully generated {len(outputs)} track file(s)!")

        # If more than one file was produced, offer a convenient ZIP download all button
        if len(outputs) > 1:
            zip_buffer = io.BytesIO()
            with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zf:
                for out_name, out_data in outputs.items():
                    zf.writestr(out_name, out_data["bytes"])
            zip_buffer.seek(0)

            st.download_button(
                label="📦 Download All Files (.zip)",
                data=zip_buffer.getvalue(),
                file_name="Consolidated_Track_Meas_Data.zip",
                mime="application/zip",
                type="primary",
            )

        st.subheader("Exported Track Files")
        for out_name, out_data in outputs.items():
            with st.container(border=True):
                c1, c2 = st.columns([3, 1])
                with c1:
                    st.markdown(f"**Track:** `{out_data['track']}`")
                    st.caption(f"File: `{out_name}` • {len(out_data['df'])} rows")
                with c2:
                    st.download_button(
                        label="⬇️ Download Excel",
                        data=out_data["bytes"],
                        file_name=out_name,
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        key=f"dl_{out_name}",
                    )
                with st.expander("Preview Data"):
                    st.dataframe(out_data["df"].head(50), use_container_width=True)
    else:
        st.warning("No valid TCM, FSheet, M-Sheet, or UGL AR-Sheet data could be extracted from the uploaded files.")

    with st.expander("Processing Log", expanded=not bool(outputs)):
        st.code("\n".join(logs), language="text")
