#!/usr/bin/env python3
"""
Unified Hospital Disinfection Surveillance Pipeline
===================================================
Single-script workflow:

  sample_info.docx + observations.xlsx + template.docx
       →  unified_pipeline.py
       →  final_report.docx

Stages:
  1. Extract sample info from .docx → DataFrame
  2. Load observation values from Excel/CSV (phone-OCR or manual)
  3. Calculate bacterial colony results (CFU/mL, CFU/cm², etc.)
  4. Fill Word template placeholders → final report

Usage:
  python unified_pipeline.py \\
      --sample-docx "4.22机关医院西院区.docx" \\
      --observations-file observations.xlsx \\
      --template "Template-hospital-survailance4.0.docx" \\
      --event-id "202605012" \\
      --client "济宁市市直机关医院(西院区)" \\
      --date-received "2026年4月22日" \\
      --date-finished "2026年4月25日" \\
      --output "final_report.docx"

Or run interactively (no --event-id etc.) to be prompted for each field.
"""

import argparse
import logging
import math
import re
import sys
from typing import Optional, Tuple, Dict, List

import pandas as pd
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[logging.StreamHandler(sys.stdout)],
)
logger = logging.getLogger("unified_pipeline")

# ---------------------------------------------------------------------------
# Stage 1: Extract sample info from .docx
# ---------------------------------------------------------------------------

EXCLUDED_COLUMNS = [
    "环境类别",
    "细菌菌落总数",
    "金黄色葡萄球菌",
    "铜绿假单胞菌",
    "紫外线灯辐射照度",
    "紫外线灯辐射照度 (μW/cm2)",
]

UV_LIGHT_PATTERN = re.compile(r"紫外线灯")

COLUMN_MAPPING = {
    "编号": "ID",
    "采样地点": "Sampling Location",
    "样品名称": "Sample Name",
    "样 品 名 称": "Sample Name",
    "采样时间": "Sampling Time",
    "采样时间 (min)": "Sampling Time",
    "采样面积": "Sampling Area",
    "采样面积 (cm2或件)": "Sampling Area",
    "溶血性链球菌": "Hemolytic",
}

COLUMN_ORDER = [
    "ID",
    "Sampling Location",
    "Sample Name",
    "Sampling Time",
    "Sampling Area",
    "Hemolytic",
    "Observation",
    "Calculated",
]


def clean_cell_text(text: Optional[str]) -> str:
    if text is None:
        return ""
    return str(text).strip().replace("\n", " ").replace("\r", "")


def extract_sample_info_from_docx(docx_path: str) -> pd.DataFrame:
    """Extract all sample tables from the .docx and combine into a DataFrame."""
    doc = Document(docx_path)
    tables = []

    for table_idx, table in enumerate(doc.tables):
        data = []
        for row in table.rows:
            row_data = [clean_cell_text(cell.text) for cell in row.cells]
            data.append(row_data)

        if not data:
            logger.warning("Table %d is empty, skipping", table_idx + 1)
            continue

        header_row = data[0]
        df = pd.DataFrame(data[1:], columns=header_row)

        before = len(df)
        df = df[~df.apply(
            lambda r: r.astype(str).str.contains(UV_LIGHT_PATTERN, na=False).any(), axis=1
        )]
        if before != len(df):
            logger.info("Table %d: removed %d UV light rows", table_idx + 1, before - len(df))

        cols_to_keep = [
            c for c in df.columns
            if not any(excl in c for excl in EXCLUDED_COLUMNS)
        ]
        df = df[cols_to_keep]

        new_cols = []
        for col in df.columns:
            if col in COLUMN_MAPPING:
                new_cols.append(COLUMN_MAPPING[col])
            else:
                base = col.split("(")[0].strip()
                new_cols.append(COLUMN_MAPPING.get(base, col))
        df.columns = new_cols

        df = df.replace("√", "未检出")
        df = df.replace(r"^\s*$", "", regex=True)
        df = df.fillna("")

        tables.append(df)

    if not tables:
        raise ValueError("No valid tables found in the document.")

    combined = pd.concat(tables, ignore_index=True)

    if "Observation" not in combined.columns:
        combined["Observation"] = ""
    if "Calculated" not in combined.columns:
        combined["Calculated"] = ""

    available = [c for c in COLUMN_ORDER if c in combined.columns]
    combined = combined[available]

    # Drop completely empty trailing rows
    bool_mask = combined.apply(
        lambda r: r.astype(str).str.strip().replace("", pd.NA).notna().any(), axis=1
    )
    combined = combined[bool_mask].reset_index(drop=True)

    logger.info("Extracted %d samples from %d tables", len(combined), len(tables))
    return combined


# ---------------------------------------------------------------------------
# Stage 2: Load observation values from file
# ---------------------------------------------------------------------------

def load_observations(
    observations_path: str, df: pd.DataFrame
) -> pd.DataFrame:
    """
    Load observation values from an Excel/CSV file and merge into the DataFrame.

    The observation file can be in one of two formats:
      1. Two columns: "ID" and "Observation" — matched by sample ID.
      2. One column "Observation" — matched by position (first N rows).
    Missing/unmatched entries are left blank.
    """
    if observations_path.endswith(".csv"):
        obs_df = pd.read_csv(observations_path)
    else:
        obs_df = pd.read_excel(observations_path)

    logger.info("Observations file has %d rows, columns: %s",
                len(obs_df), list(obs_df.columns))

    if "ID" in obs_df.columns and "Observation" in obs_df.columns:
        obs_map = dict(zip(obs_df["ID"].astype(str), obs_df["Observation"]))
        for i, row_id in enumerate(df["ID"].astype(str)):
            if row_id in obs_map:
                val = obs_map[row_id]
                df.at[i, "Observation"] = str(val) if pd.notna(val) else ""
    elif "Observation" in obs_df.columns:
        for i in range(min(len(df), len(obs_df))):
            val = obs_df.at[i, "Observation"]
            df.at[i, "Observation"] = str(val) if pd.notna(val) else ""
    else:
        # Try to auto-detect: look for numeric columns, skip sequence-number columns
        numeric_cols = obs_df.select_dtypes(include=["number"]).columns
        if len(numeric_cols) > 0:
            best_col = None
            for col in numeric_cols:
                vals = obs_df[col].dropna()
                if len(vals) == 0:
                    continue
                # Skip columns that look like row numbers (1,2,3... with no variation)
                is_sequential = (
                    len(vals) >= 3
                    and (vals.iloc[0] == 1 or vals.iloc[0] == 0)
                    and all(abs(vals.iloc[i] - vals.iloc[i-1] - 1) < 0.5
                            for i in range(1, min(len(vals), 10)))
                )
                if not is_sequential:
                    best_col = col
                    break
            if best_col is None:
                best_col = numeric_cols[0]
            logger.info("Auto-detected observation column: '%s'", best_col)
            for i in range(min(len(df), len(obs_df))):
                val = obs_df.at[i, best_col]
                df.at[i, "Observation"] = str(int(val)) if pd.notna(val) else ""
        else:
            logger.warning(
                "Cannot find observation column. Expected 'Observation' or numeric column."
            )

    filled = (df["Observation"].notna() & (df["Observation"] != "")).sum()
    logger.info("Loaded %d observation values (%d samples have no data)",
                filled, len(df) - filled)
    return df


# ---------------------------------------------------------------------------
# Stage 3: Calculate bacterial colony results
# ---------------------------------------------------------------------------

def format_number(value) -> str:
    """Format a number for display with scientific notation for large values."""
    if isinstance(value, str) and value.startswith("<"):
        return value
    try:
        num = float(value)
        if num == 0:
            return "0"
        if num >= 100:
            exp = int(math.log10(num))
            mantissa = round(num / (10**exp) * 10) / 10
            superscript_map = {
                "0": "⁰", "1": "¹", "2": "²", "3": "³", "4": "⁴",
                "5": "⁵", "6": "⁶", "7": "⁷", "8": "⁸", "9": "⁹",
            }
            exp_superscript = "".join(superscript_map[d] for d in str(exp))
            return f"{mantissa:.1f}×10{exp_superscript}"
        if num >= 10:
            return f"{int(num)}"
        return f"{num:.1f}"
    except (ValueError, TypeError):
        return str(value) if value else ""


def parse_sampling_area(area_value) -> Tuple[Optional[float], bool, bool]:
    area_str = str(area_value).strip().lower()
    if not area_str or area_str in ("nan", "none", ""):
        return None, False, False

    is_water_sample = "m" in area_str
    numeric_match = re.findall(r"[\d.]+", area_str)
    if numeric_match:
        try:
            value = float(numeric_match[0])
            return value, is_water_sample, value.is_integer()
        except ValueError:
            return None, is_water_sample, False
    return None, is_water_sample, False


def calculate_result(
    observation: str,
    sample_name: str,
    sampling_area: str,
    sampling_time: str,
) -> Tuple[str, str]:
    """
    Calculate the bacterial colony result for a single sample.
    Returns (updated_observation, result_string).
    Cells without observation data stay blank.
    """
    obs_str = str(observation).strip()
    if not obs_str or obs_str == "nan":
        return obs_str, ""

    time_val = pd.to_numeric(sampling_time, errors="coerce")
    time_suffix = (
        f"·{int(time_val)}min"
        if pd.notna(time_val) and time_val > 0
        else ""
    )

    # Multiple values (comma-separated plates)
    if "," in obs_str:
        try:
            vals = [
                float(x.strip())
                for x in obs_str.split(",")
                if x.strip() and x.strip() != "nan"
            ]
        except ValueError:
            return obs_str, ""

        if not vals:
            return obs_str, ""

        area_num, _, is_int = parse_sampling_area(sampling_area)
        plate_suffix = "" if is_int else "CFU/φ90mm皿"

        if all(v == 0 for v in vals):
            base_value = 1 / len(vals)
            formatted = format_number(base_value)
            return obs_str, f"<{formatted} {plate_suffix}{time_suffix}"

        avg_obs = sum(vals) / len(vals)
        formatted = format_number(avg_obs)
        return obs_str, f"{formatted} {plate_suffix}{time_suffix}"

    # Single value
    is_diluted = "使用中" in str(sample_name)
    has_suffix = "(十倍稀释)" in obs_str
    clean_obs = obs_str.split("(")[0].strip() if has_suffix else obs_str

    try:
        obs = float(clean_obs)
    except ValueError:
        return obs_str, ""

    area_num, is_water, is_int = parse_sampling_area(sampling_area)
    if area_num is None or area_num == 0:
        return obs_str, ""

    if is_diluted:
        if obs == 0:
            return (obs_str if has_suffix else "0 (十倍稀释)"), f"< 10 CFU/mL{time_suffix}"
        calculated = round(obs * 10, 1)
        return (
            obs_str if has_suffix else f"{int(obs)} (十倍稀释)",
            f"{format_number(calculated)} CFU/mL{time_suffix}",
        )

    if obs == 0:
        base = format_number(10 / area_num)
        if is_water or "ml" in str(sampling_area).lower():
            return obs_str, f"< {base} CFU/mL{time_suffix}"
        suffix = "" if is_int else "CFU/φ90mm皿"
        return obs_str, f"< {base} {suffix}{time_suffix}"

    calculated = round(obs * 10 / area_num, 1)
    formatted = format_number(calculated)
    if is_water or "ml" in str(sampling_area).lower():
        return obs_str, f"{formatted} CFU/mL{time_suffix}"
    suffix = "" if is_int else "CFU/φ90mm皿"
    return obs_str, f"{formatted} {suffix}{time_suffix}"


def calculate_all_results(df: pd.DataFrame) -> pd.DataFrame:
    """Apply calculate_result to every row."""
    result_df = df.copy()
    new_obs, results = [], []

    for _, row in result_df.iterrows():
        no, r = calculate_result(
            str(row.get("Observation", "")),
            str(row.get("Sample Name", "")),
            str(row.get("Sampling Area", "")),
            str(row.get("Sampling Time", "")),
        )
        new_obs.append(no)
        results.append(r)

    result_df["Observation"] = new_obs
    result_df["Result"] = results
    return result_df


def prepare_export_df(df: pd.DataFrame) -> pd.DataFrame:
    """Prepare the 8-column DataFrame for template filling."""
    hemo = df["Hemolytic"].fillna("").astype(str).replace("nan", "")
    return pd.DataFrame({
        "ID": df["ID"].astype(str),
        "Sampling Location": df.get("Sampling Location", pd.Series([""] * len(df))).astype(str),
        "Sample Name": df["Sample Name"].astype(str),
        "Observation": df["Observation"].astype(str).replace("nan", ""),
        "Result": df["Result"].astype(str).replace("nan", ""),
        "Hemolytic": hemo,
        "Staphy": hemo,
        "Pseudo": hemo,
    })


# ---------------------------------------------------------------------------
# Stage 4: Fill Word template
# ---------------------------------------------------------------------------

def fill_template(
    template_path: str,
    output_path: str,
    data_df: pd.DataFrame,
    metadata: Dict[str, str],
) -> None:
    """
    Fill a Word template with sample data and metadata.

    Template placeholders:
      [Event_ID], [Client_Name], [Date_Recieved], [Date_Finished],
      [Inspections], [Standards], [ENTRY_1] through [ENTRY_576]
    """
    doc = Document(template_path)

    # Build ENTRY map: entry_number = row_index * 8 + col_index + 1
    entry_values: Dict[str, str] = {}
    for row_idx in range(len(data_df)):
        for col_idx in range(min(8, len(data_df.columns))):
            entry_num = row_idx * 8 + col_idx + 1
            val = data_df.iloc[row_idx, col_idx]
            entry_values[f"ENTRY_{entry_num}"] = str(val) if pd.notna(val) else ""

    # Fill remaining template slots with empty strings
    for n in range(len(data_df) * 8 + 1, 577):
        entry_values.setdefault(f"ENTRY_{n}", "")

    # Merge metadata and entry values
    placeholder_map = {
        "Event_ID": metadata.get("event_id", ""),
        "Client_Name": metadata.get("client", ""),
        "Date_Recieved": metadata.get("date_received", ""),
        "Date_Finished": metadata.get("date_finished", ""),
        "Inspections": metadata.get("inspections", ""),
        "Standards": metadata.get("standards", ""),
    }
    placeholder_map.update(entry_values)
    tagged = {f"[{k}]": str(v) for k, v in placeholder_map.items()}

    # Replace in all table cells
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                cell_text = "\n".join(p.text for p in cell.paragraphs)
                modified = cell_text
                for key in sorted(tagged.keys(), key=len, reverse=True):
                    if key in modified:
                        modified = modified.replace(key, tagged[key])
                if modified != cell_text:
                    for p in list(cell.paragraphs):
                        p._element.getparent().remove(p._element)
                    new_para = cell.add_paragraph(modified)
                    new_para.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # Replace in document-level paragraphs
    for paragraph in doc.paragraphs:
        for run in paragraph.runs:
            for key in sorted(tagged.keys(), key=len, reverse=True):
                if key in run.text:
                    run.text = run.text.replace(key, tagged[key])

    doc.save(output_path)
    logger.info("Final report saved to: %s", output_path)


# ---------------------------------------------------------------------------
# Main pipeline
# ---------------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(
        description="Unified Hospital Disinfection Surveillance Pipeline",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  # Full run
  python unified_pipeline.py \\
      --sample-docx "4.22机关医院西院区.docx" \\
      --observations-file observations.xlsx \\
      --template "Template-hospital-survailance4.0.docx" \\
      --event-id "202605012" \\
      --client "济宁市市直机关医院(西院区)" \\
      --date-received "2026年4月22日" \\
      --date-finished "2026年4月25日" \\
      --output "final_report.docx"

  # Interactive mode (prompts for metadata)
  python unified_pipeline.py \\
      --sample-docx "4.22机关医院西院区.docx" \\
      --observations-file observations.xlsx \\
      --template "Template-hospital-survailance4.0.docx"
        """,
    )
    parser.add_argument("--sample-docx", required=True, help="Path to sample info .docx")
    parser.add_argument("--observations-file", required=True,
                        help="Path to observations Excel/CSV (phone-OCR output)")
    parser.add_argument("--template", required=True, help="Path to report template .docx")
    parser.add_argument("--output", default="final_report.docx", help="Output .docx path")
    parser.add_argument("--event-id", help="Event batch ID (e.g. 202605012)")
    parser.add_argument("--client", help="Client/hospital name")
    parser.add_argument("--date-received", help="Date samples were received")
    parser.add_argument("--date-finished", help="Date testing was completed")
    parser.add_argument("--inspections", default="细菌菌落总数、金黄色葡萄球菌、溶血性链球菌、铜绿假单胞菌")
    parser.add_argument("--standards", default="GB 15982-2012 医院消毒卫生标准")
    parser.add_argument("--no-interactive", action="store_true", help="Disable interactive prompts")
    parser.add_argument("--export-excel", help="Export intermediate Excel for review")

    args = parser.parse_args()

    # ------------------------------------------------------------------
    # Stage 1: Extract sample info from .docx
    # ------------------------------------------------------------------
    logger.info("=" * 60)
    logger.info("STAGE 1: Extracting sample info from .docx")
    logger.info("=" * 60)

    df = extract_sample_info_from_docx(args.sample_docx)
    print(f"\nExtracted {len(df)} samples:")
    print(df[["ID", "Sampling Location", "Sample Name", "Sampling Area"]].to_string(index=False))

    # ------------------------------------------------------------------
    # Stage 2: Load observation values
    # ------------------------------------------------------------------
    logger.info("=" * 60)
    logger.info("STAGE 2: Loading observation values from file")
    logger.info("=" * 60)

    df = load_observations(args.observations_file, df)

    print("\nObservations loaded:")
    obs_df = df[["ID", "Sample Name", "Observation"]]
    obs_df["Observation"] = obs_df["Observation"].replace("", "(blank)")
    print(obs_df.to_string(index=False))

    # ------------------------------------------------------------------
    # Stage 3: Calculate results
    # ------------------------------------------------------------------
    logger.info("=" * 60)
    logger.info("STAGE 3: Calculating bacterial colony results")
    logger.info("=" * 60)

    result_df = calculate_all_results(df)
    export_df = prepare_export_df(result_df)

    print("\nCalculated results:")
    print_df = export_df[["ID", "Sample Name", "Observation", "Result"]].copy()
    print_df["Observation"] = print_df["Observation"].replace("", "(blank)")
    print_df["Result"] = print_df["Result"].replace("", "(blank — no observation data)")
    print(print_df.to_string(index=False))

    if args.export_excel:
        export_df.to_excel(args.export_excel, index=False)
        logger.info("Intermediate data exported to: %s", args.export_excel)

    # ------------------------------------------------------------------
    # Stage 4: Fill report template
    # ------------------------------------------------------------------
    logger.info("=" * 60)
    logger.info("STAGE 4: Filling report template")
    logger.info("=" * 60)

    metadata = {
        "event_id": args.event_id,
        "client": args.client,
        "date_received": args.date_received,
        "date_finished": args.date_finished,
        "inspections": args.inspections,
        "standards": args.standards,
    }

    if not args.no_interactive:
        for key, label in [
            ("event_id", "Event ID"),
            ("client", "Client/Hospital name"),
            ("date_received", "Date received"),
            ("date_finished", "Date finished"),
        ]:
            if not metadata[key]:
                metadata[key] = input(f"{label}: ").strip()

    fill_template(args.template, args.output, export_df, metadata)

    print("\n" + "=" * 60)
    print(f"DONE — Report saved to: {args.output}")
    print("=" * 60)


if __name__ == "__main__":
    main()
