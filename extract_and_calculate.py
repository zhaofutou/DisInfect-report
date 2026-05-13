#!/usr/bin/env python3
"""
Stage A: Extract sample info from .docx and calculate bacterial colony results.

This is the standalone version of the DocxToExcelWorkflow logic.

Usage:
  python extract_and_calculate.py \
      --sample-docx "4.23机关医院洸河院区.docx" \
      --observations-file "observations.xlsx" \
      --output "processed_data.xlsx"
"""

import argparse
import logging
import math
import re
import sys
from typing import Optional, Tuple

import pandas as pd
from docx import Document

logging.basicConfig(level=logging.INFO, format="%(asctime)s [%(levelname)s] %(message)s")
logger = logging.getLogger(__name__)

# ---------------------------------------------------------------------------
# Column mapping (from DocxToExcelWorkflow/utils.py)
# ---------------------------------------------------------------------------
EXCLUDED_COLUMNS = [
    "环境类别", "细菌菌落总数", "金黄色葡萄球菌", "铜绿假单胞菌",
    "紫外线灯辐射照度", "紫外线灯辐射照度 (μW/cm2)",
]

COLUMN_MAPPING = {
    "编号": "ID", "采样地点": "Sampling Location",
    "样品名称": "Sample Name", "样 品 名 称": "Sample Name",
    "采样时间": "Sampling Time", "采样时间 (min)": "Sampling Time",
    "采样面积": "Sampling Area", "采样面积 (cm2或件)": "Sampling Area",
    "溶血性链球菌": "Hemolytic",
}

COLUMN_ORDER = [
    "ID", "Sampling Location", "Sample Name", "Sampling Time",
    "Sampling Area", "Hemolytic", "Observation", "Calculated",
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
            data.append([clean_cell_text(cell.text) for cell in row.cells])
        if not data:
            continue

        header_row = data[0]
        df = pd.DataFrame(data[1:], columns=header_row)

        # Remove UV light rows
        before = len(df)
        df = df[~df.apply(
            lambda r: r.astype(str).str.contains("紫外线灯辐射照度", na=False).any(), axis=1
        )]
        if before != len(df):
            logger.info("Table %d: removed %d UV light rows", table_idx + 1, before - len(df))

        # Drop excluded columns
        cols_to_keep = [c for c in df.columns if not any(excl in c for excl in EXCLUDED_COLUMNS)]
        df = df[cols_to_keep]

        # Map Chinese column names → English
        new_cols = []
        for col in df.columns:
            if col in COLUMN_MAPPING:
                new_cols.append(COLUMN_MAPPING[col])
            else:
                base = col.split("(")[0].strip()
                new_cols.append(COLUMN_MAPPING.get(base, col))
        df.columns = new_cols

        df = df.replace("√", "未检出").replace(r"^\s*$", "", regex=True).fillna("")
        tables.append(df)

    if not tables:
        raise ValueError("No valid tables found.")

    combined = pd.concat(tables, ignore_index=True)
    for col in ["Observation", "Calculated"]:
        if col not in combined.columns:
            combined[col] = ""
    return combined[[c for c in COLUMN_ORDER if c in combined.columns]]


# ---------------------------------------------------------------------------
# Calculation logic (from DocxToExcelWorkflow/main.py)
# ---------------------------------------------------------------------------

def format_number(value) -> str:
    if isinstance(value, str) and value.startswith("<"):
        return value
    try:
        num = float(value)
        if num == 0:
            return "0"
        if num >= 100:
            exp = int(math.log10(num))
            mantissa = round(num / (10**exp) * 10) / 10
            sup = {"0":"⁰","1":"¹","2":"²","3":"³","4":"⁴","5":"⁵","6":"⁶","7":"⁷","8":"⁸","9":"⁹"}
            return f"{mantissa:.1f}×10{''.join(sup[d] for d in str(exp))}"
        if num >= 10:
            return f"{int(num)}"
        return f"{num:.1f}"
    except (ValueError, TypeError):
        return str(value) if value else ""


def parse_sampling_area(area_value) -> Tuple[Optional[float], bool, bool]:
    area_str = str(area_value).strip().lower()
    if not area_str or area_str in ("nan", "none", ""):
        return None, False, False
    is_water = "m" in area_str
    nums = re.findall(r"[\d.]+", area_str)
    if nums:
        try:
            v = float(nums[0])
            return v, is_water, v.is_integer()
        except ValueError:
            return None, is_water, False
    return None, is_water, False


def calculate_result(observation: str, sample_name: str,
                     sampling_area: str, sampling_time: str) -> Tuple[str, str]:
    """Returns (updated_observation, result_string)."""
    obs_str = str(observation).strip()
    if not obs_str or obs_str == "nan":
        return obs_str, ""

    time_val = pd.to_numeric(sampling_time, errors="coerce")
    time_suffix = f"·{int(time_val)}min" if pd.notna(time_val) and time_val > 0 else ""

    # Comma-separated values (multiple plates)
    if "," in obs_str:
        try:
            vals = [float(x.strip()) for x in obs_str.split(",") if x.strip() and x.strip() != "nan"]
        except ValueError:
            return obs_str, ""
        if not vals:
            return obs_str, ""
        area_num, _, is_int = parse_sampling_area(sampling_area)
        plate = "" if is_int else "CFU/φ90mm皿"
        if all(v == 0 for v in vals):
            return obs_str, f"<{format_number(1/len(vals))} {plate}{time_suffix}"
        return obs_str, f"{format_number(sum(vals)/len(vals))} {plate}{time_suffix}"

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
        return (obs_str if has_suffix else f"{int(obs)} (十倍稀释)"), f"{format_number(calculated)} CFU/mL{time_suffix}"

    if obs == 0:
        base = format_number(10 / area_num)
        if is_water or "ml" in str(sampling_area).lower():
            return obs_str, f"< {base} CFU/mL{time_suffix}"
        return obs_str, f"< {base} {'CFU/φ90mm皿' if not is_int else ''}{time_suffix}"
    else:
        calculated = round(obs * 10 / area_num, 1)
        if is_water or "ml" in str(sampling_area).lower():
            return obs_str, f"{format_number(calculated)} CFU/mL{time_suffix}"
        return obs_str, f"{format_number(calculated)} {'CFU/φ90mm皿' if not is_int else ''}{time_suffix}"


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
    hemo = df["Hemolytic"].fillna("").astype(str).replace("nan", "")
    return pd.DataFrame({
        "ID": df["ID"].astype(str),
        "Sampling Location": df.get("Sampling Location", pd.Series([""]*len(df))).astype(str),
        "Sample Name": df["Sample Name"].astype(str),
        "Observation": df["Observation"].astype(str),
        "Result": df["Result"].astype(str),
        "Hemolytic": hemo,
        "Staphy": hemo,
        "Pseudo": hemo,
    })


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------
def main():
    parser = argparse.ArgumentParser(description="Extract sample info and calculate results")
    parser.add_argument("--sample-docx", required=True, help="Path to sample info .docx")
    parser.add_argument("--observations-file", required=True,
                        help="Excel/CSV with Observation values (must have ID and Observation columns)")
    parser.add_argument("--output", default="processed_data.xlsx", help="Output Excel path")
    args = parser.parse_args()

    # Extract
    logger.info("Extracting sample info from %s", args.sample_docx)
    df = extract_sample_info_from_docx(args.sample_docx)
    print(f"\nExtracted {len(df)} samples")

    # Load observations
    obs_path = args.observations_file
    obs_df = pd.read_csv(obs_path) if obs_path.endswith(".csv") else pd.read_excel(obs_path)
    if "ID" in obs_df.columns and "Observation" in obs_df.columns:
        obs_map = dict(zip(obs_df["ID"].astype(str), obs_df["Observation"].astype(str)))
        for i, rid in enumerate(df["ID"].astype(str)):
            if rid in obs_map:
                df.at[i, "Observation"] = obs_map[rid]
    elif "Observation" in obs_df.columns:
        for i in range(min(len(df), len(obs_df))):
            df.at[i, "Observation"] = str(obs_df.at[i, "Observation"])

    # Calculate
    logger.info("Calculating results")
    result_df = calculate_all_results(df)
    export_df = prepare_export_df(result_df)

    print(f"\nCalculated results (first 10):")
    print(export_df[["ID", "Sample Name", "Observation", "Result"]].head(10).to_string(index=False))

    # Export
    export_df.to_excel(args.output, index=False)
    logger.info("Exported to %s", args.output)
    print(f"\nDone — {args.output}")


if __name__ == "__main__":
    main()
