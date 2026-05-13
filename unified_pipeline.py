#!/usr/bin/env python3
"""
Unified Hospital Disinfection Surveillance Pipeline
===================================================
Single-script workflow that replaces the two-project round-trip:

  sample_info.docx + raw_results.pdf + template.docx
       →  unified_pipeline.py
       →  final_report.docx

Stages:
  1. Extract sample info from .docx → DataFrame
  2. OCR handwritten observation numbers from scanned PDF
  3. Calculate bacterial colony results (CFU/mL, CFU/cm², etc.)
  4. Fill Word template placeholders → final report

Usage:
  python unified_pipeline.py \
      --sample-docx "4.23机关医院洸河院区.docx" \
      --pdf "raw_results.pdf" \
      --template "Template-hospital-survailance4.0.docx" \
      --event-id "202605013" \
      --client "济宁市市直机关医院(洸河路院区)" \
      --date-received "2026年4月23日" \
      --date-finished "2026年4月26日" \
      --inspections "细菌菌落总数、金黄色葡萄球菌、溶血性链球菌、铜绿假单胞菌" \
      --standards "GB 15982-2012 医院消毒卫生标准" \
      --output "final_report.docx"

Or run interactively (no --event-id etc.) to be prompted for each field.

Requires Tesseract OCR for PDF scanning: https://github.com/UB-Mannheim/tesseract/wiki
Otherwise use --observations-file to provide pre-filled observation data.
"""

import argparse
import io
import logging
import math
import os
import re
import shutil
import sys
from copy import deepcopy
from typing import Optional, Tuple, List, Dict

import pandas as pd
import openpyxl
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH

# Auto-detect Tesseract on Windows
_TESSERACT_PATHS = [
    r"C:\Program Files\Tesseract-OCR\tesseract.exe",
    r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
    r"C:\Users\zhaoj\AppData\Local\Programs\Tesseract-OCR\tesseract.exe",
]
if shutil.which("tesseract"):
    pass  # already in PATH
else:
    for _p in _TESSERACT_PATHS:
        if os.path.exists(_p):
            os.environ["PATH"] = os.path.dirname(_p) + os.pathsep + os.environ.get("PATH", "")
            break

# ---------------------------------------------------------------------------
# Logging
# ---------------------------------------------------------------------------
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[logging.StreamHandler(sys.stdout)],
)
logger = logging.getLogger("unified_pipeline")

# ---------------------------------------------------------------------------
# Stage 1: Extract sample info from .docx
#   (ported from DocxToExcelWorkflow/utils.py)
# ---------------------------------------------------------------------------

EXCLUDED_COLUMNS = [
    "环境类别",
    "细菌菌落总数",
    "金黄色葡萄球菌",
    "铜绿假单胞菌",
    "紫外线灯辐射照度",
    "紫外线灯辐射照度 (μW/cm2)",
]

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
        for i, row in enumerate(table.rows):
            row_data = [clean_cell_text(cell.text) for cell in row.cells]
            data.append(row_data)

        if not data:
            logger.warning("Table %d is empty, skipping", table_idx + 1)
            continue

        header_row = data[0]
        df = pd.DataFrame(data[1:], columns=header_row)

        # Remove rows about 紫外线灯辐射照度
        filter_term = "紫外线灯辐射照度"
        before = len(df)
        df = df[~df.apply(
            lambda r: r.astype(str).str.contains(filter_term, na=False).any(), axis=1
        )]
        if before != len(df):
            logger.info("Table %d: removed %d UV light rows", table_idx + 1, before - len(df))

        # Drop excluded columns
        cols_to_keep = [
            c for c in df.columns
            if not any(excl in c for excl in EXCLUDED_COLUMNS)
        ]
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

        # Replace √ → 未检出
        df = df.replace("√", "未检出")
        df = df.replace(r"^\s*$", "", regex=True)
        df = df.fillna("")

        tables.append(df)

    if not tables:
        raise ValueError("No valid tables found in the document.")

    combined = pd.concat(tables, ignore_index=True)

    # Add Observation and Calculated columns if not present
    if "Observation" not in combined.columns:
        combined["Observation"] = ""
    if "Calculated" not in combined.columns:
        combined["Calculated"] = ""

    # Reorder columns
    available = [c for c in COLUMN_ORDER if c in combined.columns]
    combined = combined[available]

    logger.info("Extracted %d samples from %d tables", len(combined), len(tables))
    return combined


# ---------------------------------------------------------------------------
# Stage 2: OCR handwritten observation numbers from PDF
# ---------------------------------------------------------------------------

def _load_pdf_image(pdf_path: str):
    """Extract the first page image from a PDF using pymupdf."""
    import fitz  # pymupdf
    from PIL import Image

    doc = fitz.open(pdf_path)
    page = doc[0]
    images = page.get_images(full=True)
    if not images:
        doc.close()
        raise ValueError("No images found in PDF.")
    xref = images[0][0]
    base = doc.extract_image(xref)
    img = Image.open(io.BytesIO(base["image"]))
    doc.close()
    logger.info("Extracted PDF image: %dx%d, ext=%s", img.width, img.height, base["ext"])
    return img


def _preprocess_for_ocr(pil_image):
    """
    Convert to grayscale, threshold, and invert for Tesseract.
    Returns a binary image with black text on white background.
    """
    from PIL import ImageOps, ImageFilter

    img = pil_image.convert("L")
    # Increase contrast
    img = ImageOps.autocontrast(img, cutoff=5)
    # Adaptive threshold substitute: use a median filter + simple threshold
    img = img.filter(ImageFilter.MedianFilter(3))
    # Binary threshold (Otsu-like: use a fixed cutoff based on typical scanned forms)
    threshold = 140  # works well for most scanned forms
    img = img.point(lambda p: 0 if p < threshold else 255)
    # Invert: black text on white
    img = ImageOps.invert(img)
    return img


def ocr_observations_from_pdf(
    pdf_path: str,
    num_samples: int,
    calibration: Optional[dict] = None,
    interactive: bool = True,
) -> List[str]:
    """
    Extract handwritten observation values from a scanned lab results PDF.

    Parameters
    ----------
    pdf_path : str
        Path to the PDF file.
    num_samples : int
        Expected number of sample rows (from the .docx extraction).
    calibration : dict or None
        Calibration data with ROI info. If None, runs in calibration mode.
    interactive : bool
        If True, allows manual correction after OCR.

    Returns
    -------
    List[str]
        Observation value strings, one per sample, in the same order as the .docx data.
    """
    try:
        import pytesseract
        from PIL import Image
    except ImportError:
        logger.error("pytesseract not installed. Run: pip install pytesseract")
        logger.error("Also install Tesseract OCR: https://github.com/UB-Mannheim/tesseract/wiki")
        raise

    img = _load_pdf_image(pdf_path)
    processed = _preprocess_for_ocr(img)

    # ------------------------------------------------------------------
    # Calibration mode: save processed image, ask user to define ROIs
    # ------------------------------------------------------------------
    calibration_file = pdf_path.replace(".pdf", "_calibration.json")

    if calibration is None:
        if os.path.exists(calibration_file):
            import json
            with open(calibration_file, "r") as f:
                calibration = json.load(f)
            logger.info("Loaded calibration from %s", calibration_file)
        else:
            # Save preprocessed image for user inspection
            debug_path = pdf_path.replace(".pdf", "_preprocessed.png")
            _preprocess_for_ocr(img).save(debug_path)
            logger.info("No calibration found. Preprocessed image saved to: %s", debug_path)
            logger.info("Please define the observation column ROI (see instructions below).")
            logger.info("Then run with --calibrate to enter interactive calibration.")

            if interactive:
                calibration = _interactive_calibration(processed, num_samples, calibration_file)
            else:
                raise RuntimeError(
                    "No calibration file found and --no-interactive specified. "
                    "Run with --calibrate first."
                )

    # ------------------------------------------------------------------
    # Extract observation cells using calibration
    # ------------------------------------------------------------------
    observations = _extract_cells_with_calibration(
        processed, calibration, num_samples
    )

    # ------------------------------------------------------------------
    # Post-process OCR results
    # ------------------------------------------------------------------
    cleaned = []
    for i, raw in enumerate(observations):
        # Keep only digits and commas
        filtered = re.sub(r"[^0-9,]", "", raw)
        if not filtered:
            filtered = "0"
        # Normalize: multiple commas → consolidate
        if "," in filtered:
            parts = [p.strip() for p in filtered.split(",") if p.strip()]
            filtered = ",".join(parts)
        cleaned.append(filtered)

    logger.info("OCR extracted %d observation values", len(cleaned))

    # ------------------------------------------------------------------
    # Show results for manual review
    # ------------------------------------------------------------------
    if interactive:
        print("\n" + "=" * 60)
        print("OCR Results — please review before proceeding")
        print("=" * 60)
        print(f"{'#':>3}  {'OCR Value':>10}")
        print("-" * 30)
        for i, val in enumerate(cleaned):
            print(f"{i+1:>3}  {val:>10}")
        print("-" * 30)
        print(f"Total: {len(cleaned)} values (expected: {num_samples})")
        print()

        if len(cleaned) != num_samples:
            logger.warning(
                "OCR count (%d) != sample count (%d). Please verify.",
                len(cleaned), num_samples,
            )

        response = input("Press Enter to continue, or type 'edit' to manually correct: ")
        if response.strip().lower() == "edit":
            cleaned = _manual_edit_observations(cleaned, num_samples)

    return cleaned


def _interactive_calibration(processed_image, num_samples: int, calibration_file: str) -> dict:
    """
    Interactive calibration — prompt user for ROI geometry.
    The user needs to inspect the preprocessed image and provide:
      - x_start, y_start: top-left corner of the first observation cell (pixels)
      - cell_width, cell_height: size of each observation cell
      - row_pitch: vertical distance between consecutive rows
      - x_offset_per_row: (optional) horizontal shift per row for skewed scans
    """
    from PIL import Image

    w, h = processed_image.size
    print("\n" + "=" * 60)
    print("CALIBRATION MODE")
    print("=" * 60)
    print(f"Image size: {w} x {h} pixels")
    print(f"Expected number of sample rows: {num_samples}")
    print()
    print("Open the preprocessed image and locate the observation value column.")
    print("You'll need to provide the pixel coordinates for the first row's cell,")
    print("the cell dimensions, and the vertical spacing between rows.")
    print()

    try:
        x_start = int(input("X position of first observation cell (left edge): "))
        y_start = int(input("Y position of first observation cell (top edge): "))
        cell_width = int(input("Observation cell width (pixels): ") or "200")
        cell_height = int(input("Observation cell height (pixels): ") or "60")
        row_pitch = int(input("Vertical distance between rows (pixels): ") or "75")
    except (ValueError, EOFError):
        logger.error("Invalid input. Using default calibration.")
        # Sensible defaults for a typical A4 scanned form at 200 DPI
        x_start = w // 4
        y_start = h // 8
        cell_width = 200
        cell_height = 50
        row_pitch = 75

    calibration = {
        "x_start": x_start,
        "y_start": y_start,
        "cell_width": cell_width,
        "cell_height": cell_height,
        "row_pitch": row_pitch,
        "num_samples": num_samples,
    }

    import json
    with open(calibration_file, "w") as f:
        json.dump(calibration, f, indent=2)
    logger.info("Calibration saved to %s", calibration_file)

    return calibration


def _extract_cells_with_calibration(
    processed_image, calibration: dict, num_samples: int
) -> List[str]:
    """Crop each observation cell and run Tesseract on it."""
    import pytesseract
    from PIL import Image

    x = calibration["x_start"]
    y = calibration["y_start"]
    cw = calibration["cell_width"]
    ch = calibration["cell_height"]
    pitch = calibration["row_pitch"]

    custom_config = r"--oem 3 --psm 7 -c tessedit_char_whitelist=0123456789,"
    results = []

    w, h = processed_image.size

    for i in range(num_samples):
        cy = y + i * pitch
        # Bounds check
        if cy + ch > h or cx + cw > w if 'cx' in dir() else False:
            logger.warning("Row %d: cell out of image bounds", i + 1)
            results.append("0")
            continue
        if cy < 0 or cy >= h:
            logger.warning("Row %d: y=%d out of [0,%d]", i + 1, cy, h)
            results.append("0")
            continue

        # Handle x offset (for skewed scans)
        cx = x
        if "x_offset_per_row" in calibration:
            cx = x + i * calibration["x_offset_per_row"]

        crop = processed_image.crop((cx, cy, cx + cw, cy + ch))

        # Scale up 3x for better OCR (Tesseract needs ~300 DPI)
        crop = crop.resize((cw * 3, ch * 3), Image.LANCZOS)

        try:
            text = pytesseract.image_to_string(crop, config=custom_config).strip()
        except Exception as e:
            logger.warning("Tesseract error on row %d: %s", i + 1, e)
            text = "0"

        results.append(text if text else "0")

    return results


def _manual_edit_observations(current: List[str], num_samples: int) -> List[str]:
    """Allow the user to manually edit OCR results."""
    print("\nEnter corrected values (press Enter to keep current value):")
    for i in range(num_samples):
        if i < len(current):
            default = current[i]
        else:
            default = "0"
        new_val = input(f"  Row {i+1:>2} [{default}]: ").strip()
        if new_val:
            if i < len(current):
                current[i] = new_val
            else:
                current.append(new_val)
    # Pad if needed
    while len(current) < num_samples:
        current.append("0")
    return current[:num_samples]


# ---------------------------------------------------------------------------
# Stage 3: Calculate bacterial colony results
#   (ported from DocxToExcelWorkflow/main.py)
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
            mantissa = num / (10**exp)
            mantissa = round(mantissa * 10) / 10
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
    """
    Parse a sampling area value.
    Returns: (numeric_value, is_water_sample, is_integer)
    """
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

    Returns
    -------
    (updated_observation, result_string)
      updated_observation may differ from input (e.g. "0 (十倍稀释)")
      result_string is the final formatted result (e.g. "< 10 CFU/mL" or "19 ")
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

    # Handle observation that already has "(十倍稀释)" suffix
    has_dilution_suffix = "(十倍稀释)" in obs_str
    clean_obs_str = obs_str.split("(")[0].strip() if has_dilution_suffix else obs_str

    try:
        obs = float(clean_obs_str)
    except ValueError:
        return obs_str, ""
    area_num, is_water, is_int = parse_sampling_area(sampling_area)

    if area_num is None or area_num == 0:
        return obs_str, ""

    if is_diluted:
        if obs == 0:
            updated_obs = obs_str if has_dilution_suffix else "0 (十倍稀释)"
            return updated_obs, f"< 10 CFU/mL{time_suffix}"
        else:
            calculated = round(obs * 10, 1)
            formatted = format_number(calculated)
            updated_obs = obs_str if has_dilution_suffix else f"{int(obs)} (十倍稀释)"
            return updated_obs, f"{formatted} CFU/mL{time_suffix}"

    # Non-diluted
    if obs == 0:
        base_value = format_number(10 / area_num)
        if is_water or "ml" in str(sampling_area).lower():
            return obs_str, f"< {base_value} CFU/mL{time_suffix}"
        plate_suffix = "" if is_int else "CFU/φ90mm皿"
        return obs_str, f"< {base_value} {plate_suffix}{time_suffix}"
    else:
        calculated = round(obs * 10 / area_num, 1)
        formatted = format_number(calculated)
        if is_water or "ml" in str(sampling_area).lower():
            return obs_str, f"{formatted} CFU/mL{time_suffix}"
        plate_suffix = "" if is_int else "CFU/φ90mm皿"
        return obs_str, f"{formatted} {plate_suffix}{time_suffix}"


def calculate_all_results(df: pd.DataFrame) -> pd.DataFrame:
    """Apply calculate_result to every row of the DataFrame."""
    result_df = df.copy()
    new_observations = []
    results = []

    for _, row in result_df.iterrows():
        new_obs, result = calculate_result(
            str(row.get("Observation", "")),
            str(row.get("Sample Name", "")),
            str(row.get("Sampling Area", "")),
            str(row.get("Sampling Time", "")),
        )
        new_observations.append(new_obs)
        results.append(result)

    result_df["Observation"] = new_observations
    result_df["Result"] = results
    return result_df


def prepare_export_df(df: pd.DataFrame) -> pd.DataFrame:
    """Prepare the 8-column DataFrame for template filling."""
    hemolytic = df["Hemolytic"].fillna("").astype(str).replace("nan", "")
    return pd.DataFrame({
        "ID": df["ID"].astype(str),
        "Sampling Location": df.get("Sampling Location", pd.Series([""] * len(df))).astype(str),
        "Sample Name": df["Sample Name"].astype(str),
        "Observation": df["Observation"].astype(str),
        "Result": df["Result"].astype(str),
        "Hemolytic": hemolytic,
        "Staphy": hemolytic,
        "Pseudo": hemolytic,
    })


# ---------------------------------------------------------------------------
# Stage 4: Fill Word template
#   (reconstructed from document-generator/app.py)
# ---------------------------------------------------------------------------

def fill_template(
    template_path: str,
    output_path: str,
    data_df: pd.DataFrame,
    metadata: Dict[str, str],
) -> None:
    """
    Fill a Word template with sample data and metadata.

    The template uses placeholders:
      [Event_ID]       → event batch ID
      [Client_Name]    → hospital name
      [Date_Recieved]  → date sample received
      [Date_Finished]  → date testing completed
      [Inspections]    → list of inspection items
      [Standards]      → testing standard references
      [ENTRY_N]        → data entries (N = (row-1)*8 + col+1)
    """
    doc = Document(template_path)

    # Build ENTRY map from DataFrame
    entry_values: Dict[str, str] = {}
    num_columns = 8
    for row_idx in range(len(data_df)):
        for col_idx in range(num_columns):
            entry_num = row_idx * num_columns + col_idx + 1
            value = data_df.iloc[row_idx, col_idx] if col_idx < len(data_df.columns) else ""
            entry_values[f"ENTRY_{entry_num}"] = str(value) if pd.notna(value) else ""

    # Also add empty values for all remaining template slots
    # (template has capacity for many more rows than we have data)
    max_template_entries = 576  # 72 rows * 8 columns
    for n in range(len(data_df) * num_columns + 1, max_template_entries + 1):
        if f"ENTRY_{n}" not in entry_values:
            entry_values[f"ENTRY_{n}"] = ""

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

    # Build lookup of [KEY] → value
    tagged_map = {f"[{k}]": str(v) for k, v in placeholder_map.items()}

    # Replace in all tables
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                cell_text = "\n".join(p.text for p in cell.paragraphs)
                modified_text = cell_text

                # Longest keys first to avoid partial replacements
                for key in sorted(tagged_map.keys(), key=len, reverse=True):
                    if key in modified_text:
                        modified_text = modified_text.replace(key, tagged_map[key])

                if modified_text != cell_text:
                    # Remove old paragraphs
                    for p in list(cell.paragraphs):
                        p._element.getparent().remove(p._element)
                    # Add new centered paragraph
                    new_para = cell.add_paragraph(modified_text)
                    new_para.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # Also replace in document-level paragraphs (unlikely but safe)
    for paragraph in doc.paragraphs:
        for run in paragraph.runs:
            for key in sorted(tagged_map.keys(), key=len, reverse=True):
                if key in run.text:
                    run.text = run.text.replace(key, tagged_map[key])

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
  # Full automation
  python unified_pipeline.py \\
      --sample-docx "4.23机关医院洸河院区.docx" \\
      --pdf "raw_results.pdf" \\
      --template "Template-hospital-survailance4.0.docx" \\
      --event-id "202605013" \\
      --client "济宁市市直机关医院(洸河路院区)" \\
      --date-received "2026年4月23日" \\
      --date-finished "2026年4月26日" \\
      --inspections "细菌菌落总数、金黄色葡萄球菌、溶血性链球菌、铜绿假单胞菌" \\
      --standards "GB 15982-2012 医院消毒卫生标准" \\
      --output "final_report.docx"

  # Interactive mode (prompts for metadata)
  python unified_pipeline.py \\
      --sample-docx "4.23机关医院洸河院区.docx" \\
      --pdf "raw_results.pdf" \\
      --template "Template-hospital-survailance4.0.docx"
        """,
    )
    parser.add_argument("--sample-docx", required=True, help="Path to sample info .docx file")
    parser.add_argument("--pdf", help="Path to lab results PDF (not needed with --observations-file or --no-ocr)")
    parser.add_argument("--template", required=True, help="Path to report template .docx")
    parser.add_argument("--output", default="final_report.docx", help="Output .docx path")
    parser.add_argument("--event-id", help="Event batch ID (e.g. 202605013)")
    parser.add_argument("--client", help="Client/hospital name")
    parser.add_argument("--date-received", help="Date samples were received")
    parser.add_argument("--date-finished", help="Date testing was completed")
    parser.add_argument("--inspections", default="细菌菌落总数、金黄色葡萄球菌、溶血性链球菌、铜绿假单胞菌")
    parser.add_argument("--standards", default="GB 15982-2012 医院消毒卫生标准")
    parser.add_argument("--no-ocr", action="store_true", help="Skip OCR; use existing Observation values from docx")
    parser.add_argument("--observations-file", help="Load Observation values from Excel/CSV file (bypasses OCR)")
    parser.add_argument("--no-interactive", action="store_true", help="Disable interactive prompts")
    parser.add_argument("--calibrate", action="store_true", help="Run OCR calibration mode")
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
    # Stage 2: Get observation values (OCR, file, or manual)
    # ------------------------------------------------------------------
    if args.observations_file:
        logger.info("=" * 60)
        logger.info("STAGE 2: Loading observations from file")
        logger.info("=" * 60)
        obs_path = args.observations_file
        if obs_path.endswith(".csv"):
            obs_df = pd.read_csv(obs_path)
        else:
            obs_df = pd.read_excel(obs_path)
        # Map observations by ID or by position
        if "ID" in obs_df.columns and "Observation" in obs_df.columns:
            obs_map = dict(zip(obs_df["ID"].astype(str), obs_df["Observation"].astype(str)))
            for i, row_id in enumerate(df["ID"].astype(str)):
                if row_id in obs_map:
                    df.at[i, "Observation"] = obs_map[row_id]
        elif "Observation" in obs_df.columns:
            for i in range(min(len(df), len(obs_df))):
                df.at[i, "Observation"] = str(obs_df.at[i, "Observation"])
        else:
            logger.warning("Observations file must have an 'Observation' column.")
        print("\nObservations loaded:")
        print(df[["ID", "Sample Name", "Observation"]].to_string(index=False))

    elif not args.no_ocr:
        if not args.pdf:
            logger.error(
                "--pdf is required for OCR. Use --observations-file to load pre-filled data, "
                "or --no-ocr to skip."
            )
            sys.exit(1)
        logger.info("=" * 60)
        logger.info("STAGE 2: OCR observation values from PDF")
        logger.info("=" * 60)

        try:
            import pytesseract
            pytesseract.get_tesseract_version()
        except Exception:
            logger.error(
                "Tesseract OCR is not installed or not in PATH.\n"
                "  Install: https://github.com/UB-Mannheim/tesseract/wiki\n"
                "  Or use --observations-file to provide pre-filled data.\n"
                "  Or use --no-ocr to skip and fill observations manually later."
            )
            sys.exit(1)

        ocr_results = ocr_observations_from_pdf(
            args.pdf,
            len(df),
            interactive=not args.no_interactive,
        )

        # Assign OCR results to DataFrame
        for i, val in enumerate(ocr_results):
            if i < len(df):
                df.at[i, "Observation"] = val

        print("\nObservations assigned to samples:")
        print(df[["ID", "Sample Name", "Observation"]].to_string(index=False))
    else:
        logger.info("STAGE 2: Skipped (--no-ocr)")
        if df["Observation"].replace("", "0").eq("0").all():
            logger.warning(
                "All Observation values are empty. "
                "Provide data via --observations-file or run OCR."
            )

    # ------------------------------------------------------------------
    # Stage 3: Calculate results
    # ------------------------------------------------------------------
    logger.info("=" * 60)
    logger.info("STAGE 3: Calculating bacterial colony results")
    logger.info("=" * 60)

    result_df = calculate_all_results(df)
    export_df = prepare_export_df(result_df)

    print("\nCalculated results:")
    print(export_df[["ID", "Sample Name", "Observation", "Result"]].to_string(index=False))

    if args.export_excel:
        export_df.to_excel(args.export_excel, index=False)
        logger.info("Intermediate data exported to: %s", args.export_excel)

    # ------------------------------------------------------------------
    # Stage 4: Collect metadata & fill template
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

    # Interactive prompts for missing metadata
    if not args.no_interactive:
        if not metadata["event_id"]:
            metadata["event_id"] = input("Event ID (e.g. 202605013): ").strip()
        if not metadata["client"]:
            metadata["client"] = input("Client/Hospital name: ").strip()
        if not metadata["date_received"]:
            metadata["date_received"] = input("Date received (e.g. 2026年4月23日): ").strip()
        if not metadata["date_finished"]:
            metadata["date_finished"] = input("Date finished (e.g. 2026年4月26日): ").strip()

    fill_template(args.template, args.output, export_df, metadata)

    print("\n" + "=" * 60)
    print(f"DONE — Report saved to: {args.output}")
    print("=" * 60)


if __name__ == "__main__":
    main()
