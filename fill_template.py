#!/usr/bin/env python3
"""
Stage B: Fill a Word report template with sample data from Excel.

This is the standalone version of the document-generator logic.

Usage:
  python fill_template.py \
      --template "Template-hospital-survailance4.0.docx" \
      --data "processed_data.xlsx" \
      --event-id "202605013" \
      --client "济宁市市直机关医院(洸河路院区)" \
      --date-received "2026年4月23日" \
      --date-finished "2026年4月26日" \
      --inspections "细菌菌落总数、金黄色葡萄球菌、溶血性链球菌、铜绿假单胞菌" \
      --standards "GB 15982-2012 医院消毒卫生标准" \
      --output "final_report.docx"
"""

import argparse
import logging
import re
import sys
from typing import Dict

import pandas as pd
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH

logging.basicConfig(level=logging.INFO, format="%(asctime)s [%(levelname)s] %(message)s")
logger = logging.getLogger(__name__)


def fill_template(template_path: str, output_path: str,
                  data_df: pd.DataFrame, metadata: Dict[str, str]) -> None:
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

    # Merge all placeholders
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
    logger.info("Report saved to: %s", output_path)


def main():
    parser = argparse.ArgumentParser(description="Fill a Word report template")
    parser.add_argument("--template", required=True, help="Path to template .docx")
    parser.add_argument("--data", required=True, help="Path to processed_data.xlsx (8-column format)")
    parser.add_argument("--output", default="final_report.docx", help="Output path")
    parser.add_argument("--event-id", help="Event batch ID")
    parser.add_argument("--client", help="Client/hospital name")
    parser.add_argument("--date-received", help="Date samples received")
    parser.add_argument("--date-finished", help="Date testing completed")
    parser.add_argument("--inspections", default="细菌菌落总数、金黄色葡萄球菌、溶血性链球菌、铜绿假单胞菌")
    parser.add_argument("--standards", default="GB 15982-2012 医院消毒卫生标准")
    args = parser.parse_args()

    # Load data
    df = pd.read_excel(args.data)
    logger.info("Loaded %d rows from %s", len(df), args.data)
    expected_cols = ["ID", "Sampling Location", "Sample Name", "Observation",
                     "Result", "Hemolytic", "Staphy", "Pseudo"]
    if len(df.columns) != 8:
        logger.warning("Expected 8 columns (%s), got %d: %s",
                       ", ".join(expected_cols), len(df.columns), list(df.columns))

    # Collect metadata
    metadata = {
        "event_id": args.event_id,
        "client": args.client,
        "date_received": args.date_received,
        "date_finished": args.date_finished,
        "inspections": args.inspections,
        "standards": args.standards,
    }

    # Interactive prompts for missing fields
    for key, label in [
        ("event_id", "Event ID"), ("client", "Client name"),
        ("date_received", "Date received"), ("date_finished", "Date finished"),
    ]:
        if not metadata[key]:
            metadata[key] = input(f"{label}: ").strip()

    fill_template(args.template, args.output, df, metadata)
    print(f"\nDone — {args.output}")


if __name__ == "__main__":
    main()
