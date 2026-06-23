from __future__ import annotations

import argparse
import json
import re
import uuid
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import matplotlib

matplotlib.use("Agg")

import matplotlib.pyplot as plt
import pandas as pd
from fastapi import FastAPI, File, HTTPException, UploadFile
from fastapi.responses import JSONResponse
from reportlab.lib import colors
from reportlab.lib.pagesizes import letter
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib.units import inch
from reportlab.platypus import Image, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle


ROOT_DIR = Path(__file__).resolve().parents[1]
DEFAULT_OUTPUT_DIR = ROOT_DIR / "outputs"
MISSING_TOKENS = {"", "na", "n/a", "none", "null", "missing", "not available", "-"}

app = FastAPI(
    title="Data Cleaning & Reporting Automation",
    description="Upload a messy CSV or Excel file and generate cleaned data plus summary reports.",
    version="1.0.0",
)


@dataclass
class ReportPaths:
    run_id: str
    cleaned_excel: Path
    pdf_report: Path
    json_report: Path
    chart: Path


def standardize_column_name(column: str) -> str:
    cleaned = re.sub(r"[^0-9a-zA-Z]+", "_", str(column).strip().lower())
    return cleaned.strip("_") or "unnamed_column"


def read_dataset(path: Path) -> pd.DataFrame:
    suffix = path.suffix.lower()
    if suffix == ".csv":
        return pd.read_csv(path)
    if suffix in {".xlsx", ".xls"}:
        return pd.read_excel(path)
    raise ValueError("Unsupported file type. Upload a CSV, XLSX, or XLS file.")


def normalize_text_values(df: pd.DataFrame) -> pd.DataFrame:
    cleaned = df.copy()
    cleaned.columns = [standardize_column_name(column) for column in cleaned.columns]

    for column in cleaned.select_dtypes(include=["object", "string"]).columns:
        cleaned[column] = (
            cleaned[column]
            .astype("string")
            .str.strip()
            .replace({token: pd.NA for token in MISSING_TOKENS})
        )
        cleaned[column] = cleaned[column].mask(
            cleaned[column].str.lower().isin(MISSING_TOKENS),
            pd.NA,
        )

        unique_count = cleaned[column].nunique(dropna=True)
        if 1 < unique_count <= 30:
            cleaned[column] = cleaned[column].str.replace(r"\s+", " ", regex=True).str.title()

    return cleaned


def coerce_likely_dates(df: pd.DataFrame) -> pd.DataFrame:
    cleaned = df.copy()
    for column in cleaned.columns:
        if "date" not in column:
            continue
        parsed = pd.to_datetime(cleaned[column], errors="coerce")
        if parsed.notna().any():
            cleaned[column] = parsed
    return cleaned


def fill_missing_values(df: pd.DataFrame) -> pd.DataFrame:
    cleaned = df.copy()

    for column in cleaned.columns:
        if not cleaned[column].isna().any():
            continue

        if pd.api.types.is_numeric_dtype(cleaned[column]):
            fill_value = cleaned[column].median()
            cleaned[column] = cleaned[column].fillna(0 if pd.isna(fill_value) else fill_value)
        elif pd.api.types.is_datetime64_any_dtype(cleaned[column]):
            fill_value = cleaned[column].min()
            cleaned[column] = cleaned[column].fillna(fill_value)
        else:
            mode = cleaned[column].mode(dropna=True)
            cleaned[column] = cleaned[column].fillna(mode.iloc[0] if not mode.empty else "Unknown")

    return cleaned


def clean_dataframe(raw_df: pd.DataFrame) -> tuple[pd.DataFrame, dict[str, Any]]:
    normalized = normalize_text_values(raw_df)
    dated = coerce_likely_dates(normalized)

    before_rows = len(dated)
    missing_before = dated.isna().sum().to_dict()
    duplicate_rows = int(dated.duplicated().sum())

    deduped = dated.drop_duplicates().reset_index(drop=True)
    cleaned = fill_missing_values(deduped)

    missing_after = cleaned.isna().sum().to_dict()
    numeric_summary = cleaned.describe(include="number").round(2).fillna("").to_dict()

    report = {
        "rows_before": before_rows,
        "rows_after": len(cleaned),
        "duplicates_removed": duplicate_rows,
        "columns": list(cleaned.columns),
        "missing_before": {key: int(value) for key, value in missing_before.items()},
        "missing_after": {key: int(value) for key, value in missing_after.items()},
        "numeric_summary": numeric_summary,
    }

    return cleaned, report


def build_missing_chart(report: dict[str, Any], chart_path: Path) -> None:
    missing = report["missing_before"]
    columns = list(missing.keys())
    values = list(missing.values())

    plt.figure(figsize=(9, 4.8))
    bars = plt.bar(columns, values, color="#2563eb")
    plt.title("Missing Values Before Cleaning")
    plt.ylabel("Missing Count")
    plt.xticks(rotation=35, ha="right")
    plt.bar_label(bars, padding=3)
    plt.tight_layout()
    plt.savefig(chart_path, dpi=160)
    plt.close()


def write_excel_report(cleaned_df: pd.DataFrame, report: dict[str, Any], output_path: Path) -> None:
    summary_rows = [
        ["Metric", "Value"],
        ["Rows before cleaning", report["rows_before"]],
        ["Rows after cleaning", report["rows_after"]],
        ["Duplicates removed", report["duplicates_removed"]],
        ["Columns", len(report["columns"])],
    ]
    missing_rows = [["Column", "Missing before", "Missing after"]]
    missing_rows.extend(
        [column, report["missing_before"][column], report["missing_after"][column]]
        for column in report["columns"]
    )

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        cleaned_df.to_excel(writer, sheet_name="Cleaned Data", index=False)
        pd.DataFrame(summary_rows[1:], columns=summary_rows[0]).to_excel(
            writer,
            sheet_name="Summary",
            index=False,
        )
        pd.DataFrame(missing_rows[1:], columns=missing_rows[0]).to_excel(
            writer,
            sheet_name="Missing Values",
            index=False,
        )

        for sheet in writer.book.worksheets:
            sheet.freeze_panes = "A2"
            for column_cells in sheet.columns:
                max_length = max(len(str(cell.value or "")) for cell in column_cells)
                sheet.column_dimensions[column_cells[0].column_letter].width = min(max(max_length + 2, 12), 36)


def write_pdf_report(report: dict[str, Any], chart_path: Path, output_path: Path) -> None:
    styles = getSampleStyleSheet()
    doc = SimpleDocTemplate(str(output_path), pagesize=letter)
    story: list[Any] = []

    story.append(Paragraph("Data Cleaning Summary Report", styles["Title"]))
    story.append(Spacer(1, 0.2 * inch))

    summary_table = Table(
        [
            ["Metric", "Value"],
            ["Rows before cleaning", report["rows_before"]],
            ["Rows after cleaning", report["rows_after"]],
            ["Duplicates removed", report["duplicates_removed"]],
            ["Columns analyzed", len(report["columns"])],
        ],
        hAlign="LEFT",
    )
    summary_table.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1f2937")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#d1d5db")),
                ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                ("PADDING", (0, 0), (-1, -1), 7),
            ]
        )
    )
    story.extend([summary_table, Spacer(1, 0.25 * inch)])

    if chart_path.exists():
        story.append(Image(str(chart_path), width=6.6 * inch, height=3.5 * inch))
        story.append(Spacer(1, 0.25 * inch))

    missing_rows = [["Column", "Before", "After"]]
    missing_rows.extend(
        [column, report["missing_before"][column], report["missing_after"][column]]
        for column in report["columns"]
    )
    missing_table = Table(missing_rows, hAlign="LEFT")
    missing_table.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#374151")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#d1d5db")),
                ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                ("PADDING", (0, 0), (-1, -1), 6),
            ]
        )
    )
    story.append(missing_table)

    doc.build(story)


def process_file(input_path: Path, output_dir: Path = DEFAULT_OUTPUT_DIR) -> ReportPaths:
    run_id = uuid.uuid4().hex[:8]
    run_dir = output_dir / run_id
    run_dir.mkdir(parents=True, exist_ok=True)

    raw_df = read_dataset(input_path)
    cleaned_df, report = clean_dataframe(raw_df)

    paths = ReportPaths(
        run_id=run_id,
        cleaned_excel=run_dir / "cleaned_report.xlsx",
        pdf_report=run_dir / "summary_report.pdf",
        json_report=run_dir / "quality_report.json",
        chart=run_dir / "missing_values.png",
    )

    build_missing_chart(report, paths.chart)
    write_excel_report(cleaned_df, report, paths.cleaned_excel)
    write_pdf_report(report, paths.chart, paths.pdf_report)
    paths.json_report.write_text(json.dumps(report, indent=2, default=str), encoding="utf-8")

    return paths


@app.get("/")
def health_check() -> dict[str, str]:
    return {"status": "ready", "message": "Upload data at /clean-report"}


@app.post("/clean-report")
async def clean_report(file: UploadFile = File(...)) -> JSONResponse:
    suffix = Path(file.filename or "").suffix.lower()
    if suffix not in {".csv", ".xlsx", ".xls"}:
        raise HTTPException(status_code=400, detail="Please upload a CSV, XLSX, or XLS file.")

    upload_dir = DEFAULT_OUTPUT_DIR / "uploads"
    upload_dir.mkdir(parents=True, exist_ok=True)
    upload_path = upload_dir / f"{uuid.uuid4().hex}{suffix}"
    upload_path.write_bytes(await file.read())

    try:
        paths = process_file(upload_path)
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"Could not process file: {exc}") from exc

    return JSONResponse(
        {
            "run_id": paths.run_id,
            "cleaned_excel": str(paths.cleaned_excel),
            "pdf_report": str(paths.pdf_report),
            "json_report": str(paths.json_report),
            "chart": str(paths.chart),
        }
    )


def main() -> None:
    parser = argparse.ArgumentParser(description="Clean a dataset and generate automated reports.")
    parser.add_argument("--input", required=True, help="Path to a CSV, XLSX, or XLS file.")
    parser.add_argument("--output-dir", default=str(DEFAULT_OUTPUT_DIR), help="Folder for generated reports.")
    args = parser.parse_args()

    paths = process_file(Path(args.input), Path(args.output_dir))
    print(json.dumps({key: str(value) for key, value in paths.__dict__.items()}, indent=2))


if __name__ == "__main__":
    main()
