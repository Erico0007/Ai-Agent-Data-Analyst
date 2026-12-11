"""Profile and clean the Raw_Sales_Data worksheet in a sales workbook.

Run:
    python clean_sales_data.py

The script writes a clean CSV and JSON/text cleaning reports beside the
workbook. Unknown or invalid values are reported rather than silently coerced.
"""

from __future__ import annotations

import argparse
import json
import math
import re
from collections import Counter, defaultdict
from pathlib import Path
from typing import Any

import pandas as pd


DEFAULT_WORKBOOK = Path(__file__).with_name("messy_sales_data_687_rows.xlsx")
DEFAULT_SHEET = "Raw_Sales_Data"
MISSING_MARKERS = {"", "na", "n/a", "null", "none", "nan", "nat"}
NUMERIC_COLUMN_PATTERN = re.compile(
    r"(qty|quantity|units?|price|amount|sales|revenue|cost|profit|"
    r"discount|tax|total|margin|rate|percent|percentage)",
    re.IGNORECASE,
)
DATE_COLUMN_PATTERN = re.compile(r"(date|time)", re.IGNORECASE)
CATEGORICAL_COLUMN_PATTERN = re.compile(
    r"(region|country|state|province|city|category|segment|status|"
    r"payment|channel|product|customer|salesperson|representative|"
    r"shipping|gender|territory)",
    re.IGNORECASE,
)
CURRENCY_MARKERS = "$£€¥₹"


def normalize_header(value: Any) -> str:
    """Trim headers and collapse repeated whitespace."""
    return re.sub(r"\s+", " ", str(value)).strip()


def is_missing(value: Any) -> bool:
    """Handle pandas/numpy missing scalars without treating strings as NA."""
    try:
        result = pd.isna(value)
        return bool(result) if not hasattr(result, "__len__") else False
    except (TypeError, ValueError):
        return False


def parse_number(value: Any) -> float | int | None:
    """Parse common numeric strings, including currency and parentheses."""
    if is_missing(value):
        return None
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return value

    text = str(value).strip()
    if text.casefold() in MISSING_MARKERS:
        return None
    negative = text.startswith("(") and text.endswith(")")
    if negative:
        text = text[1:-1].strip()
    text = text.replace(",", "")
    for marker in CURRENCY_MARKERS:
        text = text.replace(marker, "")
    text = text.replace("%", "").strip()
    if not text:
        return None
    try:
        number = float(text)
    except ValueError:
        return None
    if not math.isfinite(number):
        return None
    if negative:
        number = -number
    return int(number) if number.is_integer() else number


def parse_dates(series: pd.Series) -> pd.Series:
    """Parse mixed date formats while supporting older pandas releases."""
    try:
        return pd.to_datetime(series, errors="coerce", format="mixed")
    except (TypeError, ValueError):
        return pd.to_datetime(series, errors="coerce")


def values_for_profile(series: pd.Series, limit: int = 8) -> list[Any]:
    """Return representative scalar values for a compact JSON profile."""
    values = []
    seen = set()
    for value in series.dropna():
        rendered = str(value)
        if rendered not in seen:
            seen.add(rendered)
            values.append(value)
        if len(values) == limit:
            break
    return values


def case_variant_summary(series: pd.Series) -> dict[str, Any]:
    """Find categorical values that differ only by letter case."""
    groups: dict[str, Counter[str]] = defaultdict(Counter)
    for value in series.dropna():
        if isinstance(value, str):
            groups[value.casefold()][value] += 1
    variants = [
        {"spellings": dict(spellings), "rows": int(sum(spellings.values()))}
        for spellings in groups.values()
        if len(spellings) > 1
    ]
    return {
        "variant_groups": len(variants),
        "affected_rows": int(sum(item["rows"] for item in variants)),
        "examples": variants[:10],
    }


def is_categorical_column(column: Any) -> bool:
    """Avoid rewriting case-sensitive identifiers such as product or customer IDs."""
    name = str(column)
    if re.search(r"(\bid\b|identifier|sku|code|number|no\.?$)", name, re.IGNORECASE) or re.search(
        r"(ID|Id)$", name
    ):
        return False
    return CATEGORICAL_COLUMN_PATTERN.search(name) is not None


def profile_frame(frame: pd.DataFrame) -> dict[str, Any]:
    """Summarize missingness, representation, duplicates, and parse failures."""
    column_profiles = {}
    for column in frame.columns:
        series = frame[column]
        string_values = series.map(lambda value: isinstance(value, str))
        blank_strings = series[string_values].map(
            lambda value: not value.strip() or value.strip().casefold() in MISSING_MARKERS
        )
        whitespace_values = series[string_values].map(
            lambda value: value != value.strip() or re.search(r"\s{2,}", value) is not None
        )
        type_counts = Counter(type(value).__name__ for value in series.dropna())
        profile: dict[str, Any] = {
            "dtype": str(series.dtype),
            "missing_values": int(series.isna().sum()),
            "blank_or_missing_marker_strings": int(blank_strings.sum()),
            "whitespace_in_strings": int(whitespace_values.sum()),
            "distinct_values": int(series.nunique(dropna=True)),
            "python_value_types": dict(type_counts),
            "case_variants": case_variant_summary(series),
            "examples": values_for_profile(series),
        }

        if NUMERIC_COLUMN_PATTERN.search(str(column)):
            parsed = series.map(parse_number)
            invalid = series.notna() & parsed.isna()
            profile["numeric_parse_failures"] = {
                "count": int(invalid.sum()),
                "examples": [
                    {"source_excel_row": int(index), "value": series.loc[index]}
                    for index in series.index[invalid][:10]
                ],
            }
        if DATE_COLUMN_PATTERN.search(str(column)):
            parsed_dates = parse_dates(series)
            invalid = series.notna() & parsed_dates.isna()
            profile["date_parse_failures"] = {
                "count": int(invalid.sum()),
                "examples": [
                    {"source_excel_row": int(index), "value": series.loc[index]}
                    for index in series.index[invalid][:10]
                ],
            }
        column_profiles[str(column)] = profile

    return {
        "row_count": int(len(frame)),
        "column_count": int(len(frame.columns)),
        "exact_duplicate_rows": int(frame.duplicated(keep="first").sum()),
        "fully_empty_rows": int(
            frame.apply(
                lambda row: all(
                    is_missing(value)
                    or (isinstance(value, str) and value.strip().casefold() in MISSING_MARKERS)
                    for value in row
                ),
                axis=1,
            ).sum()
        ),
        "columns": column_profiles,
    }


def normalize_values(
    frame: pd.DataFrame, changes: list[dict[str, Any]]
) -> pd.DataFrame:
    """Trim strings, normalize null markers, and reconcile categorical casing."""
    cleaned = frame.copy()
    for column in cleaned.columns:
        for index, value in cleaned[column].items():
            if not isinstance(value, str):
                continue
            normalized = re.sub(r"\s+", " ", value).strip()
            if normalized.casefold() in MISSING_MARKERS:
                normalized = pd.NA
            if normalized is pd.NA or normalized != value:
                changes.append(
                    {
                        "source_excel_row": int(index),
                        "column": str(column),
                        "old_value": value,
                        "new_value": normalized,
                        "change": "trim_whitespace_or_normalize_missing_marker",
                    }
                )
            cleaned.at[index, column] = normalized

        if not is_categorical_column(column):
            continue
        spellings: dict[str, Counter[str]] = defaultdict(Counter)
        for value in cleaned[column].dropna():
            if isinstance(value, str):
                key = value.casefold()
                spellings[key][value] += 1
        canonical = {
            key: min(
                counts,
                key=lambda spelling: (-counts[spelling], list(counts).index(spelling)),
            )
            for key, counts in spellings.items()
        }
        for index, value in cleaned[column].items():
            if isinstance(value, str):
                replacement = canonical[value.casefold()]
                if replacement != value:
                    changes.append(
                        {
                            "source_excel_row": int(index),
                            "column": str(column),
                            "old_value": value,
                            "new_value": replacement,
                            "change": "standardize_case_to_most_common_spelling",
                        }
                    )
                    cleaned.at[index, column] = replacement
    return cleaned


def convert_typed_columns(
    frame: pd.DataFrame,
) -> tuple[pd.DataFrame, list[dict[str, Any]]]:
    """Convert recognized numeric/date columns only when every value parses."""
    cleaned = frame.copy()
    findings: list[dict[str, Any]] = []
    for column in cleaned.columns:
        series = cleaned[column]
        nonmissing = series.notna()
        if not nonmissing.any():
            continue

        if NUMERIC_COLUMN_PATTERN.search(str(column)):
            parsed = series.map(parse_number)
            invalid = nonmissing & parsed.isna()
            if invalid.any():
                findings.append(
                    {
                        "column": str(column),
                        "type": "unparsed_numeric_values",
                        "count": int(invalid.sum()),
                        "source_excel_rows": [int(index) for index in series.index[invalid]],
                    }
                )
            else:
                cleaned[column] = pd.to_numeric(parsed, errors="raise")
        elif DATE_COLUMN_PATTERN.search(str(column)):
            parsed = parse_dates(series)
            invalid = nonmissing & parsed.isna()
            if invalid.any():
                findings.append(
                    {
                        "column": str(column),
                        "type": "unparsed_date_values",
                        "count": int(invalid.sum()),
                        "source_excel_rows": [int(index) for index in series.index[invalid]],
                    }
                )
            else:
                cleaned[column] = parsed
    return cleaned, findings


def clean_frame(
    raw: pd.DataFrame, required_columns: list[str] | None = None
) -> tuple[pd.DataFrame, dict[str, Any]]:
    """Clean rows and return an auditable summary of every fix/drop."""
    changes: list[dict[str, Any]] = []
    dropped_rows: list[dict[str, Any]] = []
    frame = raw.copy()

    original_headers = list(frame.columns)
    normalized_headers = [normalize_header(column) for column in original_headers]
    duplicate_headers = sorted(
        {name for name in normalized_headers if normalized_headers.count(name) > 1}
    )
    if duplicate_headers:
        raise ValueError(
            "Column headers are ambiguous after whitespace normalization: "
            + ", ".join(duplicate_headers)
        )
    frame.columns = normalized_headers
    for original, normalized in zip(original_headers, normalized_headers):
        if str(original) != normalized:
            changes.append(
                {
                    "column": normalized,
                    "old_value": str(original),
                    "new_value": normalized,
                    "change": "normalize_column_header",
                }
            )

    frame = normalize_values(frame, changes)

    empty_mask = frame.apply(
        lambda row: all(is_missing(value) for value in row), axis=1
    )
    for index in frame.index[empty_mask]:
        dropped_rows.append(
            {"source_excel_row": int(index), "reason": "fully_empty_row"}
        )
    frame = frame.loc[~empty_mask]

    duplicate_mask = frame.duplicated(keep="first")
    first_row_for_key: dict[tuple[Any, ...], int] = {}
    for index, row in frame.iterrows():
        key = tuple(None if is_missing(value) else str(value) for value in row)
        if key in first_row_for_key and duplicate_mask.loc[index]:
            dropped_rows.append(
                {
                    "source_excel_row": int(index),
                    "reason": "duplicate_after_standardization",
                    "kept_source_excel_row": int(first_row_for_key[key]),
                }
            )
        else:
            first_row_for_key.setdefault(key, int(index))
    frame = frame.loc[~duplicate_mask]

    if required_columns:
        missing_required = [name for name in required_columns if name not in frame.columns]
        if missing_required:
            raise ValueError(
                "Required column(s) not found: " + ", ".join(missing_required)
            )
        required_mask = frame[required_columns].isna().any(axis=1)
        for index in frame.index[required_mask]:
            missing = [
                name for name in required_columns if is_missing(frame.at[index, name])
            ]
            dropped_rows.append(
                {
                    "source_excel_row": int(index),
                    "reason": "missing_required_value",
                    "columns": missing,
                }
            )
        frame = frame.loc[~required_mask]

    frame, parse_findings = convert_typed_columns(frame)
    return frame, {
        "changes": changes,
        "dropped_rows": dropped_rows,
        "parse_findings": parse_findings,
    }


def validate_clean_frame(
    frame: pd.DataFrame, parse_findings: list[dict[str, Any]]
) -> dict[str, Any]:
    """Report remaining missingness and likely numeric-domain anomalies."""
    missing = {
        str(column): int(count)
        for column, count in frame.isna().sum().items()
        if count
    }
    negative_counts = {}
    outliers = {}
    for column in frame.select_dtypes(include="number").columns:
        values = frame[column].dropna()
        if NUMERIC_COLUMN_PATTERN.search(str(column)) and len(values):
            negative_counts[str(column)] = int((values < 0).sum())
        if len(values) >= 4:
            q1, q3 = values.quantile([0.25, 0.75])
            spread = q3 - q1
            if spread > 0:
                mask = (frame[column] < q1 - 1.5 * spread) | (
                    frame[column] > q3 + 1.5 * spread
                )
                outliers[str(column)] = {
                    "count": int(mask.sum()),
                    "source_excel_rows": [
                        int(index) for index in frame.index[mask.fillna(False)][:25]
                    ],
                    "note": "IQR flags are review prompts, not automatic drop rules.",
                }
    return {
        "remaining_missing_values": missing,
        "negative_values_in_numeric_sales_fields": negative_counts,
        "iqr_outlier_review_flags": outliers,
        "unparsed_values_retained_as_original": parse_findings,
    }


def write_text_report(report: dict[str, Any], path: Path) -> None:
    """Write a concise human-readable companion to the detailed JSON report."""
    summary = report["summary"]
    lines = [
        "Sales data cleaning summary",
        "===========================",
        f"Source workbook: {report['source']['workbook']}",
        f"Worksheet: {report['source']['sheet']}",
        f"Rows read: {summary['input_rows']}",
        f"Rows written: {summary['clean_rows']}",
        f"Rows dropped: {summary['dropped_rows']}",
        f"Cells/headers fixed: {summary['fixed_items']}",
        f"Exact duplicate rows in raw input: {report['raw_profile']['exact_duplicate_rows']}",
        "",
        "Dropped rows:",
    ]
    if report["dropped_rows"]:
        lines.extend(
            f"- Excel row {item['source_excel_row']}: {item['reason']}"
            for item in report["dropped_rows"]
        )
    else:
        lines.append("- None")
    lines.extend(["", "Remaining validation findings:"])
    findings = report["validation"]
    lines.append(f"- Fixes by type: {summary['fixes_by_type'] or 'None'}")
    lines.append(f"- Dropped rows by reason: {summary['dropped_by_reason'] or 'None'}")
    lines.append(f"- Missing values by column: {findings['remaining_missing_values'] or 'None'}")
    lines.append(
        "- Unparsed numeric/date values retained: "
        + str(findings["unparsed_values_retained_as_original"] or "None")
    )
    lines.append(
        "- Negative numeric sales values by column: "
        + str(findings["negative_values_in_numeric_sales_fields"] or "None")
    )
    lines.append(
        "- IQR outlier review flags: "
        + str(findings["iqr_outlier_review_flags"] or "None")
    )
    path.write_text("\n".join(lines) + "\n", encoding="utf-8")


def run(
    workbook: Path,
    sheet_name: str,
    output_csv: Path,
    json_report: Path,
    text_report: Path,
    required_columns: list[str] | None = None,
    header_row: int = 2,
) -> dict[str, Any]:
    """Read, profile, clean, validate, and write all requested outputs."""
    if not workbook.is_file():
        raise FileNotFoundError(f"Workbook not found: {workbook}")
    if header_row < 0:
        raise ValueError("header_row must be zero or greater")
    raw = pd.read_excel(
        workbook, sheet_name=sheet_name, header=header_row, dtype=object
    )
    first_data_excel_row = header_row + 2
    raw.index = range(first_data_excel_row, first_data_excel_row + len(raw))
    raw_profile = profile_frame(raw)
    clean, cleaning = clean_frame(raw, required_columns)
    validation = validate_clean_frame(clean, cleaning["parse_findings"])

    output_csv.parent.mkdir(parents=True, exist_ok=True)
    json_report.parent.mkdir(parents=True, exist_ok=True)
    text_report.parent.mkdir(parents=True, exist_ok=True)
    clean.to_csv(output_csv, index=False, encoding="utf-8-sig")

    report = {
        "source": {
            "workbook": str(workbook),
            "sheet": sheet_name,
            "header_excel_row": header_row + 1,
            "preamble_rows_skipped": header_row,
        },
        "outputs": {
            "clean_csv": str(output_csv),
            "json_report": str(json_report),
            "text_report": str(text_report),
        },
        "summary": {
            "input_rows": int(len(raw)),
            "clean_rows": int(len(clean)),
            "dropped_rows": len(cleaning["dropped_rows"]),
            "fixed_items": len(cleaning["changes"]),
            "dropped_by_reason": dict(
                Counter(item["reason"] for item in cleaning["dropped_rows"])
            ),
            "fixes_by_type": dict(
                Counter(item["change"] for item in cleaning["changes"])
            ),
        },
        "raw_profile": raw_profile,
        "changes": cleaning["changes"],
        "dropped_rows": cleaning["dropped_rows"],
        "validation": validation,
        "clean_profile": profile_frame(clean),
    }
    json_report.write_text(
        json.dumps(report, indent=2, ensure_ascii=False, default=str) + "\n",
        encoding="utf-8",
    )
    write_text_report(report, text_report)
    return report


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Profile and clean the workbook's Raw_Sales_Data worksheet."
    )
    parser.add_argument("--workbook", type=Path, default=DEFAULT_WORKBOOK)
    parser.add_argument("--sheet", default=DEFAULT_SHEET)
    parser.add_argument(
        "--header-row",
        type=int,
        default=2,
        help="Zero-based worksheet row containing the field names (default: third row).",
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=Path(__file__).with_name("messy_sales_data_687_rows_clean.csv"),
    )
    parser.add_argument(
        "--json-report",
        type=Path,
        default=Path(__file__).with_name("sales_data_cleaning_report.json"),
    )
    parser.add_argument(
        "--text-report",
        type=Path,
        default=Path(__file__).with_name("sales_data_cleaning_report.txt"),
    )
    parser.add_argument(
        "--required",
        action="append",
        default=[],
        metavar="COLUMN",
        help="Optional required field; rows missing it are dropped. Repeat as needed.",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    report = run(
        workbook=args.workbook,
        sheet_name=args.sheet,
        output_csv=args.output,
        json_report=args.json_report,
        text_report=args.text_report,
        required_columns=args.required,
        header_row=args.header_row,
    )
    summary = report["summary"]
    print(
        f"Cleaned {summary['input_rows']} rows to {summary['clean_rows']}; "
        f"dropped {summary['dropped_rows']}, fixed {summary['fixed_items']}."
    )
    print(f"CSV: {args.output}")
    print(f"Reports: {args.json_report} and {args.text_report}")


if __name__ == "__main__":
    main()
