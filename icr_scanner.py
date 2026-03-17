#!/usr/bin/env python3
"""
ICR Discrepancy Scanner
=======================
Scans Inter-Coder Reliability (ICR) Excel sheets for annotation discrepancies
across multiple annotators. Produces a color-coded Excel file with graduated
severity highlighting and an optional text report.

Severity is based on the number of unique annotation sets across annotators:
    - Light yellow  → 2 unique views (minor disagreement)
    - Medium yellow → 3 unique views
    - Dark yellow   → 4–5 unique views
    - Red/pink      → all annotators completely different

Usage:
    python icr_scanner.py <input.xlsx> [options]

Examples:
    # Auto-detect sheet and annotators
    python icr_scanner.py data/my_annotations.xlsx

    # Target a specific sheet
    python icr_scanner.py data/my_annotations.xlsx --sheet "Grading Progress"

    # Custom output paths
    python icr_scanner.py data/my_annotations.xlsx -o results.xlsx -r results.txt

    # Manual column configuration (1-indexed)
    python icr_scanner.py data/my_annotations.xlsx --header-row 1 --utterance-col 2 --annotator-cols 3,4,5,6

    # List all sheets in a workbook
    python icr_scanner.py data/my_annotations.xlsx --list-sheets
"""

import argparse
import os
import sys
from collections import Counter
from typing import Optional

from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

__version__ = "1.1.0"

# ── Severity color scale ─────────────────────────────────────────────────────
# Graduated fills: lighter yellow → darker yellow → red
SEVERITY_FILLS = {
    1: PatternFill(start_color="FFFDE7", end_color="FFFDE7", fill_type="solid"),
    2: PatternFill(start_color="FFF9C4", end_color="FFF9C4", fill_type="solid"),
    3: PatternFill(start_color="FFE082", end_color="FFE082", fill_type="solid"),
    4: PatternFill(start_color="FFD54F", end_color="FFD54F", fill_type="solid"),
    5: PatternFill(start_color="F4C7C3", end_color="F4C7C3", fill_type="solid"),
}
# Outlier fill: purple for annotators with unique tags
OUTLIER_FILL = PatternFill(start_color="E8DAEF", end_color="E8DAEF", fill_type="solid")
SEVERITY_LABELS = {
    1: "Low (2 unique views)",
    2: "Moderate (3 unique views)",
    3: "High (4 unique views)",
    4: "Very high (5 unique views)",
    5: "All different",
}
SEVERITY_HEX = {1: "#FFFDE7", 2: "#FFF9C4", 3: "#FFE082", 4: "#FFD54F", 5: "#F4C7C3"}

# ── Excel formatting constants ───────────────────────────────────────────────
HEADER_FILL = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
HEADER_FONT = Font(bold=True, color="FFFFFF", size=11)
BOLD_FONT = Font(bold=True, size=11)
THIN_BORDER = Border(
    left=Side(style="thin", color="D9D9D9"),
    right=Side(style="thin", color="D9D9D9"),
    top=Side(style="thin", color="D9D9D9"),
    bottom=Side(style="thin", color="D9D9D9"),
)

# Annotation keywords used for auto-detection of annotation columns
ANNOTATION_KEYWORDS = [
    "Disclosure", "Focal", "Recommendation", "Validation", "Reflection",
    "Journal", "Grounding", "Self-", "Psychoeducation", "Restructuring",
    "Summarizing", "Conceptualization", "Referral", "Diagnosis",
    "Confirmation", "Compassion", "Goal Setting", "Acceptance", "Gratitude",
    "Distortion", "Support", "Mindfulness",
]


# ═══════════════════════════════════════════════════════════════════════════════
# Core logic
# ═══════════════════════════════════════════════════════════════════════════════

def normalize_labels(cell_value: Optional[str]) -> frozenset:
    """Parse a cell value into a normalized, order-independent set of labels."""
    if cell_value is None or str(cell_value).strip() == "":
        return frozenset()
    return frozenset(lbl.strip() for lbl in str(cell_value).split(",") if lbl.strip())


def labels_to_str(labels: frozenset) -> str:
    """Convert a label set to a sorted, human-readable string."""
    if not labels:
        return "(empty)"
    return ", ".join(sorted(labels))


def compute_severity(annotations: dict[str, frozenset]) -> int:
    """
    Compute discrepancy severity from the number of unique annotation sets.

    Returns:
        1 — 2 unique views (lightest yellow)
        2 — 3 unique views
        3 — 4 unique views
        4 — 5 unique views
        5 — every annotator is completely different (red)
    """
    unique_sets = set(annotations.values())
    n_unique = len(unique_sets)
    if n_unique == len(annotations):
        return 5  # all different → red
    return min(n_unique - 1, 4)


def get_severity_fill(severity: int) -> PatternFill:
    """Return the PatternFill for a given severity level."""
    return SEVERITY_FILLS.get(min(severity, 5), SEVERITY_FILLS[5])


def find_outlier_annotators(annotations: dict[str, frozenset]) -> set[str]:
    """
    Identify annotators whose cells contain unique/outlier tags.

    An annotator is an outlier if:
      - They tagged a label that NO other annotator used, OR
      - They are missing a label that ALL other annotators used, OR
      - They left it empty while others labeled (or vice versa, sole labeler)

    Returns a set of annotator names that should get purple highlighting.
    """
    names = list(annotations.keys())
    n = len(names)
    if n < 2:
        return set()

    outliers = set()

    for name in names:
        my_labels = annotations[name]
        others = [annotations[other] for other in names if other != name]

        # Labels only this annotator has (no one else tagged it)
        all_other_labels = frozenset().union(*others) if others else frozenset()
        unique_to_me = my_labels - all_other_labels

        # Labels every other annotator has but this one doesn't
        common_in_others = frozenset.intersection(*others) if others else frozenset()
        missing_from_me = common_in_others - my_labels

        # Sole empty: everyone else labeled but this person didn't
        sole_empty = len(my_labels) == 0 and all(len(o) > 0 for o in others)

        # Sole labeler: this person labeled but no one else did
        sole_labeler = len(my_labels) > 0 and all(len(o) == 0 for o in others)

        if unique_to_me or missing_from_me or sole_empty or sole_labeler:
            outliers.add(name)

    return outliers


# ═══════════════════════════════════════════════════════════════════════════════
# Auto-detection
# ═══════════════════════════════════════════════════════════════════════════════

def detect_sheet_config(wb) -> list[dict]:
    """
    Auto-detect sheets that contain annotator columns.

    Scans the first two rows of every sheet for short, name-like headers that
    sit above columns containing known annotation keywords. Returns a ranked
    list of candidate configurations.
    """
    candidates = []

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        if ws.max_row < 3:
            continue

        for header_row_idx in [1, 2]:
            row_vals = []
            for col_idx in range(1, ws.max_column + 1):
                val = ws.cell(row=header_row_idx, column=col_idx).value
                row_vals.append((col_idx, val))

            # Filter to plausible annotator-name columns
            name_cols = [
                (c, v) for c, v in row_vals
                if v and isinstance(v, str)
                and v.strip() not in ("Speaker", "Utterance", "Label", "")
                and len(v.strip()) < 30
                and not v.startswith("http")
                and "(" not in v
            ]

            if len(name_cols) < 2:
                continue

            # Verify annotation data exists below these columns
            has_data = False
            for check_row in range(header_row_idx + 1, min(header_row_idx + 20, ws.max_row + 1)):
                for col_idx, _ in name_cols:
                    val = ws.cell(row=check_row, column=col_idx).value
                    if val and isinstance(val, str) and any(kw in val for kw in ANNOTATION_KEYWORDS):
                        has_data = True
                        break
                if has_data:
                    break

            if not has_data:
                continue

            annotator_cols = [c for c, _ in name_cols]
            annotator_names = [v.strip() for _, v in name_cols]

            # Find the utterance/text column (longest average content, not an annotator col)
            utt_col = None
            best_avg_len = 0
            for c in range(1, ws.max_column + 1):
                if c in annotator_cols:
                    continue
                total_len = 0
                count = 0
                for check_row in range(header_row_idx + 1, min(header_row_idx + 15, ws.max_row + 1)):
                    cv = ws.cell(row=check_row, column=c).value
                    if cv and isinstance(cv, str):
                        total_len += len(cv)
                        count += 1
                avg_len = total_len / max(count, 1)
                if avg_len > best_avg_len and avg_len > 5:
                    best_avg_len = avg_len
                    utt_col = c

            candidates.append({
                "sheet": sheet_name,
                "header_row": header_row_idx,
                "utterance_col": utt_col,
                "annotator_cols": annotator_cols,
                "annotator_names": annotator_names,
                "data_rows": ws.max_row - header_row_idx,
            })

    # Rank: prefer sheets whose name contains relevant keywords, then by size
    def score(c):
        name_lower = c["sheet"].lower()
        has_keyword = any(kw in name_lower for kw in ["grading", "progress", "icr"])
        return (has_keyword, c["data_rows"])

    candidates.sort(key=score, reverse=True)
    return candidates


# ═══════════════════════════════════════════════════════════════════════════════
# Scanning
# ═══════════════════════════════════════════════════════════════════════════════

def scan_discrepancies(ws, header_row, utterance_col, annotator_cols, annotator_names):
    """
    Scan a worksheet for annotation discrepancies.

    Returns:
        discrepancies: list of dicts with row, utterance, annotations, severity
        total_rows:    count of rows where at least one annotator labeled
        agreement_rows: count of rows where all annotators agree
    """
    discrepancies = []
    total_rows = 0
    agreement_rows = 0

    for row_idx in range(header_row + 1, ws.max_row + 1):
        utt_text = ws.cell(row=row_idx, column=utterance_col).value if utterance_col else None

        annotations = {}
        for col, name in zip(annotator_cols, annotator_names):
            annotations[name] = normalize_labels(ws.cell(row=row_idx, column=col).value)

        # Skip rows where every annotator left it empty
        if all(len(v) == 0 for v in annotations.values()):
            continue

        total_rows += 1

        label_sets = list(annotations.values())
        if all(s == label_sets[0] for s in label_sets):
            agreement_rows += 1
        else:
            severity = compute_severity(annotations)
            outliers = find_outlier_annotators(annotations)
            discrepancies.append({
                "row": row_idx,
                "utterance": str(utt_text or "")[:80],
                "annotations": annotations,
                "severity": severity,
                "outliers": outliers,
            })

    return discrepancies, total_rows, agreement_rows


# ═══════════════════════════════════════════════════════════════════════════════
# Output generation
# ═══════════════════════════════════════════════════════════════════════════════

def create_highlighted_workbook(input_path, output_path, sheet_name, header_row,
                                utterance_col, annotator_cols, annotator_names,
                                discrepancies, total_rows, agreement_rows):
    """
    Produce a copy of the workbook with:
      1. Graduated severity highlighting on the source annotation sheet
      2. A new "Discrepancy Report" sheet (inserted first) with legend + detail table
    """
    wb = load_workbook(input_path)
    ws = wb[sheet_name]

    # ── 1. Highlight source sheet rows ───────────────────────────────────────
    for disc in discrepancies:
        row_severity_fill = get_severity_fill(disc["severity"])
        row_idx = disc["row"]
        outliers = disc["outliers"]

        if utterance_col:
            ws.cell(row=row_idx, column=utterance_col).fill = row_severity_fill

        # Apply severity fill to all annotator cells, then override with
        # purple for outlier annotators
        for col, name in zip(annotator_cols, annotator_names):
            if name in outliers:
                ws.cell(row=row_idx, column=col).fill = OUTLIER_FILL
            else:
                ws.cell(row=row_idx, column=col).fill = row_severity_fill

    # ── 2. Build the report sheet ────────────────────────────────────────────
    report_name = "Discrepancy Report"
    if report_name in wb.sheetnames:
        del wb[report_name]
    rpt = wb.create_sheet(report_name, 0)

    # Stats
    rpt["A1"] = "ICR Discrepancy Report"
    rpt["A1"].font = Font(bold=True, size=14)
    rpt.merge_cells("A1:F1")

    stats = [
        ("Sheet Scanned:", sheet_name),
        ("Annotators:", ", ".join(annotator_names)),
        ("Total Annotated Rows:", total_rows),
        ("Agreement Rows:", agreement_rows),
        ("Discrepancy Rows:", len(discrepancies)),
        ("Agreement Rate:", f"{agreement_rows / total_rows * 100:.1f}%" if total_rows > 0 else "N/A"),
    ]
    for i, (label, value) in enumerate(stats, 3):
        rpt.cell(row=i, column=1, value=label).font = BOLD_FONT
        rpt.cell(row=i, column=2, value=value)

    # Color legend
    rpt.cell(row=10, column=1, value="Severity Legend").font = Font(bold=True, size=12)
    severity_counts = Counter(d["severity"] for d in discrepancies)
    row_off = 11
    for sev in sorted(SEVERITY_LABELS.keys()):
        rpt.cell(row=row_off, column=1, value="").fill = SEVERITY_FILLS[sev]
        rpt.cell(row=row_off, column=2, value=SEVERITY_LABELS[sev])
        rpt.cell(row=row_off, column=3, value=f"{severity_counts.get(sev, 0)} rows")
        for ci in range(1, 4):
            rpt.cell(row=row_off, column=ci).border = THIN_BORDER
        row_off += 1

    # Purple outlier legend entry
    outlier_cell_count = sum(len(d["outliers"]) for d in discrepancies)
    rpt.cell(row=row_off, column=1, value="").fill = OUTLIER_FILL
    rpt.cell(row=row_off, column=2, value="Outlier — annotator has unique tag(s)")
    rpt.cell(row=row_off, column=3, value=f"{outlier_cell_count} cells")
    for ci in range(1, 4):
        rpt.cell(row=row_off, column=ci).border = THIN_BORDER
    row_off += 1

    # Detail table
    table_start = row_off + 2
    rpt.cell(row=table_start, column=1, value="Detailed Discrepancies").font = Font(bold=True, size=12)

    headers = ["Row #", "Utterance", "Severity"] + annotator_names
    for ci, h in enumerate(headers, 1):
        cell = rpt.cell(row=table_start + 1, column=ci, value=h)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", wrap_text=True)

    for di, disc in enumerate(discrepancies):
        r = table_start + 2 + di
        sev = disc["severity"]
        row_fill = get_severity_fill(sev)
        outliers = disc["outliers"]

        rpt.cell(row=r, column=1, value=disc["row"])
        rpt.cell(row=r, column=2, value=disc["utterance"])
        rpt.cell(row=r, column=3, value=SEVERITY_LABELS[sev])

        for ai, name in enumerate(annotator_names):
            cell = rpt.cell(row=r, column=4 + ai)
            cell.value = labels_to_str(disc["annotations"].get(name, frozenset()))
            cell.alignment = Alignment(wrap_text=True)

        # Base severity fill on all cells, then override outlier annotator cells
        for ci in range(1, len(headers) + 1):
            rpt.cell(row=r, column=ci).fill = row_fill
            rpt.cell(row=r, column=ci).border = THIN_BORDER
        for ai, name in enumerate(annotator_names):
            if name in outliers:
                rpt.cell(row=r, column=4 + ai).fill = OUTLIER_FILL

    # Column widths
    rpt.column_dimensions["A"].width = 10
    rpt.column_dimensions["B"].width = 55
    rpt.column_dimensions["C"].width = 22
    for ai in range(len(annotator_names)):
        rpt.column_dimensions[get_column_letter(4 + ai)].width = 35

    wb.save(output_path)
    return output_path


def generate_text_report(discrepancies, total_rows, agreement_rows,
                         annotator_names, sheet_name, report_path):
    """Write a plain-text summary report."""
    lines = [
        "=" * 80,
        "ICR DISCREPANCY REPORT",
        "=" * 80,
        f"Sheet: {sheet_name}",
        f"Annotators: {', '.join(annotator_names)}",
        f"Total annotated rows: {total_rows}",
        f"Agreement rows: {agreement_rows}",
        f"Discrepancy rows: {len(discrepancies)}",
        f"Agreement rate: {agreement_rows / total_rows * 100:.1f}%" if total_rows > 0 else "Agreement rate: N/A",
        "",
    ]

    severity_counts = Counter(d["severity"] for d in discrepancies)
    lines.append("Severity breakdown:")
    for sev in sorted(SEVERITY_LABELS.keys()):
        count = severity_counts.get(sev, 0)
        if count > 0:
            lines.append(f"  [{SEVERITY_HEX[sev]}] {SEVERITY_LABELS[sev]}: {count}")
    lines += ["", "-" * 80]

    for disc in discrepancies:
        lines.append(f"\nRow {disc['row']}: {disc['utterance']}")
        lines.append(f"  Severity: {disc['severity']} — {SEVERITY_LABELS[disc['severity']]}")
        for name in annotator_names:
            labels = disc["annotations"].get(name, frozenset())
            lines.append(f"  {name:>12}: {labels_to_str(labels)}")

    with open(report_path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines) + "\n")


# ═══════════════════════════════════════════════════════════════════════════════
# CLI
# ═══════════════════════════════════════════════════════════════════════════════

def main():
    parser = argparse.ArgumentParser(
        prog="icr_scanner",
        description="Scan ICR annotation spreadsheets for inter-coder discrepancies.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""\
examples:
  %(prog)s data/annotations.xlsx
  %(prog)s data/annotations.xlsx --sheet "Grading Progress"
  %(prog)s data/annotations.xlsx -o results.xlsx -r results.txt
  %(prog)s data/annotations.xlsx --header-row 1 --annotator-cols 3,4,5,6
  %(prog)s data/annotations.xlsx --list-sheets
        """,
    )
    parser.add_argument("input", help="path to the input .xlsx file")
    parser.add_argument("--sheet", "-s", help="sheet name to scan (default: auto-detect)")
    parser.add_argument("--output", "-o", help="output highlighted .xlsx path (default: <input>_discrepancies.xlsx)")
    parser.add_argument("--report", "-r", help="output text report path (default: <input>_report.txt)")
    parser.add_argument("--utterance-col", type=int, help="1-indexed column containing utterance text")
    parser.add_argument("--annotator-cols", help="comma-separated 1-indexed annotator columns (e.g. 3,4,5,6)")
    parser.add_argument("--header-row", type=int, help="1-indexed row containing annotator names")
    parser.add_argument("--list-sheets", action="store_true", help="list all sheets in the workbook and exit")
    parser.add_argument("--no-report", action="store_true", help="skip generating the text report")
    parser.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    args = parser.parse_args()

    input_path = args.input
    if not os.path.exists(input_path):
        print(f"Error: file not found: {input_path}", file=sys.stderr)
        sys.exit(1)

    wb = load_workbook(input_path)

    if args.list_sheets:
        print("Sheets in workbook:")
        for name in wb.sheetnames:
            ws = wb[name]
            print(f"  {name} ({ws.max_row} rows × {ws.max_column} cols)")
        sys.exit(0)

    # ── Detect or filter sheet config ────────────────────────────────────────
    candidates = detect_sheet_config(wb)

    if args.sheet:
        candidates = [c for c in candidates if c["sheet"] == args.sheet]
        if not candidates:
            print(f"Error: sheet '{args.sheet}' not found or has no annotation data.", file=sys.stderr)
            print(f"Available sheets: {wb.sheetnames}", file=sys.stderr)
            sys.exit(1)

    if not candidates:
        print("Error: could not auto-detect any annotation sheets.", file=sys.stderr)
        print("Use --sheet, --header-row, --utterance-col, and --annotator-cols.", file=sys.stderr)
        sys.exit(1)

    print(f"Detected {len(candidates)} annotation sheet(s):\n")
    for i, c in enumerate(candidates):
        print(f"  [{i}] {c['sheet']}")
        print(f"      Header row: {c['header_row']}")
        print(f"      Utterance col: {c['utterance_col']}")
        print(f"      Annotators: {c['annotator_names']} (cols {c['annotator_cols']})")
        print(f"      Data rows: ~{c['data_rows']}")
        print()

    config = candidates[0]

    # ── Apply manual overrides ───────────────────────────────────────────────
    if args.header_row:
        config["header_row"] = args.header_row
    if args.utterance_col:
        config["utterance_col"] = args.utterance_col
    if args.annotator_cols:
        config["annotator_cols"] = [int(x) for x in args.annotator_cols.split(",")]
        ws = wb[config["sheet"]]
        config["annotator_names"] = [
            str(ws.cell(row=config["header_row"], column=c).value or f"Annotator_{c}")
            for c in config["annotator_cols"]
        ]

    sheet_name = config["sheet"]
    header_row = config["header_row"]
    utterance_col = config["utterance_col"]
    annotator_cols = config["annotator_cols"]
    annotator_names = config["annotator_names"]

    print(f"Scanning: {sheet_name}")
    print(f"  Annotators: {annotator_names}\n")

    # ── Scan ─────────────────────────────────────────────────────────────────
    ws = wb[sheet_name]
    discrepancies, total_rows, agreement_rows = scan_discrepancies(
        ws, header_row, utterance_col, annotator_cols, annotator_names
    )

    rate = f"{agreement_rows / total_rows * 100:.1f}%" if total_rows > 0 else "N/A"
    print(f"Results: {total_rows} annotated rows, {agreement_rows} agree, "
          f"{len(discrepancies)} discrepancies ({rate} agreement)\n")

    severity_counts = Counter(d["severity"] for d in discrepancies)
    for sev in sorted(SEVERITY_LABELS.keys()):
        count = severity_counts.get(sev, 0)
        if count > 0:
            print(f"  {SEVERITY_LABELS[sev]}: {count}")
    print()

    # ── Output ───────────────────────────────────────────────────────────────
    basename = os.path.splitext(os.path.basename(input_path))[0]
    output_path = args.output or f"{basename}_discrepancies.xlsx"
    report_path = args.report or f"{basename}_report.txt"

    create_highlighted_workbook(
        input_path, output_path, sheet_name, header_row,
        utterance_col, annotator_cols, annotator_names,
        discrepancies, total_rows, agreement_rows,
    )
    print(f"  Highlighted Excel → {output_path}")

    if not args.no_report:
        generate_text_report(
            discrepancies, total_rows, agreement_rows,
            annotator_names, sheet_name, report_path,
        )
        print(f"  Text report      → {report_path}")

    print("\nDone.")


if __name__ == "__main__":
    main()
