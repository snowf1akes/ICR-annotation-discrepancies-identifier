# ICR Discrepancy Scanner

A command-line tool for detecting annotation disagreements in Inter-Coder Reliability (ICR) spreadsheets. Designed for research teams who need to quickly identify and prioritize discrepancies across multiple annotators.

## What it does

Given an Excel workbook with multiple annotators' labels in separate columns, the scanner:

1. **Auto-detects** annotator columns, the header row, and the utterance/text column
2. **Compares** annotations across all annotators for each row (order-independent — `"A, B"` = `"B, A"`)
3. **Scores severity** by counting unique annotation sets per row
4. **Produces a highlighted Excel file** with graduated color coding on both the source sheet and a new summary report sheet
5. **Produces a text report** for quick terminal/editor review

### Severity color scale

| Color | Severity | Meaning |
|-------|----------|---------|
| ![#FFFDE7](https://placehold.co/15x15/FFFDE7/FFFDE7.png) `#FFFDE7` | Low | 2 unique views |
| ![#FFF9C4](https://placehold.co/15x15/FFF9C4/FFF9C4.png) `#FFF9C4` | Moderate | 3 unique views |
| ![#FFE082](https://placehold.co/15x15/FFE082/FFE082.png) `#FFE082` | High | 4 unique views |
| ![#FFD54F](https://placehold.co/15x15/FFD54F/FFD54F.png) `#FFD54F` | Very high | 5 unique views |
| ![#F4C7C3](https://placehold.co/15x15/F4C7C3/F4C7C3.png) `#F4C7C3` | All different | Every annotator disagrees |

## Installation

```bash
git clone https://github.com/snowf1akes/icr-discrepancy-scanner.git
cd icr-discrepancy-scanner
pip install -r requirements.txt
```

## Usage

```bash
# Basic — auto-detects everything
python icr_scanner.py your_annotations.xlsx

# Target a specific sheet
python icr_scanner.py your_annotations.xlsx --sheet "Grading Progress"

# Custom output paths
python icr_scanner.py your_annotations.xlsx -o results.xlsx -r results.txt

# Manual column config (1-indexed)
python icr_scanner.py your_annotations.xlsx --header-row 1 --utterance-col 2 --annotator-cols 3,4,5,6

# List sheets in a workbook
python icr_scanner.py your_annotations.xlsx --list-sheets

# Skip text report
python icr_scanner.py your_annotations.xlsx --no-report
```

### Options

| Flag | Description |
|------|-------------|
| `--sheet`, `-s` | Sheet name to scan (default: auto-detect) |
| `--output`, `-o` | Output `.xlsx` path (default: `<input>_discrepancies.xlsx`) |
| `--report`, `-r` | Output text report path (default: `<input>_report.txt`) |
| `--header-row` | 1-indexed row containing annotator names |
| `--utterance-col` | 1-indexed column containing utterance text |
| `--annotator-cols` | Comma-separated 1-indexed annotator columns |
| `--list-sheets` | List all sheets and exit |
| `--no-report` | Skip generating the text report |
| `--version` | Show version |

## Expected spreadsheet format

The tool expects a sheet structured like this:

| Utterance | Annotator A | Annotator B | Annotator C |
|-----------|------------|------------|------------|
| I feel much better today | Self-Disclosure | Self-Disclosure | Self-Disclosure |
| Try journaling every day | Recommendation | Recommendation, Reflection | Recommendation |

- **Annotator names** in a header row (auto-detected or specified with `--header-row`)
- **Comma-separated labels** in each annotator's column (e.g. `"Recommendation, Reflection"`)
- Comparison is **order-independent**: `"A, B"` and `"B, A"` are treated as identical

The auto-detector looks for known annotation keywords (e.g. `Self-Disclosure`, `Focal Point`, `Recommendation`, `Validation`, etc.) to confirm which columns contain annotation data.

## Output

### Highlighted Excel (`_discrepancies.xlsx`)

- **Source sheet**: discrepancy rows are highlighted with graduated severity fills
- **Discrepancy Report sheet** (inserted at position 1): contains summary stats, a color legend, and a full detail table with each annotator's labels side-by-side

### Text report (`_report.txt`)

```
================================================================================
ICR DISCREPANCY REPORT
================================================================================
Sheet: Grading Progress
Annotators: Angela, Rivers, Sunny, Dowon
Total annotated rows: 852
Agreement rows: 327
Discrepancy rows: 525
Agreement rate: 38.4%

Severity breakdown:
  [#FFFDE7] Low (2 unique views): 341
  [#FFF9C4] Moderate (3 unique views): 142
  [#F4C7C3] All different: 42
...
```

## Requirements

- Python 3.10+
- openpyxl

## License

MIT
