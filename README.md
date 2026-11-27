# DrawCheck (图检)

**DrawCheck reads engineering drawings and turns them into a checked IQC inspection list, ready to import into MES.**

For every new or revised part, a quality inspector used to read the drawing PDF, find each dimension to inspect, work out its tolerance, calculate the limits and type everything into the MES IQCList template. DrawCheck pre-fills that list from the drawing; the inspector reviews, adjusts and approves it.

## What it does

1. **Reads the drawing**: scanned or CAD-exported PDFs. OCR (RapidOCR) runs locally, so drawings never leave the PC.
2. **Finds the dimensions**, including vertical and diagonal ones, and ignores tables, notes, the BOM and the title block.
3. **Detects ◆ markers** (IQC key characteristics) and pre-selects those dimensions.
4. **Applies the right tolerance**, in this order:
   1. the tolerance written on the dimension (`848±0.3`, `10+2/-1`)
   2. the drawing's own rule: the harness length note (`0<L<100 → +5`…) or GB/T 1804-f/m/c/v from the notes
   3. the title-block general tolerance (X ±0.5 · X.X ±0.1 · X.XX ±0.05)

   Max and min are calculated automatically.
5. **Understands part families** (first letter of the part number):

   | Prefix | Family | Pre-selected |
   |---|---|---|
   | H | Wiring harness | all lengths, plus 导通性 (continuity) |
   | P | Part | ◆ dimensions |
   | W | Assembly (P part + ring) | ◆ dimensions of the sub-part drawing listed in the BOM |
   | F | Fastener | ◆ dimensions |

   The same value and tolerance is listed once. 电性能 (electrical performance) is added when the notes specify a hi-pot or insulation test.
6. **Review screen**: the drawing sits next to an editable table with numbered boxes. Uncertain readings are highlighted, and every other dimension found is one tick away.
7. **Export**: the Excel is written in the exact MES IQCList format, and an approval log records who approved which drawing and when.

DrawCheck prepares the list and a person approves it. Nothing goes to MES without the inspector's check.

## Setup (Windows)

```powershell
python -m venv .venv
.\.venv\Scripts\python -m pip install -r requirements.txt
```

## Use

| | |
|---|---|
| **Review screen** | double-click `Start review screen.bat`, then open http://127.0.0.1:5050 |
| **Batch, no review** | drop PDFs on `Run - drop PDF here.bat` |
| **Compare with existing MES files** | put PDFs in `Input pdf/` and inspector Excel files in `Excel Data/`, then run `python tool/compare.py`; the report goes to `Output/comparison.xlsx` |

Folders (not in git; they hold company data):

```
Input pdf/    drawing PDFs
Excel Data/   existing MES IQCList exports (used for IPQCId and comparison)
Output/       generated Excel, review images, approval_log.csv, cache
```

## Rules

Per-family settings live in [`tool/rules.json`](tool/rules.json): default item name, measuring tool (by part size), what to pre-select, harness length bands and extra check rows.

## Development

```powershell
.\.venv\Scripts\python -m pip install -r requirements-dev.txt
.\.venv\Scripts\python -m pytest
```

The tests use only made-up values and a synthetic drawing generated during the test. Real drawings and MES exports must never be committed (see `.gitignore`).
