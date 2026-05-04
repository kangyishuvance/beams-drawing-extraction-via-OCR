# Beams Drawing Extraction via OCR

Reusable Codex skill and Python runner for extracting structural beam labels from PDF drawings, annotating matched beam markers, and exporting an Excel/CSV takeoff.

## What This Does

- Detects beam labels such as `B1`, `SB1`, `SB1A`, `SB2`, and `LB15`.
- Uses vector PDF text first when available.
- Falls back to OCR only when the drawing has no usable text layer.
- Handles rotated and vertical beam labels.
- Excludes schedule/table regions before marker matching.
- Annotates the PDF by boxing the label, drawing a leader, and marking the matched long-I beam line.
- Exports CSV, XLSX, preview PNG, and `run_summary.json`.

## Usage

```powershell
python -B structural-beam-measurement\scripts\run_beam_measurement.py "C:\path\to\drawing.pdf" --out-dir "C:\path\to\output"
```

With explicit marks:

```powershell
python -B structural-beam-measurement\scripts\run_beam_measurement.py "C:\path\to\drawing.pdf" --out-dir "C:\path\to\output" --marks SB1 SB1A LB15
```

## Notes

Lengths are reported in PDF drawing units unless separate scale calibration is performed. Low-confidence matches, OCR-derived labels, table/schedule proximity, and missing gap endpoints should be reviewed manually.
