---
name: structural-beam-measurement
description: Use when measuring structural beam marks such as B1, B2, SB1, SB2, or LB15 from structural drawing PDFs, including PDFs without extractable text, producing annotated beam measurements, gap-adjusted lengths, and Excel takeoff rows using the approved annotation style.
---

# Structural Beam Measurement

Use this skill when the task is to measure beam mark or marks from a structural drawing PDF.

This skill is not tied to one sample drawing. The input PDF is always supplied at run time by the user. "v8" refers to the approved annotation style: box the mark text, draw a leader to the matched long-I marker, and place a double-arrow on the long stroke.

## Fast Path

Use `scripts/run_beam_measurement.py` first for production-style runs. It packages the tested workflow and avoids repeated probing.

Example:

```powershell
python -B .codex\skills\structural-beam-measurement\scripts\run_beam_measurement.py "C:\path\to\drawing.pdf" --out-dir "C:\path\to\output" --marks B1 B2
```

If the user does not supply marks, the script must infer beam marks from vector PDF text first using the default `SB*/B*/LB*` pattern. Use OCR only when the page has no usable vector text or when requested marks are still missing after vector selection.

## Inputs

- `pdf_path`: user-supplied structural drawing PDF
- `requested_marks`: explicit beam marks from the user, such as `B1`, `B2`, `SB1`, `SB2`, or `LB15`
- Optional free-text prompt if marks need to be parsed from natural language

## Outputs

- Annotated PDF using the approved v8 style
- Excel takeoff table with one row per label instance
- Point-to-point length, start/end gaps, adjusted length, confidence, and notes

## Core Workflow

1. Confirm the requested beam marks when provided.
2. Check whether `page.get_text("words")` or `page.get_text("dict")` has usable text before using OCR.
3. Run `scripts/run_beam_measurement.py` with `--marks` for explicit marks, or without `--marks` to infer `SB*/B*/LB*` marks from vector text.
4. Check the generated `run_summary.json`, annotated PDF, and Excel takeoff.
5. Visually inspect a preview before delivery. If obvious repeated labels such as vertical `SB1` are not boxed/demarcated, do not deliver the run; fix label selection and rerun.
6. Treat OCR-inferred marks, low-confidence rows, table/schedule proximity, and uncalibrated lengths as review items.

## Manual Workflow

Use this only when the fast-path script needs adjustment:

1. Select vector text spans whose text exactly matches the requested marks.
2. If no marks are supplied, infer vector text spans matching common beam patterns, including `B1`, `B2`, `SB1`, `SB1A`, `SB2`, `SB6`, and `LB15`. Do not rely on OCR first because rotated `SB1` is often misread as `S1`.
3. Preserve text direction from `page.get_text("dict")`, especially vertical or rotated labels with line direction like `(0, -1)` or `(-1, 0)`.
4. If the PDF has no extractable text, use RapidOCR fallback.
5. Exclude labels that fall inside schedule or table regions where practical.
6. For each label instance, identify the matching long-I beam marker.
7. Measure only the long main stroke point-to-point.
8. Compute start and end gaps using the outside-only gap rule.
9. Number labels per mark, such as `B1-1`, `B1-2`, `B2-1`.
10. Export the annotated PDF and Excel takeoff.

## Label Selection

Use `scripts/label_selector.py` for:

- Parsing marks from a free-text prompt when needed
- Selecting label spans from `page.get_text("dict")`

Prefer exact matching against `requested_marks`. Do not hard-code `SB1`, but make sure inferred mark patterns include `SB` and `LB` prefixes, not only plain `B`.

If `page.get_text("words")` returns no words, do not spend time trying more vector-text extraction. Use the RapidOCR fallback in `scripts/run_beam_measurement.py`.

For PDFs with vector text:

- Use vector spans first, including rotated/vertical labels.
- Exclude slab labels such as `S1`; do not reinterpret OCR `S1` as `SB1` unless vector text confirms it or the geometry is manually reviewed.
- Exclude steel member schedules, beam schedules, legends, and tabular mark lists before matching markers. Use nearby text such as `SCHEDULE`, `MARK`, `GRADE`, `REMARKS`, or table blocks to identify these regions.
- After annotation, inspect a preview at the plan area. Repeated beam labels visible in the drawing should be boxed and connected to their beam marker.

## Beam Marker Rules

For each label instance:

- Match the beam marker line that runs parallel to the label's intended direction.
- Use bounding-box aspect as a fallback when PDF direction metadata is unreliable.
- Prefer long-I markers: long main line with perpendicular end lines.
- Measure only the long main line, not the perpendicular end caps.

## Gap Logic

Use `scripts/gap_logic.py`.

Gap A and Gap B are measured from each end of the long stroke outward to the nearest perpendicular end line crossing the marker axis.

Use the outside-only rule to avoid false zero gaps:

- Start side: `t < -outside_tol`
- End side: `t > L + outside_tol`

If no qualifying outside perpendicular line exists, set that side's gap to `0` and add a review note.

## Dependencies

The current workspace already has the required packages:

- PyMuPDF as `fitz`
- `rapidocr_onnxruntime`
- `openpyxl`
- PIL/OpenCV support packages

Use `python -B` when running scripts to avoid writing `__pycache__` folders inside the skill directory.

## Excel Row Fields

Prefer these fields:

- Drawing file
- Sheet number
- Page number
- Requested mark
- Instance ID
- Label bbox
- Marker start
- Marker end
- Point-to-point length
- Gap A
- Gap B
- Adjusted length
- Scale or units
- Confidence
- Notes

## Review Flags

Flag the result for human review when:

- Multiple possible markers match one label
- No clear long-I marker is found
- The label is near a schedule/table region
- A label was excluded from a schedule/table region
- OCR was used even though vector text existed on the page
- Direction metadata conflicts with the detected marker
- Gap A or Gap B has no outside perpendicular hit
- Scale is unknown or inferred

## Related Project Folders

- Put raw PDFs in `02_source_documents/pdf_drawings_raw`
- Put locked or flattened test PDFs in `02_source_documents/locked_or_flattened_pdfs`
- Put ground truth measurements in `03_dataset/ground_truth_takeoffs`
- Put run outputs in `06_experiments/runs`
- Put final evaluated results in `07_evaluation/automated_results`

For the trimmed project structure, put trial checks in `06_experiments` and usable generated outputs in `07_evaluation`.
