"""Run structural beam mark measurement on a PDF.

This script packages the workflow proven during project testing:

- use vector text labels when available
- fall back to RapidOCR when the PDF has no text layer
- infer B* marks when explicit marks are not supplied
- annotate matched labels and candidate beam marker lines
- export CSV, XLSX, preview PNG, and a JSON run summary

Lengths are reported in PDF drawing units unless the caller performs separate
scale calibration.
"""

from __future__ import annotations

import argparse
import csv
import importlib.util
import json
import math
import re
import sys
from collections import defaultdict
from datetime import datetime
from pathlib import Path
from typing import Any

import fitz
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill


SCRIPT_DIR = Path(__file__).resolve().parent


def load_sibling(name: str):
    spec = importlib.util.spec_from_file_location(name, SCRIPT_DIR / f"{name}.py")
    module = importlib.util.module_from_spec(spec)
    sys.modules[name] = module
    spec.loader.exec_module(module)
    return module


gap_logic = load_sibling("gap_logic")
label_selector = load_sibling("label_selector")


def dist_point_to_segment(px: float, py: float, seg: dict[str, float]) -> tuple[float, float]:
    dx = seg["x1"] - seg["x0"]
    dy = seg["y1"] - seg["y0"]
    l2 = dx * dx + dy * dy
    if l2 == 0:
        return math.hypot(px - seg["x0"], py - seg["y0"]), 0.0
    t = max(0.0, min(1.0, ((px - seg["x0"]) * dx + (py - seg["y0"]) * dy) / l2))
    qx = seg["x0"] + t * dx
    qy = seg["y0"] + t * dy
    return math.hypot(px - qx, py - qy), t


def seg_length(seg: dict[str, float]) -> float:
    return math.hypot(seg["x1"] - seg["x0"], seg["y1"] - seg["y0"])


def orientation(seg: dict[str, float]) -> str:
    dx = abs(seg["x1"] - seg["x0"])
    dy = abs(seg["y1"] - seg["y0"])
    if dx >= dy * 4:
        return "H"
    if dy >= dx * 4:
        return "V"
    return "D"


def get_segments(page: fitz.Page) -> list[dict[str, float]]:
    segs = []
    for drawing in page.get_drawings():
        for item in drawing.get("items", []):
            if not item or item[0] != "l":
                continue
            p0, p1 = item[1], item[2]
            seg = {"x0": float(p0.x), "y0": float(p0.y), "x1": float(p1.x), "y1": float(p1.y)}
            seg["length"] = seg_length(seg)
            seg["orient"] = orientation(seg)
            if seg["length"] >= 15 and seg["orient"] in ("H", "V"):
                segs.append(seg)
    return segs


def choose_marker(
    label: dict[str, Any],
    segs: list[dict[str, float]],
    search_radius: float,
) -> tuple[tuple[float, float, float, dict[str, float]] | None, str]:
    candidates = []
    for seg in segs:
        if seg["length"] < 25 or seg["length"] > 700:
            continue
        distance, t = dist_point_to_segment(label["cx"], label["cy"], seg)
        if distance > search_radius:
            continue
        score = distance + (0 if 45 <= seg["length"] <= 350 else 12) + (8 if t < 0.02 or t > 0.98 else 0)
        candidates.append((score, distance, t, seg))

    candidates.sort(key=lambda item: item[0])
    if not candidates:
        return None, "No candidate long-I marker within search radius"

    best = candidates[0]
    near = [c for c in candidates if c[1] <= max(12, best[1] + 5)]
    if len(near) > 1:
        return best, f"Multiple possible markers near label ({len(near)} candidates)"
    return best, ""


def line_t_for_axis(axis: Any, px: float, py: float) -> float:
    vx, vy = axis.vhat
    return (px - axis.s0[0]) * vx + (py - axis.s0[1]) * vy


def perp_hits_for_axis(axis: Any, segs: list[dict[str, float]], orient: str) -> list[Any]:
    hits = []
    length = axis.L
    for seg in segs:
        if orient == "H":
            if seg["orient"] != "V":
                continue
            y_min, y_max = sorted((seg["y0"], seg["y1"]))
            if not (y_min - 4 <= axis.s0[1] <= y_max + 4):
                continue
            x = (seg["x0"] + seg["x1"]) / 2
            t = line_t_for_axis(axis, x, axis.s0[1])
            inter = (x, axis.s0[1])
        else:
            if seg["orient"] != "H":
                continue
            x_min, x_max = sorted((seg["x0"], seg["x1"]))
            if not (x_min - 4 <= axis.s0[0] <= x_max + 4):
                continue
            y = (seg["y0"] + seg["y1"]) / 2
            t = line_t_for_axis(axis, axis.s0[0], y)
            inter = (axis.s0[0], y)

        if -120 <= t <= length + 120:
            hits.append(gap_logic.PerpHit(t=t, seg=(seg["x0"], seg["y0"], seg["x1"], seg["y1"]), inter=inter))
    return hits


def block_text(block: dict[str, Any]) -> str:
    parts = []
    for line in block.get("lines", []):
        for span in line.get("spans", []):
            parts.append(str(span.get("text") or ""))
    return " ".join(parts).upper()


def rect_contains_point(rect: tuple[float, float, float, float], x: float, y: float) -> bool:
    return rect[0] <= x <= rect[2] and rect[1] <= y <= rect[3]


def schedule_table_regions(page_text_dict: dict[str, Any]) -> list[tuple[float, float, float, float]]:
    regions = []
    schedule_words = ("SCHEDULE", "MARK", "GRADE", "REMARKS")
    for block in page_text_dict.get("blocks", []):
        if block.get("type") != 0:
            continue
        text = block_text(block)
        if "SCHEDULE" not in text and not all(word in text for word in ("MARK", "GRADE")):
            continue
        bbox = block.get("bbox")
        if not bbox:
            continue
        x0, y0, x1, y1 = [float(v) for v in bbox]
        pad = 30
        regions.append((x0 - pad, y0 - pad, x1 + pad, y1 + pad))

    return regions


def vector_labels(page: fitz.Page, requested_marks: list[str], infer_regex: re.Pattern[str]) -> list[dict[str, Any]]:
    labels = []
    page_text = page.get_text("dict")
    table_regions = schedule_table_regions(page_text)

    if requested_marks:
        for item in label_selector.select_labels_by_marks(page_text, requested_marks):
            if any(rect_contains_point(region, item.center[0], item.center[1]) for region in table_regions):
                continue
            labels.append(
                {
                    "mark": item.text,
                    "ocr_text": "",
                    "ocr_confidence": "",
                    "bbox": item.bbox,
                    "cx": item.center[0],
                    "cy": item.center[1],
                    "source": "vector_text",
                    "dir": item.dir,
                }
            )
        return labels

    seen = set()
    for block in page_text.get("blocks", []):
        if block.get("type") != 0:
            continue
        for line in block.get("lines", []):
            line_dir = tuple(line.get("dir") or (1, 0))
            for span in line.get("spans", []):
                mark = str(span.get("text") or "").strip().upper().replace(" ", "")
                if not infer_regex.fullmatch(mark):
                    continue
                bbox = tuple(float(v) for v in span.get("bbox"))
                cx = (bbox[0] + bbox[2]) / 2
                cy = (bbox[1] + bbox[3]) / 2
                if any(rect_contains_point(region, cx, cy) for region in table_regions):
                    continue
                key = (mark, tuple(round(v, 1) for v in bbox))
                if key in seen:
                    continue
                seen.add(key)
                labels.append(
                    {
                        "mark": mark,
                        "ocr_text": "",
                        "ocr_confidence": "",
                        "bbox": bbox,
                        "cx": cx,
                        "cy": cy,
                        "source": "vector_text",
                        "dir": line_dir,
                    }
                )
    return labels


def ocr_labels(
    page: fitz.Page,
    image_path: Path,
    requested_marks: list[str],
    infer_regex: re.Pattern[str],
    zoom: float,
    min_conf: float,
) -> list[dict[str, Any]]:
    from rapidocr_onnxruntime import RapidOCR

    pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
    pix.save(image_path)
    result, _elapsed = RapidOCR()(str(image_path))
    labels = []
    requested = {m.upper() for m in requested_marks}
    for box, text, conf in result or []:
        mark = str(text).strip().upper().replace(" ", "")
        try:
            confidence = float(conf)
        except Exception:
            confidence = 0.0
        if confidence < min_conf:
            continue
        if requested:
            if mark not in requested:
                continue
        elif not infer_regex.fullmatch(mark):
            continue

        xs = [pt[0] / zoom for pt in box]
        ys = [pt[1] / zoom for pt in box]
        labels.append(
            {
                "mark": mark,
                "ocr_text": text,
                "ocr_confidence": confidence,
                "bbox": (min(xs), min(ys), max(xs), max(ys)),
                "cx": sum(xs) / 4,
                "cy": sum(ys) / 4,
                "source": "ocr",
            }
        )
    return labels


def annotate_marker(page: fitz.Page, label: dict[str, Any], marker: dict[str, float], instance_id: str) -> None:
    x0, y0, x1, y1 = label["bbox"]
    page.draw_rect(fitz.Rect(x0, y0, x1, y1), color=(1, 0, 0), width=1.2)
    mx0, my0, mx1, my1 = marker["x0"], marker["y0"], marker["x1"], marker["y1"]
    page.draw_line(fitz.Point(label["cx"], label["cy"]), fitz.Point((mx0 + mx1) / 2, (my0 + my1) / 2), color=(0, 0, 1), width=0.8)
    page.draw_line(fitz.Point(mx0, my0), fitz.Point(mx1, my1), color=(1, 0, 0), width=1.5)

    if marker["orient"] == "H":
        points = [
            ((mx0 + 5, my0 - 3), (mx0, my0)),
            ((mx0 + 5, my0 + 3), (mx0, my0)),
            ((mx1 - 5, my1 - 3), (mx1, my1)),
            ((mx1 - 5, my1 + 3), (mx1, my1)),
        ]
    else:
        points = [
            ((mx0 - 3, my0 + 5), (mx0, my0)),
            ((mx0 + 3, my0 + 5), (mx0, my0)),
            ((mx1 - 3, my1 - 5), (mx1, my1)),
            ((mx1 + 3, my1 - 5), (mx1, my1)),
        ]
    for start, end in points:
        page.draw_line(fitz.Point(*start), fitz.Point(*end), color=(1, 0, 0), width=1)
    page.insert_text(fitz.Point(x1 + 2, y0), instance_id, fontsize=5, color=(1, 0, 0))


def write_xlsx(path: Path, rows: list[dict[str, Any]], summary: dict[str, Any]) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "beam_takeoff"
    headers = list(rows[0].keys()) if rows else ["message"]
    ws.append(headers)
    for row in rows:
        ws.append([row.get(h, "") for h in headers])
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="4F81BD")
        cell.alignment = Alignment(wrap_text=True)
    ws.freeze_panes = "A2"
    for col in ws.columns:
        width = max(len(str(cell.value)) if cell.value is not None else 0 for cell in col)
        ws.column_dimensions[col[0].column_letter].width = min(max(width + 2, 10), 55)

    summary_ws = wb.create_sheet("summary")
    for key, value in summary.items():
        summary_ws.append([key, json.dumps(value) if isinstance(value, (dict, list)) else value])
    wb.save(path)


def main() -> int:
    parser = argparse.ArgumentParser(description="Measure structural beam marks from a PDF.")
    parser.add_argument("pdf", help="Input structural drawing PDF")
    parser.add_argument("--out-dir", default="", help="Output directory")
    parser.add_argument("--marks", nargs="*", default=[], help="Explicit marks to measure, e.g. B1 B2 SB1")
    parser.add_argument("--infer-regex", default=r"(?:S?B|LB)\d+[A-Z]?", help="Regex used when marks are not supplied")
    parser.add_argument("--zoom", type=float, default=1.5, help="OCR render zoom")
    parser.add_argument("--min-conf", type=float, default=0.5, help="Minimum OCR confidence")
    parser.add_argument("--search-radius", type=float, default=45.0, help="Marker search radius in PDF units")
    args = parser.parse_args()

    pdf_path = Path(args.pdf)
    out_dir = Path(args.out_dir) if args.out_dir else Path.cwd() / "beam_measurement_output" / pdf_path.stem
    out_dir.mkdir(parents=True, exist_ok=True)

    requested_marks = [m.upper() for m in args.marks]
    infer_regex = re.compile(args.infer_regex)
    doc = fitz.open(pdf_path)
    annot_doc = fitz.open(pdf_path)
    counters: defaultdict[str, int] = defaultdict(int)
    rows = []
    used_ocr = False

    for page_index, page in enumerate(doc):
        labels = vector_labels(page, requested_marks, infer_regex)
        if not labels:
            used_ocr = True
            labels = ocr_labels(page, out_dir / f"page_{page_index + 1}_ocr_render.png", requested_marks, infer_regex, args.zoom, args.min_conf)

        segs = get_segments(page)
        annot_page = annot_doc[page_index]
        for label in labels:
            counters[label["mark"]] += 1
            instance_id = f"{label['mark']}-{counters[label['mark']]}"
            notes = []
            if label["source"] == "ocr":
                notes.append("Mark inferred by OCR")
            if not requested_marks:
                notes.append("No explicit requested marks supplied; using inferred regex")
            notes.append("Scale/units not calibrated; lengths are PDF drawing units")

            best, marker_note = choose_marker(label, segs, args.search_radius)
            if marker_note:
                notes.append(marker_note)

            marker = None
            point_length = gap_a = gap_b = adjusted = ""
            confidence = "low"
            if best:
                _score, distance, _t, marker = best
                axis = gap_logic.MarkerAxis((marker["x0"], marker["y0"]), (marker["x1"], marker["y1"]))
                hits = perp_hits_for_axis(axis, segs, marker["orient"])
                gap_a, gap_b, gap_note = gap_logic.compute_gaps_outside_only(axis, hits, outside_tol=0.5, max_gap=120.0)
                point_length = marker["length"]
                adjusted = point_length + gap_a + gap_b
                if gap_note:
                    notes.append(gap_note)
                if distance <= 10 and label["source"] == "vector_text":
                    confidence = "medium"
                elif distance <= 10 and float(label.get("ocr_confidence") or 0) >= 0.65:
                    confidence = "medium"
                if distance <= 6 and not marker_note and not gap_note:
                    confidence = "high"
                annotate_marker(annot_page, label, marker, instance_id)
            else:
                x0, y0, x1, y1 = label["bbox"]
                annot_page.draw_rect(fitz.Rect(x0, y0, x1, y1), color=(1, 0.5, 0), width=1.2)

            rows.append(
                {
                    "drawing_file": pdf_path.name,
                    "page_number": page_index + 1,
                    "requested_mark": ", ".join(requested_marks) if requested_marks else f"inferred:{args.infer_regex}",
                    "beam_mark": label["mark"],
                    "instance_id": instance_id,
                    "label_source": label["source"],
                    "label_bbox": ",".join(f"{v:.2f}" for v in label["bbox"]),
                    "label_center_x": round(label["cx"], 3),
                    "label_center_y": round(label["cy"], 3),
                    "ocr_confidence": round(float(label.get("ocr_confidence") or 0), 3) if label["source"] == "ocr" else "",
                    "marker_start_x": round(marker["x0"], 3) if marker else "",
                    "marker_start_y": round(marker["y0"], 3) if marker else "",
                    "marker_end_x": round(marker["x1"], 3) if marker else "",
                    "marker_end_y": round(marker["y1"], 3) if marker else "",
                    "marker_orientation": marker["orient"] if marker else "",
                    "point_to_point_length_pdf_units": round(point_length, 3) if point_length != "" else "",
                    "gap_a_pdf_units": round(gap_a, 3) if gap_a != "" else "",
                    "gap_b_pdf_units": round(gap_b, 3) if gap_b != "" else "",
                    "adjusted_length_pdf_units": round(adjusted, 3) if adjusted != "" else "",
                    "scale_or_units": "PDF drawing units; scale not calibrated",
                    "confidence": confidence,
                    "review_flag": "YES" if confidence != "high" else "NO",
                    "notes": "; ".join(notes),
                }
            )

    annotated_pdf = out_dir / f"{pdf_path.stem}_annotated_beam_measurement.pdf"
    annot_doc.save(annotated_pdf, garbage=4, deflate=True)
    annot_doc.close()

    csv_path = out_dir / f"{pdf_path.stem}_beam_takeoff.csv"
    if rows:
        with csv_path.open("w", newline="", encoding="utf-8") as f:
            writer = csv.DictWriter(f, fieldnames=list(rows[0].keys()))
            writer.writeheader()
            writer.writerows(rows)

    summary = {
        "checked_at": datetime.now().isoformat(timespec="seconds"),
        "input_pdf": str(pdf_path),
        "total_rows": len(rows),
        "counts_by_mark": dict(sorted(counters.items())),
        "used_ocr": used_ocr,
        "limitations": [
            "Lengths are PDF drawing units unless scale calibration is performed.",
            "OCR-inferred marks and heuristic marker matches require review.",
        ],
    }
    xlsx_path = out_dir / f"{pdf_path.stem}_beam_takeoff.xlsx"
    write_xlsx(xlsx_path, rows, summary)

    preview = out_dir / f"{pdf_path.stem}_annotated_preview.png"
    preview_doc = fitz.open(annotated_pdf)
    preview_doc[0].get_pixmap(matrix=fitz.Matrix(0.5, 0.5), alpha=False).save(preview)

    summary.update(
        {
            "output_dir": str(out_dir),
            "annotated_pdf": str(annotated_pdf),
            "xlsx_takeoff": str(xlsx_path),
            "csv_takeoff": str(csv_path),
            "preview_png": str(preview),
        }
    )
    summary_path = out_dir / "run_summary.json"
    summary_path.write_text(json.dumps(summary, indent=2), encoding="utf-8")
    print(json.dumps(summary, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
