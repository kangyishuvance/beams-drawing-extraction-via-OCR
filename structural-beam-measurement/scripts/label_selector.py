"""Utilities for beam mark selection from PDF text.

This keeps the measurement pipeline flexible: it is not limited to SB1.
"""

from __future__ import annotations

from dataclasses import dataclass
from typing import Dict, Iterable, List, Set, Tuple
import re


@dataclass
class LabelSpan:
    text: str
    bbox: Tuple[float, float, float, float]
    center: Tuple[float, float]
    dir: Tuple[float, float]


DEFAULT_MARK_REGEX = re.compile(r"\b[A-Z]{1,3}\d+[A-Z]?\b")


def parse_requested_marks(prompt: str, allow: Iterable[str] | None = None) -> List[str]:
    """Extract candidate marks from a free-text prompt.

    If allow is provided, the output is intersected with that allow-list.
    Unique marks are returned in prompt order.
    """

    found = DEFAULT_MARK_REGEX.findall(prompt.upper())
    seen = set()
    out = []
    allow_set = {a.upper() for a in allow} if allow else None

    for mark in found:
        if allow_set is not None and mark not in allow_set:
            continue
        if mark not in seen:
            seen.add(mark)
            out.append(mark)

    return out


def select_labels_by_marks(page_text_dict: Dict, requested_marks: Iterable[str]) -> List[LabelSpan]:
    """Select vector-text spans whose text exactly equals one requested mark."""

    marks: Set[str] = {m.upper() for m in requested_marks}
    labels: List[LabelSpan] = []

    for block in page_text_dict.get("blocks", []):
        if block.get("type") != 0:
            continue

        for line in block.get("lines", []):
            line_dir = tuple(line.get("dir") or (1, 0))
            for span in line.get("spans", []):
                text = (span.get("text") or "").strip().upper()
                if text not in marks:
                    continue

                bbox = tuple(span.get("bbox"))
                cx = (bbox[0] + bbox[2]) / 2
                cy = (bbox[1] + bbox[3]) / 2
                labels.append(
                    LabelSpan(
                        text=text,
                        bbox=bbox,
                        center=(cx, cy),
                        dir=line_dir,
                    )
                )

    return labels
