"""Gap computation for long-I beam markers.

Gap A/B is measured from the end of the long stroke outward to the nearest
perpendicular end-line that crosses the marker axis.

To avoid false zeros when a perpendicular intersects exactly at the stroke end,
use the outside-only rule.
"""

from __future__ import annotations

from dataclasses import dataclass
from typing import List, Tuple
import math

Point = Tuple[float, float]
Seg = Tuple[float, float, float, float]


@dataclass
class PerpHit:
    t: float
    seg: Seg
    inter: Point


@dataclass
class MarkerAxis:
    s0: Point
    s1: Point

    @property
    def vhat(self) -> Point:
        dx = self.s1[0] - self.s0[0]
        dy = self.s1[1] - self.s0[1]
        length = math.hypot(dx, dy)
        if length == 0:
            return (0.0, 0.0)
        return (dx / length, dy / length)

    @property
    def L(self) -> float:
        return math.hypot(self.s1[0] - self.s0[0], self.s1[1] - self.s0[1])


def compute_gaps_outside_only(
    axis: MarkerAxis,
    hits: List[PerpHit],
    outside_tol: float = 0.5,
    max_gap: float = 80.0,
) -> Tuple[float, float, str]:
    """Return gap A, gap B, and notes in axis units."""

    length = axis.L
    notes = []

    left = [h for h in hits if h.t < -outside_tol and abs(h.t) <= max_gap]
    if left:
        gap_a = -max(left, key=lambda h: h.t).t
    else:
        gap_a = 0.0
        notes.append("No outside perpendicular on start side")

    right = [h for h in hits if h.t > length + outside_tol and abs(h.t - length) <= max_gap]
    if right:
        gap_b = min(right, key=lambda h: h.t).t - length
    else:
        gap_b = 0.0
        notes.append("No outside perpendicular on end side")

    return gap_a, gap_b, "; ".join(notes)
