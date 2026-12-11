"""AF Tuner history queries for use on a worker, independent of Qt and hardware."""

from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Sequence

from rapidpy_common.af_history import AfHistory, FiringTrace


TREND_METRICS = (
    "commanded_peak_mT",
    "measured_peak_v",
    "drive_peak_v",
    "estimated_peak_mT",
    "gaussmeter_peak_mT",
    "readback_drive_ratio",
)


@dataclass(frozen=True)
class FiringPage:
    firings: tuple[dict, ...]
    next_before: tuple[str, str] | None


@dataclass(frozen=True)
class TrendPoint:
    utc: datetime
    value: float
    metadata: dict


class FiringHistory:
    """Browse the shared station archive with the same filters across views."""

    def __init__(self, root: str | Path | None = None):
        self._archive = AfHistory(root)

    def list_page(self, *, page_size: int = 100, before: tuple[str, str] | None = None, **filters) -> FiringPage:
        """Return newest-first metadata and a cursor for the next older page."""
        if page_size < 1:
            raise ValueError("History page size must be positive.")
        firings = self._archive.list_firings(limit=page_size + 1, before=before, **filters)
        rows = tuple(firings[:page_size])
        next_before = (rows[-1]["utc"], rows[-1]["id"]) if len(firings) > page_size else None
        return FiringPage(rows, next_before)

    def load_firing(self, firing_id: str, *, full_resolution: bool = False) -> FiringTrace:
        """Read both trace previews or explicitly load the stored raw samples."""
        if full_resolution:
            return self._archive.load_waveform(firing_id)
        return self._archive.load_preview(firing_id)

    def compare(self, firing_ids: Sequence[str]) -> list[FiringTrace]:
        """Load comparison traces in selection order using stored previews."""
        return self._archive.compare(firing_ids)

    def trend(self, metric: str, *, limit: int = 500, **filters) -> list[TrendPoint]:
        """Return the most recent numeric observations in chronological order."""
        if metric not in TREND_METRICS:
            raise ValueError(f"Unknown AF history trend metric: {metric}")
        rows = self._archive.list_firings(with_metric=metric, limit=limit, **filters)
        return [TrendPoint(datetime.fromisoformat(row["utc"]), row[metric], row) for row in reversed(rows)]

    def export_csv(self, firing_id: str, destination: str | Path) -> None:
        """Write a new CSV with the firing metadata and lossless samples."""
        self._archive.export_csv(firing_id, destination)
