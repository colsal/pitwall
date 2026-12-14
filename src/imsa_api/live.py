"""The live race journal written by the HH plugin, read the way the Excel add-in reads it.

Journal: <root>/<session>/journal.csv with columns seq, ts_utc, source, car, channel, value
(frozen schema). <root>/current.txt names the active journal. <root> is
%LOCALAPPDATA%/Pitwall/Journals, or config.json's "journalRoot", with PITWALL_HOME overriding
%LOCALAPPDATA%/Pitwall - the same rules as Shared/BridgePaths.cs.
"""

from __future__ import annotations

import csv
import json
import os
from dataclasses import dataclass, field
from datetime import UTC, datetime
from pathlib import Path

# Same thresholds as JournalReader.cs, so the API and the workbook agree on LIVE/STALE/OFFLINE.
STALE_AFTER_S = 10
OFFLINE_AFTER_S = 60


def pitwall_home() -> Path:
    override = os.environ.get("PITWALL_HOME")
    if override:
        return Path(override)
    local = os.environ.get("LOCALAPPDATA")
    return Path(local) / "Pitwall" if local else Path.home() / "AppData" / "Local" / "Pitwall"


def journal_root() -> Path:
    config = pitwall_home() / "config.json"
    try:
        root = json.loads(config.read_text(encoding="utf-8")).get("journalRoot")
        if isinstance(root, str) and root.strip():
            return Path(root)
    except (OSError, ValueError, AttributeError):
        pass
    return pitwall_home() / "Journals"


def active_journal(root: Path) -> Path | None:
    """The journal current.txt points at, else the newest session's journal."""
    pointer = root / "current.txt"
    try:
        named = Path(pointer.read_text(encoding="utf-8-sig").strip())
        if named.exists():
            return named
    except OSError:
        pass
    candidates = sorted(root.glob("*/journal.csv"), key=lambda p: p.stat().st_mtime, reverse=True)
    return candidates[0] if candidates else None


@dataclass
class Snapshot:
    """Latest value of every (car, channel) in one journal."""

    path: Path | None
    values: dict[str, dict[str, str]] = field(default_factory=dict)  # car -> channel -> value
    updated: dict[str, datetime] = field(default_factory=dict)  # car -> last row time
    heartbeat: datetime | None = None

    def age_s(self, now: datetime | None = None) -> float | None:
        if self.heartbeat is None:
            return None
        return ((now or datetime.now(UTC)) - self.heartbeat).total_seconds()

    def status(self, now: datetime | None = None) -> str:
        age = self.age_s(now)
        if age is None or age > OFFLINE_AFTER_S:
            return "OFFLINE"
        return "LIVE" if age <= STALE_AFTER_S else "STALE"


def _parse_ts(text: str) -> datetime | None:
    try:
        ts = datetime.fromisoformat(text.replace("Z", "+00:00"))
    except ValueError:
        return None
    return ts if ts.tzinfo else ts.replace(tzinfo=UTC)


def read_snapshot(path: Path | None) -> Snapshot:
    snap = Snapshot(path)
    if path is None or not path.exists():
        return snap
    with path.open(encoding="utf-8-sig", newline="") as fh:
        for row in csv.reader(fh):
            if len(row) < 6 or row[0] == "seq":
                continue
            _, ts, _, car, channel, value = (
                row[0],
                row[1],
                row[2],
                row[3],
                row[4],
                ",".join(row[5:]),
            )
            when = _parse_ts(ts)
            if channel == "plugin_heartbeat":
                snap.heartbeat = when or snap.heartbeat
                continue
            snap.values.setdefault(car, {})[channel] = value
            if when:
                snap.updated[car] = when
    return snap


class LiveFeed:
    """Re-reads the active journal only when it has changed (size or mtime)."""

    def __init__(self, root: Path | None = None) -> None:
        self.root = Path(root) if root else journal_root()
        self._key: tuple | None = None
        self._snap = Snapshot(None)

    def snapshot(self) -> Snapshot:
        path = active_journal(self.root)
        try:
            st = path.stat() if path else None
            key = (str(path), st.st_size, st.st_mtime_ns) if st else None
        except OSError:
            key = None
        if key != self._key:
            self._snap = read_snapshot(path)
            self._key = key
        return self._snap
