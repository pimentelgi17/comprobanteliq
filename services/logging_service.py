from __future__ import annotations

from typing import Any

from .common import dt_to_iso, utcnow
from .storage import load_events, save_events


def log_event(event_type: str, *, level: str = "info", message: str = "", metadata: dict[str, Any] | None = None) -> dict:
    item = {
        "at": dt_to_iso(utcnow()),
        "event_type": event_type,
        "level": level,
        "message": message,
        "metadata": metadata or {},
    }
    items = load_events()
    items.append(item)
    save_events(items)
    return item
