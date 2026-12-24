"""Thread-safe in-memory presentation store with per-deck locking and undo/redo."""

from __future__ import annotations

import io
import threading
import time
from collections import deque
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from pptx import Presentation
from pptx.presentation import Presentation as PresentationType

from slidegen_mcp.config import get_config
from slidegen_mcp.core.atomic import atomic_save_presentation, presentation_to_bytes
from slidegen_mcp.core.colors import THEME_PRESETS
from slidegen_mcp.core.errors import DeckNotFoundError


@dataclass
class DeckSession:
    deck_id: str
    prs: PresentationType
    path: Path | None = None
    dirty: bool = True
    lock: threading.RLock = field(default_factory=threading.RLock)
    theme_colors: dict[str, str] = field(
        default_factory=lambda: dict(THEME_PRESETS["corporate_blue"])
    )
    default_font: str = "Calibri"
    created_at: float = field(default_factory=time.time)
    updated_at: float = field(default_factory=time.time)
    undo_stack: deque[bytes] = field(default_factory=lambda: deque(maxlen=20))
    redo_stack: deque[bytes] = field(default_factory=lambda: deque(maxlen=20))

    def snapshot(self) -> None:
        """Push current serialized state onto undo stack before a mutation."""
        max_len = get_config().max_undo_snapshots
        if self.undo_stack.maxlen != max_len:
            self.undo_stack = deque(self.undo_stack, maxlen=max_len)
            self.redo_stack = deque(self.redo_stack, maxlen=max_len)
        self.undo_stack.append(presentation_to_bytes(self.prs))
        self.redo_stack.clear()
        self.dirty = True
        self.updated_at = time.time()

    def undo(self) -> bool:
        if not self.undo_stack:
            return False
        self.redo_stack.append(presentation_to_bytes(self.prs))
        prev = self.undo_stack.pop()
        self.prs = Presentation(io.BytesIO(prev))
        self.dirty = True
        self.updated_at = time.time()
        return True

    def redo(self) -> bool:
        if not self.redo_stack:
            return False
        self.undo_stack.append(presentation_to_bytes(self.prs))
        nxt = self.redo_stack.pop()
        self.prs = Presentation(io.BytesIO(nxt))
        self.dirty = True
        self.updated_at = time.time()
        return True

    def save(self, path: str | Path | None = None) -> dict[str, Any]:
        target = Path(path).expanduser().resolve() if path else self.path
        if target is None:
            raise ValueError("No save path specified and presentation has never been saved.")
        result = atomic_save_presentation(self.prs, target)
        self.path = target
        self.dirty = False
        self.updated_at = time.time()
        return result

    def info(self) -> dict[str, Any]:
        return {
            "deck_id": self.deck_id,
            "path": str(self.path) if self.path else None,
            "slide_count": len(self.prs.slides),
            "width_in": round(self.prs.slide_width.inches, 4),
            "height_in": round(self.prs.slide_height.inches, 4),
            "dirty": self.dirty,
            "default_font": self.default_font,
            "undo_depth": len(self.undo_stack),
            "redo_depth": len(self.redo_stack),
            "layouts": [layout.name for layout in self.prs.slide_layouts],
        }


class DeckStore:
    """Manages multiple concurrent presentations cleanly."""

    def __init__(self) -> None:
        self._lock = threading.RLock()
        self._sessions: dict[str, DeckSession] = {}
        self._active_id: str | None = None

    def register(
        self,
        deck_id: str,
        prs: PresentationType,
        *,
        path: Path | None = None,
        theme_colors: dict[str, str] | None = None,
        default_font: str = "Calibri",
        activate: bool = True,
    ) -> DeckSession:
        with self._lock:
            session = DeckSession(
                deck_id=deck_id,
                prs=prs,
                path=path,
                dirty=path is None,
                theme_colors=dict(theme_colors or THEME_PRESETS["corporate_blue"]),
                default_font=default_font,
            )
            self._sessions[deck_id] = session
            if activate or self._active_id is None:
                self._active_id = deck_id
            return session

    def get(self, deck_id: str | None = None) -> DeckSession:
        with self._lock:
            key = deck_id or self._active_id
            if not key or key not in self._sessions:
                raise DeckNotFoundError(key or "<none>")
            return self._sessions[key]

    def activate(self, deck_id: str) -> DeckSession:
        with self._lock:
            if deck_id not in self._sessions:
                raise DeckNotFoundError(deck_id)
            self._active_id = deck_id
            return self._sessions[deck_id]

    def close(self, deck_id: str) -> bool:
        with self._lock:
            if deck_id not in self._sessions:
                return False
            del self._sessions[deck_id]
            if self._active_id == deck_id:
                self._active_id = next(iter(self._sessions), None)
            return True

    def list_sessions(self) -> list[dict[str, Any]]:
        with self._lock:
            items = []
            for did, sess in self._sessions.items():
                d = sess.info()
                d["active"] = did == self._active_id
                items.append(d)
            return items


STORE = DeckStore()
