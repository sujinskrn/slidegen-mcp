"""Tests for slidegen_mcp.core.store (isolation, undo/redo, concurrency)."""

from __future__ import annotations

import threading

import pytest
from pptx import Presentation

from slidegen_mcp.core.errors import DeckNotFoundError
from slidegen_mcp.core.store import DeckStore


def test_store_lifecycle_and_errors():
    store = DeckStore()
    with pytest.raises(DeckNotFoundError):
        store.get()

    s1 = store.register("d1", Presentation())
    s2 = store.register("d2", Presentation(), activate=False)
    assert store.get().deck_id == "d1"
    store.activate("d2")
    assert store.get().deck_id == "d2"
    assert len(store.list_sessions()) == 2

    # Undo/redo ring
    assert s1.undo() is False
    s1.snapshot()
    s1.prs.slides.add_slide(s1.prs.slide_layouts[6])
    assert len(s1.prs.slides) == 1
    assert s1.undo() is True
    assert len(s1.prs.slides) == 0
    assert s1.redo() is True
    assert len(s1.prs.slides) == 1

    assert store.close("d2") is True
    assert store.close("missing") is False
    assert s2.deck_id == "d2"


def test_concurrent_deck_mutations():
    store = DeckStore()
    errors: list[Exception] = []

    def worker(i: int) -> None:
        try:
            sess = store.register(f"conc_{i}", Presentation(), activate=False)
            with sess.lock:
                for _ in range(5):
                    sess.prs.slides.add_slide(sess.prs.slide_layouts[6])
            assert len(store.get(f"conc_{i}").prs.slides) == 5
        except Exception as exc:  # noqa: BLE001 — collect any thread failure for assertion
            errors.append(exc)

    threads = [threading.Thread(target=worker, args=(i,)) for i in range(6)]
    for t in threads:
        t.start()
    for t in threads:
        t.join()
    assert not errors
