"""Speichern/Laden von Spielstaenden als JSON (analog LabDoku)."""

from __future__ import annotations

import json
import os

from .models import Spielstand


def speichern(stand: Spielstand, pfad: str) -> None:
    with open(pfad, "w", encoding="utf-8") as f:
        json.dump(stand.to_dict(), f, ensure_ascii=False, indent=2)


def laden(pfad: str) -> Spielstand:
    with open(pfad, "r", encoding="utf-8") as f:
        d = json.load(f)
    return Spielstand.from_dict(d)


def existiert(pfad: str) -> bool:
    return os.path.exists(pfad)
