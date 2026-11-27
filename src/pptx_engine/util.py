from __future__ import annotations

import hashlib
from pathlib import Path

from .models import Length, PropertyValue


EMU_PER_POINT = 12700


def length(value: int) -> Length:
    return Length(emu=int(value), points=round(int(value) / EMU_PER_POINT, 6))


def explicit(value, raw=None) -> PropertyValue:
    return PropertyValue(value=value, source="explicit", raw=raw)


def unknown(note: str, raw=None) -> PropertyValue:
    return PropertyValue(source="unknown", raw=raw, note=note)


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for block in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(block)
    return digest.hexdigest()


def find_presentations(input_dir: Path) -> list[Path]:
    return sorted(
        (p for p in input_dir.rglob("*") if p.is_file() and p.suffix.lower() == ".pptx"),
        key=lambda p: str(p).lower(),
    )
