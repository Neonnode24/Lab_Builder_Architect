#!/usr/bin/env python3
"""Generate a synthetic Word template and tiny demo PNGs (no private data)."""

from __future__ import annotations

import struct
import zlib
from pathlib import Path

from docx import Document
from docx.shared import Pt

ROOT = Path(__file__).resolve().parent
TEMPLATE = ROOT / "templates" / "demo_template.docx"
SHOTS = ROOT / "screenshots"


def write_solid_png(path: Path, width: int, height: int, rgb: tuple[int, int, int]) -> None:
    """Write a minimal valid solid-color PNG with the standard library only."""
    r, g, b = rgb
    raw = b"".join(b"\x00" + bytes([r, g, b]) * width for _ in range(height))
    compressed = zlib.compress(raw, 9)

    def chunk(tag: bytes, data: bytes) -> bytes:
        return (
            struct.pack(">I", len(data))
            + tag
            + data
            + struct.pack(">I", zlib.crc32(tag + data) & 0xFFFFFFFF)
        )

    ihdr = struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0)
    png = (
        b"\x89PNG\r\n\x1a\n"
        + chunk(b"IHDR", ihdr)
        + chunk(b"IDAT", compressed)
        + chunk(b"IEND", b"")
    )
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_bytes(png)


def make_template() -> None:
    doc = Document()
    title = doc.add_heading("Demo Template", level=1)
    for run in title.runs:
        run.font.size = Pt(16)

    doc.add_paragraph("Step 1 — Capture the first result.")
    doc.add_paragraph("[Insert screenshot showing the first query result]")

    doc.add_paragraph("Step 2 — Capture the follow-up check.")
    doc.add_paragraph("[Insert screenshot showing the second query result]")

    doc.add_paragraph("Step 3 — Short written answer.")
    doc.add_paragraph("[Write a brief explanation of what the results show]")

    TEMPLATE.parent.mkdir(parents=True, exist_ok=True)
    doc.save(TEMPLATE)


def main() -> None:
    make_template()
    write_solid_png(SHOTS / "Screenshot_demo_1.png", 640, 360, (40, 90, 140))
    write_solid_png(SHOTS / "Screenshot_demo_2.png", 640, 360, (50, 120, 90))
    print(f"Wrote {TEMPLATE}")
    print(f"Wrote demo screenshots in {SHOTS}")


if __name__ == "__main__":
    main()
