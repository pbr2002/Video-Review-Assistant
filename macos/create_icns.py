#!/usr/bin/env python3
"""Create a PNG-backed macOS icon from the project's iconset."""

from pathlib import Path
import struct

ROOT = Path(__file__).resolve().parents[1]
ICONSET = ROOT / "assets" / "video_review.iconset"
OUTPUT = ROOT / "assets" / "VideoReviewAssistant.icns"

CHUNKS = (
    ("icp4", "icon_16x16.png"),
    ("icp5", "icon_32x32.png"),
    ("icp6", "icon_32x32@2x.png"),
    ("ic07", "icon_128x128.png"),
    ("ic08", "icon_256x256.png"),
    ("ic09", "icon_512x512.png"),
    ("ic10", "icon_512x512@2x.png"),
)

chunks = []
for kind, filename in CHUNKS:
    image = (ICONSET / filename).read_bytes()
    chunks.append(kind.encode("ascii") + struct.pack(">I", len(image) + 8) + image)

body = b"".join(chunks)
OUTPUT.write_bytes(b"icns" + struct.pack(">I", len(body) + 8) + body)
print(OUTPUT)
