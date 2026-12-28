"""Render the editable SVG into PNG and a Windows multi-resolution ICO.

Run with the project's Python environment. Uses PyMuPDF and the standard library;
the ICO embeds PNG images to preserve alpha transparency at every size.
"""

from pathlib import Path
import struct

import pymupdf


ROOT = Path(__file__).resolve().parents[1]
ASSETS = ROOT / "ui" / "assets"
SIZES = (16, 20, 24, 32, 40, 48, 64, 128, 256)


def render_png(svg: bytes, size: int) -> bytes:
    with pymupdf.open(stream=svg, filetype="svg") as document:
        page = document[0]
        pixmap = page.get_pixmap(
            matrix=pymupdf.Matrix(size / page.rect.width, size / page.rect.height),
            alpha=True,
        )
        if (pixmap.width, pixmap.height) != (size, size):
            raise ValueError(f"Unexpected icon size: {pixmap.width}x{pixmap.height}")
        return pixmap.tobytes("png")


def main() -> None:
    svg = (ASSETS / "sheetpdf.svg").read_bytes()
    (ASSETS / "sheetpdf.png").write_bytes(render_png(svg, 512))
    images = [render_png(svg, size) for size in SIZES]
    header = struct.pack("<HHH", 0, 1, len(images))
    offset = len(header) + 16 * len(images)
    entries = []
    for size, image in zip(SIZES, images):
        encoded_size = 0 if size == 256 else size
        entries.append(struct.pack("<BBBBHHII", encoded_size, encoded_size, 0, 0,
                                   1, 32, len(image), offset))
        offset += len(image)
    ico = header + b"".join(entries) + b"".join(images)
    (ASSETS / "sheetpdf.ico").write_bytes(ico)

    # Verify every directory entry addresses a PNG of its declared resolution.
    for index, expected in enumerate(SIZES):
        entry = struct.unpack_from("<BBBBHHII", ico, 6 + index * 16)
        width, height = entry[0] or 256, entry[1] or 256
        length, image_offset = entry[-2:]
        png = ico[image_offset:image_offset + length]
        assert png[:8] == b"\x89PNG\r\n\x1a\n"
        assert struct.unpack_from(">II", png, 16) == (expected, expected)
        assert (width, height) == (expected, expected)
    print(f"Created and verified {len(SIZES)} ICO sizes: {', '.join(map(str, SIZES))}")
    print(f"PNG preview: {ASSETS / 'sheetpdf.png'}")


if __name__ == "__main__":
    main()
