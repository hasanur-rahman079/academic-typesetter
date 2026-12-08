#!/usr/bin/env python3
"""
Utility helpers for PDF/X-4-compliant scholarly publishing assets in DesignCraft:
  - hex_to_cmyk: converts brand hex colors (#RRGGBB) to accurate print CMYK dicts
  - ensure_srgb_icc: attaches macOS sRGB ICC profile to RGB PNG/JPEG images so PDF/X-4 passes
  - rasterize_svg: converts RGB SVGs (e.g. Crossmark, CC BY) to crisp 600 DPI sRGB PNGs via designcraft-cli
"""
import argparse
import json
import os
import re
import shutil
import subprocess
import tempfile

CLI = os.environ.get(
    "DESIGNCRAFT_CLI",
    "/Applications/DesignCraft.app/Contents/MacOS/designcraft-cli",
)
SRGB_ICC = "/System/Library/ColorSync/Profiles/sRGB Profile.icc"


def hex_to_cmyk(hex_color: str) -> dict:
    """Convert #RRGGBB hex string to {c, m, y, k} (0..100 integers)."""
    h = hex_color.lstrip("#").strip()
    if len(h) != 6:
        raise ValueError(f"Expected 6-char hex color, got: {hex_color!r}")
    r, g, b = (int(h[i : i + 2], 16) / 255.0 for i in (0, 2, 4))
    k = 1.0 - max(r, g, b)
    if k >= 0.9999:
        return {"c": 0, "m": 0, "y": 0, "k": 100}
    c = (1.0 - r - k) / (1.0 - k)
    m = (1.0 - g - k) / (1.0 - k)
    y = (1.0 - b - k) / (1.0 - k)
    return {
        "c": round(c * 100),
        "m": round(m * 100),
        "y": round(y * 100),
        "k": round(k * 100),
    }


def ensure_srgb_icc(src_path: str, dst_path: str) -> str:
    """Copy raster image to dst_path and embed macOS sRGB ICC profile for PDF/X-4."""
    os.makedirs(os.path.dirname(os.path.abspath(dst_path)), exist_ok=True)
    if os.path.abspath(src_path) != os.path.abspath(dst_path):
        shutil.copy2(src_path, dst_path)
    if shutil.which("sips") and os.path.exists(SRGB_ICC):
        subprocess.run(
            ["sips", "-m", SRGB_ICC, dst_path],
            check=True,
            capture_output=True,
            text=True,
        )
    return dst_path


def rasterize_svg(svg_path: str, dst_png: str, scale: float = 5.0) -> str:
    """Render an SVG via DesignCraft at high scale and embed sRGB ICC profile."""
    with open(svg_path, "r", encoding="utf-8", errors="replace") as f:
        head = f.read(4096)
    m = re.search(r'viewBox="[^"]*?\s+([\d.]+)\s+([\d.]+)"', head)
    if m:
        w, h = float(m.group(1)), float(m.group(2))
    else:
        mw = re.search(r'width="([\d.]+)"', head)
        mh = re.search(r'height="([\d.]+)"', head)
        w = float(mw.group(1)) if mw else 100.0
        h = float(mh.group(1)) if mh else 100.0

    os.makedirs(os.path.dirname(os.path.abspath(dst_png)), exist_ok=True)
    with tempfile.TemporaryDirectory() as td:
        sc = os.path.join(td, "render.dcscript")
        dc = os.path.join(td, "render.designcraft")
        steps = [
            {
                "command": "file.new",
                "params": {"width": w, "height": h, "units": "points", "margins": 0, "facingPages": False},
            },
            {
                "command": "frame.create",
                "params": {"spread": 0, "rect": [0, 0, w, h], "content": "graphic"},
            },
            {
                "command": "file.place",
                "params": {"path": os.path.abspath(svg_path), "frame": "$1.id", "embed": True},
            },
            {
                "command": "object.fittingOptions",
                "params": {"ids": ["$1.id"], "fitting": "fitProportionally", "align": 4},
            },
        ]
        with open(sc, "w") as f:
            json.dump(steps, f)
        subprocess.run([CLI, "script", sc, "--save", dc], check=True, capture_output=True)
        subprocess.run(
            [CLI, "run", "--in", dc, "--page", "0", "--scale", str(scale), "--export", dst_png],
            check=True,
            capture_output=True,
        )
    return ensure_srgb_icc(dst_png, dst_png)


def main():
    p = argparse.ArgumentParser(description="Prepare brand colors and PDF/X-4-compliant images.")
    sub = p.add_subparsers(dest="cmd", required=True)

    p_cmyk = sub.add_parser("cmyk", help="Convert #RRGGBB hex to CMYK JSON")
    p_cmyk.add_argument("hex_color")

    p_icc = sub.add_parser("icc", help="Copy image and embed sRGB ICC profile")
    p_icc.add_argument("src")
    p_icc.add_argument("dst")

    p_svg = sub.add_parser("svg", help="Rasterize SVG to high-res sRGB PNG")
    p_svg.add_argument("src")
    p_svg.add_argument("dst")
    p_svg.add_argument("--scale", type=float, default=5.0)

    args = p.parse_args()
    if args.cmd == "cmyk":
        print(json.dumps(hex_to_cmyk(args.hex_color)))
    elif args.cmd == "icc":
        print(ensure_srgb_icc(args.src, args.dst))
    elif args.cmd == "svg":
        print(rasterize_svg(args.src, args.dst, scale=args.scale))


if __name__ == "__main__":
    main()
