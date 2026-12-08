"""Crop the T&E logo the user supplied (2026-11-11) to its content, for the fuel price tracker.

  dashboards/fuel_price_tracker/assets/te_logo_source.png  as supplied (680 x 453, white background)
  dashboards/fuel_price_tracker/assets/te_logo.png         cropped, 480 px wide, white background kept

The colours are NOT touched. The page always shows it on a white badge (the white background is part of the file).
Run once, or again if comms supply a new file:  uv run --with pillow python scripts/make_logo.py
"""
from pathlib import Path

from PIL import Image, ImageChops

A = Path(__file__).resolve().parent.parent / "dashboards" / "fuel_price_tracker" / "assets"
im = Image.open(A / "te_logo_source.png").convert("RGB")
box = ImageChops.difference(im, Image.new("RGB", im.size, (255, 255, 255))).convert("L").point(lambda v: 255 if v > 12 else 0).getbbox()
pad = 4
im = im.crop((max(0, box[0] - pad), max(0, box[1] - pad), min(im.width, box[2] + pad), min(im.height, box[3] + pad)))
im = im.resize((480, round(480 * im.height / im.width)), Image.LANCZOS)
im.save(A / "te_logo.png", optimize=True)
print("wrote", A / "te_logo.png", im.size)
