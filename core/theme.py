"""Locked visual theme tokens and typography for the ISO/IEC 7816 presentation."""

from pathlib import Path
from pptx.dml.color import RGBColor

REPO_ROOT = Path(__file__).resolve().parent.parent
IMG_DIR = REPO_ROOT / "assets" / "orig_imgs"
BASE_TEMPLATE = REPO_ROOT / "templates" / "base_template.pptx"

TITLE_FONT = "Gatwick Bold"
BODY_FONT = "Inter"
MONO_FONT = "Consolas"

PAL = {
    "bg": RGBColor(0x07, 0x11, 0x1F),
    "surface": RGBColor(0x0C, 0x1D, 0x36),
    "surface2": RGBColor(0x13, 0x29, 0x4B),
    "frame": RGBColor(0x0A, 0x18, 0x2E),
    "border": RGBColor(0x21, 0x3F, 0x68),
    "cyan": RGBColor(0x24, 0xD5, 0xF2),
    "gold": RGBColor(0xE3, 0xB3, 0x59),
    "blue": RGBColor(0x3B, 0x82, 0xF6),
    "emerald": RGBColor(0x10, 0xB9, 0x81),
    "coral": RGBColor(0xF8, 0x71, 0x71),
    "violet": RGBColor(0x8B, 0x5C, 0xF6),
    "white": RGBColor(0xFF, 0xFF, 0xFF),
    "text": RGBColor(0xEA, 0xF2, 0xFF),
    "muted": RGBColor(0x98, 0xAD, 0xCC),
}
