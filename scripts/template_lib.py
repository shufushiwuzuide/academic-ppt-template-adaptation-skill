"""template_lib.py — theme parsing, layout policy, width estimation and contrast.

This module is the template/format adaptation layer. It reads real theme XML
(color scheme + font scheme) and enforces an explicit, versioned layout policy
(font ladder, minimum sizes, contrast, CJK/Latin width). Width estimation here
mirrors make_deck.required_lines exactly so verification never diverges from
the builder.
"""
from __future__ import annotations

import json
import math
import re
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

A_NS = "{http://schemas.openxmlformats.org/drawingml/2006/main}"

# Han, kana, Hangul (and Jamo/compatibility blocks) are full-width; this is
# used only for reporting, while width estimation stays byte-width-based to
# match the builder (ord(c) > 255).
CJK_RE = re.compile(r"[\u3400-\u9fff\u3040-\u30ff\uff66-\uff9d\uac00-\ud7af"
                    r"\u1100-\u11ff\u3130-\u318f\U00020000-\U0002fa1f]")

# Versioned planning policy. These are defaults an Agent may override with an
# explicit assets/layout-policy.json, but never below hard floors.
DEFAULT_POLICY = {
    "version": "1.0",
    "note": "planning assumptions, not measurements of a specific template",
    "font_ladder_pt": {"cover_title": 32, "title": 28, "section": 24,
                       "body": 18, "bullet": 16, "table": 12, "caption": 12,
                       "footer": 10},
    "hard_min_body_pt": 14,
    "hard_min_caption_pt": 10,
    "title_max_lines": 2,
    "spacing_pt": {"paragraph_after": 6, "bullet_after": 4, "title_after": 12},
    "contrast_min_ratio": 4.5,
    "figure_min_short_side_pt": 144,
    "width_model": {"wide_unit": 2.0, "upper_unit": 0.94, "base_unit": 1.0,
                    "chars_per_line_factor": 1.75, "side_margin_pt": 14},
}


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


# ---------------------------------------------------------------- theme XML
def parse_theme_xml(xml_bytes: bytes) -> dict:
    """Parse one ppt/theme/*.xml into {name, colors, fonts}. Never mutates."""
    try:
        root = ET.fromstring(xml_bytes)
    except ET.ParseError:
        return {"name": None, "colors": {}, "fonts": {"major": {}, "minor": {}}}
    colors: dict = {}
    scheme_name = None
    for el in root.iter():
        if _local(el.tag) != "clrScheme":
            continue
        scheme_name = el.get("name")
        for slot in el:
            slot_name = _local(slot.tag)
            for child in slot:
                t = _local(child.tag)
                if t == "srgbClr":
                    colors[slot_name] = child.get("val")
                elif t == "sysClr":
                    colors[slot_name] = child.get("lastClr")
    fonts = {"major": {}, "minor": {}}
    for el in root.iter():
        if _local(el.tag) != "fontScheme":
            continue
        for group in el:
            gname = _local(group.tag)
            if gname not in fonts:
                continue
            for child in group:
                cname = _local(child.tag)
                if cname in ("latin", "ea", "cs"):
                    fonts[gname][cname] = child.get("typeface")
    return {"name": scheme_name, "colors": colors, "fonts": fonts}


def theme_inventory(pptx_path) -> list:
    """Read every ppt/theme/*.xml from a package without rewriting it."""
    out = []
    with zipfile.ZipFile(pptx_path) as package:
        for name in package.namelist():
            if name.startswith("ppt/theme/") and name.endswith(".xml"):
                item = parse_theme_xml(package.read(name))
                item["theme"] = name
                out.append(item)
    return out


# ------------------------------------------------------------- width model
def char_units(char: str) -> float:
    """Width unit per character; identical to make_deck.required_lines."""
    if ord(char) > 255:
        return 2.0
    if char.isupper():
        return 0.94
    return 1.0


def text_units(text) -> float:
    return sum(char_units(c) for c in str(text))


def line_capacity(width_emu, font_size_pt: float) -> int:
    """Characters (in the same units) that fit one line; mirrors make_deck."""
    width_pt = max(20.0, float(width_emu) / 12700.0 - 14.0)
    return max(8, int(width_pt / float(font_size_pt) * 1.75))


def estimated_lines(text, width_emu, font_size_pt: float) -> int:
    cap = line_capacity(width_emu, font_size_pt)
    total = 0
    for line in str(text).splitlines() or [""]:
        total += max(1, math.ceil(text_units(line) / cap))
    return total


def cjk_fraction(text) -> float:
    s = str(text)
    if not s:
        return 0.0
    return len(CJK_RE.findall(s)) / len(s)


# ----------------------------------------------------------------- contrast
def _hex_rgb(value) -> tuple:
    value = str(value or "").lstrip("#")
    if len(value) != 6:
        raise ValueError("hex color must be 6 digits")
    return tuple(int(value[i:i + 2], 16) for i in (0, 2, 4))


def _linear(channel: float) -> float:
    channel = channel / 255.0
    return channel / 12.92 if channel <= 0.03928 else ((channel + 0.055) / 1.055) ** 2.4


def relative_luminance(rgb: tuple) -> float:
    r, g, b = rgb
    return 0.2126 * _linear(r) + 0.7152 * _linear(g) + 0.0722 * _linear(b)


def contrast_ratio(fg_hex, bg_hex) -> float:
    l1 = relative_luminance(_hex_rgb(fg_hex))
    l2 = relative_luminance(_hex_rgb(bg_hex))
    hi, lo = max(l1, l2), min(l1, l2)
    return (hi + 0.05) / (lo + 0.05)


def is_readable(fg_hex, bg_hex, minimum: float = 4.5) -> bool:
    try:
        return contrast_ratio(fg_hex, bg_hex) >= minimum
    except ValueError:
        return False


# ------------------------------------------------------------ layout policy
def load_policy(path=None) -> dict:
    """Merge an optional policy file over the defaults (shallow)."""
    policy = json.loads(json.dumps(DEFAULT_POLICY))  # deep copy
    if path and Path(path).is_file():
        with open(path, "r", encoding="utf-8") as f:
            override = json.load(f)
        if not isinstance(override, dict):
            raise ValueError("layout policy must be a JSON object")
        policy.update(override)
    return policy


def ladder_entry(policy: dict, name: str, default: float) -> float:
    return float(policy.get("font_ladder_pt", {}).get(name, default))
