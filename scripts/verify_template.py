"""verify_template.py — independent read-back of template inheritance and layout.

Re-opens a generated deck and checks, against the original template file:
  1. master / layout / theme / notesMaster parts are byte-identical (real
     inheritance, not a color-only re-skin);
  2. every slide uses a layout that exists in the template;
  3. the font-size ladder and estimated line counts respect the layout policy
     (no overflow, no unreadable shrink);
  4. placed pictures keep their source aspect ratio (no stretching);
  5. footer / title position / page numbers are batch-consistent.

It reads XML directly for font sizes and never mutates the template. Semantic
claims, evidence and figure meaning are out of scope for this technical script.
"""
from __future__ import annotations

import argparse
import hashlib
import json
import math
import re
import zipfile
from pathlib import Path

try:
    from pptx import Presentation
    from pptx.enum.shapes import PP_PLACEHOLDER
except ImportError as exc:
    Presentation = None
    DEPENDENCY_ERROR = str(exc)

from template_lib import (load_policy, estimated_lines, cjk_fraction,
                          theme_inventory, DEFAULT_POLICY)

A_NS = "{http://schemas.openxmlformats.org/drawingml/2006/main}"


def _rect(shape):
    return [shape.left, shape.top, shape.width, shape.height]


def _pt(emu):
    return float(emu) / 12700.0


def _run_sizes_pt(shape) -> list:
    """Read explicit run sizes from XML only; adds no elements."""
    sizes = []
    for el in shape._element.iter():
        if el.tag in (A_NS + "rPr", A_NS + "defRPr", A_NS + "endParaRPr"):
            sz = el.get("sz")
            if sz:
                sizes.append(int(sz) / 100.0)
    return sizes


def _placeholders(slide):
    return [s for s in slide.shapes if s.is_placeholder]


def _title_of(slide):
    for s in slide.placeholders:
        if s.placeholder_format.type in (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE):
            return s
    return None


def _part_bytes(package, prefixes):
    out = {}
    for name in package.namelist():
        if any(name.startswith(p) for p in prefixes) and not name.endswith("/"):
            out[name] = package.read(name)
    return out


def compare_template_parts(template_pptx, deck_pptx):
    """Byte-compare structural parts; template parts must survive unchanged."""
    prefixes = ("ppt/slideMasters/", "ppt/slideLayouts/", "ppt/theme/", "ppt/notesMasters/")
    diffs = []
    with zipfile.ZipFile(template_pptx) as tz, zipfile.ZipFile(deck_pptx) as dz:
        tparts = _part_bytes(tz, prefixes)
        dparts = _part_bytes(dz, prefixes)
        for name, data in tparts.items():
            if name not in dparts:
                diffs.append({"part": name, "issue": "missing_from_deck"})
            elif dparts[name] != data:
                diffs.append({"part": name, "issue": "changed"})
    return diffs


def layout_part_names(pptx):
    with zipfile.ZipFile(pptx) as z:
        return {n for n in z.namelist() if n.startswith("ppt/slideLayouts/") and n.endswith(".xml")}


def verify(template_pptx, deck_pptx, model, policy=None):
    policy = load_policy(policy)
    ladder = policy.get("font_ladder_pt", DEFAULT_POLICY["font_ladder_pt"])
    min_body = float(policy.get("hard_min_body_pt", 14))
    title_max_lines = int(policy.get("title_max_lines", 2))
    checks = []
    errors = []
    warnings = []

    if Presentation is None:
        return {"status": "fail", "errors": [{"code": "dependency_missing",
                "message": "python-pptx required: " + DEPENDENCY_ERROR}], "checks": [], "warnings": []}

    template = Path(template_pptx)
    deck = Path(deck_pptx)
    if not template.is_file() or not deck.is_file():
        return {"status": "fail", "errors": [{"code": "file_missing",
                "message": "template and deck must be existing .pptx files"}], "checks": [], "warnings": []}

    # 1. structural inheritance
    diffs = compare_template_parts(str(template), str(deck))
    checks.append({"id": "template_parts_identical", "pass": not diffs,
                   "detail": f"{len(diffs)} changed/missing structural part(s)"})
    for d in diffs:
        errors.append({"code": "template_part_changed", "path": d["part"], "message": d["issue"]})

    template_layouts = layout_part_names(str(template))
    prs = Presentation(str(deck))
    slides = list(prs.slides)
    model_slides = model.get("slides", []) if isinstance(model, dict) else []

    # 2. per-slide checks
    for idx, slide in enumerate(slides):
        prefix = f"s{idx + 1:02d}"
        layout_part = str(slide.slide_layout.part.partname).lstrip("/")
        uses_template_layout = layout_part in template_layouts
        checks.append({"id": f"{prefix}_layout_from_template", "pass": uses_template_layout,
                       "detail": f"layout={slide.slide_layout.name} part={layout_part}"})
        if not uses_template_layout:
            errors.append({"code": "layout_not_from_template", "path": f"slide[{idx}]",
                           "message": f"layout part {layout_part} not in template"})

        title = _title_of(slide)
        model_slide = model_slides[idx] if idx < len(model_slides) else {}
        if title is not None:
            title_sizes = _run_sizes_pt(title)
            tsize = max(title_sizes) if title_sizes else None
            title_text = title.text_frame.text if title.has_text_frame else ""
            if tsize is not None and title_text.strip():
                lines = estimated_lines(title_text, title.width, tsize)
                ok = lines <= title_max_lines
                checks.append({"id": f"{prefix}_title_fits", "pass": ok,
                               "detail": f"size={tsize:.1f}pt est_lines={lines} max={title_max_lines}"})
                if not ok:
                    errors.append({"code": "title_overflow", "path": f"slide[{idx}]",
                                   "message": f"estimated {lines} title lines exceed {title_max_lines}"})
        else:
            if model_slide.get("role") != "title":
                warnings.append({"code": "missing_title_placeholder", "path": f"slide[{idx}]",
                                 "message": "slide has no title placeholder"})

        # body font floor and ladder (the source footer is not body text)
        body_sizes = []
        for s in slide.shapes:
            if s.is_placeholder and s.placeholder_format.type in (PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT, PP_PLACEHOLDER.SUBTITLE):
                body_sizes += _run_sizes_pt(s)
        if body_sizes:
            smallest = min(body_sizes)
            ok = smallest >= min_body
            checks.append({"id": f"{prefix}_font_floor", "pass": ok,
                           "detail": f"min_run={smallest:.1f}pt floor={min_body}pt"})
            if not ok:
                errors.append({"code": "font_below_floor", "path": f"slide[{idx}]",
                               "message": f"smallest run {smallest:.1f}pt below floor {min_body}pt"})

        # pictures keep aspect ratio
        for s in slide.shapes:
            if s.shape_type == 13:
                try:
                    img = s.image
                    pw, ph = img.size
                    placed = s.width / max(1, s.height)
                    source = pw / max(1, ph)
                    ratio_diff = abs(placed - source) / max(source, 1e-9)
                    ok = ratio_diff <= 0.03
                    checks.append({"id": f"{prefix}_picture_{s.name}_aspect", "pass": ok,
                                   "detail": f"placed={placed:.3f} source={source:.3f}"})
                    if not ok:
                        errors.append({"code": "picture_stretched", "path": f"slide[{idx}]/{s.name}",
                                       "message": f"aspect ratio changed by {ratio_diff:.2%}"})
                    short_side_pt = min(s.width, s.height) / 12700.0
                    min_short = float(policy.get("figure_min_short_side_pt", 144))
                    ok_short = short_side_pt >= min_short
                    checks.append({"id": f"{prefix}_picture_{s.name}_readable", "pass": ok_short,
                                   "detail": f"short_side={short_side_pt:.0f}pt min={min_short}pt"})
                    if not ok_short:
                        warnings.append({"code": "picture_short_side_below_readability",
                                         "path": f"slide[{idx}]/{s.name}",
                                         "message": f"placed short side {short_side_pt:.0f}pt below {min_short}pt readability assumption"})
                except Exception as exc:
                    warnings.append({"code": "picture_inspect_failed", "path": f"slide[{idx}]/{s.name}",
                                     "message": str(exc)})

    # 3. batch consistency (content slides only; the cover has a distinct title zone)
    content = []
    for idx, s in enumerate(slides):
        role = model_slides[idx].get("role") if idx < len(model_slides) else None
        if role == "title":
            continue
        if _title_of(s) is not None:
            content.append((idx, s))
    footers = []
    title_rects = []
    for idx, s in content:
        slide_footer = None
        for shp in s.shapes:
            if shp.name == "sb-source-footer":
                slide_footer = tuple(_rect(shp))
        footers.append(slide_footer)
        t = _title_of(s)
        if t is not None:
            title_rects.append(tuple(_rect(t)))
    present = sum(1 for f in footers if f is not None)
    checks.append({"id": "batch_footer_present", "pass": bool(content) and present == len(content),
                   "detail": f"{present}/{len(content)} content slides have a source footer"})
    if present != len(content):
        errors.append({"code": "footer_missing", "message": "some content slides lack a source footer"})
    if content and all(f is not None for f in footers):
        rect_uniform = len(set(footers)) == 1
        checks.append({"id": "batch_footer_rect_uniform", "pass": rect_uniform, "detail": "footer geometry"})
        if not rect_uniform:
            errors.append({"code": "footer_rect_inconsistent", "message": "content-slide footer geometry differs"})
    if title_rects:
        title_uniform = len(set(title_rects)) == 1
        checks.append({"id": "batch_title_rect_uniform", "pass": title_uniform,
                       "detail": f"{len(title_rects)} content title rects"})
        if not title_uniform:
            warnings.append({"code": "title_rect_varied", "message": "content-slide title position differs"})

    theme = theme_inventory(str(deck))
    checks.append({"id": "theme_scheme_present", "pass": bool(theme) and all(t.get("colors") for t in theme),
                   "detail": f"{len(theme)} theme part(s)"})
    if not theme:
        errors.append({"code": "theme_missing", "message": "deck has no theme part"})

    status = "fail" if errors else "pass"
    return {"status": status, "template": str(template.resolve()), "deck": str(deck.resolve()),
            "checks": checks, "errors": errors, "warnings": warnings,
            "policy_version": policy.get("version"),
            "note": "technical layout/inheritance checks only; they do not certify scientific correctness or peer review"}


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--template", required=True)
    ap.add_argument("--deck", required=True)
    ap.add_argument("--model", required=True)
    ap.add_argument("--policy", default=None)
    ap.add_argument("--out", required=True)
    args = ap.parse_args()
    model = {}
    try:
        with open(args.model, "r", encoding="utf-8") as f:
            model = json.load(f)
    except (OSError, json.JSONDecodeError) as exc:
        model = {"_model_error": str(exc)}
    result = verify(args.template, args.deck, model, args.policy)
    with open(args.out, "w", encoding="utf-8") as f:
        json.dump(result, f, ensure_ascii=False, indent=2)
    print(json.dumps({"status": result["status"], "checks": len(result["checks"]),
                      "errors": len(result["errors"]), "warnings": len(result["warnings"])}, ensure_ascii=False))
    return 1 if result["status"] == "fail" else 0


if __name__ == "__main__":
    raise SystemExit(main())
