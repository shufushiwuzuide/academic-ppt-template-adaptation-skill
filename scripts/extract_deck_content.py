"""extract_deck_content.py — read-only inventory of an existing starting deck.

For template migration the Skill must first know what the starting deck actually
contains, without mutating it. This script returns a faithful structured
inventory: per-slide layout and shapes (text, geometry, pictures with sha256,
tables), speaker notes, and the package theme. It never rewrites the deck and
never assigns scientific meaning to a shape.
"""
from __future__ import annotations

import argparse
import hashlib
import json
import zipfile
from pathlib import Path

try:
    from pptx import Presentation
    from pptx.enum.shapes import PP_PLACEHOLDER
except ImportError as exc:
    Presentation = None
    DEPENDENCY_ERROR = str(exc)

from template_lib import theme_inventory


def _sha(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def _rect(shape) -> list:
    return [shape.left, shape.top, shape.width, shape.height]


def _shape_record(shape, slide, asset_dir=None, slide_number=None) -> dict:
    rec = {
        "name": shape.name,
        "shape_type": str(shape.shape_type),
        "rect_emu": _rect(shape),
    }
    if shape.is_placeholder:
        rec["placeholder_type"] = str(shape.placeholder_format.type)
        rec["placeholder_idx"] = int(shape.placeholder_format.idx)
    if getattr(shape, "has_text_frame", False) and shape.text_frame is not None:
        rec["text"] = shape.text_frame.text
        sizes = []
        for p in shape.text_frame.paragraphs:
            for r in p.runs:
                if r.font.size is not None:
                    sizes.append(round(r.font.size.pt, 1))
        if sizes:
            rec["explicit_run_sizes_pt"] = sizes
    if shape.shape_type == 13:  # PICTURE
        try:
            image = shape.image
            blob = image.blob
            rec["image"] = {
                "sha256": _sha(blob),
                "content_type": image.content_type,
                "pixel_size": list(image.size),
            }
            if asset_dir is not None:
                ext = {"image/png": ".png", "image/jpeg": ".jpg",
                       "image/jpg": ".jpg"}.get(image.content_type, ".img")
                safe_name = "".join(c if c.isalnum() or c in "_-" else "_" for c in shape.name)[:48] or "pic"
                fname = "s%02d_%s_%s%s" % (slide_number or 0, safe_name,
                                           rec["image"]["sha256"][:8], ext)
                fpath = Path(asset_dir) / fname
                fpath.parent.mkdir(parents=True, exist_ok=True)
                fpath.write_bytes(blob)
                rec["image"]["path"] = str(fpath.resolve())
        except Exception as exc:  # embedded media unavailable in this backend
            rec["image_unavailable"] = str(exc)
    if getattr(shape, "has_table", False) and shape.table is not None:
        rec["table"] = {
            "rows": len(shape.table.rows),
            "cols": len(shape.table.columns),
            "cells": [[cell.text for cell in row.cells] for row in shape.table.rows],
        }
    return rec


def extract(path, asset_dir=None) -> dict:
    path = Path(path)
    if path.suffix.lower() != ".pptx" or not path.is_file():
        raise ValueError("extract_deck_content requires an actual editable .pptx")
    if Presentation is None:
        raise RuntimeError("python-pptx required: " + DEPENDENCY_ERROR)
    prs = Presentation(str(path))
    slides = []
    for number, slide in enumerate(prs.slides, 1):
        notes = None
        try:
            if slide.has_notes_slide:
                notes = slide.notes_slide.notes_text_frame.text
        except Exception:
            notes = None
        layout = slide.slide_layout
        layout_relid = None
        try:
            from pptx.oxml.ns import qn
            for child in slide._element:
                if child.tag == qn("p:sldLayout"):
                    layout_relid = child.get(qn("r:id"))
        except Exception:
            layout_relid = None
        slides.append({
            "number": number,
            "layout": layout.name,
            "layout_index": list(prs.slide_layouts).index(layout) if layout in list(prs.slide_layouts) else None,
            "layout_relid": layout_relid,
            "shape_count": len(slide.shapes),
            "shapes": [_shape_record(s, slide, asset_dir, number) for s in slide.shapes],
            "notes": notes,
        })
    return {
        "path": str(path.resolve()),
        "sha256": _sha(path.read_bytes()),
        "width_emu": int(prs.slide_width),
        "height_emu": int(prs.slide_height),
        "slide_count": len(slides),
        "slides": slides,
        "theme": theme_inventory(str(path)),
        "note": "reading only; this inventory does not interpret figure meaning or rewrite the deck",
    }


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("pptx")
    ap.add_argument("--out", required=True)
    ap.add_argument("--asset-dir", default=None,
                    help="optional directory to write extracted picture blobs; "
                         "records image.path per shape for template migration")
    args = ap.parse_args()
    try:
        result = extract(args.pptx, args.asset_dir)
    except Exception as exc:
        print(type(exc).__name__ + ": " + str(exc))
        return 2
    with open(args.out, "w", encoding="utf-8") as f:
        json.dump(result, f, ensure_ascii=False, indent=2)
    print(json.dumps({"status": "ok", "slides": result["slide_count"],
                      "themes": len(result["theme"]), "out": args.out}, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
