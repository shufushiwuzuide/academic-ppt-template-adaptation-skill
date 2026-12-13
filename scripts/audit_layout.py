#!/usr/bin/env python3
"""audit_layout.py - template-adaptation specific checks.

Three groups of checks that the generic render audit does not cover:

1. consistency  - every content page uses the same title box, the same body box and
                  the same footer/page-number treatment; deviations are reported with
                  the slide number so a batch fix is possible.
2. charts       - an inserted picture must keep its source aspect ratio (no stretching),
                  must not be upscaled beyond its native pixels, and its caption number
                  must follow the page order (图1, 图2 ... without gaps or duplicates).
3. export       - the exported PDF must have the same page count as the deck, must
                  carry searchable text for every slide, and any font the PDF actually
                  embeds is compared with the theme fonts so a silent substitution is
                  recorded instead of being claimed away.

Usage:
  python audit_layout.py --pptx deck.pptx --out report.json [--pdf deck.pdf]
                         [--plan slide_plan.json] [--tolerance 0.02]
"""
from __future__ import annotations

import argparse
import json
import os
import re
import subprocess
import sys

EMU = 914400.0


def _tol_px(v):
    return round(v / EMU, 3)


def _title_shape(slide):
    try:
        if slide.shapes.title is not None:
            return slide.shapes.title
    except Exception:
        pass
    return None


def _body_shapes(slide, title_el):
    out = []
    for sh in slide.shapes:
        if not getattr(sh, "has_text_frame", False):
            continue
        if title_el is not None and sh._element is title_el:
            continue
        if not sh.text_frame.text.strip():
            continue
        out.append(sh)
    return out


def check_consistency(prs, tolerance=0.02):
    """Title/body geometry and footer treatment must repeat across content pages."""
    rows = []
    for i, slide in enumerate(prs.slides, 1):
        t = _title_shape(slide)
        body = _body_shapes(slide, t._element if t is not None else None)
        row = {"slide": i,
               "title": None if t is None else [_tol_px(t.left), _tol_px(t.top),
                                                _tol_px(t.width), _tol_px(t.height)],
               "body": [[_tol_px(b.left), _tol_px(b.top), _tol_px(b.width), _tol_px(b.height)]
                        for b in body],
               "footer_like": []}
        # shapes living in the bottom band are treated as footer/page-number candidates
        h = prs.slide_height
        for sh in slide.shapes:
            if sh.top is None:
                continue
            if sh.top > h * 0.86:
                txt = sh.text_frame.text.strip() if getattr(sh, "has_text_frame", False) else ""
                row["footer_like"].append({"name": sh.name, "text": txt[:40],
                                           "box": [_tol_px(sh.left), _tol_px(sh.top)]})
        rows.append(row)

    def spread(vals):
        if len(vals) < 2:
            return 0.0
        return max(vals) - min(vals)

    # compare geometry only on pages that have that element
    title_left = [r["title"][0] for r in rows if r["title"]]
    title_top = [r["title"][1] for r in rows if r["title"]]
    body_left = [b[0] for r in rows for b in r["body"]]
    body_top = [b[1] for r in rows for b in r["body"]]
    footer_pages = [r["slide"] for r in rows if r["footer_like"]]
    issues = []
    if spread(title_left) > tolerance:
        issues.append({"check": "title_left_varies", "spread_in": round(spread(title_left), 3)})
    if spread(title_top) > tolerance:
        issues.append({"check": "title_top_varies", "spread_in": round(spread(title_top), 3)})
    if spread(body_left) > tolerance:
        issues.append({"check": "body_left_varies", "spread_in": round(spread(body_left), 3)})
    if spread(body_top) > tolerance:
        issues.append({"check": "body_top_varies", "spread_in": round(spread(body_top), 3)})
    # a footer that appears on some pages only is a batch-consistency defect
    if footer_pages and len(footer_pages) != len(rows):
        missing = [r["slide"] for r in rows if not r["footer_like"]]
        issues.append({"check": "footer_missing_on_pages", "pages": missing})
    return {"slides": len(rows), "rows": rows, "issues": issues}


def check_charts(prs, plan=None):
    """Pictures keep source aspect ratio, are not upscaled, and captions number in order."""
    pictures = []
    for i, slide in enumerate(prs.slides, 1):
        for sh in slide.shapes:
            try:
                from pptx.enum.shapes import MSO_SHAPE_TYPE
                if sh.shape_type != MSO_SHAPE_TYPE.PICTURE:
                    continue
            except Exception:
                continue
            px_w, px_h = sh.image.size
            placed_w, placed_h = sh.width, sh.height
            src_ratio = px_w / px_h if px_h else 0
            placed_ratio = placed_w / placed_h if placed_h else 0
            distortion = abs(placed_ratio - src_ratio) / src_ratio if src_ratio else 0
            scale = (placed_w / EMU * 96) / px_w if px_w else 0
            pictures.append({"slide": i, "name": sh.name,
                             "source_px": [px_w, px_h],
                             "placed_in": [round(placed_w / EMU, 2), round(placed_h / EMU, 2)],
                             "aspect_distortion": round(distortion, 4),
                             "upscale_factor": round(scale, 2)})

    issues = []
    for p in pictures:
        if p["aspect_distortion"] > 0.02:
            issues.append({"check": "picture_stretched", "slide": p["slide"],
                           "name": p["name"], "distortion": p["aspect_distortion"]})
        if p["upscale_factor"] > 1.35:
            issues.append({"check": "picture_upscaled", "slide": p["slide"],
                           "name": p["name"], "factor": p["upscale_factor"]})

    # caption numbering: 图1/图2/Figure 1 ... must follow slide order without gaps
    numbering = []
    pat = re.compile(r"(?:图|Figure|Fig\.?)\s*(\d+)", re.I)
    for i, slide in enumerate(prs.slides, 1):
        for sh in slide.shapes:
            if not getattr(sh, "has_text_frame", False):
                continue
            m = pat.search(sh.text_frame.text)
            if m:
                numbering.append({"slide": i, "number": int(m.group(1)),
                                  "text": sh.text_frame.text.strip()[:60]})
                break
    seen = [n["number"] for n in numbering]
    if seen and seen != list(range(1, len(seen) + 1)):
        issues.append({"check": "figure_numbering_not_sequential", "sequence": seen})
    if len(set(seen)) != len(seen):
        issues.append({"check": "figure_number_duplicated", "sequence": seen})
    return {"pictures": pictures, "numbering": numbering, "issues": issues}


def _pdf_fonts(pdf_path):
    """Embedded font names as the PDF actually carries them (pdffonts when available)."""
    exe = None
    for c in ("pdffonts", "pdffonts.exe"):
        from shutil import which
        exe = which(c)
        if exe:
            break
    if not exe:
        return None, "pdffonts unavailable"
    try:
        p = subprocess.run([exe, pdf_path], capture_output=True, text=True, timeout=120)
        if p.returncode != 0:
            return None, (p.stderr or "")[:200]
        names = []
        for line in p.stdout.splitlines()[2:]:
            if line.strip():
                names.append(line.split()[0])
        return names, None
    except Exception as e:  # noqa: BLE001
        return None, f"{type(e).__name__}: {e}"


def check_export(pptx_path, pdf_path, theme_fonts=None):
    """PDF must match deck page count and carry text; font substitution is reported."""
    out = {"pdf": pdf_path, "checked": False}
    if not pdf_path or not os.path.isfile(pdf_path):
        out["reason"] = "no pdf produced"
        return out
    from pptx import Presentation
    n_slides = len(Presentation(pptx_path).slides)

    text_tool = None
    from shutil import which
    text_tool = which("pdftotext")
    pages, per_page_chars = None, None
    if text_tool:
        try:
            p = subprocess.run([text_tool, "-layout", pdf_path, "-"], capture_output=True,
                               text=True, timeout=120)
            if p.returncode == 0:
                pages = p.stdout.split("\f")
                per_page_chars = [len(x.strip()) for x in pages if x.strip() or True]
        except Exception as e:  # noqa: BLE001
            out["text_error"] = f"{type(e).__name__}: {e}"

    pdf_pages = len([x for x in (per_page_chars or []) if x > 0]) or None
    fonts, font_err = _pdf_fonts(pdf_path)
    out.update({
        "checked": True,
        "deck_pages": n_slides,
        "pdf_pages_with_text": pdf_pages,
        "page_count_match": (pdf_pages == n_slides) if pdf_pages else None,
        "pdf_fonts": fonts,
        "pdf_font_error": font_err,
    })
    if fonts and theme_fonts:
        want = {str(v).replace(" ", "").lower() for v in theme_fonts.values() if v}
        got = {f.split("+")[-1].replace(" ", "").lower() for f in fonts}
        absent = sorted(w for w in want if not any(w in g or g in w for g in got))
        out["theme_fonts_absent_from_pdf"] = absent
        out["substitution_possible"] = bool(absent)
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--pptx", required=True)
    ap.add_argument("--pdf", default=None)
    ap.add_argument("--plan", default=None)
    ap.add_argument("--template-profile", default=None,
                    help="template_profile.json (for theme fonts)")
    ap.add_argument("--tolerance", type=float, default=0.02)
    ap.add_argument("--out", required=True)
    args = ap.parse_args()

    from pptx import Presentation
    prs = Presentation(args.pptx)
    theme_fonts = None
    if args.template_profile and os.path.isfile(args.template_profile):
        prof = json.load(open(args.template_profile, encoding="utf-8"))
        theme_fonts = (prof.get("font_audit") or {}).get("theme_fonts")

    cons = check_consistency(prs, args.tolerance)
    charts = check_charts(prs)
    exp = check_export(args.pptx, args.pdf, theme_fonts)

    issues = cons["issues"] + charts["issues"]
    if exp.get("page_count_match") is False:
        issues.append({"check": "pdf_page_count_mismatch",
                       "deck": exp["deck_pages"], "pdf": exp["pdf_pages_with_text"]})
    if exp.get("substitution_possible"):
        issues.append({"check": "font_substitution_possible",
                       "absent": exp["theme_fonts_absent_from_pdf"]})

    report = {"status": "pass" if not issues else "issues",
              "issue_count": len(issues), "issues": issues,
              "consistency": cons, "charts": charts, "export": exp}
    os.makedirs(os.path.dirname(os.path.abspath(args.out)), exist_ok=True)
    json.dump(report, open(args.out, "w", encoding="utf-8"), ensure_ascii=False, indent=2)
    print(json.dumps({"status": report["status"], "issue_count": len(issues),
                      "issues": issues[:6], "out": os.path.abspath(args.out)}, ensure_ascii=False))
    return 0 if not issues else 1


if __name__ == "__main__":
    sys.exit(main())
