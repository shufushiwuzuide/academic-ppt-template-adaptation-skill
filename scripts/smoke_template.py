"""smoke_template.py — local synthetic regression for the template/format layer.

Exercises the new template-migration path: build a plain starting deck, extract
its content, re-type it into a synthetic institutional template, then verify
real master/layout/theme inheritance, font floors, and batch consistency.
Never an evaluation of the three official cases.
"""
from __future__ import annotations

import argparse
import copy
import hashlib
import json
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

from deck_lib import load_json, save_json
try:
    from pptx import Presentation
    from pptx.util import Inches, Pt
    from pptx.dml.color import RGBColor
except ImportError:
    Presentation = None

ROOT = Path(__file__).resolve().parents[1]
SCRIPTS = ROOT / "scripts"


class Harness:
    def __init__(self, work):
        self.work = Path(work); self.steps = {}
    def run(self, name, args, expect=0):
        proc = subprocess.run([sys.executable] + [str(a) for a in args],
                              capture_output=True, text=True, encoding="utf-8",
                              errors="replace", timeout=240)
        self.steps[name] = {"actual_returncode": proc.returncode,
                            "expected_returncode": expect,
                            "stdout": proc.stdout[-1200:], "stderr": proc.stderr[-1200:]}
        if proc.returncode != expect:
            raise RuntimeError(f"{name}: actual {proc.returncode} != {expect}\n{proc.stdout[-700:]}\n{proc.stderr[-400:]}")
        return proc


def write_json(path, data):
    Path(path).write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def make_target_template(path):
    """Synthetic institutional template with distinct inherited header/footer."""
    prs = Presentation()
    temporary = prs.slides.add_slide(prs.slide_layouts[6])
    for index, layout_name in enumerate(("Title Slide", "Title and Content")):
        layout = next(l for l in prs.slide_layouts if l.name == layout_name)
        for kind, y, text in (("header", 0.10, "INSTITUTION TEMPLATE · interface fixture"),
                              ("footer", 6.94, "INSTITUTION · retained footer")):
            shape = temporary.shapes.add_textbox(Inches(0.60), Inches(y), Inches(3.6), Inches(0.30))
            shape.text = text
            shape.text_frame.paragraphs[0].font.size = Pt(13 if kind == "header" else 10)
            el = copy.deepcopy(shape._element)
            el.nvSpPr.cNvPr.set("id", str(600 + index * 10 + (kind == "footer")))
            el.nvSpPr.cNvPr.set("name", "Institution " + kind)
            layout.shapes._spTree.append(el)
    slide_id = prs.slides._sldIdLst[-1]
    prs.part.drop_rel(slide_id.rId)
    prs.slides._sldIdLst.remove(slide_id)
    prs.save(str(path))


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--work", default=str(Path(tempfile.gettempdir()) / "template-format-smoke"))
    args = ap.parse_args()
    if Presentation is None:
        print("python-pptx required"); return 2
    work = Path(args.work); work.mkdir(parents=True, exist_ok=True)
    h = Harness(work)
    interface_model = ROOT / "examples/synthetic-interface/deck-model.json"
    migration_model = ROOT / "examples/synthetic-migration/deck-model.json"
    try:
        # 1. starting deck (plain, no template)
        starting = work / "starting.pptx"
        h.run("build_starting_deck", [SCRIPTS / "make_deck.py", interface_model,
                                      "--out", starting, "--report", work / "starting-build.json"])

        # 2. read-only content extraction of the starting deck
        inventory = work / "starting-inventory.json"
        h.run("extract_starting_deck", [SCRIPTS / "extract_deck_content.py", starting, "--out", inventory])
        inv = load_json(inventory)
        assert inv["slide_count"] == 6 and all(s.get("notes") is not None for s in inv["slides"])
        assert inv["theme"], "starting deck theme inventory empty"

        # 3. target institutional template
        target = work / "target-template.pptx"
        make_target_template(target)
        t_inv = work / "target-inventory.json"
        h.run("inspect_target_template", [SCRIPTS / "inspect_template.py", target, "--out", t_inv])
        ti = load_json(t_inv)
        assert ti["layout_count"] >= 2
        assert any(s.get("colors") for s in ti.get("theme_schemes", [])), "theme color scheme not extracted"

        # 4. migrate: re-type migration model into the target template
        mig_model = load_json(migration_model)
        mig_model["template_path"] = str(target.resolve())
        mig_path = work / "migrated-model.json"
        write_json(mig_path, mig_model)
        migrated = work / "migrated.pptx"
        h.run("build_migrated_deck", [SCRIPTS / "make_deck.py", mig_path,
                                      "--out", migrated, "--report", work / "migrated-build.json"])

        # 5. content read-back (native) + template/format read-back (new)
        h.run("migrated_readback", [SCRIPTS / "verify_deck.py", mig_path, migrated,
                                    "--out", work / "migrated-verify.json"])
        vreport = work / "template-verify.json"
        h.run("template_format_readback", [SCRIPTS / "verify_template.py",
                                           "--template", target, "--deck", migrated,
                                           "--model", mig_path, "--out", vreport])
        v = load_json(vreport)
        assert v["status"] == "pass", [e for e in v.get("errors", [])]
        checks = {c["id"]: c for c in v["checks"]}
        assert checks["template_parts_identical"]["pass"]
        layout_checks = [c for c in v["checks"] if c["id"].endswith("_layout_from_template")]
        assert layout_checks and all(c["pass"] for c in layout_checks)
        assert any(c["id"] == "batch_footer_present" and c["pass"] for c in v["checks"])
        assert any(c["id"] == "batch_footer_rect_uniform" and c["pass"] for c in v["checks"])

        # 6. negative probe: a mutated layout part must be detected
        corrupted = work / "corrupted.pptx"
        with zipfile.ZipFile(migrated) as src, zipfile.ZipFile(corrupted, "w", zipfile.ZIP_DEFLATED) as dst:
            for entry in src.infolist():
                content = src.read(entry.filename)
                if entry.filename.startswith("ppt/slideLayouts/") and entry.filename.endswith(".xml"):
                    content = content.replace(b"</p:sldLayout>", b" </p:sldLayout>")
                dst.writestr(entry, content)
        neg = work / "corrupted-verify.json"
        proc = subprocess.run([sys.executable, str(SCRIPTS / "verify_template.py"),
                               "--template", str(target), "--deck", str(corrupted),
                               "--model", str(mig_path), "--out", str(neg)],
                              capture_output=True, text=True, encoding="utf-8", errors="replace")
        h.steps["mutated_layout_detected"] = {"actual_returncode": proc.returncode, "expected_returncode": 1}
        assert proc.returncode == 1, proc.stdout[-600:]
        assert any(e["code"] == "template_part_changed" for e in load_json(neg)["errors"])

        result = {"status": "template_migration_checks_pass",
                  "steps": h.steps,
                  "checks": len(v["checks"]),
                  "local_boundary": "synthetic fixtures only; not a platform case, benchmark result or cross-agent comparison"}
        save_json(work / "template-smoke-summary.json", result)
        print(json.dumps({"status": result["status"], "steps": len(h.steps), "template_checks": len(v["checks"])}, ensure_ascii=False))
        return 0
    except Exception as exc:
        save_json(work / "template-smoke-summary.json", {"status": "fail", "error": str(exc), "steps": h.steps})
        print(type(exc).__name__ + ": " + str(exc)); return 1


if __name__ == "__main__":
    raise SystemExit(main())
