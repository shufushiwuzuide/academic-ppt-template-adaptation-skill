#!/usr/bin/env python3
"""run.py - single entry point for the academic-ppt-template-adaptation skill.

  prepare:  python run.py prepare --case /input/case.json --out /app/output
            writes an honest result.json skeleton + probe.json + version_log.json.
  build:    python run.py build --case /input/case.json --out /app/output
              --plan /app/work/slide_plan.json [--paper P --template T]
            runs paper_ingest -> template_inspect -> plan_check -> build_deck
            -> audit_render -> pack_result in one process.

The Agent authors /app/work/slide_plan.json between the two phases and reruns
the same build command after corrections.
"""
from __future__ import annotations
import argparse, json, os, subprocess, sys

HERE = os.path.dirname(os.path.abspath(__file__))


def run(cmd):
    return subprocess.run(cmd, capture_output=True, text=True)


def py(): return sys.executable


def load_json(p):
    with open(p, "r", encoding="utf-8-sig") as f:
        return json.load(f)


def probe_case(case_path):
    """Detect paper/template/figure candidate paths from case.json."""
    if not os.path.isfile(case_path):
        return {}, f"case not found: {case_path}"
    case = load_json(case_path)
    cand = {"paper": None, "template": None, "figures_dir": None, "case_id": None,
            "start_deck": None, "tables": []}
    for k in ("case_id", "caseId", "id", "caseID"):
        if isinstance(case.get(k), str) and case[k]:
            cand["case_id"] = case[k]
    # materials[] with explicit role hints (template / start_deck / source / figure / table):
    # the real case marks each material's role, so prefer it over filename-suffix guessing
    case_dir = os.path.dirname(os.path.abspath(case_path))

    def resolve_rel(p):
        if not p or os.path.isabs(p):
            return p
        joined = os.path.join(case_dir, p)
        return joined if os.path.isfile(joined) else p

    mats = case.get("materials") if isinstance(case.get("materials"), list) else []
    for m in mats:
        if not isinstance(m, dict):
            continue
        role = str(m.get("role_hint") or m.get("role") or "").lower()
        rel = resolve_rel(m.get("rel") or m.get("path") or "")
        if not rel:
            continue
        if role in ("template", "master", "target_template"):
            cand["template"] = rel
        elif role in ("start_deck", "starting_deck", "start", "source_deck", "current_deck"):
            cand["start_deck"] = rel
        elif role in ("source", "paper", "document", "manuscript"):
            cand["paper"] = rel
        elif role in ("figure", "fig", "image"):
            cand["figures_dir"] = cand["figures_dir"] or rel
        elif role in ("table", "data"):
            cand["tables"].append(rel)
    # inputs{} (source_pdf / template_pptx / starting_deck) is another material location
    inputs = case.get("inputs") if isinstance(case.get("inputs"), dict) else {}
    for src_key, dst_key in (("source_pdf", "paper"), ("paper", "paper"),
                             ("template_pptx", "template"), ("template", "template"),
                             ("starting_deck", "start_deck"), ("start_deck", "start_deck")):
        if not cand[dst_key] and isinstance(inputs.get(src_key), str) and inputs[src_key]:
            cand[dst_key] = resolve_rel(inputs[src_key])
    # scan case dict for path-like values
    def scan(node):
        if isinstance(node, dict):
            for k, v in node.items():
                if isinstance(v, str) and v and any(x in k.lower() for x in
                                                    ("paper", "pdf", "template", "ppt", "deck", "figure", "fig")):
                    if v.lower().endswith((".pdf", ".docx", ".txt", ".md", ".tex")) and not cand["paper"]:
                        cand["paper"] = v
                    elif v.lower().endswith((".pptx", ".potx")) and not cand["template"]:
                        cand["template"] = v
                scan(v)
        elif isinstance(node, list):
            for x in node:
                scan(x)
    scan(case)
    # input constraints (audience/duration/page count) and the score evidence scope the task
    # says each case carries — surface them so the Agent covers every review checkpoint
    def find(node, keys, out):
        if isinstance(node, dict):
            for k, v in node.items():
                kl = k.lower()
                if any(t in kl for t in keys):
                    out[k] = v
                find(v, keys, out)
        elif isinstance(node, list):
            for x in node:
                find(x, keys, out)
    constraints = {}
    find(case, ("audience", "duration", "time_budget", "timebudget", "time_minutes",
                "page_limit", "page_count", "pagecount", "slide_count", "slide_limit",
                "target_slide_count", "font_size_floor", "min_font_size_pt", "caption_numbering",
                "language"),
         constraints)
    scope = {}
    find(case, ("evidence_scope", "score_scope", "review_scope", "evaluation_scope",
                "evidence_requirements", "rubric", "checklist", "review_checkpoint"), scope)
    cand["constraints"] = constraints
    cand["evidence_scope"] = scope
    # also look for files in /input
    if not cand["paper"] or not cand["template"]:
        for d in ("/input", "."):
            if not os.path.isdir(d):
                continue
            for root, _, files in os.walk(d):
                for f in files:
                    low = f.lower()
                    if not cand["paper"] and low.endswith((".pdf", ".docx", ".tex", ".md", ".txt")):
                        cand["paper"] = os.path.join(root, f)
                    if not cand["template"] and low.endswith((".pptx", ".potx")):
                        cand["template"] = os.path.join(root, f)
    return cand, None


def prepare(args):
    os.makedirs(args.out, exist_ok=True)
    cand, problem = probe_case(args.case)
    case = load_json(args.case) if os.path.isfile(args.case) else {}
    # record the tools the platform actually declares/provides (task: environment/resources.yaml)
    try:
        import toolchain
        tools = toolchain.probe_all()
    except Exception as e:  # noqa: BLE001
        tools = {"error": f"{type(e).__name__}: {e}"}
    with open(os.path.join(args.out, "toolchain_probe.json"), "w", encoding="utf-8") as f:
        json.dump(tools, f, ensure_ascii=False, indent=2)
    keys = []
    oc = case.get("output_contract") or case.get("outputContract")
    if isinstance(oc, dict):
        keys = list(oc.keys())
    elif isinstance(oc, list):
        keys = [x if isinstance(x, str) else (x.get("name") or "?") for x in oc]
    cid = cand.get("case_id") or (case.get("case_id") or case.get("id"))

    result = {"case_id": cid, "status": "running"}
    nr = {}
    for k in keys:
        result[k] = None; nr[k] = "not yet produced; fill slide_plan.json then run build"
    result["sources"] = []
    result["uncertainty"] = []
    if problem:
        result["uncertainty"].append({"item": "input", "reason": problem})
    if isinstance(tools, dict):
        declared = tools.get("declared_tools") or []
        missing = [k for k, v in (tools.get("jobs") or {}).items() if not v.get("name")]
        result["declared_platform_tools"] = declared
        if not tools.get("resources_yaml"):
            result["uncertainty"].append({"item": "environment",
                                          "reason": "environment/resources.yaml not found; used local fallbacks"})
        if missing:
            result["uncertainty"].append({"item": "toolchain",
                                          "reason": f"no backend yet for: {', '.join(missing)}"})
    result["null_reasons"] = nr
    result["change_records"] = [{"time": __import__("datetime").datetime.now(
        __import__("datetime").timezone.utc).astimezone().isoformat(timespec="seconds"),
        "step": "prepare", "action": "run.py prepare"}]
    with open(os.path.join(args.out, "result.json"), "w", encoding="utf-8") as f:
        json.dump(result, f, ensure_ascii=False, indent=2)
    with open(os.path.join(args.out, "case_probe.json"), "w", encoding="utf-8") as f:
        json.dump({"candidates": cand, "contract_fields": keys, "problem": problem}, f,
                  ensure_ascii=False, indent=2)
    with open(os.path.join(args.out, "version_log.json"), "w", encoding="utf-8") as f:
        json.dump({"status": "prepared", "steps": []}, f, ensure_ascii=False, indent=2)
    print(json.dumps({"status": "prepared", "candidates": cand,
                      "contract_fields": keys, "problem": problem}, ensure_ascii=False, indent=2))
    return 0


def build(args):
    os.makedirs(args.out, exist_ok=True)
    os.makedirs(args.work, exist_ok=True)
    cand, problem = probe_case(args.case)
    paper = args.paper or cand.get("paper")
    template = args.template or cand.get("template")
    plan = args.plan
    steps = {}

    def step(name, cmd):
        r = run(cmd)
        steps[name] = r.returncode
        if r.returncode != 0:
            print(json.dumps({"status": "failed", "step": name, "detail": r.stderr[-600:]},
                             ensure_ascii=False, indent=2))
            return None, r
        return r, None

    if not plan or not os.path.isfile(plan):
        print(json.dumps({"status": "error", "reason": "slide_plan.json not found; author it first"},
                         ensure_ascii=False))
        return 2

    # 1. ingest paper
    ingest_dir = os.path.join(args.work, "ingest")
    r, e = step("paper_ingest", [py(), os.path.join(HERE, "paper_ingest.py"),
                                 "--input", paper, "--out-dir", ingest_dir]) if paper else (None, None)
    paper_text = os.path.join(ingest_dir, "paper_text.json") if paper else None

    # 2. template inspect
    tprof = os.path.join(args.work, "template_profile.json")
    if template:
        r, e = step("template_inspect", [py(), os.path.join(HERE, "template_inspect.py"),
                                         "--template", template, "--out", tprof])
        if e:
            tprof = None

    # 3. plan check
    r, e = step("plan_check", [py(), os.path.join(HERE, "plan_check.py"), plan,
                               "--out", os.path.join(args.work, "plan_check.json")])
    if e:
        return 1

    # 3.5 evidence verification (warn-only; report still written)
    if paper_text and os.path.isfile(paper_text):
        step("verify_evidence", [py(), os.path.join(HERE, "verify_evidence.py"),
                                 "--plan", plan, "--paper-text", paper_text,
                                 "--out", os.path.join(args.out, "evidence_verify_report.json")])

    # 4. build deck
    deck = os.path.join(args.out, "deck.pptx")
    emap = os.path.join(args.out, "evidence_map.json")
    inh = os.path.join(args.out, "inheritance_report.json")
    brep = os.path.join(args.out, "build_report.json")
    cmd = [py(), os.path.join(HERE, "build_deck.py"), "--plan", plan, "--out", deck,
           "--evidence-map-out", emap, "--inheritance-out", inh, "--build-report-out", brep]
    if template:
        cmd += ["--template", template]
    r, e = step("build_deck", cmd)
    if e:
        return 1

    # 4.5 read-back verification (the deck must actually carry the planned content)
    vrep = os.path.join(args.out, "verification.json")
    step("verify_deck", [py(), os.path.join(HERE, "verify_deck.py"),
                         "--plan", plan, "--pptx", deck, "--out", vrep])

    # 5. audit + render
    arep = os.path.join(args.out, "audit_report.json")
    r, e = step("audit_render", [py(), os.path.join(HERE, "audit_render.py"),
                                 "--pptx", deck, "--out-dir", args.out,
                                 "--plan", plan, "--evidence-map", emap, "--out", arep,
                                 "--template", template or "",
                                 "--expected-slides", str(len((load_json(plan) or {}).get("slides") or []))])
    # audit fail is not fatal (render may be unavailable)

    # 6. pack result
    pdf = os.path.join(args.out, "deck.pdf")
    status = "completed" if (os.path.isfile(deck) and os.path.isfile(pdf)) else \
             ("partial" if os.path.isfile(deck) else "failed")
    cmd = [py(), os.path.join(HERE, "pack_result.py"), "--case", args.case, "--out", args.out,
           "--status", status, "--pptx", deck,
           "--evidence-map", emap, "--inheritance", inh, "--audit", arep,
           "--build-report", brep, "--plan", plan,
           "--version-log", os.path.join(args.out, "version_log.json"),
           "--paper-text", paper_text or "",
           "--toolchain", os.path.join(ingest_dir, "toolchain_report.json"),
           "--time-budget", arep,
           "--paper", paper or "", "--template", template or ""]
    if os.path.isfile(pdf):
        cmd += ["--pdf", pdf]
    r, e = step("pack_result", cmd)

    # write version log
    vlog = {"status": "completed" if status == "completed" else "completed_with_review",
            "steps": steps, "problem": problem}
    with open(os.path.join(args.out, "version_log.json"), "w", encoding="utf-8") as f:
        json.dump(vlog, f, ensure_ascii=False, indent=2)

    print(json.dumps({"status": status, "steps": steps, "deck": deck,
                      "pdf": pdf if os.path.isfile(pdf) else None,
                      "problem": problem}, ensure_ascii=False, indent=2))
    return 0


def edit(args):
    """Source-preserving edit of an existing starting deck (edit/adapt case)."""
    os.makedirs(args.out, exist_ok=True)
    r = run([py(), os.path.join(HERE, "edit_deck.py"),
             "--start", args.start, "--plan", args.plan, "--out", args.deck,
             "--report", os.path.join(args.out, "edit_report.json"),
             "--change-log", os.path.join(args.out, "change_log.jsonl")])
    # render the edited deck too
    run([py(), os.path.join(HERE, "audit_render.py"),
         "--pptx", args.deck, "--out-dir", args.out,
         "--out", os.path.join(args.out, "audit_report.json")])
    print(json.dumps({"status": "ok" if r.returncode == 0 else "edit_failed",
                      "deck": args.deck,
                      "report": os.path.join(args.out, "edit_report.json")},
                     ensure_ascii=False, indent=2))
    return r.returncode


def extract_start(args):
    """Dump a starting deck's per-slide content so it can be migrated into a NEW
    template via build (cross-template adaptation, not just in-place edits)."""
    os.makedirs(args.out, exist_ok=True)
    r = run([py(), os.path.join(HERE, "edit_deck.py"),
             "--start", args.start, "--extract",
             "--out", os.path.join(args.out, "start_deck_content.json")])
    if r.returncode != 0:
        print(json.dumps({"status": "extract_failed", "detail": r.stderr[-400:]},
                         ensure_ascii=False, indent=2))
        return r.returncode
    print(json.dumps({"status": "extracted",
                      "content": os.path.join(args.out, "start_deck_content.json"),
                      "next": "author slide_plan.json from the extracted content, then run.py build --template <new.pptx>"},
                     ensure_ascii=False, indent=2))
    return 0


def main():
    ap = argparse.ArgumentParser()
    sub = ap.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("prepare"); p.add_argument("--case", default="/input/case.json")
    p.add_argument("--out", default="/app/output")
    b = sub.add_parser("build"); b.add_argument("--case", default="/input/case.json")
    b.add_argument("--out", default="/app/output"); b.add_argument("--work", default="/app/work")
    b.add_argument("--plan", required=True)
    b.add_argument("--paper", default=None); b.add_argument("--template", default=None)
    e = sub.add_parser("edit"); e.add_argument("--start", required=True)
    e.add_argument("--plan", required=True)
    e.add_argument("--out", default="/app/output")
    e.add_argument("--deck", default=None)
    x = sub.add_parser("extract-start"); x.add_argument("--start", required=True)
    x.add_argument("--out", default="/app/output")
    args = ap.parse_args()
    if args.cmd == "prepare":
        sys.exit(prepare(args))
    if args.cmd == "edit":
        if not args.deck:
            args.deck = os.path.join(args.out, "deck.pptx")
        sys.exit(edit(args))
    if args.cmd == "extract-start":
        sys.exit(extract_start(args))
    sys.exit(build(args))


if __name__ == "__main__":
    main()
