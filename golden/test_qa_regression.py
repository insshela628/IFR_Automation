# -*- coding: utf-8 -*-
"""QA golden-master regression gate.

Runs the REAL `_qa_validate_ab_pdf` over the SAME live PDFs and asserts the
per-PDF warnings + verdict are byte-identical to the frozen golden snapshot
(`qa_verdicts.json`). OFFLINE, read-only — never opens AutoCAD, never mutates.

WHY this lives OUTSIDE the QA module: the gate must treat QA as a black box.
If it lived inside QA, one edit could change both the behaviour and the check
that should catch it. Keeping it separate makes it a true independent net for
①(structured fault objects)/②/③ — those must NOT shift any verdict.

Pass  -> exit 0, "GATE PASS".
Fail  -> exit 1, prints each drifted PDF (added/removed warnings, verdict flip,
         and whether the PDF itself changed size = input drift vs logic drift).

Run:  python golden/test_qa_regression.py
Re-baseline (only after deliberately accepting a new golden): gen_qa_golden.py

Unattended mode (pm-automation auto_drain, daily):
  --logic-only   fail ONLY on LOGIC DRIFT (same PDF bytes, different verdict =
                 the QA code changed). MISSING / NEW / INPUT CHANGED are business
                 events (files reconverted, moved, delivered) — counted, not failed.
                 The gate still never rewrites its own baseline.
  --if-changed   skip (exit 0) when the QA code + baseline are byte-identical to
                 the last passing run (logs/qa_golden_last_pass.json). A full run
                 is ~30 min of Dropbox reads; the code changes a few times a week.
  Last line is `RESULT_JSON: {...}` for the caller.
"""
import sys, json, hashlib, time
from pathlib import Path

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
from gen_qa_golden import collect, GOLDEN, PROJECTS_ROOT, root_ok  # same source → same fidelity

LAST_PASS = HERE.parent / "logs" / "qa_golden_last_pass.json"
# What decides a verdict: the engine, the gate itself, the frozen baseline.
_FINGERPRINT_FILES = (HERE.parent / "ifr_automation_v10.py", HERE / "gen_qa_golden.py",
                      HERE / "test_qa_regression.py", GOLDEN)


def _fingerprint() -> str:
    h = hashlib.sha256()
    for f in _FINGERPRINT_FILES:
        h.update(f.name.encode())
        h.update(f.read_bytes() if f.exists() else b"<absent>")
    return h.hexdigest()[:16]


def _result(status: str, **kw) -> None:
    print("RESULT_JSON: " + json.dumps(dict(status=status, **kw), ensure_ascii=False))


def main(argv=None):
    argv = sys.argv[1:] if argv is None else argv
    logic_only, if_changed = "--logic-only" in argv, "--if-changed" in argv
    if not root_ok():
        # an absent root is "nothing scanned", not "everything missing"
        print(f"GATE ERROR — Project (EPC) root not found: {PROJECTS_ROOT}")
        _result("error", message=f"root not found: {PROJECTS_ROOT}")
        return 2
    if not GOLDEN.exists():
        print("NO GOLDEN baseline — run gen_qa_golden.py first.")
        _result("error", message="no golden baseline")
        return 2
    fp = _fingerprint()
    if if_changed:
        try:
            last = json.loads(LAST_PASS.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            last = {}
        if last.get("fingerprint") == fp:
            print(f"SKIP — QA code + baseline unchanged since last pass ({last.get('at')}).")
            _result("skip", fingerprint=fp)
            return 0
    golden = json.loads(GOLDEN.read_text(encoding="utf-8"))
    current = collect()

    drift = []
    # PDFs missing / newly appeared
    for name in sorted(set(golden) - set(current)):
        drift.append((name, "MISSING (in golden, not on disk)", None))
    for name in sorted(set(current) - set(golden)):
        drift.append((name, "NEW (on disk, not in golden)", None))

    for name in sorted(set(golden) & set(current)):
        g, c = golden[name], current[name]
        gw, cw = set(g["warnings"]), set(c["warnings"])
        if g["verdict"] != c["verdict"] or gw != cw:
            note = []
            if g["verdict"] != c["verdict"]:
                note.append(f"verdict {g['verdict']} -> {c['verdict']}")
            for w in sorted(cw - gw):
                note.append(f"+ {w}")
            for w in sorted(gw - cw):
                note.append(f"- {w}")
            input_changed = g.get("size") != c.get("size")
            tag = "INPUT CHANGED (PDF reconverted)" if input_changed \
                else "LOGIC DRIFT (same PDF, different QA result)"
            drift.append((name, tag, note))

    logic = [d for d in drift if d[1].startswith("LOGIC")]
    counts = {}
    for _, tag, _ in drift:
        k = tag.split(" (")[0]
        counts[k] = counts.get(k, 0) + 1
    # compared = PDFs whose verdict was actually checked against the baseline
    compared = len(set(golden) & set(current)) - counts.get("INPUT CHANGED", 0)
    failing = logic if logic_only else drift

    if not failing:
        if drift:
            print(f"GATE PASS (logic) — {compared} unchanged PDFs keep their verdicts; "
                  f"input drift not judged: {counts}")
        else:
            print(f"GATE PASS — {len(current)} PDFs, all verdicts + warnings match golden.")
        try:
            LAST_PASS.parent.mkdir(parents=True, exist_ok=True)
            LAST_PASS.write_text(json.dumps({"fingerprint": fp, "at": time.strftime(
                "%Y-%m-%d %H:%M"), "compared": compared, "drift": counts}), encoding="utf-8")
        except OSError:
            pass
        _result("pass", compared=compared, drift=counts, fingerprint=fp)
        return 0

    print(f"GATE FAIL — {len(failing)} PDF(s) drifted from golden:\n")
    for name, tag, note in failing:
        print(f"  [{tag}] {name}")
        for line in (note or []):
            print(f"       {line}")
    print("\nIf this drift is INTENDED, re-baseline with gen_qa_golden.py.")
    _result("fail", compared=compared, drift=counts,
            logic=[{"pdf": n, "note": (nt or [])[:3]} for n, _, nt in logic[:10]])
    return 1


if __name__ == "__main__":
    sys.exit(main())
