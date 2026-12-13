"""Master Presentation Compiler for ISO/IEC 7816 Smart Cards (5-Member Team).

Usage:
    python build.py                        # Build complete 32-slide deck (dist/ISO_IEC_7816_Unanimated.pptx)
    python build.py --part 2               # Build only Part 2 preview (dist/part_02_preview.pptx)
    python build.py --part 2 --validate    # Build Part 2 + run OOXML validate.py + audit_layout.py
    python build.py --validate             # Build full deck + run OOXML validate.py + audit_layout.py
    python build.py --animate              # Build + apply PowerPoint COM animations -> dist/ISO_IEC_7816_Smart_Cards_Final_Animated.pptx
    python build.py --list                 # Show all 5 team parts and owned files
"""

from __future__ import annotations

import argparse
import importlib
import json
import subprocess
import sys
from pathlib import Path

from pptx import Presentation

from core.engine import CreativeSlide
from core.notes import apply_rtl_notes, patch_notes_master_rtl
from core.theme import BASE_TEMPLATE, REPO_ROOT

DIST_DIR = REPO_ROOT / "dist"
VALIDATE_SCRIPT = REPO_ROOT / ".agents" / "skills" / "pptx" / "scripts" / "office" / "validate.py"
AUDIT_SCRIPT = REPO_ROOT / "scripts" / "audit_layout.py"
ANIM_SCRIPT = REPO_ROOT / "scripts" / "animate_and_render.ps1"

INTRO_PART = ("parts.part_00_intro", "build_part_00", "Team Shared", "Cover & 5-Stage Roadmap")
PARTS_REGISTRY = {
    1: ("parts.part_01_soc_standards", "build_part_01", "Omar Mounir Mohamed Arafa", "SoC Architecture, Interfaces & Standards Ecosystem"),
    2: ("parts.part_02_physical_signals", "build_part_02", "Omar Mohamed Fawzy", "Physical Form Factors, C1–C8 Pads & Signals"),
    3: ("parts.part_03_atr_pps_timing", "build_part_03", "Amr Khaled Hesseny", "ATR Structure, PPS Negotiation & Timing Equations"),
    4: ("parts.part_04_apdu_transport", "build_part_04", "Anas Mohamed Ahmed", "APDU Architecture, SW1–SW2 & T=0 / T=1 Transport"),
    5: ("parts.part_05_security_apps", "build_part_05", "Mohamed Nabil", "Crypto, MF/DF/EF, Security, Apps & References"),
}


def _drop_slides_except(prs: Presentation, keep_1based: set[int]) -> None:
    """Remove slides not in `keep_1based` from a single-part preview presentation."""
    sldIdLst = prs.slides._sldIdLst
    r_ns = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
    to_remove = []
    for idx, sldId in enumerate(list(sldIdLst), 1):
        if idx not in keep_1based:
            to_remove.append((sldId, sldId.get(f"{r_ns}id")))
    for sldId, rid in to_remove:
        sldIdLst.remove(sldId)
        if rid and rid in prs.part.rels:
            prs.part.drop_rel(rid)


def build_deck(part_only: int | None = None, out_path: Path | None = None) -> tuple[Path, Path]:
    DIST_DIR.mkdir(parents=True, exist_ok=True)
    prs = Presentation(str(BASE_TEMPLATE))
    cs_list = [CreativeSlide(s, i + 1) for i, s in enumerate(prs.slides)]

    selected = [INTRO_PART] + [PARTS_REGISTRY[n] for n in sorted(PARTS_REGISTRY)]
    if part_only is not None:
        selected = [PARTS_REGISTRY[part_only]]
        print(f"Building single-part preview: Part {part_only:02d}")
    else:
        print("Building full 32-slide deck (Intro + Parts 01–05):")

    keep_1based: set[int] = set()
    anim_plan: list[dict] = []
    for mod_name, fn_name, owner, topic in selected:
        mod = importlib.import_module(mod_name)
        fn = getattr(mod, fn_name)
        fn(cs_list)
        snums: list[int] = list(mod.SLIDE_NUMBERS)
        notes_map: dict[int, str] = mod.NOTES
        for snum in snums:
            cs = cs_list[snum - 1]
            cs.end()
            if snum in notes_map:
                apply_rtl_notes(cs.slide, notes_map[snum])
            keep_1based.add(snum)
        print(f"  Slides {snums[0]:02d}–{snums[-1]:02d} | {topic} ({owner})")

    patch_notes_master_rtl(prs)

    if part_only is not None:
        ordered = sorted(keep_1based)
        for new_idx, old_num in enumerate(ordered, 1):
            anim_plan.append({"slide": new_idx, "groups": cs_list[old_num - 1].groups})
        _drop_slides_except(prs, keep_1based)
        target = out_path or (DIST_DIR / f"part_{part_only:02d}_preview.pptx")
        plan_path = DIST_DIR / f"part_{part_only:02d}_anim_plan.json"
    else:
        for idx, cs in enumerate(cs_list, 1):
            anim_plan.append({"slide": idx, "groups": cs.groups})
        target = out_path or (DIST_DIR / "ISO_IEC_7816_Unanimated.pptx")
        plan_path = DIST_DIR / "anim_plan_32.json"

    prs.save(str(target))
    plan_path.write_text(json.dumps(anim_plan, indent=2), encoding="utf-8")
    print(f"\nSaved: {target} ({len(prs.slides)} slide(s))")
    return target, plan_path


def run_validation(pptx_path: Path, full_audit: bool = False) -> int:
    rc = 0
    if VALIDATE_SCRIPT.exists():
        print(f"\nRunning OOXML validation on {pptx_path.name} ...")
        rc |= subprocess.run([sys.executable, str(VALIDATE_SCRIPT), str(pptx_path)]).returncode
    else:
        print(f"[WARN] validate.py not found at {VALIDATE_SCRIPT}")
        rc = 1
    if full_audit and AUDIT_SCRIPT.exists():
        print(f"\nRunning layout & overlap audit on {pptx_path.name} ...")
        rc |= subprocess.run([sys.executable, str(AUDIT_SCRIPT), str(pptx_path)]).returncode
    return rc


def main() -> int:
    parser = argparse.ArgumentParser(description="Build ISO/IEC 7816 Smart Cards PPTX presentation.")
    parser.add_argument("--part", type=int, choices=range(1, 6), metavar="1..5", help="Build only one member part preview")
    parser.add_argument("--out", type=Path, help="Optional custom output .pptx path")
    parser.add_argument("--validate", action="store_true", help="Run OOXML validate.py (and layout audit for full deck)")
    parser.add_argument("--animate", action="store_true", help="Apply PowerPoint COM animations (Windows + PowerPoint required)")
    parser.add_argument("--list", action="store_true", help="List all 5 team parts and owners")
    args = parser.parse_args()

    if args.list:
        print("ISO/IEC 7816 Smart Cards — 5-Member Team Parts:")
        print(f"  Intro   | parts/part_00_intro.py             | Slides 01–02 | Team Shared")
        for num, (mod_name, _, owner, topic) in PARTS_REGISTRY.items():
            fp = mod_name.replace(".", "/") + ".py"
            print(f"  Part {num:02d} | {fp:36s} | {topic:48s} | {owner}")
        return 0

    out_file, plan_file = build_deck(part_only=args.part, out_path=args.out)

    rc = 0
    if args.validate:
        rc |= run_validation(out_file, full_audit=(args.part is None))

    if args.animate:
        final_out = args.out or (
            DIST_DIR / f"part_{args.part:02d}_animated.pptx"
            if args.part is not None
            else DIST_DIR / "ISO_IEC_7816_Smart_Cards_Final_Animated.pptx"
        )
        cmd = [
            "powershell", "-ExecutionPolicy", "Bypass", "-File", str(ANIM_SCRIPT),
            "-InputPptx", str(out_file),
            "-PlanJson", str(plan_file),
            "-OutputPptx", str(final_out),
        ]
        rc |= subprocess.run(cmd).returncode
    return rc


if __name__ == "__main__":
    raise SystemExit(main())
