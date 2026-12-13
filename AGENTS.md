# AGENTS.md — ISO/IEC 7816 Smart Cards Presentation

> **Universal Agent & Contributor Contract** (Antigravity, Claude Code, Cursor, Codex, and human contributors).
> Read this entire file **before** modifying any file in this repository.

---

## 1. Project Context

- **Topic:** *ISO/IEC 7816 Protocol — Smart Cards: Architecture, Communication & Applications*
- **Supervisor:** Dr. Ahmed Othman
- **Team Size:** **5 Members** (`32` slides total, `20.0" × 11.25"` widescreen `16:9`)
- **Strict Part Isolation:** Each contributor (and their AI agent) edits **ONLY their assigned `parts/part_0N_*.py`** file. Every part file contains **both** its slide builders AND its Egyptian Arabic `NOTES = { ... }` dictionary.

---

## 2. Mandatory Agent Startup Protocol

1. **Read Project Skills First:** Read `.agents/skills/pptx/SKILL.md` in full before editing slides.
   - *Stack Note:* Use **Python (`python-pptx` + `core/`)** so all 5 parts compile cleanly into one unified animated `.pptx` via `build.py`.
2. **Inspect the Shared Core:** Read `core/theme.py`, `core/engine.py`, and `core/notes.py`. Never hardcode colors, fonts, or break auto-fit bounds.
3. **Never Modify Locked Files:** Do **NOT** edit `core/*`, `templates/*`, `assets/*`, or another teammate's `parts/part_0M_*.py` unless explicitly requested by the repo lead.

---

## 3. Locked Design System (`core/theme.py` & `core/engine.py`)

- **Palette:** Background `#07111F`, Surface `#0C1D36`, Elevated `#13294B`, Frame `#0A182E`, Border `#213F68`, Cyan `#24D5F2`, Gold `#E3B359`, Emerald `#10B981`, Coral `#F87171`, Text `#EAF2FF`, Muted `#98ADCC`.
- **Typography:**
  - Slide Titles: `Gatwick Bold` (embedded in `templates/base_template.pptx`). Because `Gatwick Bold` is ultra-wide (~`0.80 em`), `CreativeSlide.reset_to_header()` auto-fits every title to **1 single line** (`21–26.5pt`).
  - Body / Card Headings / Kickers: `Inter` (`13.5pt` tracked kicker, `20–24pt` headings, `19–22pt` body).
  - Hex bytes, APDUs, ATR fields, pins, equations: inline backticks `` `0x3B` `` rendered automatically in `Consolas` monospace.
- **Speaker Notes (`NOTES`):** Pure spoken Egyptian Arabic (no metadata headers like `[الفرد 1 | الوقت: ...]`). `core/notes.py` automatically applies OOXML `rtl="1"` + `algn="r"` and `\u200E` BiDi isolation around English tokens.

---

## 4. Technical Accuracy Rules (Do Not Break)

- Keep **all 32 slides** in exact order (`01–32`).
- **ISO/IEC 7816-1:2011** is **withdrawn** (Aug 2024) and consolidated into **ISO/IEC 7810:2019 + Amd 1:2024**.
- **ISO/IEC 7816-3 Amd 1:2025** adds further voltage classes beyond A/B/C; start class depends on the application standard (e.g., EMV contact terminals use `5 V`).
- **Active Shield / Sensors / Encrypted Bus** are **optional / implementation-dependent** (not universal across all 7816 cards).
- **Java Card firewall** = software isolation in the VM; a hardware MPU may add memory isolation on some chips.
- **T=1** is common in PKI/eID cards; EMV allows T=0 or T=1; ePassports are contactless (`ISO 14443`, `T=CL`).
- **FIDO2 / WebAuthn (`CTAP2/CBOR`)** is its own protocol and does not use the 7816 file system or applets; over NFC it is carried in 7816-4-style APDUs.
- **848 kbps** applies to `ISO 14443` only; antenna coils are embedded in a PVC inlay.
- **ISO/IEC 7816-6 / -9 Amd 1:2026** add data elements/objects for quantum-safe keys.
- First-make/last-break `C5 GND` is a **reader-socket spring-contact design practice**.

---

## 5. Mandatory Verification Before Opening a PR

```powershell
# 1. Build & validate your part:
python build.py --part N --validate

# 2. Render preview PNGs & inspect visually (Windows + PowerPoint):
.\scripts\render_qa.ps1 -InputPptx dist\part_0N_preview.pptx -OutDir dist\qa_part_0N

# 3. Repo Lead (full deck + layout audit + animations):
python build.py --validate --animate
```
Zero OOXML errors, zero text overlaps, zero wrapped titles, and zero clipped badges!
