# ISO/IEC 7816 Smart Cards — Engineering Keynote (5-Member Team)

Unified **5-member** *ISO/IEC 7816 Smart Cards: Architecture, Communication & Applications* presentation built with modular **Python (`python-pptx` + native PowerPoint COM animations)**, locked to `templates/base_template.pptx` (Dark Navy `#07111F`, Cyan `#24D5F2`, Gold `#E3B359`, Emerald `#10B981`, `Gatwick Bold` titles, `Inter` body, `Consolas` monospace).

> **Every contributor & AI agent MUST read [`AGENTS.md`](./AGENTS.md) and `.agents/skills/pptx/SKILL.md` before editing any file.**

---

## Quick Start for Team Members (Fork & Edit Your Part)

1. **Fork this repo** on GitHub, then clone your fork:
   ```bash
   git clone https://github.com/omararafa295-cmd/iso7816_smart_cards_presentation.git
   cd iso7816_smart_cards_presentation
   pip install -r requirements.txt
   ```
2. **Create a branch for your part (zero merge conflicts):**
   ```bash
   git checkout -b part-0N-update
   ```
3. **Edit ONLY your owned file (`parts/part_0N_*.py`)** — **both** your slide layout code AND your Egyptian Arabic speaker notes (`NOTES = { ... }`) live right inside your file!
   - Or prompt your AI coding agent (Antigravity / Cursor / Claude Code / Codex):
     > *"Read `AGENTS.md` and `.agents/skills/pptx/SKILL.md`, inspect `core/`, and update my speaker notes or slides ONLY in `parts/part_0N_*.py`. Do not modify any other file or change the locked theme."*
4. **Build & validate ONLY your part:**
   ```powershell
   python build.py --part N --validate
   .\scripts\render_qa.ps1 -InputPptx dist\part_0N_preview.pptx -OutDir dist\qa_part_0N
   ```
5. **Commit, push to your fork, and open a Pull Request!**

---

## Team Part Ownership (5 Members — 32 Slides Total)

| Part | Slides | Member | Topic | Owned File (Slides + Notes) |
| :---: | :---: | :--- | :--- | :--- |
| **00** | `01–02` | *Team Shared* | Cover & 5-Stage Roadmap | `parts/part_00_intro.py` |
| **01** | `03–07` | **Omar Mounir Mohamed Arafa** | SoC Architecture, Interfaces & Parts 1–15 Status | `parts/part_01_soc_standards.py` |
| **02** | `08–13` | **Omar Mohamed Fawzy** | Physical Form Factors, C1–C8 Pads, Electrical & Reset | `parts/part_02_physical_signals.py` |
| **03** | `14–19` | **Amr Khaled Hesseny** | ATR Structure, PPS Negotiation & Timing Equations | `parts/part_03_atr_pps_timing.py` |
| **04** | `20–25` | **Anas Mohamed Ahmed** | APDU Cases 1–4, SW1–SW2 & T=0 / T=1 Transport | `parts/part_04_apdu_transport.py` |
| **05** | `26–32` | **Mohamed Nabil** | Crypto, MF/DF/EF, Security, Apps, References & Q&A | `parts/part_05_security_apps.py` |

> **Target speaking time:** ~5 minutes per member (~25–30 minutes total).

---

## Full Deck Compilation (Repo Lead)

```powershell
# Build + OOXML validation + layout/overlap audit:
python build.py --validate

# Build + apply PowerPoint COM Fade/Wipe animations:
python build.py --validate --animate

# Export QA PNG renders + combined 3-column grid.png:
.\scripts\render_qa.ps1
```

Outputs:
- `dist/ISO_IEC_7816_Smart_Cards_Final_Animated.pptx` — Final 32-slide animated keynote
- `references/ISO_IEC_7816_References.txt` — Plain-text verified references (matches Slide 31)
