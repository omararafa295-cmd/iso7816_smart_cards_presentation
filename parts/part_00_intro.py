"""Part module: Shared Intro (Cover & 5-Stage Roadmap)
Owner: Team Shared
Slides: 01–02

Edit ONLY this file when working on your branch/fork.
Both slide layout code and Egyptian Arabic speaker notes (`NOTES`) live here.
"""

from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from core.engine import CreativeSlide, style_run
from core.theme import TITLE_FONT, BODY_FONT

SLIDE_NUMBERS = [1, 2]

# Egyptian Arabic speaker notes (applied with RTL BiDi protection during build)
NOTES: dict[int, str] = {
    1: "السلام عليكم يا دكتور أحمد، السلام عليكم يا شباب.\nالنهارده إن شاء الله هنتكلم عن واحد من أهم البروتوكولات في عالم الـ Embedded Systems والـ Security، وهو بروتوكول ISO/IEC 7816 الخاص بالـ Smart Cards.\nمعاكم الفريق: عمر منير، عمر محمد فوزي، عمرو خالد، أنس محمد، ومحمد نبيل، تحت إشراف دكتور أحمد عثمان.\nقسمنا العرض على خمس أجزاء، كل واحد فينا هياخد حوالي خمس دقايق عشان نغطي الموضوع من أول الـ Silicon لحد الـ Applications والـ Security.\nيلا نبدأ بأول سؤال: إيه هي الـ Smart Card أصلاً؟",
    2: "أول حاجة لازم نوضحها إن الـ Smart Card مش مجرد كارت ميموري بيتخزن عليه داتا وخلاص، دي عبارة عن Microcomputer كامل ومتكامل محطوط في حجم ضُفر الصباع، جواه CPU و Mask ROM للـ OS و SRAM للعمليات المؤقتة و EEPROM أو Flash للتخزين الدائم.\nالكارت ده بيشتغل بنظام Passive Responder، يعني مفيش جواه بطارية خالص، بياخد الـ VCC والـ Clock من الـ Reader اللي بنسميه IFD، وما بينطقش ولا ينفذ أي أمر غير لما الـ Host يبعتله.\nودول الخمس مراحل اللي هنمشي عليهم النهارده: أولاً الـ SoC والستاندردز، ثانياً الـ Physical & Electrical Signals، ثالثاً الـ ATR والـ PPS، رابعاً الـ APDUs وبروتوكولات T=0 و T=1، وخامساً الـ Security والتطبيقات.\nتعالوا نفرق بسرعة بين الـ Memory Cards القديمة والـ Microprocessor Cards."
}


def build_part_00(cs_list: list[CreativeSlide]) -> None:
    """Populate slides 01–02 in-place on `cs_list`."""
    # ==========================================================================
    # SLIDE 01 — Full-Bleed Hero Cover (Enhanced Typography & Team Pills)
    # ==========================================================================
    cs = cs_list[0]
    s1_map = {sh.shape_id: sh for sh in cs.slide.shapes}
    old_t = cs.slide._element.find("{http://schemas.openxmlformats.org/presentationml/2006/main}timing")
    if old_t is not None:
        cs.slide._element.remove(old_t)
    # Remove old small bottom text boxes (12, 15, 21, 22, 23) and replace with rich presenter showcase!
    spTree = cs.slide.shapes._spTree
    for sid in (12, 15, 21, 22, 23):
        if sid in s1_map:
            spTree.remove(s1_map[sid]._element)
    # Upgrade title/subtitle sizes
    for sid in (9, 18, 19, 20):
        if sid in s1_map:
            cs.groups.append({"effect": "fade", "ids": [sid]})
    if 18 in s1_map:
        s1_map[18].top = int(2.10 * 914400)
        s1_map[18].width = int(10.80 * 914400)
        s1_map[18].height = int(2.35 * 914400)
    if 19 in s1_map:
        s1_map[19].width = int(11.20 * 914400)
        s1_map[19].height = int(0.36 * 914400)
        for r in s1_map[19].text_frame.paragraphs[0].runs:
            style_run(r, BODY_FONT, 14.0, "cyan", bold=True)
    if 20 in s1_map:
        s1_map[20].top = int(4.60 * 914400)
        s1_map[20].width = int(10.8 * 914400)
        s1_map[20].height = int(0.85 * 914400)
        for r in s1_map[20].text_frame.paragraphs[0].runs:
            style_run(r, BODY_FONT, 25.0, "cyan", bold=True)

    # Rich bottom glass/navy presenter bar with 5 team badges!
    cs.begin("wipe")
    cs.box(0.80, 7.35, 18.40, 3.25, fill="surface", border="border", border_pt=1.3, radius=18)
    cs.box(0.80, 7.35, 0.10, 3.25, fill="gold", border=None, radius=3)
    cs.text(1.16, 7.54, 10.5, 0.42, "SUPERVISED BY DR. AHMED OTHMAN", pt=22.0, col="gold", bold=True)
    cs.pill(12.20, 7.50, 6.70, 0.46, "Computer & Systems  •  Embedded Systems", fill="surface2", border="cyan", col="cyan", pt=16.5)

    members = [
        ("01  Omar Mounir Arafa", "cyan"),
        ("02  Omar Mohamed Fawzy", "gold"),
        ("03  Amr Khaled Hesseny", "cyan"),
        ("04  Anas Mohamed Ahmed", "gold"),
        ("05  Mohamed Nabil", "cyan"),
    ]
    mw = (17.70 - 4 * 0.22) / 5.0
    for idx, (mname, mcol) in enumerate(members):
        cs.pill(1.16 + idx * (mw + 0.22), 8.20, mw, 0.92, mname, fill="surface2", border=mcol, col="white", pt=18.5)
    cs.text(1.16, 9.38, 17.70, 0.96, "Complete 5-Stage Engineering Deep Dive: Silicon SoC  •  C1–C8 Electrical  •  ATR & PPS  •  APDUs & T=0/T=1  •  Crypto, CC & 5G/EMV", pt=19.5, col="muted", align=PP_ALIGN.LEFT)
    cs.end()

    # ==========================================================================
    # SLIDE 02 — Asymmetric Bento Top + 5 Connected Chevron Pillars
    # ==========================================================================
    cs = cs_list[1]
    cs.reset_to_header(title="Smart Card Definition & 5-Stage Engineering Roadmap")
    cs.card(
        0.80, 1.66, 10.70, 2.72,
        "POCKET-SIZED PASSIVE MICROCOMPUTER",
        "Ultra-thin silicon `SoC` (`CPU` + `ROM` + `SRAM` + `EEPROM`/Flash) powered & clocked solely by the host `IFD`—zero battery.",
        accent="cyan", badge="MASTER–SLAVE", head_pt=24.0, body_pt=22.0,
    )
    cs.card(
        11.80, 1.66, 7.40, 2.72,
        "ZERO-EXPORT KEY VAULT",
        "Private cryptographic keys generate & execute inside isolated `NVM`—never exported in plaintext.",
        accent="gold", badge="SECURITY CORE", head_pt=24.0, body_pt=22.0,
    )

    stages = [
        ("01", "SoC & Ecosystem", "MCU vs. memory cards, dual-interface & `Parts 1–15` status.", "Omar Mounir", "cyan"),
        ("02", "Physical & Signals", "`ID-1` to `MFF2`, `C1–C8` pads, `A/B/C` classes & `Reset`.", "Omar Fawzy", "gold"),
        ("03", "ATR & PPS Timing", "`≤33 B` `ATR`, `TS`/`T0`, `PPS` speedup & `ETU` equations.", "Amr Khaled", "cyan"),
        ("04", "APDU & Transport", "Cases `1–4`, `SW1–SW2` & `T=0` byte vs. `T=1` block links.", "Anas Mohamed", "gold"),
        ("05", "Security & Apps", "Crypto/`TRNG`, `MF/DF/EF`, `CC` `TOE`, `EMV`, `5G` & `PQC`.", "Mohamed Nabil", "emerald"),
    ]
    cs.begin("wipe")
    sgap = 0.28
    sw = (18.40 - 4 * sgap) / 5.0
    for idx, (num, stit, sdesc, spkr, scol) in enumerate(stages):
        sx = 0.80 + idx * (sw + sgap)
        cs.box(sx, 4.68, sw, 5.86, fill="surface", border=scol if idx == 0 else "border", border_pt=1.4 if idx == 0 else 1.1, radius=16)
        cs.box(sx, 4.68, sw, 0.09, fill=scol, border=None, radius=3)
        cs.pill(sx + 0.22, 4.98, 1.15, 0.62, num, fill="surface2", border=scol, col=scol, pt=24.0)
        cs.text(sx + 0.22, 5.82, sw - 0.44, 0.86, stit, pt=23.5, col="white", bold=True, line_spc=1.10)
        cs.text(sx + 0.22, 6.80, sw - 0.44, 2.75, sdesc, pt=20.5, col="text", mono_col=scol, line_spc=1.22)
        cs.pill(sx + 0.22, 9.84, sw - 0.44, 0.46, spkr, fill="bg", border=scol, col=scol, pt=16.5)
        if idx < 4:
            cs.line(sx + sw + 0.03, 7.55, sx + sw + sgap - 0.03, 7.55, col="cyan", width_pt=2.2, arrow=True)
    cs.end()
