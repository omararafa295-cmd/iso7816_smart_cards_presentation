"""Part module: SoC Architecture, Interfaces & Standards Ecosystem
Owner: Omar Mounir Mohamed Arafa
Slides: 03–07

Edit ONLY this file when working on your branch/fork.
Both slide layout code and Egyptian Arabic speaker notes (`NOTES`) live here.
"""

from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from core.engine import CreativeSlide, style_run
from core.theme import TITLE_FONT, BODY_FONT

SLIDE_NUMBERS = [3, 4, 5, 6, 7]

# Egyptian Arabic speaker notes (applied with RTL BiDi protection during build)
NOTES: dict[int, str] = {
    3: "لو بصينا على المعمارية هنا، عندنا الـ Host Terminal أو الـ IFD هو الـ Master، والكارت هو الـ Slave اللي بيستقبل الباور والـ Clock على البنات C1–C5 ويتكلم على خط واحد هو C7 I/O.\nهنا في فرق جوهري بين نوعين: النوع الأول هو الـ Legacy Memory Cards، ودي مجرد EEPROM بسيطة بقفل أو عدّاد PIN بدائي زي كروت التليفون القديمة، مفيهاش CPU ولا تقدر تعمل تشفير ديناميكي.\nالنوع التاني هو الـ ISO/IEC 7816 Microprocessor Smart Cards، ودي فيها معالج 8 أو 16 أو 32-bit، ونظام ملفات هرمي MF/DF/EF، وتقدر تشغّل أكتر من تطبيق زي الـ Java Card.\nونقطة مهمة لازم نفرّق فيها: الحمايات المتقدمة زي الـ Active Shields والـ Glitch Sensors بتكون موجودة في الـ Hardened Security ICs كخصائص Implementation-Dependent، مش شرط تكون موجودة في كل كارت 7816 عادي.\nطب إزاي الكارت ده بيتوصل بالـ Reader؟",
    4: "عندنا تلات طرق توصيل أساسية.\nأولاً، الـ Contact Interface حسب ISO/IEC 7816، وده توصيل كهربائي مباشر عن طريق التمن بنات الدهبي C1–C8، والـ Reader بيديله باور و Clock من 1 إلى 5 MHz وقت الـ Activation.\nثانياً، الـ Contactless RF حسب ISO/IEC 14443 و 15693، وده بيشتغل بتردد 13.56 MHz عن طريق ملف هوائي مدمج في طبقة PVC Inlay، وبيسحب منه باور ويبعت داتا لاسلكي بتوصل لحد 848 kbps في معيار ISO 14443 بس.\nثالثاً، الـ Dual-Interface أو الـ Combi Card، وده الموجود في كروت البنك الحديثة، عبارة عن شريحة Secure Element واحدة متوصلة بالاتنين في نفس الوقت: الـ Gold Pads والـ RF Coil، والاتنين بيستخدموا نفس الـ ISO/IEC 7816-4 APDU Stack بالظبط سواء على T=0 و T=1 أو على 14443-4 T=CL.\nتعالوا نعمل زووم جوه الشريحة اللي مساحتها 25 mm² دي.",
    5: "الـ Die كله مساحته حوالي 25 mm² وسمكه رفيع جداً حوالي 0.1 إلى 0.2 mm عشان يستحمل التني جوه الجيب من غير ما يتكسر.\nجواه أربع وحدات أساسية: أولاً الـ CPU Core زي ARM SecurCore SC300 ومعاه أحياناً Hardware MPU لعزل التطبيقات.\nثانياً الـ Tri-Tier Memory، وهي الـ Mask ROM اللي فيها الـ OS، والـ SRAM الصغيرة بالكيلوبايت للـ Session Keys اللي بتتمسح أول ما الكهرباء تفصل، والـ EEPROM أو Flash للملفات.\nثالثاً الـ Crypto Engines لـ AES و 3DES و RSA و ECC ومعاها AIS-31 TRNG لتوليد أرقام عشوائية حقيقية.\nرابعاً الـ Serial I/O وهو خط واحد Half-Duplex UART بيبدأ على سرعة 9,600 bps كوضع افتراضي.\nوبنأكد تاني إن الـ Active Mesh والـ Sensors والـ Encrypted Bus دي خصائص Implementation-Dependent في الشرائح المؤمّنة، مش عامة على كل كروت 7816.\nطب إزاي دورة التعامل بين الكارت والـ Reader بتتم؟",
    6: "زمان قبل 7816 كان كل مصنّع بيعمل Reader مخصوص لكروته، فكانت فيه فوضى N × M بين الكروت والقوارئ. لكن ISO/IEC 7816 وحّد الطبقة اللي في النص، فبقى أي ATM أو POS أو موبايل يقرأ أي كارت في العالم.\nالدورة بتمشي في خمس خطوات ثابتة: أولاً الـ IFD بيعمل Activation و Reset.\nثانياً الكارت يبعت الـ ATR بحد أقصى 33 بايت على السرعة الافتراضية 372/f.\nثالثاً لو الاتنين عايزين سرعة أعلى بيعملوا PPS.\nورابعاً وخامساً يبدأ الـ Loop بتاع الـ Command APDU والـ Response APDU ومعاه كود الحالة SW1–SW2.\nآخر نقطة في الجزء بتاعي هي خريطة أجزاء المعيار الـ 15 وحالتها الرسمية.",
    7: "المعيار ISO/IEC 7816 متقسم من Part 1 لحد Part 15، وراجعنا حالتهم الرسمية على موقع ISO.\nأهم تحديث لازم ناخد بالنا منه إن Part 1:2011 الخاص بالخواص الفيزيائية اتسحب رسمياً Withdrawn في أغسطس 2024، ومتطلباته اتدمجت جوه ISO/IEC 7810:2019 + Amendment 1:2024.\nالأجزاء الأساسية الشغالة Active هي: Part 2:2007 لأماكن البنات، و Part 3:2006 + Amd 1:2025 للإشارات الكهربائية والـ ATR والـ PPS وبروتوكولات T=0 و T=1، و Part 4:2020 + Amd 1:2023 للـ APDUs ونظام الملفات، و Part 8:2021 للأوامر الأمنية.\nكمان Part 7:1999 الخاص بـ SCQL اتسحب Withdrawn، و Part 14 عمره ما نزل أصلاً Unused.\nبكده خلصنا المقدمة والمعمارية، وهسيبكم دلوقتي مع عمر محمد فوزي يشرح الـ Form Factors والبنات والإشارات الكهربائية."
}


def build_part_01(cs_list: list[CreativeSlide]) -> None:
    """Populate slides 03–07 in-place on `cs_list`."""
    # ==========================================================================
    # SLIDE 03 — Bento Grid: Tight Diagram Left + Top Hero & Bottom VS Split Right
    # ==========================================================================
    cs = cs_list[2]
    cs.reset_to_header(title="Core ICC Properties: Memory Cards vs. Microprocessor ICCs")
    cs.framed_image(
        "s03_0.png", 0.80, 1.66, 8.40, 7.15, is_white=True, border="cyan",
        caption="Active Shield, Sensors & Encrypted Bus = Optional (Impl.-Dep.)",
    )
    cs.pill(0.80, 9.02, 8.40, 1.52, "Master–Slave Wire Rule:\nHost `IFD` supplies `VCC`/`CLK`/`RST`; Card speaks on `C7 I/O` only after `C-APDU`", fill="surface", border="gold", col="gold", pt=19.5)

    # Right Bento: 1 wide card top + 2 VS contrast pillars below!
    cs.card(
        9.52, 1.66, 9.68, 3.20,
        "1. DETERMINISTIC PASSIVE RESPONDER",
        "Boots cleanly on `RST`, transmits self-describing `ATR`, and runs `C-APDU` commands across `Mask ROM`, volatile `SRAM`, and persistent `EEPROM`/Flash.",
        accent="cyan", badge="CORE MODEL", head_pt=24.0, body_pt=21.5,
    )
    cs.card(
        9.52, 5.14, 4.46, 5.40,
        "LEGACY MEMORY",
        "Fixed `EEPROM`/`ROM` with simple fuse locks or basic `PIN` counters—no `CPU`, dynamic crypto, or applets.",
        accent="gold", footer_pill="Static Storage Only", head_pt=23.0, body_pt=21.0, top_bar=True,
    )
    cs.card(
        14.74, 5.14, 4.46, 5.40,
        "7816 MCU CARDS",
        "`8/16/32-bit` `CPU` + `10-ETU` `UART` + `MF/DF/EF` OS & multi-app Java Card; hardened ICs add optional crypto/shields.",
        accent="emerald", footer_pill="Dynamic Compute + Crypto", head_pt=23.0, body_pt=21.0, top_bar=True,
    )
    cs.pill(13.91, 7.42, 0.90, 0.50, "VS", fill="bg", border="cyan", col="cyan", pt=16.5)

    # ==========================================================================
    # SLIDE 04 — 2 Tall Pillars + Spanning Combi Bridge Left | Tight Photo + Pills Right
    # ==========================================================================
    cs = cs_list[3]
    cs.reset_to_header(title="Contact, Contactless & Dual-Interface Architectures")
    cs.card(
        0.80, 1.66, 4.92, 5.45,
        "CONTACT (`ISO 7816`)",
        "Direct galvanic mating on `8` gold pads (`C1–C8`) driven by `1–5 MHz` activation `CLK` and half-duplex `C7 I/O`.",
        accent="cyan", footer_pill="Galvanic Pads • T=0 / T=1", head_pt=23.5, body_pt=21.5, top_bar=True,
    )
    cs.card(
        6.00, 1.66, 4.92, 5.45,
        "CONTACTLESS (`14443`)",
        "`13.56 MHz` inductive RF power & data (up to `848 kbps` in `ISO 14443` only) via antenna coil in a `PVC` inlay.",
        accent="gold", footer_pill="13.56 MHz RF • PVC Inlay", head_pt=23.5, body_pt=21.5, top_bar=True,
    )
    cs.card(
        0.80, 7.38, 10.12, 3.16,
        "DUAL-INTERFACE COMBI  •  UNIFIED `7816-4` APDU STACK",
        "One shared Secure Element serves both `C1–C8` pads (`T=0`/`T=1`) and the `PVC` `RF` coil (`ISO 14443-4` `T=CL`) with identical `7816-4` `APDUs`.",
        accent="emerald", badge="MODERN EMV", head_pt=23.5, body_pt=21.5,
    )
    cs.framed_image("s04_0.png", 11.24, 1.66, 7.96, 6.22, is_white=False, border="cyan")
    cs.begin("fade")
    cs.pill(11.24, 8.12, 3.86, 1.10, "`C1–C8`\n8 Gold Pads", fill="surface", border="cyan", col="cyan", pt=19.5)
    cs.pill(15.34, 8.12, 3.86, 1.10, "`848 kbps`\nISO 14443 Max", fill="surface", border="gold", col="gold", pt=19.5)
    cs.pill(11.24, 9.42, 7.96, 1.12, "Single Shared Chip  •  Zero Duplicate Applets", fill="surface2", border="emerald", col="emerald", pt=19.5)
    cs.end()

    # ==========================================================================
    # SLIDE 05 — CENTRAL SILICON DIE HUB (4-Corner Radial Callouts Around Photo!)
    # ==========================================================================
    cs = cs_list[4]
    cs.reset_to_header(title="Smart Card SoC Architecture in a ~25 mm² Die")
    # 4 Corner Subsystem Cards
    cs.card(
        0.80, 1.66, 5.75, 3.35,
        "1. EMBEDDED CPU CORE",
        "`8/16/32-bit` `MCU`/`RISC` (e.g., `SC300`); hardened ICs add optional `MPU` or lockstep.",
        accent="cyan", head_pt=22.5, body_pt=20.5,
    )
    cs.card(
        13.45, 1.66, 5.75, 3.35,
        "2. TRI-TIER MEMORY",
        "`Mask ROM` OS (`100s KB`), volatile `SRAM` (`KB` session keys) & `EEPROM`/Flash `EF`.",
        accent="gold", head_pt=22.5, body_pt=20.5,
    )
    cs.card(
        0.80, 5.30, 5.75, 3.35,
        "3. CRYPTO & `AIS-31` TRNG",
        "Hardware `AES`/`3DES`/`RSA`/`ECC` engines + physical `TRNG` entropy inside silicon.",
        accent="gold", head_pt=22.5, body_pt=20.5,
    )
    cs.card(
        13.45, 5.30, 5.75, 3.35,
        "4. `7816-3` SERIAL UART",
        "Single-wire `C7` half-duplex `UART` (`9,600 bps` default, `PPS`-scalable) + `ETU` timers.",
        accent="cyan", head_pt=22.5, body_pt=20.5,
    )
    # Center Silicon Die Photo Hub + Radial Connectors!
    cs.framed_image("s05_0.png", 6.85, 2.05, 6.30, 6.20, is_white=False, border="gold", caption="~25 mm² Thinned Silicon Die (0.1–0.2 mm)")
    cs.begin("fade")
    cs.line(6.55, 3.30, 6.85, 3.80, col="cyan", width_pt=2.2)
    cs.line(13.45, 3.30, 13.15, 3.80, col="gold", width_pt=2.2)
    cs.line(6.55, 6.95, 6.85, 6.45, col="gold", width_pt=2.2)
    cs.line(13.45, 6.95, 13.15, 6.45, col="cyan", width_pt=2.2)
    cs.end()
    # Bottom Full-Width Optional Silicon Guards Ribbon (FIX #8)
    cs.card(
        0.80, 8.92, 18.40, 1.62,
        "OPTIONAL SILICON GUARDS (IMPLEMENTATION-DEPENDENT)",
        "Hardened security ICs add active metal shields, light/glitch sensors & encrypted buses—optional, not on every `7816` card.",
        accent="emerald", head_pt=21.5, body_pt=20.5,
    )

    # ==========================================================================
    # SLIDE 06 — Panoramic Diagram + 5-Step Connected Session Chevron Ribbon
    # ==========================================================================
    cs = cs_list[5]
    cs.reset_to_header(title="Master–Slave Transaction Cycle & Open Interoperability")
    cs.framed_image("s06_0.png", 0.80, 1.62, 18.40, 4.78, is_white=True, border="cyan")
    phases6 = [
        ("1. ACTIVATE", "`RST=L` → `VCC` → `I/O Rx` → `CLK` (`≥400 CLK`)", "cyan"),
        ("2. COLD `ATR`", "`≤33 B` capability frame @ default `372/f`", "gold"),
        ("3. `PPS` (OPT.)", "`3–6 B` negotiates `(Fi, Di)` dividers & `T`", "cyan"),
        ("4. `C-APDU`", "Host sends `CLA INS P1 P2` command", "gold"),
        ("5. `R-APDU`", "Card returns data + mandatory `SW1–SW2`", "emerald"),
    ]
    cs.begin("wipe")
    pw6 = (18.40 - 4 * 0.26) / 5.0
    for idx, (ptit, pdesc, pcol) in enumerate(phases6):
        px = 0.80 + idx * (pw6 + 0.26)
        cs.box(px, 6.66, pw6, 2.65, fill="surface", border=pcol, border_pt=1.3, radius=14)
        cs.pill(px + 0.20, 6.88, pw6 - 0.40, 0.50, ptit, fill="surface2", border=pcol, col=pcol, pt=19.0)
        cs.text(px + 0.20, 7.56, pw6 - 0.40, 1.55, pdesc, pt=20.0, col="text", mono_col=pcol, align=PP_ALIGN.CENTER, line_spc=1.20)
        if idx < 4:
            cs.line(px + pw6 + 0.02, 7.98, px + pw6 + 0.24, 7.98, col="cyan", width_pt=2.2, arrow=True)
    cs.pill(0.80, 9.52, 18.40, 1.02, "Eliminates N × M Proprietary Silos: One `ISO/IEC 7816` Card Speaks to Any Compliant `EMV` POS, `5G` Handset, or `ICAO` Gate Worldwide", fill="surface2", border="gold", col="white", pt=19.5)
    cs.end()

    # ==========================================================================
    # SLIDE 07 — Dashboard KPI Counters Left + Tight Status Table & 2026 Bar Right
    # ==========================================================================
    cs = cs_list[6]
    cs.reset_to_header(title="ISO/IEC 7816 Scope & Verified Status Across Parts 1–15")
    kpis7 = [
        ("12 ACTIVE", "PARTS 2–6, 8–13 & 15", "Core pads (`Pt 2`), signals/`ATR`/`T=0,1` (`Pt 3`), `APDUs`/`FS` (`Pt 4`), `AID`/`PQC` (`Pt 5–6, 8–9`) & `USB`/bio (`Pt 10–15`).", "emerald"),
        ("2 WITHDRAWN", "PART 1 (2024) & PART 7", "`Part 1:2011` merged into `ISO 7810 Amd 1:2024` (Aug 2024); `Part 7:1999` (`SCQL`) withdrawn.", "coral"),
        ("1 UNUSED", "PART 14 RESERVED", "Number `7816-14` was reserved in JTC 1/SC 17 numbering and never published.", "gold"),
    ]
    for idx, (knum, ksub, ktxt, kcol) in enumerate(kpis7):
        cy = 1.66 + idx * 3.02
        cs.card(0.80, cy, 8.20, 2.80, ksub, ktxt, accent=kcol, badge=knum, head_pt=22.5, body_pt=20.0)

    cs.framed_image("s07_0.png", 9.32, 1.66, 9.88, 7.42, is_white=False, border="cyan")
    cs.pill(9.32, 9.28, 9.88, 1.26, "Latest Amendments: `7810 Amd 1:2024` • `7816-3 Amd 1:2025` (Voltage)\n`7816-6 & 7816-9 Amd 1:2026` (Quantum-Safe Key Data Objects)", fill="surface2", border="cyan", col="cyan", pt=18.5)
