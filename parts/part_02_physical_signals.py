"""Part module: Physical Form Factors, C1–C8 Pads & Signals
Owner: Omar Mohamed Fawzy
Slides: 08–13

Edit ONLY this file when working on your branch/fork.
Both slide layout code and Egyptian Arabic speaker notes (`NOTES`) live here.
"""

from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from core.engine import CreativeSlide, style_run
from core.theme import TITLE_FONT, BODY_FONT

SLIDE_NUMBERS = [8, 9, 10, 11, 12, 13]

# Egyptian Arabic speaker notes (applied with RTL BiDi protection during build)
NOTES: dict[int, str] = {
    8: "شكراً يا عمر، السلام عليكم يا دكتور أحمد.\nأنا عمر محمد فوزي وهتكلم معاكم في الجزء التاني عن الـ Physical Form Factors والبنات C1–C8 والـ Electrical Envelope وتوقيتات الـ Reset.\nلو بصينا على تدرج الأحجام هنا، حجم الكارت صِغِر على مدار السنين من ID-1 كارت البنك الكامل بأبعاد 85.6 × 53.98 × 0.76 mm، لـ 2FF Mini-SIM اللي بيكافئ ID-000 في ISO 7810، ولـ 3FF Micro-SIM و 4FF Nano-SIM بأبعاد 12.3 × 8.8 mm حسب مواصفة ETSI TS 102 221، لحد الـ MFF2 بأبعاد 6 × 5 mm اللي بيتلحم مباشرة على البوردة في العربيات والـ IoT.\nالمبهر في ISO/IEC 7816-2 إن مهما قصينا البلاستيك من ID-1 لـ 4FF، أبعاد التمن بنات متثبتة بدقة أقل من الملليمتر بالنسبة للحافة العلوية والشمال، ومطلية دهب صلب فوق طبقة نيكل عشان تستحمل آلاف مرات الإدخال.\nتعالوا نعرف وظيفة كل بنة من التمن بنات دول.",
    9: "الشريحة متقسمة عمودين: الشمال C1–C4 وهي VCC و RST و CLK و RFU، واليمين C5–C8 وهي GND و SPU و I/O و RFU.\nأولاً C1 VCC و C5 GND، وفي تصميم ريش التلامس جوه الـ Reader نفسه بيتعمل غالباً أسلوب First-Make / Last-Break لبنة الأرضي C5 عشان الأرضي يتوصل قبل الباور ويفصل بعده، فيحمي الـ CMOS من الـ Latch-up والكهرباء الاستاتيكية.\nثانياً C2 RST و C3 CLK، الـ Reader هو اللي بيدي الـ Clock من 1 إلى 5 MHz وقت التشغيل وبيعمل Active-Low Reset.\nثالثاً C7 I/O، وده السلك الوحيد اللي رايح جاي عليه كل الداتا زي الـ ATR والـ PPS والـ APDUs.\nرابعاً C6 و C4 و C8، عملياً الكارت الـ Asynchronous محتاج خمس بنات بس وهي C1 و C2 و C3 و C5 و C7. أما C6 فكانت زمان VPP واتلغت وبقت SPU زي NFC SWP في الـ SIM، و C4 و C8 اختياري للـ USB حسب 7816-12، وعشان كده الشرائح الـ 6-pin بتشيلهم خالص.\nطب إزاي سلك واحد C7 بيبعت ويستقبل من غير ما يحصل Short Circuit؟",
    10: "السؤال ده مهم جداً في الـ Embedded: لو الـ Reader والكارت اتكلموا في نفس اللحظة على سلك واحد C7، ليه الشريحة ما بتتحرقش؟\nالحل هو إن الاتنين شغالين Open-Drain مع Pull-up Resistor قيمته حوالي 10–20 kΩ على نظام Wired-AND، يعني كل طرف يقدر يشد الخط Low بس، ولو الاتنين شدوا Low مع بعض عمر ما الـ VCC يقفل مع الـ GND.\nالنقطة التانية المهمة هي الـ Clock: وقت الـ Activation والـ Cold Reset، الستاندرد بيشترط تردد من 1 إلى 5 MHz بـ Duty Cycle من 40% إلى 60%.\nبعد الـ ATR، أقصى تردد تشغيل f_max بيتحدد حسب اللي الكارت أعلنه في بايت TA1.\nومعلومة دقيقة جداً لازم نركز عليها: الـ PPS بيغيّر معاملات القسمة Fi و Di عشان يسرّع الـ Baud Rate، لكن الـ PPS عمره ما بيعلّي تردد الـ Clock الفيزيائي f. وكمان فيه ميزة Clock Stop بتوقف الـ Clock وقت الخمول لتوفير البطارية.\nطب إيه موضوع فئات الجهد A و B و C؟",
    11: "في ISO/IEC 7816-3 عندنا تلات فئات جهد.\nأولاً Class A بجهد 5.0 V ومدى من 4.5 إلى 5.5 V وأقصى تيار 60 mA.\nثانياً Class B بجهد 3.0 V ومدى من 2.7 إلى 3.3 V وأقصى تيار 50 mA.\nثالثاً Class C بجهد 1.8 V ومدى من 1.62 إلى 1.98 V وأقصى تيار 30 mA.\nوهنا لازم نصحح معلومة غلط منتشرة: مش كل كارت أو Reader بيبدأ دايماً بـ 1.8 V، اختيار الجهد بيعتمد على إمكانيات الاتنين مع بعض Capability-Dependent.\nوفئة الجهد اللي الـ Reader بيبدأ بيها بتعتمد على مواصفة التطبيق نفسه، مثلاً ماكينات الدفع التلامسية EMV بتشتغل على 5 V، وكمان التعديل الجديد ISO/IEC 7816-3 Amd 1:2025 بيضيف فئات جهد إضافية بعد A و B و C. لو الكارت ما ردش بـ ATR سليم، الـ Reader لازم يعمل Deactivation كامل ويستنى على الأقل 10 ms قبل ما يطلع للـ Class الأعلى، وبعدين يتأكد من بايت T=15 في الـ ATR إن الجهد ده متوافق مع الكارت.\nبعد ما الكارت ياخد باور سليم، البايت الواحد بيتبعت إزاي على خط C7؟",
    12: "كل حرف Character بيتبعت على عشر وحدات زمنية اسمها ETU أو Elementary Time Unit.\nبيبدأ بواحد Start Bit دايماً Low، بعدها 8 Data Bits، وبعدها واحد Even Parity Bit، وترتيب البتات والـ Logic Polarity بيتحدد من أول بايت في الـ ATR اسمه TS.\nالمسافة بين بداية حرف والتاني اسمها Guard Time أو GT: الافتراضي 12 ETU يعني اتنين ETU راحة، وفي بروتوكول T=1 ممكن تنضغط لـ 11 ETU لو N=255.\nوالميزة العبقرية في بروتوكول T=0 إن لو المستقبِل لقى الـ Even Parity غلط، بيشد سلك C7 Low عند اللحظة 10.5 ETU لمدة 1 إلى 2 ETU، فالمرسِل يشوف الإشارة دي ويعيد إرسال نفس البايت فوراً على مستوى الهاردوير.\nآخر حاجة في الجزء بتاعي هي الترتيب الإجباري للتشغيل والـ Reset والإطفاء.",
    13: "في ISO/IEC 7816-3 Clauses 6.2 و 6.4 الترتيب ده إجباري عشان الشريحة ما تبوظش.\nأولاً في الـ Activation حسب Clause 6.2.1: أول حاجة نثبّت RST على Low، بعدين نفتح VCC، بعدين الـ IFD يجهز I/O للاستقبال والكارت يرفعه High في أقل من أو يساوي 200 CLK، وأخيراً نشغّل الـ CLK من 1 إلى 5 MHz.\nثانياً في الـ Cold Reset حسب Clause 6.2.2: نفضل ماسكين RST على Low على الأقل 400 CLK بعد بداية الـ CLK، وبعدين نرفع RST لـ High، فالكارت لازم يبدأ يبعت الـ ATR في خلال 400 إلى 40,000 CLK.\nثالثاً في الـ Warm Reset حسب Clause 6.2.3: لو VCC و CLK شغالين أصلاً وعايزين نرستر الكارت، ننزل RST على Low على الأقل 400 CLK ونرفعه تاني، فيبعت ATR تاني في خلال 400 إلى 40,000 CLK.\nرابعاً في الـ Safe Deactivation حسب Clause 6.4: بنمشي بالترتيب العكسي الإجباري، ننزل RST لـ Low، بعدين CLK لـ Low، بعدين I/O لـ Low، وآخر حاجة نفصل VCC لصفر فولت.\nأول ما الـ RST يطلع High الكارت بينطق بالـ ATR، وهسيبكم دلوقتي مع عمرو خالد يفك شفرة الـ ATR والـ PPS ومعادلات التوقيت."
}


def build_part_02(cs_list: list[CreativeSlide]) -> None:
    """Populate slides 08–13 in-place on `cs_list`."""
    # ==========================================================================
    # SLIDE 08 — Tight Cutdown Diagram Left + Cascading Proportional Size Bars Right
    # ==========================================================================
    cs = cs_list[7]
    cs.reset_to_header(title="Form Factor Scaling (ID-1 to MFF2) & Contact Datum")
    cs.framed_image("s08_0.png", 0.80, 1.66, 8.50, 7.05, is_white=True, border="gold")
    cs.card(
        0.80, 8.90, 8.50, 1.64,
        "HARD-GOLD MECHANICAL MATING",
        "Hard gold over nickel barrier plating resists spring-pin wear & contact bounce.",
        accent="cyan", head_pt=21.5, body_pt=20.0,
    )
    # Right: Clean 3-Column Proportional Form-Factor Rows (Label | Visual Track | Dimensions — zero overlap!)
    cs.begin("wipe")
    cs.box(9.60, 1.66, 9.60, 5.95, fill="surface", border="border", border_pt=1.1, radius=16)
    cs.text(9.90, 1.88, 9.00, 0.42, "PROPORTIONAL FOOTPRINT (`ISO 7810` & `ETSI TS 102 221`)", pt=19.0, col="gold", mono_col="gold", bold=True)
    bars8 = [
        ("`ID-1` Full (`ISO 7810`)", "`85.60 × 53.98 × 0.76 mm`", 1.00, "cyan"),
        ("`2FF` Mini (`ID-000`)", "`25.0 × 15.0 × 0.76 mm`", 0.58, "gold"),
        ("`3FF` Micro (`ETSI`)", "`15.0 × 12.0 × 0.76 mm`", 0.42, "cyan"),
        ("`4FF` Nano (`ETSI`)", "`12.3 × 8.8 × 0.67 mm`", 0.32, "gold"),
        ("`MFF2` `eUICC` (`QFN-8`)", "`6.0 × 5.0 mm` (SMD)", 0.18, "emerald"),
    ]
    for idx, (blbl, bdim, bfrac, bcol) in enumerate(bars8):
        by = 2.48 + idx * 0.98
        cs.box(9.88, by, 9.04, 0.80, fill="bg", border="border", border_pt=1.0, radius=10)
        # Col 1: Label (left, never crossed by bar!)
        cs.text(10.04, by + 0.18, 3.24, 0.44, blbl, pt=17.5, col="white", mono_col=bcol, bold=True)
        # Col 2: Dedicated visual meter track in the middle!
        trk_x, trk_w = 13.34, 1.82
        cs.box(trk_x, by + 0.27, trk_w, 0.26, fill="surface", border="border", border_pt=0.8, radius=6)
        cs.box(trk_x, by + 0.27, trk_w * bfrac, 0.26, fill=bcol, border=None, radius=6)
        # Col 3: Dimensions (right, generous 3.58" width so zero wrap!)
        cs.text(15.22, by + 0.18, 3.58, 0.44, bdim, pt=17.0, col=bcol, mono_col=bcol, align=PP_ALIGN.RIGHT, bold=True)
    cs.end()

    cs.card(
        9.60, 7.82, 9.60, 2.72,
        "`ISO/IEC 7816-2` SUB-MILLIMETER DATUM",
        "Top/left card-edge datum (`X = 10.25–21.55 mm`; each contact zone `≥ 2.0 × 1.7 mm`) preserves identical `C1–C8` alignment from `ID-1` down to `4FF`.",
        accent="gold", head_pt=23.0, body_pt=21.0,
    )

    # ==========================================================================
    # SLIDE 09 — CENTRAL 2x4 GOLD CHIP PINOUT WITH LEFT & RIGHT CALLOUT WINGS!
    # ==========================================================================
    cs = cs_list[8]
    cs.reset_to_header(title="Eight Gold Contact Pads (C1–C8) & Signal Evolution")
    # Center 2x4 Gold Pad Carrier (x = 7.40 .. 12.60, w = 5.20")
    cs.begin("fade")
    cs.box(7.40, 1.66, 5.20, 7.45, fill="frame", border="gold", border_pt=1.8, radius=24)
    cs.text(7.60, 1.88, 4.80, 0.42, "`7816-2` PAD MODULE", pt=19.5, col="gold", mono_col="gold", bold=True, align=PP_ALIGN.CENTER)
    pads_l = [("C1", "VCC", True), ("C2", "RST", True), ("C3", "CLK", True), ("C4", "RFU", False)]
    pads_r = [("C5", "GND", True), ("C6", "SPU", False), ("C7", "I/O", True), ("C8", "RFU", False)]
    for r in range(4):
        py = 2.52 + r * 1.56
        for c, plist in enumerate((pads_l, pads_r)):
            pnum, psig, mand = plist[r]
            px = 7.76 + c * 2.36
            cs.box(px, py, 2.12, 1.32, fill="surface2" if mand else "surface", border="gold" if mand else "border", border_pt=2.0 if mand else 1.2, radius=12, dashed=not mand)
            cs.text(px + 0.10, py + 0.18, 1.92, 0.50, f"`{pnum}`", pt=24.0, col="gold" if mand else "muted", mono_col="gold" if mand else "muted", bold=True, align=PP_ALIGN.CENTER)
            cs.text(px + 0.10, py + 0.72, 1.92, 0.44, psig, pt=20.0, col="white" if mand else "muted", bold=True, align=PP_ALIGN.CENTER)
    cs.end()

    # Left Wing Callouts (C1..C4) & Right Wing Callouts (C5..C8) — FIX #5 applied!
    left_wings = [
        ("`C1 VCC` — Regulated Supply", "Host `IFD` supplies Class `A`/`B`/`C` DC.", "gold"),
        ("`C2 RST` — Active-Low Reset", "Cold & Warm Reset (`≥400 CLK` hold).", "cyan"),
        ("`C3 CLK` — External Clock", "`1–5 MHz` boot clock (`CPU` & `ETU`).", "cyan"),
        ("`C4 RFU` — Optional `USB D+`", "`7816-12` `USB`; omitted on 6-pin.", "muted"),
    ]
    right_wings = [
        ("`C5 GND` — Reference Ground", "Reader uses first-make/last-break `GND`.", "gold"),
        ("`C6 SPU` — Ex-`VPP` / `SWP`", "Ex-`VPP`; carries `NFC SWP` on `UICC`.", "muted"),
        ("`C7 I/O` — Half-Duplex Data", "Open-drain line (`ATR`, `PPS`, `APDUs`).", "emerald"),
        ("`C8 RFU` — Optional `USB D−`", "Paired with `C4`; omitted on 6-pin.", "muted"),
    ]
    cs.begin("wipe")
    for r in range(4):
        wy = 2.28 + r * 1.68
        lt, ld, lc = left_wings[r]
        cs.card(0.80, wy, 6.20, 1.50, lt, ld, accent=lc, head_pt=20.0, body_pt=18.0)
        cs.line(7.00, wy + 0.75, 7.76, 2.52 + r * 1.56 + 0.66, col=lc, width_pt=1.8)

        rt, rd, rc = right_wings[r]
        cs.card(13.00, wy, 6.20, 1.50, rt, rd, accent=rc, head_pt=20.0, body_pt=18.0)
        cs.line(13.00, wy + 0.75, 12.24, 2.52 + r * 1.56 + 0.66, col=rc, width_pt=1.8)
    cs.pill(0.80, 9.32, 18.40, 1.20, "5 Mandatory Asynchronous Contacts: `C1 (VCC)` • `C2 (RST)` • `C3 (CLK)` • `C5 (GND)` • `C7 (I/O)`   |   Dashed `C4, C6, C8` Optional", fill="surface2", border="gold", col="white", pt=19.5)
    cs.end()

    # ==========================================================================
    # SLIDE 10 — Asymmetric Bento: Left Spec Cards + Bottom Banner | Right Diagram
    # ==========================================================================
    cs = cs_list[9]
    cs.reset_to_header(title="Open-Drain Half-Duplex C7 Bus & Clock Envelope")
    cs.card(
        0.80, 1.66, 9.60, 3.30,
        "WIRED-AND OPEN-DRAIN BUS",
        "`C7 I/O` ties `IFD` and `ICC` open-drain drivers to a `~10–20 kΩ` pull-up—simultaneous low pulls never short `VCC` to `GND`.",
        accent="cyan", badge="10–20 kΩ", head_pt=23.5, body_pt=21.5,
    )
    cs.card(
        0.80, 5.20, 9.60, 3.30,
        "BOOT `CLK` vs. `TA1 f_max`",
        "Cold Reset requires `1.0–5.0 MHz` (`40–60%` duty); active session `CLK` is bounded by the card's `TA1` `f_max` rating.",
        accent="gold", badge="40–60% DUTY", head_pt=23.5, body_pt=21.5,
    )
    cs.framed_image("s10_0.png", 10.70, 1.66, 8.50, 6.84, is_white=False, border="cyan")
    cs.card(
        0.80, 8.76, 18.40, 1.78,
        "`PPS` BAUD DIVIDERS & IDLE `CLOCK STOP`",
        "`PPS` updates `(Fi, Di)` dividers only—it NEVER raises physical `CLK` `f`. Supported cards (`T=15` `TA`) freeze `CLK` when idle to save power.",
        accent="emerald", head_pt=22.5, body_pt=21.0,
    )

    # ==========================================================================
    # SLIDE 11 — Panoramic Diagram + 3 Giant Voltage Gauges + Amd 1:2025 Strip
    # ==========================================================================
    cs = cs_list[10]
    cs.reset_to_header(title="Supply Voltage Classes (A / B / C) & Class Selection")
    cs.framed_image("s11_0.png", 0.80, 1.60, 18.40, 4.28, is_white=True, border="cyan")
    vgauges = [
        ("5.0 V", "CLASS A", "`4.5 – 5.5 V`  •  Max `60 mA`", "Legacy & `EMV` contact POS standard.", 1.00, "gold"),
        ("3.0 V", "CLASS B", "`2.7 – 3.3 V`  •  Max `50 mA`", "Mid-voltage mainstream `CMOS` tier.", 0.65, "cyan"),
        ("1.8 V", "CLASS C", "`1.62 – 1.98 V`  •  Max `30 mA`", "Low-power mobile `UICC` (`SIM`) tier.", 0.38, "emerald"),
    ]
    cs.begin("wipe")
    vw11 = (18.40 - 2 * 0.30) / 3.0
    for idx, (vnum, vcls, vrng, vtxt, vfrac, vcol) in enumerate(vgauges):
        vx = 0.80 + idx * (vw11 + 0.30)
        cs.box(vx, 6.10, vw11, 2.86, fill="surface", border=vcol, border_pt=1.3, radius=16)
        cs.text(vx + 0.28, 6.20, 3.10, 0.82, f"`{vnum}`", pt=38.0, col=vcol, mono_col=vcol, bold=True)
        cs.pill(vx + vw11 - 2.00, 6.34, 1.72, 0.48, vcls, fill="surface2", border=vcol, col=vcol, pt=18.0)
        cs.box(vx + 0.28, 7.18, vw11 - 0.56, 0.22, fill="bg", border="border", border_pt=0.8, radius=6)
        cs.box(vx + 0.28, 7.18, (vw11 - 0.56) * vfrac, 0.22, fill=vcol, border=None, radius=6)
        cs.text(vx + 0.28, 7.52, vw11 - 0.56, 1.25, [vrng, vtxt], pt=19.5, col="text", mono_col=vcol, line_spc=1.18, space_after=3)
    cs.end()
    # FIX #4 Banner!
    cs.pill(
        0.80, 9.16, 18.40, 1.38,
        "Start class depends on the application standard (e.g., `EMV` contact terminals use `5 V`); `≥10 ms` deactivation precedes class switch.\n`ISO/IEC 7816-3 Amd 1:2025` adds further voltage classes beyond `A` / `B` / `C`.",
        fill="surface2", border="cyan", col="text", pt=19.5,
    )

    # ==========================================================================
    # SLIDE 12 — Top 12-Slot 10-ETU Bit Strip + Tight Waveform Left & Cards Right
    # ==========================================================================
    cs = cs_list[11]
    cs.reset_to_header(title="Asynchronous Character Framing Over 10-ETU Slots")
    cs.begin("wipe")
    cs.box(0.80, 1.62, 18.40, 2.12, fill="surface", border="border", border_pt=1.1, radius=16)
    cs.text(1.08, 1.76, 17.80, 0.36, "`10-ETU` CHARACTER FRAME + `≥2 ETU` GUARD TIME (`GT`)  •  `TS` SETS LOGIC & BIT ORDER", pt=18.0, col="cyan", mono_col="cyan", bold=True)
    slots12 = [("Start", "Low", "cyan"), ("b1", "D0", "border"), ("b2", "D1", "border"), ("b3", "D2", "border"), ("b4", "D3", "border"), ("b5", "D4", "border"), ("b6", "D5", "border"), ("b7", "D6", "border"), ("b8", "D7", "border"), ("Parity", "Even", "gold"), ("GT 11", "10.5 Err", "coral"), ("GT 12", "Idle H", "emerald")]
    sw12 = (17.84 - 11 * 0.10) / 12.0
    for idx, (st, sb_lbl, sc) in enumerate(slots12):
        sx = 1.08 + idx * (sw12 + 0.10)
        cs.box(sx, 2.22, sw12, 1.32, fill="surface2" if sc != "border" else "bg", border=sc, border_pt=1.4 if sc != "border" else 0.9, radius=10)
        cs.text(sx + 0.04, 2.34, sw12 - 0.08, 0.44, f"`{st}`", pt=18.5, col="white" if sc == "border" else sc, mono_col="white" if sc == "border" else sc, bold=True, align=PP_ALIGN.CENTER)
        cs.text(sx + 0.04, 2.90, sw12 - 0.08, 0.42, sb_lbl, pt=17.5, col="muted" if sc == "border" else sc, align=PP_ALIGN.CENTER, bold=(sc != "border"))
    cs.end()

    cs.framed_image("s12_0.png", 0.80, 4.00, 8.15, 6.54, is_white=True, border="cyan")
    cs.card(
        9.25, 4.00, 9.95, 3.12,
        "GUARD TIME SPACING (`GT = 12 + N`)",
        "`12 ETU` default start-to-start spacing (`2 ETU` idle pause when `N=0`); `T=1` allows `11 ETU` minimum spacing when `TC1` sets `N=255`.",
        accent="gold", badge="12 ETU DEF", head_pt=23.5, body_pt=21.5,
    )
    cs.card(
        9.25, 7.42, 9.95, 3.12,
        "`T=0` HARDWARE PARITY RETRY (`10.5 ETU`)",
        "On even-parity mismatch in `T=0`, receiver pulls `C7` Low at `10.5 ETU` for `1–2 ETU`, forcing immediate single-byte retransmission.",
        accent="coral", badge="10.5 ETU NACK", head_pt=23.5, body_pt=21.5,
    )

    # ==========================================================================
    # SLIDE 13 — Panoramic 4-Trace Timing Diagram + 4 Connected Clause Steppers
    # ==========================================================================
    cs = cs_list[12]
    cs.reset_to_header(title="Activation, Cold Reset, Warm Reset & Safe Deactivation")
    cs.framed_image("s13_0.png", 0.80, 1.62, 18.40, 4.88, is_white=True, border="cyan")
    clauses13 = [
        ("01  ACTIVATION", "`Cl. 6.2.1`", "`1) RST=L` → `2) VCC` → `3) I/O Rx` (`H ≤200 CLK`) → `4) CLK` (`1–5 MHz`).", "cyan"),
        ("02  COLD RESET", "`Cl. 6.2.2`", "Hold `RST=L ≥400 CLK` after `CLK` starts, raise `RST=H` → `ATR` in `400–40k CLK`.", "gold"),
        ("03  WARM RESET", "`Cl. 6.2.3`", "Keep `VCC` & `CLK` stable; pulse `RST=L ≥400 CLK` → fresh `ATR` (`400–40k CLK`).", "cyan"),
        ("04  DEACTIVATION", "`Cl. 6.4`", "Mandatory teardown: `1) RST=L` → `2) CLK=L` → `3) I/O=L` → `4) VCC=0 V`.", "coral"),
    ]
    cs.begin("wipe")
    cw13 = (18.40 - 3 * 0.28) / 4.0
    for idx, (ctit, ccl, ctxt, ccol) in enumerate(clauses13):
        cx = 0.80 + idx * (cw13 + 0.28)
        cs.card(cx, 6.76, cw13, 3.78, ctit, ctxt, accent=ccol, footer_pill=ccl, head_pt=21.5, body_pt=19.5, top_bar=True)
    cs.end()
