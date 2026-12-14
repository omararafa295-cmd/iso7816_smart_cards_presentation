"""Part module: ATR Structure, PPS Negotiation & Timing Equations
Owner: Amr Khaled Hesseny
Slides: 14–19

Edit ONLY this file when working on your branch/fork.
Both slide layout code and Egyptian Arabic speaker notes (`NOTES`) live here.
"""

from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from core.engine import CreativeSlide, style_run
from core.theme import TITLE_FONT, BODY_FONT

SLIDE_NUMBERS = [14, 15, 16, 17, 18, 19]

# Egyptian Arabic speaker notes (applied with RTL BiDi protection during build)
NOTES: dict[int, str] = {
    14: "شكراً يا عمر، السلام عليكم يا دكتور أحمد.\nأنا عمرو خالد وهتكلم معاكم في الجزء التالت عن الـ ATR (Answer to Reset)، وتفاوض السرعة PPS (Protocol and Parameter Selection)، ومعادلات التوقيت.\nلما الكارت يصحى بعد الـ Reset، بيبدأ دايماً على سرعة أمان موحّدة وهي 372 نبضة Clock لكل ETU (Elementary Time Unit)، يعني حوالي 9,600 bps (Bits Per Second) على 3.57 MHz عشان أي Reader في الدنيا يفهمه.\nأقصى طول مسموح للـ ATR كله هو 33 بايت شامل الـ TS والـ TCK. الحاجتين الإجباريين بس هم TS ببايت واحد و T0 ببايت واحد. يتبقى 31 بايت كحد أقصى بيتقسموا بين الـ Interface Bytes من TAi لـ TDi، والـ Historical Bytes من 0 لـ 15 بايت، وبايت التحقق TCK.\nوبالنسبة لقاعدة الـ TCK، بيتحذف لو الكارت بيدعم T=0 بس، وبيكون إجباري لو عرض أي بروتوكول تاني غير T=0، وقيمته بتتأكد إن الـ XOR من أول T0 لحد TCK شامل الـ TCK يساوي 0x00 من غير ما ندخل TS.\nتعالوا نشوف أول بايتين إجباريين: TS و T0.",
    15: "أول بايت هو TS حسب Clause 8.1، وده بيحدد منطق الكهرباء وترتيب البتات، وليه قيمتين بس.\nالقيمة الأولى 0x3B وهي Direct Convention، بيكون فيها الـ Logic 1 هو High والـ LSB بيتبعت الأول.\nالقيمة التانية 0x3F وهي Inverse Convention، بيكون فيها الـ Logic 1 هو Low والـ MSB (Most Significant Bit) بيتبعت الأول.\nولاحظ إن الاتنين بيبدأوا بالنمط L H H L عشان الـ Reader يعاير طول الـ ETU (Elementary Time Unit) فوراً.\nتاني بايت هو T0 وده متقسم نصين: الـ High Nibble أو Y1 عبارة عن Bitmask بيقول مين من TA1 و TB1 و TC1 و TD1 جاي بعده، والـ Low Nibble أو K بيقول عدد الـ Historical Bytes من 0 لـ 15. مثلاً لو T0 تساوي 0x95 يعني جاي TA1 و TD1 ومعاهم خمسة Historical Bytes.\nطب إزاي سلسلة الـ TAi–TDi بتكمل بعد كده؟",
    16: "سلسلة الـ Interface Bytes شغالة بشكل Recursive، كل TD_i نصها العالي Y_(i+1) بيقول إيه اللي جاي في المجموعة اللي بعدها، ونصها الواطي T بيعرض البروتوكول، والسلسلة بتقف أول ما TD يختفي أو Y تساوي صفر. ولو بايت TA2 موجود يبقى الكارت شغال Specific Mode يعني مش محتاج PPS (Protocol and Parameter Selection).\nوفيه نقطة مهمة جداً لازم نوضحها: لما نشوف T=15 في الـ Low Nibble، T=15 ده مش بروتوكول إرسال أصلاً، ده مجرد علامة بتقول إن الـ TA والـ TB اللي جايين بعده هما Global Interface Bytes بيحددوا الـ Clock Stop والـ Voltage Classes المدعومة ووظيفة بنة C6 SPU.\nوأخيراً الـ Historical Bytes من T1 لـ TK بصيغة Compact-TLV (Tag - Length - Value) حسب 7816-4 بتوصف حالة الكارت LCS (Life Cycle State) وطريقة اختيار الـ AID وهل بيدعم Extended APDUs ولا لأ.\nلو الكارت أعلن إنه يقدر يشتغل أسرع في TA1، إزاي بنرفع السرعة؟ عن طريق الـ PPS.",
    17: "الـ PPS (Protocol and Parameter Selection) هدفه إن الـ Reader يتفق مع الكارت على البروتوكول T ومعاملات السرعة Fi و Di، وبنأكد تاني إن الـ PPS بيقلل عدد نبضات الـ Clock لكل ETU (Elementary Time Unit)، مش بيغيّر تردد الـ Clock الفيزيائي f.\nحجم رسالة الـ PPS متغيّر من 3 إلى 6 بايت ومش ثابت أربعة بايت. الأجزاء الإجبارية هي PPSS وقيمتها دايماً 0xFF، و PPS0 اللي بتحدد وجود PPS1 و PPS2 و PPS3 في البتات b5–b7 مع البروتوكول T، و PCK وده بايت الـ XOR Checksum. أما PPS1 بتاعة Fi و Di و PPS2 و PPS3 فهي اختيارية.\nمثال عملي سليم من أربع بايتات هو FF 10 96 79: أولاً PPSS تساوي FF، ثانياً PPS0 تساوي 10 يعني PPS1 موجودة والبروتوكول T=0، ثالثاً PPS1 تساوي 96 يعني Fi=512 و Di=32 وده بيدينا 16 clk/ETU بدل 372 يعني أسرع 23 مرة، ورابعاً PCK تساوي 79. والكارت لو وافق بيرد بنفس الرسالة بالظبط.\nتعالوا نجمع معادلات التوقيت التلاتة الأساسية في سلايد واحدة.",
    18: "دول أهم تلات معادلات في ISO/IEC 7816-3 بالرموز والوحدات.\nأولاً معادلة الـ ETU (Elementary Time Unit) وهي ETU = F / (D · f) بالثانية. في البداية Fi=372 و Di=1، فعلى تردد 3.57 MHz الـ ETU بيكون حوالي 104 ميكروثانية يعني 9,600 bps (Bits Per Second). وبعد الـ PPS (Protocol and Parameter Selection) اللي فاتت اللي وصلت لـ 16 clk/ETU السرعة بتوصل حوالي 223 kbps على نفس الـ Clock.\nثانياً معادلة الـ Guard Time وهي GT = 12 + N بوحدة الـ ETU، حيث N من بايت TC1 بقيمة من 0 لـ 255. الافتراضي 12 ETU، وفي T=1 لو N=255 بتبقى 11 ETU.\nثالثاً معادلة الـ Work Waiting Time في T=0 وهي WWT = 960 · WI · Fi / f بالثانية، وده بيساوي 960 · D · WI بوحدة الـ ETU لما F=Fi. بالقيمة الافتراضية WI=10 على 3.57 MHz بتطلع ثانية واحدة بالظبط، ولو الكارت اتأخر عنها الـ Reader يعتبره Timeout.\nيلا نطبّق كل اللي قلناه ده عملياً على ATR (Answer to Reset) حقيقي من 11 بايت.",
    19: "قدامنا ATR (Answer to Reset) حقيقي وهو 3B 95 96 80 01 80 31 80 81 05 37، طوله 11 بايت جوه حد الـ 33 بايت.\nبايت رقم صفر هو 3B وده TS Direct Convention ومش داخل في حساب الـ TCK.\nبايت رقم واحد هو 95 وده T0 يعني فيه TA1 و TD1، ومعاهم خمسة Historical Bytes.\nبايت رقم اتنين هو 96 وده TA1 يعني الكارت بيدعم Fi=512 و Di=32 أي 16 clk/ETU (Elementary Time Unit).\nبايت رقم تلاتة هو 80 وده TD1 بتقول فيه TD2 بعدها وبتعرض T=0.\nبايت رقم أربعة هو 01 وده TD2 نهايتها Y3=0 يعني آخر بايت في السلسلة وبتعرض T=1.\nالبايتات من خمسة لتسعة وهي 80 31 80 81 05 دي الخمسة Historical Bytes بصيغة Compact-TLV (Tag - Length - Value) بتقول إن الكارت شغال بحالة Operational يعني LCS (Life Cycle State) تساوي 05.\nوآخر بايت رقم عشرة هو 37 وده TCK إجباري عشان T=1 اتعرضت، ولو عملنا XOR من أول 95 لحد 37 الناتج بيطلع 0x00 بالظبط.\nكده الكارت جاهز يستقبل أوامر، وهسيبكم دلوقتي مع أنس محمد يشرح الـ APDUs وبروتوكولات النقل T=0 و T=1."
}


def build_part_03(cs_list: list[CreativeSlide]) -> None:
    """Populate slides 14–19 in-place on `cs_list`."""
    # ==========================================================================
    # SLIDE 14 — Top Proportional 33-Byte ATR Budget Bar + Split Cards & Diagram
    # ==========================================================================
    cs = cs_list[13]
    cs.reset_to_header(title="Complete ISO/IEC 7816-3 ATR Structure & Boot Rules")
    cs.begin("wipe")
    cs.box(0.80, 1.62, 18.40, 2.15, fill="surface", border="border", border_pt=1.1, radius=16)
    cs.text(1.10, 1.76, 17.80, 0.36, "PROPORTIONAL `≤ 33-BYTE` ATR ENVELOPE (INCL. `TS` & `TCK`)  •  DEFAULT BOOT `ETU = 372 / f`", pt=18.0, col="cyan", mono_col="cyan", bold=True)
    cs.pill(1.10, 2.26, 2.35, 1.26, "`TS` (`1 B`)\nMandatory", fill="surface2", border="cyan", col="cyan", pt=19.0)
    cs.pill(3.60, 2.26, 2.35, 1.26, "`T0` (`1 B`)\nMandatory", fill="surface2", border="cyan", col="cyan", pt=19.0)
    cs.pill(6.10, 2.26, 9.45, 1.26, "Optional `TAi..TDi` + Historical `T1..TK` (`0–15 B`)\nShared Budget `≤ 31 Bytes` (incl. `TCK`)", fill="surface2", border="gold", col="gold", pt=19.0)
    cs.pill(15.70, 2.26, 3.20, 1.26, "`TCK` (`0–1 B`)\n`XOR == 0x00`", fill="surface2", border="emerald", col="emerald", pt=19.0)
    cs.end()

    cs.card(
        0.80, 4.02, 9.85, 3.12,
        "SAFE BASELINE BOOT (`372 / f`)",
        "Every card boots at `Fi=372, Di=1` (`9,600 bps @ 3.57 MHz`) so any reader decodes `TS` (`0x3B`/`0x3F`) and `T0` (`Y1` + `K`) without negotiation.",
        accent="cyan", badge="2B MANDATORY", head_pt=23.0, body_pt=21.0,
    )
    cs.card(
        0.80, 7.40, 9.85, 3.14,
        "CONDITIONAL `TCK` CHECKSUM MANDATE",
        "Omitted ONLY when `T=0` alone is indicated; mandatory whenever any `T ≠ 0` (`T=1`, `T=15`) appears (`XOR` from `T0` through `TCK == 0x00`, excl. `TS`).",
        accent="gold", badge="EXCLUDES TS", head_pt=23.0, body_pt=21.0,
    )
    cs.framed_image("s14_0.png", 10.95, 4.02, 8.25, 6.52, is_white=True, border="gold")

    # ==========================================================================
    # SLIDE 15 — Top Hex Showcase Tiles (0x3B vs 0x3F + T0=0x95) + Panoramic Diagram
    # ==========================================================================
    cs = cs_list[14]
    cs.reset_to_header(title="Initial Character TS (0x3B / 0x3F) & Format Byte T0")
    cs.begin("wipe")
    tiles15 = [
        ("0x3B", "DIRECT CONVENTION", "`1 = High`, `LSB` (`b1`) first • Sync `L H H L`", "cyan"),
        ("0x3F", "INVERSE CONVENTION", "`1 = Low`, `MSB` (`b8`) first • Sync `L H H L`", "gold"),
        ("T0 = Y1 | K", "8-BIT FORMAT MASK", "`b8..b5` flags `TD1..TA1` • `b4..b1` = `0–15` Hist. B", "emerald"),
    ]
    tw15 = (18.40 - 2 * 0.30) / 3.0
    for idx, (tbig, tsub, tdesc, tcol) in enumerate(tiles15):
        tx = 0.80 + idx * (tw15 + 0.30)
        cs.box(tx, 1.62, tw15, 2.52, fill="surface", border=tcol, border_pt=1.4, radius=16)
        cs.text(tx + 0.24, 1.76, tw15 - 0.48, 0.78, f"`{tbig}`", pt=34.0, col=tcol, mono_col=tcol, bold=True, align=PP_ALIGN.CENTER)
        cs.text(tx + 0.24, 2.62, tw15 - 0.48, 0.38, tsub, pt=19.0, col="white", bold=True, align=PP_ALIGN.CENTER)
        cs.text(tx + 0.24, 3.08, tw15 - 0.48, 0.88, tdesc, pt=19.0, col="text", mono_col=tcol, align=PP_ALIGN.CENTER, line_spc=1.15)
    cs.end()
    cs.framed_image("s15_0.png", 0.80, 4.38, 18.40, 4.72, is_white=True, border="cyan")
    cs.pill(0.80, 9.32, 18.40, 1.20, "Live Decode Example: `T0 = 0x95` (`1001 0101₂`)  →  `Y1 = 1001₂` (`TD1` + `TA1` present; `TB1, TC1` absent)  +  `K = 5` Historical Bytes (`T1..T5`)", fill="surface2", border="gold", col="white", pt=19.5)

    # ==========================================================================
    # SLIDE 16 — Left 3 Connected Vertical Cascade Cards + Right Tight Diagram
    # ==========================================================================
    cs = cs_list[15]
    cs.reset_to_header(title="Recursive TAi–TDi Chain, T=15 Global & Compact-TLV")
    casc16 = [
        ("STEP 1  •  RECURSIVE `TDi` & `TA2` MODE", "Each `TDi` high nibble `Y(i+1)` flags `TA..TD(i+1)`; `TA2` locks Specific Mode without `PPS`.", "cyan"),
        ("STEP 2  •  `T=15` GLOBAL BYTES (NOT A PROTOCOL)", "`T=15` in `TDi` qualifies global hardware bytes: `TA` (`Clock Stop` + V-Class) & `TB` (`C6 SPU`).", "gold"),
        ("STEP 3  •  COMPACT-TLV HISTORICAL (`T1–TK`)", "`0–15 B` (`0x00`/`0x80` per `7816-4`) advertise lifecycle `LCS`, `AID` selection & Extended `APDU`.", "emerald"),
    ]
    cs.begin("wipe")
    for idx, (ctit, cbody, ccol) in enumerate(casc16):
        cy = 1.66 + idx * 3.08
        cs.card(0.80, cy, 9.60, 2.72, ctit, cbody, accent=ccol, head_pt=22.0, body_pt=20.5)
        if idx < 2:
            cs.line(5.60, cy + 2.74, 5.60, cy + 3.06, col="cyan", width_pt=2.4, arrow=True)
    cs.end()
    cs.framed_image("s16_0.png", 10.72, 1.66, 8.48, 7.10, is_white=False, border="cyan")
    cs.pill(10.72, 8.98, 8.48, 1.56, "Zero-Overhead Bitmap Rule:\nChain ends when `TDi` is omitted or `Y(i+1) == 0000₂`", fill="surface2", border="gold", col="gold", pt=19.5)

    # ==========================================================================
    # SLIDE 17 — Top 4-Byte Live PPS Speedometer Ribbon + Diagram Left & Cards Right
    # ==========================================================================
    cs = cs_list[16]
    cs.reset_to_header(title="PPS Frame Architecture (3–6 Bytes) & Baud Negotiation")
    cs.begin("wipe")
    cs.box(0.80, 1.62, 18.40, 2.15, fill="surface", border="border", border_pt=1.1, radius=16)
    cs.text(1.08, 1.76, 17.80, 0.36, "LIVE 4-BYTE PPS EXCHANGE (`FF 10 96 79`)  •  CARD ECHOES IDENTICAL BYTES TO COMMIT", pt=18.0, col="cyan", mono_col="cyan", bold=True)
    pps_boxes = [
        ("0xFF", "PPSS Fixed", "cyan"),
        ("0x10", "PPS0 (PPS1+T=0)", "cyan"),
        ("0x96", "PPS1 (512/32=16)", "gold"),
        ("0x79", "PCK (XOR==00)", "cyan"),
    ]
    for idx, (hx, lb, col) in enumerate(pps_boxes):
        bx = 1.08 + idx * 3.12
        cs.box(bx, 2.24, 2.92, 1.32, fill="surface2", border=col, border_pt=1.5, radius=12)
        cs.text(bx + 0.08, 2.34, 2.76, 0.56, f"`{hx}`", pt=27.0, col=col, mono_col=col, bold=True, align=PP_ALIGN.CENTER)
        cs.text(bx + 0.08, 2.96, 2.76, 0.42, lb, pt=17.5, col="white", align=PP_ALIGN.CENTER, bold=True)
    cs.line(13.48, 2.90, 14.12, 2.90, col="gold", width_pt=2.6, arrow=True)
    cs.pill(14.22, 2.24, 4.68, 1.32, "`372 → 16 clk/ETU`\n23.25× FASTER BAUD", fill="bg", border="emerald", col="emerald", pt=20.5)
    cs.end()

    cs.framed_image("s17_0.png", 0.80, 4.02, 8.25, 6.52, is_white=True, border="cyan")
    cs.card(
        9.35, 4.02, 9.85, 3.12,
        "GENERAL VARIABLE FRAME (`3 TO 6 BYTES`)",
        "`PPSS` (`0xFF`), `PPS0` (`b7..b5` + `T`), and `PCK` (`XOR == 0x00`) are mandatory; `PPS1` (`Fi/Di`), `PPS2`, and `PPS3` appear only if `PPS0` flags them.",
        accent="gold", badge="3–6 BYTES", head_pt=23.0, body_pt=21.0,
    )
    cs.card(
        9.35, 7.42, 9.85, 3.12,
        "PHYSICAL `CLK` INVARIANT & ECHO HANDSHAKE",
        "`PPS` updates `(Fi, Di)` baud dividers & protocol `T`—it NEVER alters physical `CLK` frequency `f`. Speed takes effect once the card echoes the request.",
        accent="cyan", badge="CLK INVARIANT", head_pt=23.0, body_pt=21.0,
    )

    # ==========================================================================
    # SLIDE 18 — Panoramic Timeline + 3 Giant Formula Showcase Cards (FIX #10)
    # ==========================================================================
    cs = cs_list[17]
    cs.reset_to_header(title="Timing Equations: ETU, Guard Time & Work Waiting Time")
    cs.framed_image("s18_0.png", 0.80, 1.60, 18.40, 4.25, is_white=False, border="cyan")
    eqs18 = [
        (
            "ETU = F / (D · f)",
            "ELEMENTARY TIME UNIT (s)",
            "`F` = clock factor, `D` = baud divisor, `f` = `CLK` (Hz). Default `Fi=372, Di=1`.",
            "~104 µs (9,600 bps) @ 3.57 MHz",
            "cyan",
        ),
        (
            "GT = 12 + N",
            "GUARD TIME (ETUs)",
            "`N` = extra guard integer in `TC1` (`0..255`). Minimum start-to-start spacing.",
            "12 ETU Def • 11 ETU if T=1, N=255",
            "gold",
        ),
        (
            "WWT = 960·WI·Fi / f",
            "WORK WAITING TIME (T=0, s)",
            "`WI` = `TC2` integer (default `10`), `Fi` = `ATR` clock factor (`= 960·D·WI` `ETUs`).",
            "1.00 s Default Timeout @ 3.57 MHz",
            "emerald",
        ),
    ]
    cs.begin("wipe")
    ew18 = (18.40 - 2 * 0.30) / 3.0
    for idx, (feq, fsub, fdesc, fpill, fcol) in enumerate(eqs18):
        ex = 0.80 + idx * (ew18 + 0.30)
        cs.box(ex, 6.08, ew18, 4.46, fill="surface", border=fcol, border_pt=1.3, radius=16)
        cs.box(ex + 0.24, 6.32, ew18 - 0.48, 1.12, fill="surface2", border=fcol, border_pt=1.5, radius=12)
        cs.text(ex + 0.30, 6.56, ew18 - 0.60, 0.68, f"`{feq}`", pt=28.0 if "WWT" in feq else 31.0, col=fcol, mono_col=fcol, bold=True, align=PP_ALIGN.CENTER)
        cs.text(ex + 0.26, 7.62, ew18 - 0.52, 0.42, fsub, pt=19.5, col="white", bold=True, align=PP_ALIGN.CENTER)
        cs.text(ex + 0.26, 8.12, ew18 - 0.52, 1.50, fdesc, pt=19.5, col="text", mono_col=fcol, align=PP_ALIGN.CENTER, line_spc=1.18)
        cs.pill(ex + 0.26, 9.84, ew18 - 0.52, 0.48, fpill, fill="bg", border=fcol, col=fcol, pt=17.5)
    cs.end()

    # ==========================================================================
    # SLIDE 19 — Top 11-Box Live ATR Hex Strip + Trace Left & Cards Right
    # ==========================================================================
    cs = cs_list[18]
    cs.reset_to_header(title="Live 11-Byte ATR Hex Dissection & XOR Verification")
    cs.begin("wipe")
    cs.box(0.80, 1.62, 18.40, 2.15, fill="surface", border="border", border_pt=1.1, radius=16)
    atr19 = [
        ("3B", "TS", "cyan"), ("95", "T0", "cyan"), ("96", "TA1", "gold"),
        ("80", "TD1", "cyan"), ("01", "TD2", "cyan"), ("80", "T1", "gold"),
        ("31", "T2", "gold"), ("80", "T3", "gold"), ("81", "T4", "gold"),
        ("05", "T5", "gold"), ("37", "TCK", "emerald"),
    ]
    bw19 = (17.84 - 10 * 0.12) / 11.0
    for idx, (hx, lb, col) in enumerate(atr19):
        bx = 1.08 + idx * (bw19 + 0.12)
        cs.box(bx, 1.82, bw19, 1.74, fill="surface2", border=col, border_pt=1.4, radius=10)
        cs.text(bx + 0.04, 1.90, bw19 - 0.08, 0.34, f"`[{idx}]`", pt=16.5, col="muted", mono_col="muted", align=PP_ALIGN.CENTER)
        cs.text(bx + 0.04, 2.30, bw19 - 0.08, 0.62, f"`{hx}`", pt=27.0, col=col, mono_col=col, bold=True, align=PP_ALIGN.CENTER)
        cs.text(bx + 0.04, 3.02, bw19 - 0.08, 0.40, lb, pt=18.0, col="white", bold=True, align=PP_ALIGN.CENTER)
    cs.end()

    cs.framed_image("s19_0.png", 0.80, 4.02, 8.20, 6.52, is_white=True, border="cyan")
    cs.card(
        9.30, 4.02, 9.90, 2.45,
        "HEADER & BAUD (`3B | 95 | 96`)",
        "`3B` Direct logic; `95` (`T0`) = `TA1+TD1` & `K=5`; `96` (`TA1`) = `Fi=512, Di=32` (`16 clk/ETU`).",
        accent="cyan", head_pt=22.0, body_pt=20.0,
    )
    cs.card(
        9.30, 6.68, 9.90, 2.35,
        "PROTOCOL CHAIN & TLV (`80 | 01 | 80..05`)",
        "`80` (`TD1`) offers `T=0`; `01` (`TD2`) offers `T=1` & ends chain; `80..05` sets active `LCS=05`.",
        accent="gold", head_pt=22.0, body_pt=20.0,
    )
    cs.pill(9.30, 9.24, 9.90, 1.30, "Mandatory `TCK = 0x37` (`T=1` offered, `TS` excluded):\n`95 ⊕ 96 ⊕ 80 ⊕ 01 ⊕ 80 ⊕ 31 ⊕ 80 ⊕ 81 ⊕ 05 ⊕ 37 == 0x00`", fill="surface2", border="emerald", col="emerald", pt=18.5)
