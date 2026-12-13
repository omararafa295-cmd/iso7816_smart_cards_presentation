"""Part module: APDU Architecture, SW1–SW2 & T=0 / T=1 Transport
Owner: Anas Mohamed Ahmed
Slides: 20–25

Edit ONLY this file when working on your branch/fork.
Both slide layout code and Egyptian Arabic speaker notes (`NOTES`) live here.
"""

from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from core.engine import CreativeSlide, style_run
from core.theme import TITLE_FONT, BODY_FONT

SLIDE_NUMBERS = [20, 21, 22, 23, 24, 25]

# Egyptian Arabic speaker notes (applied with RTL BiDi protection during build)
NOTES: dict[int, str] = {
    20: "شكراً يا عمرو، السلام عليكم يا دكتور أحمد.\nأنا أنس محمد وهتكلم معاكم في الجزء الرابع عن لغة التخاطب بين الـ Reader والكارت وهي الـ APDUs حسب ISO/IEC 7816-4، وطريقة نقلها على السلك عبر T=0 و T=1.\nأي Command APDU لازم يبدأ بـ Header إجباري من أربع بايتات: CLA لفئة الأمر، و INS للأمر نفسه، و P1 و P2 كبارامترات. بعدهم اختيارياً حسب نوع الأمر بيجي Lc لطول الداتا المبعوتة، والـ Data، و Le لطول الرد المتوقع.\nوده بيدينا أربع حالات قياسية: Case 1 عبارة عن Header بس أربع بايتات وردّه SW1–SW2 بس؛ Case 2 عبارة عن Header و Le زي أمر READ BINARY لما بقرأ من الكارت؛ Case 3 عبارة عن Header و Lc و Data زي VERIFY PIN لما ببعت داتا للكارت؛ و Case 4 عبارة عن Header و Lc و Data و Le رايح جاي زي SELECT AID.\nوفي المقابل، كل رد R-APDU بيكون فيه داتا اختيارية في Case 2 و Case 4 بس، ولازم ينتهي ببايتين إجباريين SW1–SW2، ودايماً بنشيك عليهم قبل ما نقرأ أي داتا.\nطب إيه الفرق بين الـ Short والـ Extended APDU وإزاي بنفك الـ Header؟",
    21: "أولاً الفرق بين الـ Short والـ Extended APDU: الـ Short APDU ده الوضع الافتراضي ومدعوم في كل الكروت، بيكون فيه Lc بايت واحد لحد 255 بايت، و Le بايت واحد ولو قيمته 0x00 معناها 256 بايت.\nأما الـ Extended APDU فبيحط Prefix قيمته 0x00 وبعده اتنين بايت Big-Endian فبينقل لحد 65,535 بايت، بس نخلي بالنا إن دعم الـ Extended APDU اختياري ولازم الكارت يعلن عنه في الـ ATR أو ملف EF.ATR، وده أساسي للشهادات الكبيرة والبصمات ومفاتيح الـ Post-Quantum.\nثانياً فك الـ Header: في بايت الـ CLA الأساسي اللي فيه b8=0 و b7=0، البتات b4–b3 بتتحكم في الـ Secure Messaging، والبتات b2–b1 بتختار الـ Logical Channel من 0 لـ 3، وفي الـ Extended CLA بتوصل لـ 19 قناة. أما الـ INS فزي A4 للـ SELECT و B0 للـ READ و 20 للـ VERIFY و C0 للـ GET RESPONSE.\nيلا نشوف Trace حقيقي لأمر EMV SELECT AID ونفهم أكواد الـ SW1–SW2.",
    22: "ده أمر حقيقي لما تحط كارت Mastercard في ماكينة POS وهو 00 A4 04 00 07 A0000000041010 00.\nالبايت 00 هو CLA، و A4 هو SELECT، و 04 اختيار بالـ DF Name أو AID، و 00 رجّعلي الـ FCI، و 07 طول الـ AID بتاع ماستركارد سبع بايتات، وآخر 00 يعني مستني لحد 256 بايت. الكارت يرد ببيانات FCI بصيغة BER-TLV Tag 6F وآخرها 90 00.\nوبالنسبة لأكواد SW1–SW2، في النجاح والتحكم في النقل عندنا: 90 00 يعني تم بنجاح، و 61 xx يعني فيه xx بايت جاهزين ابعت GET RESPONSE، و 6C xx يعني قيمة Le غلط عيد نفس الأمر بقيمة Le تساوي xx.\nوفي التحذيرات والأخطاء عندنا: 63 Cx يعني الـ PIN غلط وفاضلك x محاولات، مثلاً 63 C2 يعني فاضلك محاولتين قبل ما الكارت يقفل، و 67 00 طول غلط، و 69 82 محتاج Authentication الأول، و 6A 82 الملف أو الـ AID مش موجود.\nطب الـ APDUs دي بتتنقل إزاي على السلك في بروتوكول T=0؟",
    23: "بروتوكول T=0 هو بروتوكول قديم شوية شغال Byte-by-Byte أو Character-Oriented.\nالـ Reader بيبعت دايماً خمس بايتات وهي CLA و INS و P1 و P2 و P3، والكارت بيتحكم في السرعة عن طريق Procedure Bytes: لو رد بنفس INS يعني ابعت بقية الداتا كلها، لو رد بمقلوبها ~INS يعني ابعت بايت واحد بس، ولو رد بـ 0x60 أو NULL يعني اصبر عليا أنا شغال وجدد الـ WWT Timer.\nمعالجة الأخطاء بتتم على مستوى البايت: لو الـ Parity باظت، المستقبِل يشد خط C7 Low عند 10.5 ETU فالبايت يتبعت تاني فوراً، وده مبيحتاجش SRAM كبيرة في الكارت.\nوعيبه الأساسي في Case 4: لأن P3 بتشيل طول واحد بس، لازم الأمر يتقسم على خطوتين، نبعت الداتا بـ Lc فالكارت يرد بـ 61 xx، فنرجع نبعتله أمر GET RESPONSE وهو 00 C0 00 00 xx عشان نسحب الرد.\nوعشان نحل قيود T=0، اتعمل البروتوكول الحديث T=1.",
    24: "بروتوكول T=1 شغال Block-Oriented زي شبكات الداتا الحديثة، وكل Block بيتكون من تلات أجزاء.\nأولاً الـ Prologue من تلات بايتات وهي NAD و PCB و LEN.\nثانياً الـ Information Field أو INF، وده بيشيل من 0 لـ 254 بايت كحد أقصى للـ Block الواحد، وهنا معلومة مهمة جداً: الـ 254 بايت دي حد الـ Block الواحد، مش حد طول الـ APDU الكلي.\nثالثاً الـ Epilogue، وده إما بايت واحد LRC بـ XOR أو اتنين بايت CRC-16 لاكتشاف الأخطاء.\nوبالنسبة لحجم البفر بتاع الكارت IFSC، الافتراضي بيكون 32 بايت بس، إلا لو الكارت أعلن رقم أكبر في الـ ATR أو اتفقوا عليه بـ S-Block IFS.\nولو الـ APDU أكبر من الـ IFSC، بيتقسم أوتوماتيك على كذا I-Block باستخدام بت الـ Chaining اللي اسمه M-bit في الـ PCB، والـ R-Block بيعمل ACK و NAK، والـ S-Block بيعمل WTX و RESYNCH.\nتعالوا نقارن سريعاً بين T=0 و T=1 عشان نعرف كل واحد بيستخدم فين.",
    25: "في المقارنة دي بنشوف الفرق الهندسي بوضوح.\nبروتوكول T=0 بيقدم حماية على مستوى البايت بالـ Parity وإعادة إرسال عند 10.5 ETU، وبيستهلك RAM قليلة جداً، لكنه بيخلط طبقة النقل بطبقة الـ APDU ومحتاج GET RESPONSE في Case 4، ولسه هو الأساس المنتشر في شرائح الـ SIM والـ USIM.\nأما بروتوكول T=1 فبيقدم حماية على مستوى الـ Block كله بـ LRC أو CRC-16، مع فصل تام بين الطبقات، وبيدعم الـ Chaining بالـ M-bit والـ WTX، وبينفذ Case 4 في تبادل واحد طبيعي، وعشان كده T=1 منتشر في كروت الـ PKI والبطاقات الذكية الوطنية eID، بينما معيار EMV بيسمح ببروتوكول T=0 أو T=1، وجوازات السفر الإلكترونية الـ ePassports بتشتغل لاتلامسي ببروتوكول ISO 14443 T=CL.\nبعد ما غطينا كل طبقات الاتصال، هسيبكم دلوقتي مع محمد نبيل يتكلم عن التشفير والأمان والتطبيقات العالمية والمراجع."
}


def build_part_04(cs_list: list[CreativeSlide]) -> None:
    """Populate slides 20–25 in-place on `cs_list`."""
    # ==========================================================================
    # SLIDE 20 — Top 7-Field C-APDU Strip + 2x2 Cases Grid + Right R-APDU Pillar
    # ==========================================================================
    cs = cs_list[19]
    cs.reset_to_header(title="C-APDU 4-Byte Header, Cases 1–4 & R-APDU Trailer")
    cs.begin("wipe")
    apdu20 = [
        ("CLA", "1 B Class", 2.05, "cyan", False),
        ("INS", "1 B Opcode", 2.05, "cyan", False),
        ("P1", "1 B Param 1", 2.05, "cyan", False),
        ("P2", "1 B Param 2", 2.05, "cyan", False),
        ("Lc", "0 / 1 / 3 B", 2.30, "gold", True),
        ("Command Data", "0 – 65,535 B", 4.50, "gold", True),
        ("Le", "0 – 3 B", 2.20, "gold", True),
    ]
    ax20 = 0.80
    for fnam, fsz, fw20, fcol, opt in apdu20:
        cs.box(ax20, 1.62, fw20, 1.98, fill="surface2" if not opt else "surface", border=fcol, border_pt=1.5, radius=14, dashed=opt)
        cs.text(ax20 + 0.08, 1.84, fw20 - 0.16, 0.72, f"`{fnam}`", pt=26.0, col=fcol, mono_col=fcol, bold=True, align=PP_ALIGN.CENTER)
        cs.text(ax20 + 0.08, 2.74, fw20 - 0.16, 0.56, fsz, pt=18.5, col="white" if not opt else "muted", align=PP_ALIGN.CENTER, bold=True)
        ax20 += fw20 + 0.20
    cs.end()

    cases20 = [
        ("CASE 1  •  Header Only", "`CLA | INS | P1 | P2`\nNo payload; returns `SW1–SW2` only.", "cyan"),
        ("CASE 2  •  Header + `Le`", "`CLA | INS | P1 | P2 | Le`\nReads up to `Le` bytes (`READ BINARY`).", "gold"),
        ("CASE 3  •  Header + `Lc` + Data", "`CLA | INS | P1 | P2 | Lc | Data`\nSends command payload (`VERIFY PIN`).", "gold"),
        ("CASE 4  •  Full Bidirectional", "`CLA | INS | P1 | P2 | Lc | Data | Le`\nSends `Lc` + receives `Le` (`SELECT AID`).", "cyan"),
    ]
    mw20, mh20 = 5.95, 3.20
    for idx, (ctit, cbody, ccol) in enumerate(cases20):
        r, c = divmod(idx, 2)
        cs.card(0.80 + c * (mw20 + 0.28), 3.90 + r * (mh20 + 0.24), mw20, mh20, ctit, cbody, accent=ccol, head_pt=22.5, body_pt=20.5, top_bar=True)

    # Right Tall R-APDU Pillar!
    cs.begin("fade")
    cs.box(13.26, 3.90, 5.94, 6.64, fill="surface", border="emerald", border_pt=1.5, radius=16)
    cs.box(13.26, 3.90, 5.94, 0.09, fill="emerald", border=None, radius=3)
    cs.text(13.56, 4.18, 5.34, 0.48, "RESPONSE APDU (`R-APDU`)", pt=24.0, col="emerald", mono_col="emerald", bold=True)
    cs.pill(13.56, 4.92, 5.34, 1.32, "Optional Body (`0 .. Le` Bytes)\nPresent in Case 2 & Case 4", fill="surface2", border="border", col="text", pt=19.0)
    cs.pill(13.56, 6.50, 2.55, 1.45, "`SW1`\nStatus 1", fill="surface2", border="emerald", col="emerald", pt=22.0)
    cs.pill(16.35, 6.50, 2.55, 1.45, "`SW2`\nStatus 2", fill="surface2", border="emerald", col="emerald", pt=22.0)
    cs.text(13.56, 8.26, 5.34, 2.00, "Mandatory 2-byte trailer returned after EVERY command—always inspect `SW1–SW2` before parsing data.", pt=20.0, col="text", mono_col="emerald", line_spc=1.20)
    cs.end()

    # ==========================================================================
    # SLIDE 21 — Panoramic Encoding Diagram + Left Card & Right 2x2 Opcode Grid
    # ==========================================================================
    cs = cs_list[20]
    cs.reset_to_header(title="Short vs. Extended APDUs & Header Bitfields")
    cs.framed_image("s21_0.png", 0.80, 1.60, 18.40, 4.55, is_white=True, border="cyan")
    cs.card(
        0.80, 6.42, 8.95, 4.12,
        "SHORT (UNIVERSAL) vs. EXTENDED (OPTIONAL)",
        [
            "Short `APDU`: `1 B` `Lc` (`1–255 B`) & `1 B` `Le` (`00=256 B`)—universal on `T=0` & `T=1`.",
            "Extended `APDU`: `0x00` prefix + `2 B` big-endian (`≤65,535 B`)—optional in `ATR`/`EF.ATR`.",
        ],
        accent="cyan", head_pt=22.5, body_pt=20.0, bullet=True, top_bar=True,
    )
    # Right Bento: CLA Bitfield Header + 2x2 INS Opcode Cheat-Sheet!
    cs.begin("wipe")
    cs.box(10.05, 6.42, 9.15, 4.12, fill="surface", border="border", border_pt=1.1, radius=16)
    cs.box(10.05, 6.42, 9.15, 0.09, fill="gold", border=None, radius=3)
    cs.text(10.35, 6.66, 8.55, 0.40, "`CLA` BITFIELDS & COMMON `INS` OPCODES", pt=21.0, col="gold", mono_col="gold", bold=True)
    cs.pill(10.35, 7.22, 8.55, 0.68, "`CLA`: `b8=0` ISO  •  `b4–b3` Secure Msg  •  `b2–b1` Ch `0–3` (`4–19` Ext)", fill="bg", border="border", col="text", pt=17.5)
    ins21 = [("`0xA4`  SELECT", "cyan"), ("`0xB0`  READ BINARY", "cyan"), ("`0x20`  VERIFY PIN", "gold"), ("`0xC0`  GET RESPONSE", "emerald")]
    for idx, (itxt, icol) in enumerate(ins21):
        r, c = divmod(idx, 2)
        cs.pill(10.35 + c * 4.38, 8.12 + r * 1.12, 4.18, 0.96, itxt, fill="surface2", border=icol, col=icol, pt=19.5)
    cs.end()

    # ==========================================================================
    # SLIDE 22 — Top 13-Box Mastercard SELECT Strip + 2x2 SW1–SW2 Grid & Trace
    # ==========================================================================
    cs = cs_list[21]
    cs.reset_to_header(title="Live EMV SELECT AID Trace & SW1–SW2 Status Taxonomy")
    cs.begin("wipe")
    cs.box(0.80, 1.62, 18.40, 2.12, fill="surface", border="border", border_pt=1.1, radius=16)
    emv22 = [
        ("00", "CLA", "cyan"), ("A4", "INS", "cyan"), ("04", "P1", "cyan"), ("00", "P2", "cyan"),
        ("07", "Lc", "gold"), ("A0", "RID", "cyan"), ("00", "RID", "cyan"), ("00", "RID", "cyan"),
        ("00", "RID", "cyan"), ("04", "RID", "cyan"), ("10", "PIX", "gold"), ("10", "PIX", "gold"),
        ("00", "Le", "emerald"),
    ]
    bw22 = (17.84 - 12 * 0.10) / 13.0
    for idx, (hx, lb, col) in enumerate(emv22):
        bx = 1.08 + idx * (bw22 + 0.10)
        cs.box(bx, 1.82, bw22, 1.72, fill="surface2", border=col, border_pt=1.3, radius=10)
        cs.text(bx + 0.02, 1.98, bw22 - 0.04, 0.68, f"`{hx}`", pt=25.0, col=col, mono_col=col, bold=True, align=PP_ALIGN.CENTER)
        cs.text(bx + 0.02, 2.86, bw22 - 0.04, 0.44, lb, pt=17.5, col="white", align=PP_ALIGN.CENTER, bold=True)
    cs.end()

    # Bottom Left: 2x2 SW1-SW2 Status Dashboard!
    sw_cards = [
        ("`90 00` — SUCCESS", "Command completed; `Tag 6F` `FCI` (`DF Name` + `PDOL`) valid.", "emerald"),
        ("`61 xx` — BYTES READY", "`xx` response bytes waiting; issue `00 C0 00 00 xx` (`T=0`).", "cyan"),
        ("`6C xx` — WRONG `Le`", "Exact length is `xx`; resend same command with `Le = xx`.", "gold"),
        ("`63 Cx` • `69 82` • `6A 82`", "`63 C2` = `2` `PIN` tries left; `69 82` = auth; `6A 82` = not found.", "coral"),
    ]
    sw_w, sw_h = 4.82, 3.12
    for idx, (stit, sbody, scol) in enumerate(sw_cards):
        r, c = divmod(idx, 2)
        cs.card(0.80 + c * (sw_w + 0.26), 4.02 + r * (sw_h + 0.28), sw_w, sw_h, stit, sbody, accent=scol, head_pt=21.5, body_pt=19.5, top_bar=True)

    cs.framed_image("s22_0.png", 10.98, 4.02, 8.22, 6.52, is_white=True, border="cyan")

    # ==========================================================================
    # SLIDE 23 — Left 4 Ping-Pong Exchange Cards + Right Tight T=0 Diagram
    # ==========================================================================
    cs = cs_list[22]
    cs.reset_to_header(title="Protocol T=0: Asynchronous Character-Oriented Transport")
    pings23 = [
        ("1. `IFD → ICC`: 5-BYTE HEADER", "Host always starts with `CLA | INS | P1 | P2 | P3` (`P3` = single 1-byte length).", "cyan"),
        ("2. `ICC → IFD`: PROCEDURE BYTES", "Card replies `INS` (send all), `~INS` (send 1 byte), or `0x60` `NULL` (reset `WWT`).", "gold"),
        ("3. `10.5 ETU` BYTE PARITY RETRY", "Receiver pulls `C7` Low at `10.5 ETU` on parity fault—minimal `SRAM` overhead.", "coral"),
        ("4. CASE 4 TWO-STEP (`61 xx` + `00 C0`)", "Sends `Lc` payload first, receives `61 xx`, then calls `GET RESPONSE` (`00 C0`).", "emerald"),
    ]
    for idx, (ptit, pbody, pcol) in enumerate(pings23):
        cs.card(0.80, 1.66 + idx * 2.26, 9.55, 2.04, ptit, pbody, accent=pcol, head_pt=21.5, body_pt=19.5)

    cs.framed_image("s23_0.png", 10.65, 1.66, 8.55, 7.10, is_white=True, border="gold")
    cs.pill(10.65, 8.98, 8.55, 1.56, "Legacy Telecom Workhorse:\nUniversal `SIM`/`USIM` baseline due to tiny `SRAM` footprint", fill="surface2", border="cyan", col="cyan", pt=19.5)

    # ==========================================================================
    # SLIDE 24 — Top T=1 Block Envelope Strip + Diagram Left & Cards Right
    # ==========================================================================
    cs = cs_list[23]
    cs.reset_to_header(title="Protocol T=1: Block Framing, IFSC & M-Bit Chaining")
    cs.begin("wipe")
    t1_strip = [
        ("NAD", "1 B Prologue", 2.55, "cyan"),
        ("PCB", "1 B (I/R/S + M)", 3.05, "cyan"),
        ("LEN", "1 B (00..FE)", 2.55, "cyan"),
        ("INF (APDU Slice)", "0..254 B/blk (Def IFSC=32 B)", 6.35, "gold"),
        ("EDC", "LRC (1B) / CRC (2B)", 3.10, "emerald"),
    ]
    tx24 = 0.80
    for fnam, fsub, fw24, fcol in t1_strip:
        cs.box(tx24, 1.62, fw24, 1.98, fill="surface2", border=fcol, border_pt=1.5, radius=14)
        cs.text(tx24 + 0.08, 1.82, fw24 - 0.16, 0.72, f"`{fnam}`", pt=25.0, col=fcol, mono_col=fcol, bold=True, align=PP_ALIGN.CENTER)
        cs.text(tx24 + 0.08, 2.72, fw24 - 0.16, 0.56, fsub, pt=18.0, col="white", align=PP_ALIGN.CENTER, bold=True)
        tx24 += fw24 + 0.20
    cs.end()

    cs.framed_image("s24_0.png", 0.80, 3.90, 8.35, 6.64, is_white=True, border="cyan")
    cs.card(
        9.45, 3.90, 9.75, 3.16,
        "PER-BLOCK `254 B` CAP & `IFSC`",
        "`254 B` caps a single block's `INF`—NOT total `APDU` length! Card buffer `IFSC` defaults to `32 B` unless raised in `ATR` `TAi` or negotiated via `S-Block IFS`.",
        accent="gold", badge="IFSC = 32 B", head_pt=22.5, body_pt=20.5,
    )
    cs.card(
        9.45, 7.36, 9.75, 3.18,
        "`I / R / S` BLOCKS & `PCB M-BIT` CHAINING",
        "`I-Blocks` split large payloads across linked blocks via `M-bit`; `R-Blocks` carry `ACK`/`NAK` recovery; `S-Blocks` manage `WTX` time extension & `RESYNCH`.",
        accent="cyan", badge="CLEAN OSI", head_pt=22.5, body_pt=20.5,
    )

    # ==========================================================================
    # SLIDE 25 — Panoramic Diagram + 3-Row Head-to-Head VS Battle Matrix (FIX #2)
    # ==========================================================================
    cs = cs_list[24]
    cs.reset_to_header(title="Comparing T=0 vs. T=1 Across Overhead, Reliability & Use")
    cs.framed_image("s25_0.png", 0.80, 1.58, 18.40, 4.18, is_white=True, border="cyan")
    cs.begin("wipe")
    cs.pill(0.80, 5.94, 7.60, 0.64, "PROTOCOL `T=0`  •  CHARACTER LINK", fill="surface2", border="cyan", col="cyan", pt=20.5)
    cs.pill(8.60, 5.94, 2.80, 0.64, "DIMENSION", fill="bg", border="border", col="muted", pt=18.0)
    cs.pill(11.60, 5.94, 7.60, 0.64, "PROTOCOL `T=1`  •  BLOCK LINK", fill="surface2", border="gold", col="gold", pt=20.5)

    vs_rows = [
        ("Per-byte even parity + `10.5 ETU` pull-low; minimal `SRAM`.", "ERROR & RAM", "Block `LRC` (`XOR`) or `16-bit CRC` + `R-Block` resend."),
        ("Mixes link & `APDU` layers; two-step `61 xx` + `GET RESPONSE`.", "OSI & CASE 4", "Clean layer split; `M-bit` chaining + single-trip Case 4."),
        ("Universal `SIM`/`USIM` baseline (`EMV` allows `T=0` or `T=1`).", "DEPLOYMENTS", "`T=1` common in `PKI`/`eID`; `EMV` allows `T=0`/`T=1`; `ePassports` contactless (`ISO 14443`, `T=CL`)."),
    ]
    for idx, (ltxt, mid, rtxt) in enumerate(vs_rows):
        ry = 6.74 + idx * 1.28
        rh = 1.14 if idx < 2 else 1.26
        cs.box(0.80, ry, 7.60, rh, fill="surface", border="cyan", border_pt=1.1, radius=12)
        cs.text(1.04, ry + 0.12, 7.12, rh - 0.24, ltxt, pt=19.5, col="text", mono_col="cyan", anchor=MSO_ANCHOR.MIDDLE, line_spc=1.14)
        cs.pill(8.60, ry + 0.14, 2.80, rh - 0.28, mid, fill="surface2", border="border", col="white", pt=17.5)
        cs.box(11.60, ry, 7.60, rh, fill="surface", border="gold", border_pt=1.1, radius=12)
        cs.text(11.84, ry + 0.12, 7.12, rh - 0.24, rtxt, pt=19.0 if idx == 2 else 19.5, col="text", mono_col="gold", anchor=MSO_ANCHOR.MIDDLE, line_spc=1.12)
    cs.end()
