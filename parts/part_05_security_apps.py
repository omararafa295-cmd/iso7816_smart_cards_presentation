"""Part module: Crypto, MF/DF/EF, Security, Applications & References
Owner: Mohamed Nabil
Slides: 26–32

Edit ONLY this file when working on your branch/fork.
Both slide layout code and Egyptian Arabic speaker notes (`NOTES`) live here.
"""

from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from core.engine import CreativeSlide, style_run
from core.theme import TITLE_FONT, BODY_FONT

SLIDE_NUMBERS = [26, 27, 28, 29, 30, 31, 32]

# Egyptian Arabic speaker notes (applied with RTL BiDi protection during build)
NOTES: dict[int, str] = {
    26: "شكراً يا أنس، السلام عليكم يا دكتور أحمد.\nأنا محمد نبيل وهختم معاكم الجزء الخامس والأخير: التشفير، نظام الملفات، الحماية من الهجمات الفيزيائية، التطبيقات العالمية، والمراجع.\nأول حاجة نفهمها إن الـ Smart Card شغالة في بيئة Hostile-Hands، يعني الكارت حرفياً في إيد المهاجم ويقدر يلعب في الـ VCC والـ CLK والـ I/O. عشان كده الشرائح المؤمّنة فيها Hardware Coprocessors مخصصة لـ AES-128 و AES-256 و 3DES و RSA-2048 و RSA-4096 و ECC، ومعاها AIS-31 TRNG عشان المفاتيح السرية تتولّد جوه السيليكون وما تخرجش منه أبداً.\nوفي ISO/IEC 7816-4 و 7816-8 عندنا تلات عمليات مصادقة أساسية: أمر 0x20 VERIFY للـ PIN بعدّاد محاولات في الـ NVM، وأمر 0x88 INTERNAL AUTH اللي فيه الكارت يوقّع تحدي عشان يثبت إنه أصلي، وأمري 0x84 و 0x82 EXTERNAL AUTH للمصادقة المتبادلة وفتح Secure Messaging.\nطب إزاي الملفات والمفاتيح دي متنظمة ومعزولة جوه الكارت؟",
    27: "معيار ISO/IEC 7816-4 بيفرض نظام ملفات هرمي منظم جداً.\nالجذر فوق اسمه Master File أو MF ورقمه ثابت 3F00.\nتحته Dedicated Files أو DF و ADF، كل تطبيق له فولدر معزول بنختاره بـ File ID من اتنين بايت أو بـ AID مسجل من 5 لـ 16 بايت.\nجوه كل DF فيه Elementary Files أو EF اللي بتشيل الداتا الفعلية بأربع أشكال: Transparent باينري، و Linear Fixed أو Variable للسجلات، و Cyclic للوجات العمليات المالية، و BER-TLV.\nوالعزل في الـ Java Card بيتم عن طريق الـ Java Card Firewall وده عزل برمجي جوه الـ Virtual Machine، وبعض الشرائح بتضيف كمان Hardware MPU لعزل الذاكرة، بجانب الـ Access Control Lists على كل ملف اللي بتشترط PIN أو Secure Messaging.\nطب لو المهاجم حاول يهاجم الشريحة نفسها في معمل بالكهرباء أو الليزر؟",
    28: "عندنا نوعين من الهجمات الفيزيائية: النوع الأول هو Side-Channel Attacks زي SPA و DPA و CPA، وفيه المهاجم يقيس استهلاك الباور أو الإشعاع الكهرومغناطيسي بالميكروثانية ويحللها إحصائياً عشان يسرب المفتاح.\nالنوع التاني هو Fault Injection أو DFA، وفيه يضرب الشريحة بنبضة ليزر أو يوقع الـ VCC أو الـ CLK لحظياً عشان يخلي المعالج ينط على فحص الـ PIN.\nفي الشرائح المؤمّنة بنستخدم Masking و Dual-Rail Logic و Clock Jitter و Active Shields وحساسات مع مسح فوري للمفاتيح Zeroization، وطبعاً دي خصائص Implementation-Dependent مش موجودة في كل كارت 7816.\nوهنا التمييز الجوهري في الـ Common Criteria، لازم نفرق بين تلات حاجات: الـ Protection Profile زي BSI-CC-PP-0084 للشرائح و BSI-CC-PP-0117 للـ 3S in SoC ده بيحط المتطلبات بس، المعمل بيعمل Evaluation، والشهادة Certification بتغطي المنتج المُختبر ده بس أو الـ TOE، مش أي شريحة تانية.\nتعالوا نشوف الكلام ده كله شغال على أرض الواقع فين حوالينا.",
    29: "أكبر تطبيقين عالميين لـ ISO/IEC 7816 في حياتنا اليومية هما البنوك والمحمول.\nأولاً كروت البنوك EMV Chip & PIN، ودي بتشتغل بمواصفات EMVCo Books 1–4 فوق 7816-3 و 7816-4 تلامسي و 14443 لاتلامسي: بتبدأ بـ SELECT AID، وبعدها مصادقة PKI سواء SDA أو DDA أو CDA، وبعدها توليد كود ARQC ديناميكي بيتغير مع كل معاملة عشان يمنع استنساخ الكارت.\nثانياً شبكات المحمول 5G USIM و eSIM و iSIM: الـ USIM حسب 3GPP TS 31.102 بينفذ Milenage أو TUAK وبيشفّر هوية المشترك SUCI جوه الشريحة بـ ECIES عشان يمنع الـ IMSI Catchers. والـ eUICC على باكج MFF2 بيتبرمج Over-The-Air حسب GSMA SGP.22، وأحدث جيل الـ iSIM بيدمج الـ Secure Sub-System جوه مودم الموبايل نفسه زي PP-0117.\nطب إيه التطبيقات الحكومية، وإيه الحاجات اللي الناس بتتلخبط وتفتكرها 7816 وهي لأ؟",
    30: "أولاً جوازات السفر الإلكترونية حسب ICAO Doc 9303 والبطاقات الذكية الوطنية، ودي مبنية فعلاً على نظام ملفات و APDUs بتاعة ISO/IEC 7816-4 لتخزين البصمات والبيانات DG1–DG14 وحمايتها بـ BAC و PACE والتوقيع الرقمي.\nثانياً كروت المواصلات MIFARE DESFire، وهنا الدقة الهندسية مهمة: DESFire لها Native Command Set خاص بيها فوق ISO/IEC 14443-4، وبتقبل لفّ أوامر 7816-4 كخيار إضافي Optional Wrapping بس.\nثالثاً مفاتيح الأمان FIDO2 و WebAuthn، بروتوكول CTAP2/CBOR هو بروتوكول مستقل خاص بيها ومبيستخدمش نظام ملفات 7816 ولا الـ Applets بتاعته، لكن فوق الـ NFC الرسائل بتاعته بتتشال جوه أوامر على شكل 7816-4 APDUs.\nأخيراً تعالوا نشوف المستقبل مع التشفير ما بعد الكمي وقائمة المراجع المدقّقة.",
    31: "في الشريط اللي فوق بنلخّص الرحلة والمستقبل: مع ظهور الحوسبة الكمية، العالم بدأ ينتقل لخوارزميات NIST FIPS 203 أو ML-KEM و FIPS 204 أو ML-DSA، ولأن مفاتيحها وتوقيعاتها بالكيلوبايت، هتعتمد بشكل مباشر على الـ Extended APDUs والـ T=1 Chaining ومع تعديلات ISO الجديدة 7816-6 و 7816-9 Amd 1:2026 اللي بتضيف Data Elements و Data Objects للمفاتيح المقاومة للحوسبة الكمية.\nوقدام حضرتك يا دكتور أحمد قايمة المراجع الـ 14 مرقّمة ومنظمة بالكامل ومُدقّقة من الكتالوجات الرسمية.\nفي العمود الشمال من واحد لسبعة عندنا معايير ISO/IEC الرسمية بإصداراتها وتعديلاتها، شاملة توضيح سحب 7816-1:2011 ودمجه في 7810:2019 + Amd 1:2024، وسحب 7816-7 وعدم استخدام 7816-14، ومعيار 14443-4.\nوفي العمود اليمين من تمانية لأربعتاشر عندنا مواصفات EMVCo v4.4 و ETSI TS 102 221 و 3GPP TS 31.102 و GSMA SGP.22 و ICAO Doc 9303 و FIDO CTAP 2.1 و 2.2، وملفات BSI Common Criteria و AIS 31، ومعايير NIST FIPS 203 و 204، ومرجع Smart Card Handbook الطبعة الرابعة لـ Rankl & Effing.\nوبكده نكون وصلنا لنهاية عرضنا.",
    32: "شكراً جداً لحضرتك يا دكتور أحمد عثمان، وشكراً لكل الزملاء على الاستماع.\nبالنيابة عن الفريق كله: عمر منير، عمر محمد فوزي، عمرو خالد، أنس محمد، وأنا محمد نبيل، يسعدنا جداً نسمع أسئلة حضرتك وملاحظاتك في أي جزء من العرض."
}


def build_part_05(cs_list: list[CreativeSlide]) -> None:
    """Populate slides 26–32 in-place on `cs_list`."""
    # ==========================================================================
    # SLIDE 26 — Panoramic Auth Diagram + Asymmetric Crypto Chips & Opcode Stack
    # ==========================================================================
    cs = cs_list[25]
    cs.reset_to_header(title="Hardware Crypto Coprocessors, TRNG & 7816-4/-8 Auth")
    cs.framed_image("s26_0.png", 0.80, 1.58, 18.40, 4.42, is_white=True, border="cyan")

    # Left 9.4": Hostile-Hands Silicon Crypto + 4 Engine Chips!
    cs.begin("fade")
    cs.box(0.80, 6.24, 9.35, 4.30, fill="surface", border="border", border_pt=1.1, radius=16)
    cs.box(0.80, 6.24, 9.35, 0.09, fill="cyan", border=None, radius=3)
    cs.text(1.10, 6.48, 8.75, 0.44, "HOSTILE-HANDS SILICON CRYPTO & `AIS-31` TRNG", pt=22.5, col="cyan", mono_col="cyan", bold=True)
    cs.text(1.10, 7.00, 8.75, 1.10, "`VCC`, `CLK` & `I/O` face untrusted terminals—dedicated hardware engines execute keys inside silicon:", pt=20.0, col="text", mono_col="cyan", line_spc=1.18)
    chips26 = [("`AES-128/256` & `3DES`", "cyan"), ("`RSA-2048 / 4096`", "gold"), ("`ECC` (`P-256 / 384`)", "cyan"), ("`AIS-31` Physical `TRNG`", "emerald")]
    for idx, (ctxt, ccol) in enumerate(chips26):
        r, c = divmod(idx, 2)
        cs.pill(1.10 + c * 4.46, 8.26 + r * 1.04, 4.26, 0.88, ctxt, fill="surface2", border=ccol, col=ccol, pt=19.0)
    cs.end()

    # Right 8.75": 3 Stacked Auth Opcode Strips!
    auths26 = [
        ("`0x20 VERIFY` (PIN)", "Checks secret against `NVM` retry counter (`0` = lock).", "cyan"),
        ("`0x88 INTERNAL AUTH`", "Card signs terminal nonce to prove genuine silicon.", "gold"),
        ("`0x84 + 0x82` MUTUAL", "Challenge–response derives `SM` `MAC+ENC` keys.", "emerald"),
    ]
    cs.begin("wipe")
    for idx, (atit, abody, acol) in enumerate(auths26):
        cs.card(10.45, 6.24 + idx * 1.48, 8.75, 1.36, atit, abody, accent=acol, head_pt=20.0, body_pt=18.0)
    cs.end()

    # ==========================================================================
    # SLIDE 27 — Left Tight Tree Diagram + Right 3 Indented Hierarchy Cards (FIX #1)
    # ==========================================================================
    cs = cs_list[26]
    cs.reset_to_header(title="Hierarchical File System (MF / DF / EF) & Access Control")
    cs.framed_image("s27_0.png", 0.80, 1.66, 8.40, 7.10, is_white=False, border="cyan")
    cs.pill(0.80, 8.98, 8.40, 1.56, "Per-File `ACLs`:\nEvery Read/Update/Sign Enforces `PIN` or `Secure Messaging`", fill="surface2", border="gold", col="gold", pt=19.5)

    # Indented hierarchy cards visually mirroring tree depth! (FIX #1 applied verbatim!)
    cs.card(
        9.50, 1.66, 9.70, 2.55,
        "LEVEL 0  •  ROOT MASTER FILE (`MF 3F00`)",
        "Single root directory (`FID 3F00`) anchoring the entire card file tree across multi-tenant applications.",
        accent="gold", head_pt=22.5, body_pt=20.5,
    )
    cs.card(
        9.95, 4.46, 9.25, 2.65,
        "LEVEL 1  •  DEDICATED FILES (`DF / ADF`)",
        "Isolated application directories selected by `2 B` `FID` or registered `5–16 B` `AID` (`ISO/IEC 7816-5`).",
        accent="cyan", head_pt=22.5, body_pt=20.5,
    )
    cs.card(
        10.40, 7.36, 8.80, 3.18,
        "LEVEL 2  •  `EF` RECORDS & VM ISOLATION",
        "Transparent, Linear, Cyclic & `BER-TLV` `EFs`. Java Card firewall = software isolation in the VM; a hardware `MPU` may add memory isolation on some chips.",
        accent="emerald", head_pt=22.0, body_pt=19.5,
    )

    # ==========================================================================
    # SLIDE 28 — Panoramic Diagram + 3-Stage Threat-to-Assurance Pipeline
    # ==========================================================================
    cs = cs_list[27]
    cs.reset_to_header(title="Side-Channel & Fault Defenses vs. Common Criteria TOEs")
    cs.framed_image("s28_0.png", 0.80, 1.60, 18.40, 4.35, is_white=False, border="cyan")
    pipe28 = [
        ("01  PHYSICAL ATTACKS", "Correlates `µs` power/`EM` traces (`SPA/DPA/CPA`) or injects laser/`VCC`/`CLK` faults (`DFA`) to leak keys.", "Hostile Lab Vectors", "coral"),
        ("02  OPTIONAL DEFENSES", "Hardened ICs combine boolean masking, dual-rail logic, `CLK` jitter, active shields & `SRAM` zeroization.", "Impl.-Dependent (Not All Cards)", "cyan"),
        ("03  CC CERTIFICATION", "`PP-0084` (`2014/V2-2026`) & `PP-0117` (`3S in SoC`) set criteria; labs certify ONLY that specific `TOE`.", "TOE-Specific Assurance", "gold"),
    ]
    cs.begin("wipe")
    pw28 = (18.40 - 2 * 0.44) / 3.0
    for idx, (ptit, pbody, pfoot, pcol) in enumerate(pipe28):
        px = 0.80 + idx * (pw28 + 0.44)
        cs.card(px, 6.20, pw28, 4.34, ptit, pbody, accent=pcol, footer_pill=pfoot, head_pt=22.5, body_pt=20.5, top_bar=True)
        if idx < 2:
            cs.line(px + pw28 + 0.04, 8.35, px + pw28 + 0.40, 8.35, col="cyan", width_pt=2.6, arrow=True)
    cs.end()

    # ==========================================================================
    # SLIDE 29 — Left Asymmetric Bento + Right Tight Photo & Spec Badges
    # ==========================================================================
    cs = cs_list[28]
    cs.reset_to_header(title="EMV Chip & PIN Banking and 5G USIM, eUICC & iSIM")
    cs.card(
        0.80, 1.66, 10.15, 3.55,
        "`EMV` CHIP & PIN TRANSACTION FLOW",
        "`SELECT AID` (`7816-4`) → offline `PKI` card auth (`SDA`/`DDA`/`CDA`) → per-transaction dynamic `ARQC` cryptogram over `7816-3` contact & `14443` contactless.",
        accent="cyan", badge="ANTI-CLONING", head_pt=23.5, body_pt=21.5,
    )
    cs.card(
        0.80, 5.48, 4.92, 5.06,
        "`5G USIM` & `SUCI`",
        "Removable `UICC` (`2FF–4FF`) runs `Milenage`/`TUAK` mutual auth & on-chip `ECIES` `SUCI` encryption against `IMSI` catchers.",
        accent="gold", footer_pill="3GPP TS 31.102", head_pt=23.0, body_pt=20.5, top_bar=True,
    )
    cs.card(
        6.03, 5.48, 4.92, 5.06,
        "`eUICC` (`eSIM`) & `iSIM`",
        "Soldered `MFF2` `eUICC` supports remote `OTA` provisioning; `iSIM` embeds an isolated `3S-in-SoC` (`PP-0117`) in modems.",
        accent="emerald", footer_pill="GSMA SGP.22", head_pt=23.0, body_pt=20.5, top_bar=True,
    )
    cs.framed_image("s29_0.png", 11.25, 1.66, 7.95, 6.22, is_white=False, border="cyan")
    cs.begin("fade")
    cs.pill(11.25, 8.12, 3.85, 1.10, "`ARQC` Dynamic\nPer-Tx Cryptogram", fill="surface", border="cyan", col="cyan", pt=19.0)
    cs.pill(15.35, 8.12, 3.85, 1.10, "`ECIES SUCI`\n5G Identity Privacy", fill="surface", border="gold", col="gold", pt=19.0)
    cs.pill(11.25, 9.42, 7.95, 1.12, "Billions of Active Secure Elements Worldwide", fill="surface2", border="emerald", col="emerald", pt=19.5)
    cs.end()

    # ==========================================================================
    # SLIDE 30 — Left Framed Photo + Right 3 Status-Badge Boundary Cards (FIX #3)
    # ==========================================================================
    cs = cs_list[29]
    cs.reset_to_header(title="ICAO ePassports, National eID, DESFire & FIDO2 Boundaries")
    cs.framed_image("s30_0.png", 0.80, 1.66, 8.05, 6.40, is_white=True, border="gold")
    cs.pill(0.80, 8.30, 8.05, 2.24, "Protocol Boundary Discipline:\nNot every contactless card or security token uses the `ISO/IEC 7816` file system or applets!", fill="surface2", border="gold", col="white", pt=19.5)

    cs.card(
        9.15, 1.66, 10.05, 2.76,
        "`ICAO DOC 9303` ePASSPORTS & NATIONAL `eID`",
        "Genuine `ISO/IEC 7816-4` `DF`/`EF` files & `APDUs` storing `DG1–DG14` biometrics (`BAC`/`PACE`) and `PKI` signatures.",
        accent="emerald", badge="NATIVE 7816-4", head_pt=22.5, body_pt=20.5,
    )
    cs.card(
        9.15, 4.66, 10.05, 2.76,
        "TRANSIT CARDS: `MIFARE DESFIRE` (`14443-4`)",
        "Operates its own native command set over `ISO/IEC 14443-4` frames, offering `7816-4` `APDU` wrapping only as an option.",
        accent="gold", badge="OPTIONAL WRAP", head_pt=22.5, body_pt=20.5,
    )
    # FIX #3 applied verbatim!
    cs.card(
        9.15, 7.66, 10.05, 2.88,
        "`FIDO2` / WEBAUTHN AUTHENTICATORS",
        "`CTAP2`/`CBOR` is its own protocol and does not use the `7816` file system or applets; over `NFC` it is carried in `7816-4`-style `APDUs`.",
        accent="cyan", badge="NFC 7816-STYLE", head_pt=22.5, body_pt=20.5,
    )

    # ==========================================================================
    # SLIDE 31 — Post-Quantum Banner + 2 Crisp Balanced Reference Columns (FIX #9)
    # ==========================================================================
    cs = cs_list[30]
    cs.reset_to_header(
        kicker="POST-QUANTUM HORIZON  •  NORMATIVE REFERENCES",
        title="Authoritative References & Normative Standards",
    )
    cs.card(
        0.80, 1.52, 18.40, 1.56,
        "POST-QUANTUM SILICON HORIZON (`NIST FIPS 203 & 204`)",
        "`ML-KEM` & `ML-DSA` keys leverage Extended `APDUs` & `T=1` chaining; `ISO/IEC 7816-6 & 7816-9 Amd 1:2026` add data elements/objects for quantum-safe keys.",
        accent="emerald", head_pt=20.0, body_pt=18.0,
    )
    refs_l = [
        "`[1]` `ISO/IEC 7810:2019 + Amd 1:2024` — Physical characteristics (absorbs withdrawn `7816-1:2011`, Aug 2024).",
        "`[2]` `ISO/IEC 7816-2:2007` — Dimensions & location of contacts (`C1–C8` datum).",
        "`[3]` `ISO/IEC 7816-3:2006 + Amd 1:2025` — Electrical interface (`A/B/C+`, Reset, `ATR`, `PPS`, `T=0/1`).",
        "`[4]` `ISO/IEC 7816-4:2020 + Amd 1:2023` — Organization, security & commands (`APDUs`, `MF/DF/EF`, `SM`).",
        "`[5]` `ISO/IEC 7816-5:2004` (`AID`) • `7816-6:2023+Amd 1:2026` (`PQC`) • `7816-8:2021+Amd 1` • `7816-9:2017+Amd 1:2026`.",
        "`[6]` `ISO/IEC 7816-10:1999` • `7816-11:2022` • `7816-12:2005+Cor 1` • `7816-13:2007` • `7816-15:2016+Amd 1` [`Pt 7` Wdn; `Pt 14` Unused].",
        "`[7]` `ISO/IEC 14443-4:2018 + Amd 1:2021` — Contactless proximity transmission protocol (`T=CL`).",
    ]
    refs_r = [
        "`[8]` `EMVCo` (Oct 2022) — EMV ICC Specifications for Payment Systems, Version 4.4 (Books 1–4).",
        "`[9]` `ETSI TS 102 221` & `3GPP TS 31.102` — `UICC` interface (`2FF–MFF2`, `C6 SPU`) & `5G USIM` application.",
        "`[10]` `GSMA SGP.22` (v3.1) — Remote SIM Provisioning (`RSP`) Specification for Consumer `eUICC` / `eSIM`.",
        "`[11]` `ICAO Doc 9303` (8th Ed., 2021) — Machine Readable Travel Documents (`eMRTD` `DG1–DG14`, `BAC`/`PACE`).",
        "`[12]` FIDO Alliance `CTAP 2.1 / 2.2` — Client to Authenticator Protocol (`CTAP2`/`CBOR`; `7816-4`-style `APDUs` over `NFC`).",
        "`[13]` `BSI-CC-PP-0084` (`2014 / V2-2026`), `BSI-CC-PP-0117-V2-2023` (`3S in SoC`) & `BSI AIS 20/31` v3.0 (2024).",
        "`[14]` `NIST FIPS 203 & 204` (Aug 2024, `ML-KEM`/`ML-DSA`) • Rankl & Effing (2010), Smart Card Handbook (4th ed., Wiley).",
    ]
    cs.card(0.80, 3.22, 9.05, 7.42, "I. CORE ISO/IEC NORMATIVE STANDARDS (JTC 1 / SC 17)", refs_l, accent="cyan", head_pt=19.0, body_pt=17.4, top_bar=True)
    cs.card(10.15, 3.22, 9.05, 7.42, "II. DOMAIN SPECIFICATIONS, ASSURANCE & HANDBOOK", refs_r, accent="gold", head_pt=19.0, body_pt=17.4, top_bar=True)

    # ==========================================================================
    # SLIDE 32 — Full-Bleed Closing Slide (Enhanced Typography & Team Showcase)
    # ==========================================================================
    cs = cs_list[31]
    s32_map = {sh.shape_id: sh for sh in cs.slide.shapes}
    old_t = cs.slide._element.find("{http://schemas.openxmlformats.org/presentationml/2006/main}timing")
    if old_t is not None:
        cs.slide._element.remove(old_t)
    spTree32 = cs.slide.shapes._spTree
    for sid in (13, 16, 19):
        if sid in s32_map:
            spTree32.remove(s32_map[sid]._element)
    for sid in (8, 11, 12, 20, 23):
        if sid in s32_map:
            cs.groups.append({"effect": "fade", "ids": [sid]})
    if 11 in s32_map:
        s32_map[11].height = int(1.10 * 914400)
    if 12 in s32_map:
        s32_map[12].height = int(0.62 * 914400)
        for r in s32_map[12].text_frame.paragraphs[0].runs:
            style_run(r, BODY_FONT, 28.0, "cyan", bold=True)

    cs.card(
        1.25, 6.25, 9.20, 3.55,
        "SUPERVISED BY DR. AHMED OTHMAN",
        [
            "Omar Mounir Arafa  •  Omar Mohamed Fawzy  •  Amr Khaled Hesseny",
            "Anas Mohamed Ahmed  •  Mohamed Nabil",
            "`ISO/IEC 7816` Smart Cards — Architecture, Communication & Applications",
        ],
        accent="gold", head_pt=22.0, body_pt=20.0,
    )
