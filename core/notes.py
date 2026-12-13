"""RTL Egyptian Arabic speaker notes writer with BiDi LRM protection."""

import re
from pptx.util import Pt
from pptx.enum.text import PP_ALIGN

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
A = f"{{{A_NS}}}"

_BIDI_RE = re.compile(
    r"([A-Za-z0-9][A-Za-z0-9\s\.\-\_\/\:\+\=\~\,\&\(\)\%\×\•\–\*]*[A-Za-z0-9\)]|[A-Za-z0-9])"
)


def apply_rtl_notes(slide, note_text: str) -> None:
    """Write pure spoken Arabic speaker notes with OOXML rtl='1' and BiDi isolation."""
    ns = slide.notes_slide
    tf = ns.notes_text_frame
    tf.clear()
    txBody = tf._txBody
    for p_el in list(txBody.findall(f"{A}p"))[1:]:
        txBody.remove(p_el)

    for idx, line in enumerate(note_text.strip().split("\n")):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.RIGHT
        pPr = p._p.get_or_add_pPr()
        pPr.set("rtl", "1")
        pPr.set("algn", "r")
        r = p.add_run()
        r.text = _BIDI_RE.sub(lambda m: f"\u200E{m.group(0)}\u200E", line)
        r.font.name = "Arial"
        r.font.size = Pt(13.5)


def patch_notes_master_rtl(prs) -> None:
    """Set notes master paragraph properties to RTL so PowerPoint notes pane aligns right."""
    try:
        nm = prs.notes_master
        for pPr in nm._element.findall(f".//{A}pPr"):
            pPr.set("rtl", "1")
            pPr.set("algn", "r")
    except Exception:
        pass
