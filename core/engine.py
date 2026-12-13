"""Core slide layout engine preserving the exact ISO/IEC 7816 creative design."""

import re
from PIL import Image
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from lxml import etree

from core.theme import PAL, TITLE_FONT, BODY_FONT, MONO_FONT, IMG_DIR

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = f"{{{A_NS}}}"
P = f"{{{P_NS}}}"


def set_radius(shape, px: int = 16):
    spPr = shape._element.spPr
    prst = spPr.find(f"{A}prstGeom")
    if prst is not None:
        av = prst.find(f"{A}avLst")
        if av is None:
            av = etree.SubElement(prst, f"{A}avLst")
        for g in list(av):
            av.remove(g)
        m = min(shape.width, shape.height)
        adj = max(1500, min(50000, int((px * 12700 / max(m, 1)) * 100000)))
        etree.SubElement(av, f"{A}gd", name="adj", fmla=f"val {adj}")


def style_run(r, font_name: str, pt: float, color_key: str, bold: bool = False):
    r.font.name = font_name
    r.font.size = Pt(pt)
    r.font.bold = bold
    r.font.color.rgb = PAL[color_key]
    rPr = r._r.get_or_add_rPr()
    for tag in ("latin", "ea", "cs"):
        el = rPr.find(f"{A}{tag}")
        if el is None:
            el = etree.SubElement(rPr, f"{A}{tag}")
        el.set("typeface", font_name)


def fill_para(p, text: str, body_pt: float, body_col: str = "text",
              mono_col: str = "cyan", bold: bool = False,
              align=PP_ALIGN.LEFT, line_spc: float = 1.18):
    """Supports `inline code` in Consolas with accent color, and normal text in Inter."""
    p.alignment = align
    p.line_spacing = line_spc
    for r_el in list(p._p.findall(f"{A}r")):
        p._p.remove(r_el)
    parts = re.split(r"(`[^`]+`)", text)
    for part in parts:
        if not part:
            continue
        r = p.add_run()
        if part.startswith("`") and part.endswith("`"):
            r.text = part[1:-1]
            style_run(r, MONO_FONT, max(17.5, body_pt - 0.5), mono_col, bold=True)
        else:
            r.text = part
            style_run(r, BODY_FONT, body_pt, body_col, bold=bold)


class CreativeSlide:
    def __init__(self, slide, idx: int):
        self.slide = slide
        self.idx = idx
        self.groups: list[dict] = []
        self._cur: list[int] | None = None
        self._cur_eff: str = "fade"

    def _reg(self, sh):
        if self._cur is not None:
            self._cur.append(sh.shape_id)
        return sh

    def begin(self, effect: str = "fade"):
        self.end()
        self._cur = []
        self._cur_eff = effect

    def end(self):
        if self._cur:
            self.groups.append({"effect": self._cur_eff, "ids": list(self._cur)})
        self._cur = None

    def reset_to_header(self, kicker: str | None = None, title: str | None = None,
                        kicker_col: str = "cyan", title_pt: float = 26.5):
        """Keep dark bg (id=2), kicker bar (id=5), kicker (id=8), title (id=9); remove old body shapes & old timing."""
        keep_ids = {2, 5, 8, 9}
        spTree = self.slide.shapes._spTree
        for el in list(spTree):
            cNvPr = el.find(f".//{P}cNvPr")
            if cNvPr is not None:
                sid = int(cNvPr.get("id", "0"))
                if sid not in keep_ids and sid != 1:
                    spTree.remove(el)
        old_t = self.slide._element.find(f"{P}timing")
        if old_t is not None:
            self.slide._element.remove(old_t)

        by_id = {sh.shape_id: sh for sh in self.slide.shapes}
        if 5 in by_id:
            by_id[5].left, by_id[5].top = Inches(0.80), Inches(0.44)
            by_id[5].width, by_id[5].height = Inches(0.55), Inches(0.08)
        if 8 in by_id:
            sh8 = by_id[8]
            sh8.left, sh8.top = Inches(1.50), Inches(0.32)
            sh8.width, sh8.height = Inches(17.70), Inches(0.32)
            txt_k = kicker if kicker is not None else sh8.text_frame.text.strip()
            p = sh8.text_frame.paragraphs[0]
            for r_el in list(p._p.findall(f"{A}r")):
                p._p.remove(r_el)
            r = p.add_run()
            r.text = txt_k
            style_run(r, BODY_FONT, 13.5, kicker_col, bold=True)
            r._r.get_or_add_rPr().set("spc", "140")
        if 9 in by_id:
            sh9 = by_id[9]
            sh9.left, sh9.top = Inches(0.80), Inches(0.72)
            sh9.width, sh9.height = Inches(18.40), Inches(0.68)
            txt_t = title if title is not None else sh9.text_frame.text.strip()
            safe_pt = min(title_pt, (17.60 / max(len(txt_t) * 0.80, 1.0)) * 72.0)
            safe_pt = max(21.0, round(safe_pt, 1))
            p = sh9.text_frame.paragraphs[0]
            p.line_spacing = 1.05
            for r_el in list(p._p.findall(f"{A}r")):
                p._p.remove(r_el)
            r = p.add_run()
            r.text = txt_t
            style_run(r, TITLE_FONT, safe_pt, "white", bold=True)
            self.groups.append({"effect": "fade", "ids": [s for s in (5, 8, 9) if s in by_id]})

    def box(self, x: float, y: float, w: float, h: float,
            fill: str = "surface", border: str | None = "border",
            border_pt: float = 1.1, radius: int = 16, dashed: bool = False):
        sh = self.slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
        sh.fill.solid()
        sh.fill.fore_color.rgb = PAL[fill]
        if border and border_pt > 0:
            sh.line.color.rgb = PAL[border]
            sh.line.width = Pt(border_pt)
            if dashed:
                ln = sh._element.spPr.find(f"{A}ln")
                if ln is not None:
                    etree.SubElement(ln, f"{A}prstDash", val="dash")
        else:
            sh.line.fill.background()
        set_radius(sh, radius)
        return self._reg(sh)

    def line(self, x1: float, y1: float, x2: float, y2: float,
             col: str = "cyan", width_pt: float = 2.0, arrow: bool = False, dashed: bool = False):
        cxn = self.slide.shapes.add_connector(1, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
        cxn.line.color.rgb = PAL[col]
        cxn.line.width = Pt(width_pt)
        ln = cxn._element.spPr.find(f"{A}ln")
        if ln is not None:
            if dashed:
                etree.SubElement(ln, f"{A}prstDash", val="dash")
            if arrow:
                etree.SubElement(ln, f"{A}tailEnd", type="triangle", w="med", len="med")
        return self._reg(cxn)

    def text(self, x: float, y: float, w: float, h: float,
             lines, pt: float = 22.0, col: str = "text", mono_col: str = "cyan",
             bold: bool = False, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP,
             line_spc: float = 1.18, space_after: float = 5.0, bullet: bool = False,
             use_title_font: bool = False):
        tb = self.slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tf = tb.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = anchor
        tf.margin_left = tf.margin_right = Inches(0.04)
        tf.margin_top = tf.margin_bottom = Inches(0.02)
        seq = [lines] if isinstance(lines, str) else list(lines)
        for i, item in enumerate(seq):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.space_after = Pt(space_after if i < len(seq) - 1 else 0)
            txt = f"▸  {item}" if bullet else item
            if use_title_font:
                p.alignment = align
                p.line_spacing = line_spc
                r = p.add_run()
                r.text = txt
                style_run(r, TITLE_FONT, pt, col, bold=bold)
            else:
                fill_para(p, txt, pt, col, mono_col, bold=bold, align=align, line_spc=line_spc)
        return self._reg(tb)

    def pill(self, x: float, y: float, w: float, h: float,
             txt: str, fill: str = "surface2", border: str = "cyan",
             col: str = "cyan", pt: float = 18.5, bold: bool = True):
        sh = self.box(x, y, w, h, fill=fill, border=border, border_pt=1.3, radius=18)
        tf = sh.text_frame
        lines = txt.split("\n")
        tf.word_wrap = len(lines) > 1 or w > 2.2
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        mx = 0.03 if w < 1.5 else 0.08
        tf.margin_left = tf.margin_right = Inches(mx)
        tf.margin_top = tf.margin_bottom = Inches(0.02)
        max_line_chars = max(len(ln_s.replace("`", "")) for ln_s in lines)
        inner_w = max(0.25, w - 2 * mx - 0.14)
        fit_pt = min(pt, (inner_w / max(max_line_chars * 0.65, 1.0)) * 72.0)
        fit_pt = max(13.5, round(fit_pt, 1))
        for i, ln_txt in enumerate(lines):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            fill_para(p, ln_txt, fit_pt, col, col, bold=bold, align=PP_ALIGN.CENTER, line_spc=1.10)
        return sh

    def card(self, x: float, y: float, w: float, h: float,
             heading: str, body, accent: str = "cyan",
             badge: str | None = None, footer_pill: str | None = None,
             head_pt: float = 24.0, body_pt: float = 21.5,
             top_bar: bool = False, effect: str = "fade", bullet: bool = False):
        auto_g = self._cur is None
        if auto_g:
            self.begin(effect)
        self.box(x, y, w, h, fill="surface", border="border", border_pt=1.1, radius=16)
        if top_bar:
            self.box(x, y, w, 0.08, fill=accent, border=None, radius=3)
        else:
            self.box(x, y, 0.09, h, fill=accent, border=None, radius=3)

        is_compact = h < 1.85
        px = x + (0.26 if not top_bar else 0.24)
        py = y + (0.12 if is_compact else (0.20 if not top_bar else 0.22))
        hw = (w - 0.46) if not badge else (w - 2.82)

        if badge:
            self.pill(x + w - 2.55, py - 0.02, 2.32, 0.44, badge, fill="surface2", border=accent, col=accent, pt=15.0)

        clean_hd = heading.replace("`", "")
        fit_hpt = min(head_pt, ((hw - 0.10) / max(len(clean_hd) * 0.68, 1.0)) * 72.0)
        fit_hpt = max(17.5, round(fit_hpt, 1))
        hh = 0.38 if is_compact else (0.44 if len(clean_hd) * (fit_hpt / 72.0) * 0.68 <= hw else 0.82)
        self.text(px, py, hw, hh, heading, pt=fit_hpt, col=accent, mono_col=accent, bold=True, line_spc=1.06)

        by = py + hh + (0.04 if is_compact else 0.08)
        bh = h - (by - y) - (0.76 if footer_pill else (0.10 if is_compact else 0.16))
        self.text(
            px, by, w - 0.48, max(0.45, bh), body,
            pt=body_pt, col="text", mono_col=accent,
            anchor=MSO_ANCHOR.MIDDLE if not footer_pill and h >= 2.8 else MSO_ANCHOR.TOP,
            line_spc=1.15 if is_compact else 1.20, space_after=4.5 if is_compact else 6.0, bullet=bullet,
        )
        if footer_pill:
            self.pill(px, y + h - 0.64, w - 0.48, 0.46, footer_pill, fill="bg", border=accent, col=accent, pt=17.5)
        if auto_g:
            self.end()

    def framed_image(self, img_file: str, x: float, y: float, w: float, h: float,
                     is_white: bool = True, border: str = "cyan", pad: float | None = None,
                     caption: str | None = None, effect: str = "wipe"):
        auto_g = self._cur is None
        if auto_g:
            self.begin(effect)
        self.box(x, y, w, h, fill="frame" if is_white else "surface", border=border, border_pt=1.4, radius=18)
        p = pad if pad is not None else (0.22 if is_white else 0.12)
        cap_h = 0.48 if caption else 0.0
        aw = max(0.5, w - 2 * p)
        ah = max(0.5, h - 2 * p - cap_h)

        full_path = IMG_DIR / img_file
        with Image.open(full_path) as im:
            iw, ih = im.size
        scale = min(aw / iw, ah / ih)
        nw, nh = iw * scale, ih * scale
        nx = x + p + (aw - nw) / 2.0
        ny = y + p + (ah - nh) / 2.0
        pic = self.slide.shapes.add_picture(str(full_path), Inches(nx), Inches(ny), Inches(nw), Inches(nh))
        self._reg(pic)

        if caption:
            self.pill(x + 0.18, y + h - 0.54, w - 0.36, 0.42, caption, fill="surface2", border=border, col=border, pt=15.5)
        if auto_g:
            self.end()
