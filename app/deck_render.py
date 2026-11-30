"""Renders a slide outline (JSON from the deck agent) into a designed 16:9 .pptx with python-pptx.

Design system: one theme = dark (title/closing backgrounds), primary (dominant), accent (sharp highlight),
tint (card fill on light slides). Motif: numbered accent circles + rounded tint cards. Charts stay native.
"""
import io
from pathlib import Path

from lxml import etree
from PIL import Image as PILImage
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

THEMES = {
    "midnight": {"label": "Midnight Executive", "dark": "1E2761", "primary": "1E2761", "accent": "F7B32B", "tint": "EEF1FA", "head": "Cambria"},
    "forest": {"label": "Forest & Moss", "dark": "1F3B26", "primary": "2C5F2D", "accent": "97BC62", "tint": "EFF5EA", "head": "Cambria"},
    "coral": {"label": "Coral Energy", "dark": "2F3C7E", "primary": "2F3C7E", "accent": "F96167", "tint": "FDEFF0", "head": "Calibri"},
    "terracotta": {"label": "Warm Terracotta", "dark": "3A2622", "primary": "B85042", "accent": "6E9C86", "tint": "F7EEEB", "head": "Cambria"},
    "teal": {"label": "Teal Trust", "dark": "063D45", "primary": "028090", "accent": "02C39A", "tint": "E6F4F3", "head": "Calibri"},
    "charcoal": {"label": "Charcoal Minimal", "dark": "212121", "primary": "36454F", "accent": "E4572E", "tint": "F2F2F2", "head": "Calibri"},
    "berry": {"label": "Berry & Cream", "dark": "45192B", "primary": "6D2E46", "accent": "D08C60", "tint": "F6EDEF", "head": "Cambria"},
    # sky-blue family (corporate / utility / energy look)
    "sky": {"label": "Sky Blue", "dark": "0B3A60", "primary": "0072BC", "accent": "5BC2E7", "tint": "EAF6FC", "head": "Calibri"},
    "harbour": {"label": "Harbour Blue", "dark": "06243F", "primary": "0E4C92", "accent": "38B6FF", "tint": "EBF5FD", "head": "Cambria"},
    "azure": {"label": "Azure Bright", "dark": "0A2540", "primary": "1F6FD1", "accent": "00B8D9", "tint": "E8F3FC", "head": "Calibri"},
    "energy": {"label": "Clean Energy Blue", "dark": "00375E", "primary": "005EB8", "accent": "7AC143", "tint": "EAF3FA", "head": "Calibri"},
    "skyline": {"label": "Skyline Warm", "dark": "0D3B66", "primary": "1D70B8", "accent": "F4A259", "tint": "EDF5FC", "head": "Cambria"},
}
LAYOUTS = ["title", "section", "agenda", "bullets", "cards", "stats", "process", "comparison",
           "quote", "image", "chart", "table", "timeline", "closing"]

TEXT, MUTED, WHITE, ON_DARK = "1F2328", "5E6670", "FFFFFF", "D9DEE8"
BODY = "Calibri"
SW, SH = 13.333, 7.5
MX = 0.6                      # side margin
CW = SW - 2 * MX              # content width
TOP, BOTTOM = 1.65, 6.75      # content area on light slides


def _rgb(h: str) -> RGBColor:
    return RGBColor.from_string(h)


def _clip(s, n: int) -> str:
    s = " ".join(str(s or "").split())
    return s if len(s) <= n else s[: n - 1].rstrip() + "…"


def _luminance(h: str) -> float:
    def ch(v):
        v /= 255
        return v / 12.92 if v <= 0.03928 else ((v + 0.055) / 1.055) ** 2.4
    r, g, b = (ch(int(h[i:i + 2], 16)) for i in (0, 2, 4))
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


def _contrast(a: str, b: str) -> float:
    la, lb = sorted((_luminance(a), _luminance(b)), reverse=True)
    return (la + 0.05) / (lb + 0.05)


def _mix(h: str, other: str, t: float) -> str:
    """Blend hex color h toward `other` by t (0..1)."""
    a = [int(h[i:i + 2], 16) for i in (0, 2, 4)]
    b = [int(other[i:i + 2], 16) for i in (0, 2, 4)]
    return "".join(f"{round(x + (y - x) * t):02X}" for x, y in zip(a, b))


class DeckRenderer:
    def __init__(self, theme: str, images: list[Path], deck_title: str = ""):
        self.t = THEMES.get(theme, THEMES["midnight"])
        self.images = images
        self.deck_title = deck_title
        self.prs = Presentation()
        self.prs.slide_width, self.prs.slide_height = Inches(SW), Inches(SH)
        self.blank = self.prs.slide_layouts[6]
        self.page = 0
        self.section_no = 0
        p = self.t
        # accent as text on white only when it has ~3:1 contrast (large text); else use primary
        self.accent_text = p["accent"] if 1.05 / (_luminance(p["accent"]) + 0.05) >= 3 else p["primary"]
        # small label colour on primary-filled cards
        self.label_on_primary = p["accent"] if _contrast(p["accent"], p["primary"]) >= 3 else ON_DARK
        self.series_colors = [p["primary"], p["accent"], _mix(p["primary"], WHITE, 0.45),
                              _mix(p["accent"], "000000", 0.25), _mix(p["primary"], WHITE, 0.7), MUTED]

    # ---------- primitives ----------
    def _slide(self, dark: bool = False):
        s = self.prs.slides.add_slide(self.blank)
        s.background.fill.solid()
        s.background.fill.fore_color.rgb = _rgb(self.t["dark"] if dark else WHITE)
        self.page += 1
        return s

    def _text(self, slide, x, y, w, h, paras, size=16, color=TEXT, bold=False, font=None, align=PP_ALIGN.LEFT,
              anchor=MSO_ANCHOR.TOP, italic=False, space_after=6, name=None):
        tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        if name:
            tb.name = name
        tf = tb.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        tf.vertical_anchor = anchor
        for i, para in enumerate([paras] if isinstance(paras, str) else paras):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.alignment = align
            p.space_after = Pt(space_after)
            r = p.add_run()
            r.text = para
            f = r.font
            f.size, f.bold, f.italic, f.name = Pt(size), bold, italic, font or BODY
            f.color.rgb = _rgb(color)
        return tb

    def _shape(self, slide, kind, x, y, w, h, fill, radius=None, line=None):
        sh = slide.shapes.add_shape(kind, Inches(x), Inches(y), Inches(w), Inches(h))
        sh.fill.solid()
        sh.fill.fore_color.rgb = _rgb(fill)
        if line:
            sh.line.color.rgb = _rgb(line)
            sh.line.width = Pt(1)
        else:
            sh.line.fill.background()
        sh.shadow.inherit = False
        if radius is not None:
            sh.adjustments[0] = radius
        return sh

    def _card(self, slide, x, y, w, h, fill=None):
        return self._shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h, fill or self.t["tint"], radius=0.06)

    def _badge(self, slide, x, y, d, label, fill=None, color=WHITE, size=None):
        fill = fill or self.t["accent"]
        if color == WHITE and _contrast(WHITE, fill) < 3:  # light circle (e.g. sky blue): use dark text
            color = self.t["dark"]
        c = self._shape(slide, MSO_SHAPE.OVAL, x, y, d, d, fill)
        tf = c.text_frame
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = str(label)
        r.font.size, r.font.bold, r.font.name = Pt(size or d * 26), True, BODY
        r.font.color.rgb = _rgb(color)
        return c

    def _dot(self, slide, x, y, d=0.14):
        return self._shape(slide, MSO_SHAPE.OVAL, x, y, d, d, self.t["accent"])

    def _title(self, slide, title, subtitle=None):
        n = len(title)
        size = 34 if n <= 48 else 28 if n <= 60 else 24
        # with a subtitle the title block moves up so the subtitle sits underneath it, never on top of it
        y, h = (0.25, 0.85) if subtitle else (0.45, 0.95)
        self._text(slide, MX, y, CW, h, _clip(title, 90), size=size, color=self.t["primary"], bold=True,
                   font=self.t["head"], anchor=MSO_ANCHOR.BOTTOM, name="Title")
        if subtitle:
            self._text(slide, MX, 1.17, CW, 0.38, _clip(subtitle, 130), size=15, color=MUTED, italic=True)

    def _footer(self, slide):
        if self.deck_title:
            self._text(slide, MX, 7.02, 8, 0.3, _clip(self.deck_title, 80), size=10, color=MUTED)
        self._text(slide, SW - MX - 1, 7.02, 1, 0.3, str(self.page), size=10, color=MUTED, align=PP_ALIGN.RIGHT)

    def _image(self, slide, idx, x, y, w, h, mode="contain", rounded=True):
        """Place image #idx in the box. cover = fill & crop; contain = fit inside, centered."""
        if idx is None or not isinstance(idx, int) or not (0 <= idx < len(self.images)):
            return None
        path = self.images[idx]
        with PILImage.open(path) as im:
            iw, ih = im.size
        box_r, img_r = w / h, iw / ih
        if mode == "cover":
            pic = slide.shapes.add_picture(str(path), Inches(x), Inches(y), Inches(w), Inches(h))
            if img_r > box_r:
                c = (1 - box_r / img_r) / 2
                pic.crop_left = pic.crop_right = c
            else:
                c = (1 - img_r / box_r) / 2
                pic.crop_top = pic.crop_bottom = c
        else:
            pw, ph = (w, w / img_r) if img_r > box_r else (h * img_r, h)
            pic = slide.shapes.add_picture(str(path), Inches(x + (w - pw) / 2), Inches(y + (h - ph) / 2),
                                           Inches(pw), Inches(ph))
        if rounded:
            geom = pic._element.spPr.find(qn("a:prstGeom"))
            if geom is not None:
                geom.set("prst", "roundRect")
                av = geom.find(qn("a:avLst"))
                if av is None:
                    av = etree.SubElement(geom, qn("a:avLst"))
                gd = etree.SubElement(av, qn("a:gd"))
                gd.set("name", "adj")
                gd.set("fmla", "val 5000")
        pic.name = f"Image {idx}"
        return pic

    def _rows(self, slide, x, y, w, h, items, size=18, color=TEXT, dot=True):
        """Readable list: one accent dot per item, evenly spaced rows (no plain bullets)."""
        items = [i for i in items if str(i).strip()]
        if not items:
            return
        row_h = min(h / len(items), 0.85)
        for i, item in enumerate(items):
            ry = y + i * row_h
            if dot:
                self._dot(slide, x, ry + size / 72 * 0.38)
            self._text(slide, x + (0.35 if dot else 0), ry, w - (0.35 if dot else 0), row_h, item, size=size, color=color)

    @staticmethod
    def _fit(items, base=20, floor=15):
        """Step the font size down as the total text volume grows."""
        total = sum(len(str(i)) for i in items)
        if total > 520:
            return max(floor, base - 4)
        if total > 380:
            return max(floor, base - 2)
        return base

    def _takeaway(self, slide, x, label, text, size):
        w = SW - MX - x
        chars_per_line = max(10, (w - 0.6) * 72 / (size * 0.48))
        lines = -(-len(text) // int(chars_per_line))
        h = min(BOTTOM - TOP, max(2.6, 1.3 + lines * size * 1.3 / 72 + 0.4))
        self._card(slide, x, TOP, w, h, fill=self.t["primary"])
        self._text(slide, x + 0.3, TOP + 0.35, w - 0.6, 0.4, label, size=12, bold=True, color=self.label_on_primary)
        self._text(slide, x + 0.3, TOP + 0.9, w - 0.6, h - 1.1, text, size=size, italic=True, color=WHITE,
                   font=self.t["head"])

    def _notes(self, slide, notes):
        if notes:
            slide.notes_slide.notes_text_frame.text = str(notes)

    # ---------- layouts ----------
    def title(self, d):
        s = self._slide(dark=True)
        self._shape(s, MSO_SHAPE.OVAL, 9.9, 3.9, 5.2, 5.2, self.t["accent"])
        self._shape(s, MSO_SHAPE.OVAL, 9.2, 5.6, 1.3, 1.3, _mix(self.t["dark"], WHITE, 0.18))
        if d.get("eyebrow"):
            self._text(s, 0.8, 1.7, 8.5, 0.4, _clip(d["eyebrow"], 60).upper(), size=14, color=self.t["accent"], bold=True)
        t = _clip(d.get("title"), 90)
        self._text(s, 0.8, 2.2, 9.2, 2.2, t, size=48 if len(t) <= 40 else 40, color=WHITE, bold=True,
                   font=self.t["head"], anchor=MSO_ANCHOR.BOTTOM, name="Title")
        if d.get("subtitle"):
            self._text(s, 0.8, 4.6, 8.6, 1.2, _clip(d["subtitle"], 160), size=20, color=ON_DARK)
        return s

    def section(self, d):
        s = self._slide(dark=True)
        self.section_no += 1
        self._badge(s, 0.8, 2.75, 1.2, d.get("number") or f"{self.section_no:02d}", size=30, color=self.t["dark"])
        self._text(s, 2.4, 2.55, 10, 1.2, _clip(d.get("title"), 70), size=40, color=WHITE, bold=True,
                   font=self.t["head"], anchor=MSO_ANCHOR.MIDDLE, name="Title")
        if d.get("subtitle"):
            self._text(s, 2.4, 3.85, 9.5, 1.0, _clip(d["subtitle"], 150), size=18, color=ON_DARK)
        return s

    def agenda(self, d):
        s = self._slide()
        self._title(s, d.get("title") or "Agenda", d.get("subtitle"))
        items = [_clip(i, 70) for i in (d.get("items") or [])][:8]
        cols = 2 if len(items) > 4 else 1
        per_col = -(-len(items) // cols)
        col_w = (CW - 0.5 * (cols - 1)) / cols
        row_h = min((BOTTOM - TOP) / max(per_col, 1), 1.15)
        for i, item in enumerate(items):
            c, r = divmod(i, per_col)
            x, y = MX + c * (col_w + 0.5), TOP + 0.1 + r * row_h
            self._card(s, x, y, col_w, row_h - 0.2)
            self._badge(s, x + 0.25, y + (row_h - 0.2 - 0.6) / 2, 0.6, f"{i + 1:02d}", size=15)
            self._text(s, x + 1.1, y, col_w - 1.3, row_h - 0.2, item, size=19, anchor=MSO_ANCHOR.MIDDLE, bold=True,
                       color=self.t["primary"])
        return s

    def bullets(self, d):
        s = self._slide()
        self._title(s, d.get("title"), d.get("subtitle"))
        items = [_clip(b, 130) for b in (d.get("bullets") or [])][:6]
        img, takeaway = d.get("image"), d.get("takeaway")
        size = self._fit(items)
        if isinstance(img, int) and 0 <= img < len(self.images):
            self._card(s, 7.3, TOP, SW - MX - 7.3, BOTTOM - TOP)
            self._image(s, img, 7.45, TOP + 0.15, SW - MX - 7.6, BOTTOM - TOP - 0.3)
            self._rows(s, MX, TOP + 0.1, 6.3, BOTTOM - TOP - 0.1, items, size=size)
        elif takeaway:
            self._rows(s, MX, TOP + 0.1, 7.6, BOTTOM - TOP - 0.1, items, size=size)
            self._takeaway(s, 8.75, "KEY TAKEAWAY", _clip(takeaway, 160), 22)
        else:
            self._rows(s, MX, TOP + 0.1, 10.5, BOTTOM - TOP - 0.1, items, size=size + 2)
        return s

    def cards(self, d):
        s = self._slide()
        self._title(s, d.get("title"), d.get("subtitle"))
        items = (d.get("items") or [])[:6]
        n = len(items) or 1
        cols = n if n <= 4 else 3
        rows = -(-n // cols)
        gap = 0.3
        cw = (CW - gap * (cols - 1)) / cols
        ch = (BOTTOM - TOP - gap * (rows - 1)) / rows
        hsize, bsize = (20, 15) if rows == 1 else (17, 14)
        tlen = 220 if rows == 1 else 110
        if rows == 1:  # estimate wrapped lines of the longest card text, then size cards to fit
            chars_per_line = max(10, (cw - 0.6) * 72 / (bsize * 0.5))
            longest = max((len(_clip(it.get("text"), tlen)) for it in items), default=0)
            lines = -(-longest // int(chars_per_line)) + 1
            ch = min(ch, max(3.0, 1.05 + 0.8 + lines * bsize * 1.25 / 72 + 0.5))
        for i, it in enumerate(items):
            r, c = divmod(i, cols)
            x, y = MX + c * (cw + gap), TOP + r * (ch + gap)
            self._card(s, x, y, cw, ch)
            self._badge(s, x + 0.3, y + 0.3, 0.55, i + 1, size=16)
            self._text(s, x + 0.3, y + 1.05, cw - 0.6, 0.8, _clip(it.get("heading"), 50), size=hsize, bold=True,
                       color=self.t["primary"])
            self._text(s, x + 0.3, y + 1.05 + (0.8 if rows == 1 else 0.6), cw - 0.6, ch - 1.9, _clip(it.get("text"), tlen),
                       size=bsize, color=TEXT)
        return s

    def stats(self, d):
        s = self._slide()
        self._title(s, d.get("title"), d.get("subtitle"))
        stats = (d.get("stats") or [])[:4]
        n = len(stats) or 1
        gap = 0.3
        cw = (CW - gap * (n - 1)) / n
        ch = 3.3 if d.get("caption") else 4.2
        for i, st in enumerate(stats):
            x = MX + i * (cw + gap)
            self._card(s, x, TOP + 0.2, cw, ch)
            val = _clip(st.get("value"), 10)
            self._text(s, x + 0.3, TOP + 0.5, cw - 0.6, 1.6, val, size=60 if len(val) <= 5 and n <= 3 else 44,
                       bold=True, color=self.t["primary"], font=self.t["head"], anchor=MSO_ANCHOR.BOTTOM)
            self._text(s, x + 0.3, TOP + 2.25, cw - 0.6, ch - 2.2, _clip(st.get("label"), 90), size=16, color=MUTED)
        if d.get("caption"):
            self._dot(s, MX, TOP + ch + 0.62)
            self._text(s, MX + 0.35, TOP + ch + 0.5, CW - 0.35, 0.9, _clip(d["caption"], 200), size=17, italic=True)
        return s

    def process(self, d):
        s = self._slide()
        self._title(s, d.get("title"), d.get("subtitle"))
        steps = (d.get("steps") or [])[:5]
        n = len(steps) or 1
        cw = CW / n
        longest = max((len(_clip(st.get("text"), 150)) for st in steps), default=0)
        group_h = 1.6 + 0.9 + (-(-longest // int(max(10, (cw - 0.3) * 72 / 7.5)))) * 0.26
        cy = TOP + max(0.5, (BOTTOM - TOP - group_h) / 2) + 0.45
        line = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(MX + cw / 2), Inches(cy),
                                      Inches(MX + cw * (n - 0.5)), Inches(cy))
        line.line.color.rgb = _rgb(_mix(self.t["primary"], WHITE, 0.6))
        line.line.width = Pt(2.5)
        for i, st in enumerate(steps):
            x = MX + i * cw
            self._badge(s, x + cw / 2 - 0.45, cy - 0.45, 0.9, i + 1, fill=self.t["primary"] if i % 2 == 0 else self.t["accent"], size=24)
            self._text(s, x + 0.15, cy + 0.75, cw - 0.3, 0.8, _clip(st.get("heading"), 40), size=19, bold=True,
                       color=self.t["primary"], align=PP_ALIGN.CENTER)
            self._text(s, x + 0.15, cy + 1.6, cw - 0.3, max(0.8, BOTTOM - cy - 1.6), _clip(st.get("text"), 150), size=15,
                       align=PP_ALIGN.CENTER)
        return s

    def comparison(self, d):
        s = self._slide()
        self._title(s, d.get("title"), d.get("subtitle"))
        w = (CW - 0.4) / 2
        for i, side in enumerate([d.get("left") or {}, d.get("right") or {}]):
            x = MX + i * (w + 0.4)
            head_fill = self.t["primary"] if i == 0 else self.t["accent"]
            self._card(s, x, TOP, w, BOTTOM - TOP)
            pill = self._shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x + 0.3, TOP + 0.3, w - 0.6, 0.65, head_fill, radius=0.5)
            tf = pill.text_frame
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            r = p.add_run()
            r.text = _clip(side.get("heading"), 40)
            r.font.size, r.font.bold, r.font.name = Pt(19), True, BODY
            r.font.color.rgb = _rgb(WHITE if i == 0 else self.t["dark"])
            pts = [_clip(x_, 110) for x_ in (side.get("points") or [])][:5]
            self._rows(s, x + 0.4, TOP + 1.25, w - 0.8, BOTTOM - TOP - 1.45, pts, size=self._fit(pts, base=17, floor=14))
        return s

    def quote(self, d):
        s = self._slide()
        self._card(s, MX, 0.9, CW, 5.6)
        self._text(s, MX + 0.5, 0.9, 1.5, 1.6, "“", size=130, color=self.t["accent"], font=self.t["head"], bold=True)
        q = _clip(d.get("quote"), 260)
        self._text(s, MX + 1.2, 2.0, CW - 2.4, 3.0, q, size=30 if len(q) < 140 else 24, italic=True,
                   color=self.t["primary"], font=self.t["head"], anchor=MSO_ANCHOR.MIDDLE)
        if d.get("attribution"):
            self._text(s, MX + 1.2, 5.2, CW - 2.4, 0.6, "— " + _clip(d["attribution"], 80), size=18, color=MUTED)
        return s

    def image(self, d):
        s = self._slide()
        idx = d.get("image")
        has_img = isinstance(idx, int) and 0 <= idx < len(self.images)
        if has_img:
            with PILImage.open(self.images[idx]) as im:
                r = im.size[0] / im.size[1]
            box_r = 6.4 / SH
            if 0.6 < r / box_r < 1.7:      # photo-like: half-bleed cover
                self._image(s, idx, 0, 0, 6.4, SH, mode="cover", rounded=False)
            else:                           # diagram/screenshot: keep it whole on a tint panel
                self._shape(s, MSO_SHAPE.RECTANGLE, 0, 0, 6.4, SH, self.t["tint"])
                self._image(s, idx, 0.4, 0.6, 5.6, SH - 1.2)
        x = 6.9 if has_img else MX
        w = SW - x - MX
        t = _clip(d.get("title"), 70)
        self._text(s, x, 0.8, w, 1.4, t, size=32 if len(t) <= 40 else 26, bold=True, color=self.t["primary"],
                   font=self.t["head"], anchor=MSO_ANCHOR.BOTTOM, name="Title")
        y = 2.5
        if d.get("text"):
            self._text(s, x, y, w, 1.5, _clip(d["text"], 260), size=17)
            y += 1.7
        pts = [_clip(b, 100) for b in (d.get("bullets") or [])][:4]
        self._rows(s, x, y, w, 6.6 - y, pts, size=16)
        if d.get("caption"):
            self._text(s, x, 6.65, w, 0.4, _clip(d["caption"], 110), size=11, italic=True, color=MUTED)
        return s

    def chart(self, d):
        s = self._slide()
        self._title(s, d.get("title"), d.get("subtitle"))
        spec = d.get("chart") or {}
        kind = {"bar": XL_CHART_TYPE.BAR_CLUSTERED, "column": XL_CHART_TYPE.COLUMN_CLUSTERED,
                "line": XL_CHART_TYPE.LINE_MARKERS, "pie": XL_CHART_TYPE.PIE,
                "doughnut": XL_CHART_TYPE.DOUGHNUT}.get(str(spec.get("type", "column")).lower(), XL_CHART_TYPE.COLUMN_CLUSTERED)
        cats = [str(c) for c in (spec.get("categories") or [])][:12]
        series = [sr for sr in (spec.get("series") or []) if sr.get("values")][:4]
        cd = CategoryChartData()
        cd.categories = cats
        for sr in series:
            vals = []
            for v in list(sr["values"])[: len(cats)]:
                try:
                    vals.append(float(v))
                except (TypeError, ValueError):
                    vals.append(None)
            cd.add_series(_clip(sr.get("name") or "Series", 40), vals)
        takeaway = d.get("takeaway")
        cwid = 8.3 if takeaway else CW
        if not cats or not series:
            self._text(s, MX, TOP, CW, 1, "(chart data missing)", size=16, color=MUTED)
            return s
        ch = s.shapes.add_chart(kind, Inches(MX), Inches(TOP), Inches(cwid), Inches(BOTTOM - TOP), cd).chart
        ch.has_title = False
        ch.font.name, ch.font.size = BODY, Pt(13)
        ch.font.color.rgb = _rgb(MUTED)
        plot = ch.plots[0]
        plot.has_data_labels = True
        dl = plot.data_labels
        dl.font.size, dl.font.name = Pt(12), BODY
        dl.font.color.rgb = _rgb(TEXT)
        pie_like = kind in (XL_CHART_TYPE.PIE, XL_CHART_TYPE.DOUGHNUT)
        if pie_like:
            plot.vary_by_categories = True
            dl.show_percentage, dl.show_value = True, False
            dl.number_format, dl.number_format_is_linked = "0%", False
            for i, pt in enumerate(plot.series[0].points):
                fill = self.series_colors[i % len(self.series_colors)]
                pt.format.fill.solid()
                pt.format.fill.fore_color.rgb = _rgb(fill)
                if kind == XL_CHART_TYPE.DOUGHNUT:  # labels sit on the slice: pick a contrasting colour
                    pt.data_label.font.size, pt.data_label.font.bold = Pt(14), True
                    pt.data_label.font.color.rgb = _rgb(WHITE if _luminance(fill) < 0.35 else TEXT)
                    pt.data_label.show_percentage, pt.data_label.show_value = True, False
            ch.has_legend = True
            if kind == XL_CHART_TYPE.PIE:
                dl.position = XL_LABEL_POSITION.OUTSIDE_END
        else:
            for i, sr in enumerate(plot.series):
                col = _rgb(self.series_colors[i % len(self.series_colors)])
                if kind == XL_CHART_TYPE.LINE_MARKERS:
                    sr.format.line.color.rgb = col
                    sr.format.line.width = Pt(2.5)
                    sr.smooth = False
                    sr.marker.format.fill.solid()
                    sr.marker.format.fill.fore_color.rgb = col
                else:
                    sr.format.fill.solid()
                    sr.format.fill.fore_color.rgb = col
            dl.position = XL_LABEL_POSITION.ABOVE if kind == XL_CHART_TYPE.LINE_MARKERS else XL_LABEL_POSITION.OUTSIDE_END
            if kind != XL_CHART_TYPE.LINE_MARKERS:
                plot.gap_width = 70
            va = ch.value_axis
            va.has_major_gridlines = True
            va.major_gridlines.format.line.color.rgb = _rgb("E3E6EA")
            va.format.line.fill.background()
            va.tick_labels.font.size = Pt(12)
            ch.category_axis.tick_labels.font.size = Pt(12)
            ch.category_axis.format.line.color.rgb = _rgb("C9CED6")
            ch.has_legend = len(series) > 1
        if ch.has_legend:
            ch.legend.position = XL_LEGEND_POSITION.BOTTOM
            ch.legend.include_in_layout = False
            ch.legend.font.size = Pt(12)
        if takeaway:
            self._takeaway(s, MX + cwid + 0.3, "WHAT IT SHOWS", _clip(takeaway, 170), 19)
        return s

    def table(self, d):
        s = self._slide()
        self._title(s, d.get("title"), d.get("subtitle"))
        cols = [_clip(c, 30) for c in (d.get("columns") or [])][:6]
        rows = [[_clip(v, 80) for v in r][: len(cols)] for r in (d.get("rows") or [])][:8]
        if not cols:
            return s
        row_h = min(0.6, (BOTTOM - TOP) / (len(rows) + 1))
        gt = s.shapes.add_table(len(rows) + 1, len(cols), Inches(MX), Inches(TOP), Inches(CW),
                                Inches(row_h * (len(rows) + 1))).table
        gt.horz_banding = False
        size = 14 if len(cols) <= 4 else 12
        for r in range(len(rows) + 1):
            for c in range(len(cols)):
                cell = gt.cell(r, c)
                cell.fill.solid()
                cell.fill.fore_color.rgb = _rgb(self.t["primary"] if r == 0 else (self.t["tint"] if r % 2 == 0 else WHITE))
                cell.margin_left = cell.margin_right = Inches(0.12)
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                tf = cell.text_frame
                tf.word_wrap = True
                p = tf.paragraphs[0]
                run = p.add_run()
                run.text = cols[c] if r == 0 else (rows[r - 1][c] if c < len(rows[r - 1]) else "")
                run.font.size, run.font.name = Pt(size), BODY
                run.font.bold = r == 0 or c == 0
                run.font.color.rgb = _rgb(WHITE if r == 0 else TEXT)
        if d.get("caption"):
            self._text(s, MX, BOTTOM + 0.05, CW, 0.35, _clip(d["caption"], 140), size=12, italic=True, color=MUTED)
        return s

    def timeline(self, d):
        s = self._slide()
        self._title(s, d.get("title"), d.get("subtitle"))
        ev = (d.get("events") or [])[:6]
        n = len(ev) or 1
        cw = CW / n
        ly = TOP + max(1.35, (BOTTOM - TOP) / 2 - 0.4)
        line = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(MX), Inches(ly), Inches(SW - MX), Inches(ly))
        line.line.color.rgb = _rgb(_mix(self.t["primary"], WHITE, 0.55))
        line.line.width = Pt(2.5)
        for i, e in enumerate(ev):
            x = MX + i * cw
            self._text(s, x + 0.1, ly - 0.95, cw - 0.2, 0.7, _clip(e.get("date"), 18), size=20, bold=True,
                       color=self.accent_text,
                       anchor=MSO_ANCHOR.BOTTOM)
            self._shape(s, MSO_SHAPE.OVAL, x + 0.1, ly - 0.17, 0.34, 0.34, self.t["accent"])
            self._text(s, x + 0.1, ly + 0.45, cw - 0.3, 0.8, _clip(e.get("heading"), 40), size=17, bold=True,
                       color=self.t["primary"])
            self._text(s, x + 0.1, ly + 1.25, cw - 0.3, BOTTOM - ly - 1.25, _clip(e.get("text"), 130), size=14)
        return s

    def closing(self, d):
        s = self._slide(dark=True)
        self._shape(s, MSO_SHAPE.OVAL, 10.6, 4.8, 4.4, 4.4, self.t["accent"])
        self._text(s, 0.8, 0.9, 11.7, 1.3, _clip(d.get("title") or "Thank you", 70), size=40, bold=True, color=WHITE,
                   font=self.t["head"], anchor=MSO_ANCHOR.BOTTOM, name="Title")
        pts = [_clip(p, 120) for p in (d.get("points") or [])][:5]
        if pts:
            row_h = min(0.85, 3.6 / len(pts))
            for i, p in enumerate(pts):
                y = 2.6 + i * row_h
                self._shape(s, MSO_SHAPE.OVAL, 0.8, y + 0.12, 0.16, 0.16, self.t["accent"])
                self._text(s, 1.2, y, 8.9, row_h, p, size=20, color=WHITE)
        if d.get("subtitle"):
            self._text(s, 0.8, 6.4, 9.2, 0.5, _clip(d["subtitle"], 120), size=16, color=ON_DARK)
        return s

    # ---------- entry ----------
    def render(self, outline: dict) -> bytes:
        no_footer = {"title", "section", "closing", "image"}
        for d in outline.get("slides") or []:
            layout = d.get("layout") if d.get("layout") in LAYOUTS else "bullets"
            s = getattr(self, layout)(d)
            if layout not in no_footer:
                self._footer(s)
            self._notes(s, d.get("notes"))
        buf = io.BytesIO()
        self.prs.save(buf)
        return buf.getvalue()


def render_deck(outline: dict, theme: str, images: list[Path]) -> bytes:
    return DeckRenderer(theme, images, deck_title=outline.get("title", "")).render(outline)
