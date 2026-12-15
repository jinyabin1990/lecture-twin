#!/usr/bin/env python3
"""Build a local 16:9 .pptx deck from a JSON outline.

Usage:
    python3 build_deck.py outline.json -o deck.pptx

The JSON outline schema (all fields optional unless noted):

{
  "theme": {"primary": "16324F", "accent": "C8A15A", "muted": "6B7B8C",
            "bg": "FFFFFF", "dark": "12222E", "font": "PingFang SC"},
  "footer": "佛山市第一人民医院 · 2026",
  "slides": [
    {"layout": "cover",  "title": "...", "subtitle": "...", "meta": "报告人 / 日期"},
    {"layout": "section","title": "...", "index": "01"},
    {"layout": "bullets","title": "...", "bullets": ["要点", {"text": "子要点", "level": 1}],
                        "image": "assets/fig1.png", "notes": "讲稿……"},
    {"layout": "image",  "title": "...", "image": "assets/fig2.png", "caption": "图注"},
    {"layout": "quote",  "text": "...", "by": "—— 出处"},
    {"layout": "end",    "title": "谢谢", "subtitle": "欢迎提问"}
  ]
}

Notes are written into the slide's speaker-notes pane, so the narration
script can later be read or embedded by embed_narration.py.
"""

from __future__ import annotations

import argparse
import json
import os
import sys

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt
from lxml import etree

SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)

DEFAULT_THEME = {
    "primary": "16324F",
    "accent": "C8A15A",
    "muted": "6B7B8C",
    "bg": "FFFFFF",
    "dark": "12222E",
    "font": "PingFang SC",
}


def rgb(hex_value: str) -> RGBColor:
    return RGBColor.from_string(hex_value.replace("#", "").upper())


def style_run(run, size, color, bold, font):
    """Apply a font to the latin, east-asian and complex-script slots."""
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = rgb(color)
    run.font.name = font
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:ea", "a:cs"):
        el = rPr.find(qn(tag))
        if el is None:
            el = etree.SubElement(rPr, qn(tag))
        el.set("typeface", font)


class DeckBuilder:
    def __init__(self, theme: dict, footer: str | None = None):
        self.theme = {**DEFAULT_THEME, **(theme or {})}
        self.footer = footer
        self.prs = Presentation()
        self.prs.slide_width = SLIDE_W
        self.prs.slide_height = SLIDE_H
        self.blank = self.prs.slide_layouts[6]
        self.total = 0

    # ---------- primitives ----------
    def new_slide(self, background: str | None = None):
        slide = self.prs.slides.add_slide(self.blank)
        if background:
            bg = slide.background
            bg.fill.solid()
            bg.fill.fore_color.rgb = rgb(background)
        return slide

    def textbox(self, slide, x, y, w, h, text, size, color, bold=False,
                align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, line_spacing=1.2,
                font=None, space_after=0, margins=(0.0, 0.0, 0.0, 0.0)):
        box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tf = box.text_frame
        tf.word_wrap = True
        tf.auto_size = MSO_AUTO_SIZE.NONE
        tf.vertical_anchor = anchor
        tf.margin_left, tf.margin_right, tf.margin_top, tf.margin_bottom = [Inches(m) for m in margins]
        tf.clear()
        lines = text.split("\n") if isinstance(text, str) else text
        for i, line in enumerate(lines):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.alignment = align
            p.line_spacing = line_spacing
            p.space_after = Pt(space_after)
            run = p.add_run()
            run.text = line
            style_run(run, size, color, bold, font or self.theme["font"])
        return box

    def bullet(self, p, char="•", indent=0):
        pPr = p._p.get_or_add_pPr()
        pPr.set("marL", str(int(Inches(0.32 + indent * 0.38))))
        pPr.set("indent", str(int(-Inches(0.32))))
        for tag in ("a:buNone", "a:buChar"):
            for el in pPr.findall(qn(tag)):
                pPr.remove(el)
        if char:
            el = etree.SubElement(pPr, qn("a:buChar"))
            el.set("char", char)
        else:
            etree.SubElement(pPr, qn("a:buNone"))

    def bullets(self, slide, x, y, w, h, items, size=18):
        box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tf = box.text_frame
        tf.word_wrap = True
        tf.auto_size = MSO_AUTO_SIZE.NONE
        tf.clear()
        tf.margin_left = tf.margin_right = Inches(0)
        for i, item in enumerate(items):
            level = 0
            if isinstance(item, dict):
                level = int(item.get("level", 0))
                item = item.get("text", "")
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.line_spacing = 1.25
            p.space_after = Pt(9 if level == 0 else 4)
            run = p.add_run()
            run.text = str(item)
            style_run(run, size - 2 * level,
                      self.theme["primary"] if level == 0 else self.theme["muted"],
                      level == 0, self.theme["font"])
            self.bullet(p, "•" if level == 0 else "", level)
        return box

    def accent_rule(self, slide, x, y, width=1.1, thickness=0.055):
        bar = slide.shapes.add_shape(1, Inches(x), Inches(y), Inches(width), Inches(thickness))
        bar.fill.solid()
        bar.fill.fore_color.rgb = rgb(self.theme["accent"])
        bar.line.fill.background()
        return bar

    def picture_fit(self, slide, path, x, y, w, h, align="center"):
        pic = slide.shapes.add_picture(path, Inches(x), Inches(y))
        iw, ih = pic.image.size
        scale = min(Inches(w) / iw, Inches(h) / ih)
        pw, ph = int(iw * scale), int(ih * scale)
        pic.width, pic.height = pw, ph
        pic.left = Inches(x) + int((Inches(w) - pw) / 2) if align == "center" else Inches(x)
        pic.top = Inches(y) + int((Inches(h) - ph) / 2) if align == "center" else Inches(y)
        return pic

    def page_number(self, slide, number):
        self.textbox(slide, 11.9, 6.95, 1.0, 0.3, f"{number:02d}", 10,
                     self.theme["muted"], align=PP_ALIGN.RIGHT)
        if self.footer:
            self.textbox(slide, 0.9, 6.95, 6.0, 0.3, self.footer, 9, self.theme["muted"])

    # ---------- layouts ----------
    def cover(self, spec):
        s = self.new_slide(self.theme["bg"])
        self.accent_rule(s, 0.9, 1.85, 1.5, 0.07)
        self.textbox(s, 0.9, 2.05, 11.2, 2.1, spec.get("title", ""), 44, self.theme["primary"], bold=True, line_spacing=1.1)
        if spec.get("subtitle"):
            self.textbox(s, 0.9, 4.05, 10.5, 1.0, spec["subtitle"], 20, self.theme["muted"], line_spacing=1.3)
        if spec.get("meta"):
            self.textbox(s, 0.9, 6.15, 10.0, 0.5, spec["meta"], 12, self.theme["muted"])

    def section(self, spec):
        s = self.new_slide(self.theme["dark"])
        idx = str(spec.get("index", "")).zfill(2) if spec.get("index") else ""
        if idx:
            self.textbox(s, 0.9, 0.9, 2.0, 1.2, idx, 54, self.theme["accent"], bold=True)
        self.textbox(s, 0.9, 3.05, 11.2, 1.6, spec.get("title", ""), 36, "FFFFFF", bold=True, line_spacing=1.15)
        self.accent_rule(s, 0.9, 4.72, 1.1, 0.05)

    def content_title(self, s, title):
        self.textbox(s, 0.9, 0.55, 11.4, 0.9, title, 28, self.theme["primary"], bold=True)
        self.accent_rule(s, 0.9, 1.42, 0.9, 0.045)

    def bullets_layout(self, spec, number):
        s = self.new_slide(self.theme["bg"])
        self.content_title(s, spec.get("title", ""))
        image = spec.get("image")
        if image and os.path.exists(image):
            self.picture_fit(s, image, 8.15, 1.9, 4.45, 4.15)
            text_w = 6.6
        else:
            if image:
                warn(f"图片不存在，已跳过：{image}")
            text_w = 11.3
        self.bullets(s, 0.9, 1.95, text_w, 4.6, spec.get("bullets", []))
        self.page_number(s, number)

    def image_layout(self, spec, number):
        s = self.new_slide(self.theme["bg"])
        self.content_title(s, spec.get("title", ""))
        image = spec.get("image")
        cap_h = 0.5 if spec.get("caption") else 0.0
        if image and os.path.exists(image):
            self.picture_fit(s, image, 0.9, 1.85, 11.5, 4.95 - cap_h)
        elif image:
            warn(f"图片不存在，已跳过：{image}")
        if spec.get("caption"):
            self.textbox(s, 0.9, 6.45 - cap_h, 11.5, 0.4, spec["caption"], 11,
                         self.theme["muted"], align=PP_ALIGN.CENTER)
        self.page_number(s, number)

    def quote_layout(self, spec, number):
        s = self.new_slide(self.theme["bg"])
        self.accent_rule(s, 5.92, 2.15, 1.5, 0.06)
        self.textbox(s, 1.4, 2.5, 10.5, 2.2, spec.get("text", ""), 30,
                     self.theme["primary"], bold=True, align=PP_ALIGN.CENTER,
                     anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.3)
        if spec.get("by"):
            self.textbox(s, 1.4, 4.85, 10.5, 0.5, spec["by"], 14,
                         self.theme["muted"], align=PP_ALIGN.CENTER)
        self.page_number(s, number)

    def end(self, spec):
        s = self.new_slide(self.theme["dark"])
        self.textbox(s, 0.9, 2.75, 11.5, 1.3, spec.get("title", "谢谢"), 56,
                     "FFFFFF", bold=True, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        self.accent_rule(s, 6.12, 4.15, 1.1, 0.05)
        if spec.get("subtitle"):
            self.textbox(s, 0.9, 4.45, 11.5, 0.6, spec["subtitle"], 18,
                         "D9E2EA", align=PP_ALIGN.CENTER)

    # ---------- build ----------
    def build(self, spec: dict) -> Presentation:
        slides = spec.get("slides", [])
        self.total = len(slides)
        for number, slide_spec in enumerate(slides, start=1):
            layout = slide_spec.get("layout", "bullets")
            handler = {
                "cover": self.cover,
                "section": self.section,
                "bullets": lambda sp: self.bullets_layout(sp, number),
                "image": lambda sp: self.image_layout(sp, number),
                "quote": lambda sp: self.quote_layout(sp, number),
                "end": self.end,
            }.get(layout, lambda sp: self.bullets_layout(sp, number))
            handler(slide_spec)
            notes = slide_spec.get("notes")
            if notes:
                target = self.prs.slides[number - 1].notes_slide
                target.notes_text_frame.text = notes
        return self.prs


def warn(msg: str) -> None:
    print(f"[warn] {msg}", file=sys.stderr)


def estimate_overflow(prs) -> list[str]:
    """Rough text-fit check: flag boxes whose estimated text height exceeds their frame."""
    problems = []
    for idx, slide in enumerate(prs.slides, start=1):
        for shape in slide.shapes:
            if not shape.has_text_frame or not shape.text_frame.text.strip():
                continue
            if shape.width is None or shape.height is None:
                continue
            width_pt = shape.width / 12700.0
            height_pt = shape.height / 12700.0
            needed = 0.0
            for p in shape.text_frame.paragraphs:
                text = "".join(r.text for r in p.runs)
                if not text:
                    needed += 10
                    continue
                size = max([r.font.size.pt for r in p.runs if r.font.size] or [18])
                char_em = sum(1.0 if ord(c) > 0x2E80 else 0.55 for c in text)
                lines = max(1, int(char_em * size / max(width_pt, 1) + 0.9))
                spacing = p.line_spacing if isinstance(p.line_spacing, float) else 1.2
                needed += lines * size * spacing * 1.2
                if p.space_after:
                    needed += p.space_after.pt
            if needed > height_pt * 1.02:
                problems.append(
                    f"第 {idx} 页「{shape.text_frame.text[:18]}…」可能溢出：需约 {needed/72:.1f} in，框高 {height_pt/72:.1f} in"
                )
    return problems


def main() -> int:
    ap = argparse.ArgumentParser(description="Build a 16:9 .pptx from a JSON outline")
    ap.add_argument("outline", help="path to outline.json")
    ap.add_argument("-o", "--output", required=True, help="output .pptx path")
    args = ap.parse_args()

    with open(args.outline, encoding="utf-8") as f:
        spec = json.load(f)

    builder = DeckBuilder(spec.get("theme", {}), spec.get("footer"))
    prs = builder.build(spec)
    for problem in estimate_overflow(prs):
        warn(problem)
    prs.save(args.output)

    print(f"[ok] {len(prs.slides._sldIdLst)} slides -> {args.output}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
