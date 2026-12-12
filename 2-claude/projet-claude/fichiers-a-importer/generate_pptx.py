"""
Générateur universel et multi-OS de présentations PowerPoint (.pptx)
Charte Graphique : La Chapelaine Handball · Porterie Handball (PHB) · Alliance Portes de l'Erdre (incl. HBC Gesvres)

Compatible :
- Dossier structuré (identite-portes-erdre/) OU fichiers à plat (/mnt/data sous Claude, Mistral, Gemini).
- Windows, macOS et Linux.
- Format 16:9 Widescreen, Mode clair prioritaire (#FFFFFF) avec option --dark-cover, 100% Aptos Display & Aptos.
"""

from __future__ import annotations

import argparse
import base64
import json
import tempfile
from pathlib import Path
from typing import Any

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls
from pptx.util import Inches, Pt

SCRIPT_DIR = Path(__file__).resolve().parent
SKILL_ROOT = SCRIPT_DIR.parent

SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)

FALLBACK_ASSETS_B64 = {
    "logo-hbc-gesvres.png": (
        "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"
    ),
    "cross-x-light.png": (
        "iVBORw0KGgoAAAANSUhEUgAAADAAAAAwCAYAAABXAvmHAAADk0lEQVR42u2Zv44cRRDGe+Z2l9CRRYYPMoj8BuYpnJLCQ6AzBAROiBBPAIEl3515Ab+AJYR0yZ1BMoKE1JY85536+kdA91EzN7fs7PXsndB2tH+7v6qu+uqrmhB2a7d261YuoCq5WQ1URTdd89zim0xphHfSG968f20jgFkIIRj2OfAUmBfzzDD4WQghCH1jsj+Bj9N3ext7HviMtISOgEU6rJ4I/KOL86Q/nBH1JjH/BRBNFk22TJselzTCgwcOAExmJmvTeX8B90cZkQyYCR2nDd8pCknL9L6IEen/e97zJjOLhsks3fqr8/PzT4DqgIN6VDIBc6HDtPFSUTjPHAGLKlQb5YQHDzxKYFt/BvCyodnfKO8yGwCLBBaT5QOW3oixB/Q8/1X2fNrbEvgzYH/jJO7lwiKFDUJLH07phtZmpw546WsX89GFzRlw71rgh4xICYykZe+qD10i1qvAP+f5LIQQWtpB8MDpW97e8zReshIvTPYMwPgnJ0TnJq404qqw6Xn+1Hl+NklZ7xjRS2zDjoaM6PC8OuDpgd8vEjarQqAKVTjhZOEotsMcqdjNe0ZfBt+lytOmaT6cFPzATcwT2CEjjoF5puI+z3u2MdkZsB3wA0bMUthcoliTPXvBi7mPecfzlsjAg5+FcANSN1XsQ0+x7iZ+NOzLq6iyaZqPtur5VUYkKr24CaFMi5gsdjyPXjbcMPihnDBdhFOOc5lM+XUC/2sGn2vCbWj/cp14T9IPScFKUWTwMUaAn0tTZSlNTwhhVlXVu7quT0MI/a6NqqqCon6vqupVurV4a5pvV2GzPFBKWPVpM1PsVJ3daPBD2sbHvP9MaJR22qbnB7WNyX5xsqMdo522AX4dbfNB+v0o7XQz4OMl8LnC1mO103bAr6ltXGe3UjudcJLb02pr4NfVNutqp03a02uBH6NtVmonukYUnTsNzW0S+NHaZqV2yj12ybnTVXMbRdGqzTE/Stv0+olD32Nnii01dwrrzG02aUZ8e+pGNkXnThd/mmpuA9QJ3H/Nneajp+JJXdaSHk85t1k1d+rdxN1RzyfcbPT7vGmO+dJzm6G5k8lakyk3RS3tpyGE8IQne6MfNLRqv3Xj7knmNh0j/q3YJikCDzeejbo8+A74zWmbvQk7u4Wkn4Bo2MPrzkbzlLp+zeu7U/ewTnbcWbJ8UPy8bShGn6ilq/HWnlCWfoS1W7v1f15/A/aZVS8Wc5/ZAAAAAElFTkSuQmCC"
    ),
    "cross-x-dark.png": (
        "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"
    ),
}

_TEMP_FALLBACK_CACHE: dict[str, Path] = {}


def resolve_file(rel_path: str | Path) -> Path | None:
    rel = Path(rel_path)
    candidates = [
        SKILL_ROOT / rel,
        SCRIPT_DIR / rel.name,
        Path.cwd() / rel,
        Path.cwd() / rel.name,
    ]
    for c in candidates:
        if c.exists():
            return c
    if rel.name in FALLBACK_ASSETS_B64:
        if rel.name not in _TEMP_FALLBACK_CACHE:
            out = Path(tempfile.gettempdir()) / f"pehb_{rel.name}"
            out.write_bytes(base64.b64decode(FALLBACK_ASSETS_B64[rel.name]))
            _TEMP_FALLBACK_CACHE[rel.name] = out
        return _TEMP_FALLBACK_CACHE[rel.name]
    return None


def load_tokens() -> dict[str, Any]:
    tok_p = resolve_file("assets/brand-tokens.json")
    if tok_p is None:
        raise FileNotFoundError("brand-tokens.json introuvable dans le dossier du skill ou le dossier courant.")
    return json.loads(tok_p.read_text(encoding="utf-8"))


def rgb(hex_color: str) -> RGBColor:
    h = hex_color.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def set_shape_alpha(shape, alpha_pct: int) -> None:
    spPr = shape._element.spPr
    solid = spPr.find("{http://schemas.openxmlformats.org/drawingml/2006/main}solidFill")
    if solid is not None and len(solid):
        clr = solid[0]
        for child in list(clr):
            if child.tag.endswith("alpha"):
                clr.remove(child)
        clr.append(parse_xml(f'<a:alpha {nsdecls("a")} val="{alpha_pct * 1000}"/>'))


def set_bg_color(slide, hex_color: str) -> None:
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = rgb(hex_color)


def add_picture_fit(slide, path: Path, left: float, top: float, max_w: float | None = None,
                    max_h: float | None = None) -> tuple[float, float]:
    with Image.open(path) as im:
        iw, ih = im.size
    ratio = iw / ih
    if max_h is not None and max_w is not None:
        w = max_w
        h = w / ratio
        if h > max_h:
            h = max_h
            w = h * ratio
    elif max_h is not None:
        h = max_h
        w = h * ratio
    elif max_w is not None:
        w = max_w
        h = w / ratio
    else:
        w, h = 1.0, 1.0 / ratio
    slide.shapes.add_picture(str(path), Inches(left), Inches(top), width=Inches(w), height=Inches(h))
    return w, h


def add_textbox(slide, left: float, top: float, width: float, height: float,
                text: str = "", font_name: str = "Aptos", size_pt: float = 16,
                bold: bool = False, color_hex: str = "#111827",
                align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, word_wrap: bool = True):
    tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = tb.text_frame
    tf.word_wrap = word_wrap
    tf.vertical_anchor = anchor
    tf.margin_left = Inches(0.05)
    tf.margin_right = Inches(0.05)
    tf.margin_top = Inches(0.03)
    tf.margin_bottom = Inches(0.03)
    if text:
        p = tf.paragraphs[0]
        p.alignment = align
        r = p.add_run()
        r.text = text
        r.font.name = font_name
        r.font.size = Pt(size_pt)
        r.font.bold = bold
        r.font.color.rgb = rgb(color_hex)
    return tb


def add_accent_decorations(slide, profile: dict[str, Any], identity_id: str, dark: bool = False) -> None:
    primary = profile["primary"]
    secondary = profile["secondary"]

    if identity_id in ("chapelaine", "alliance-chapelaine"):
        s1 = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(10.6), Inches(4.7), Inches(3.8), Inches(3.8))
        s1.rotation = -28
        s1.line.fill.background()
        s1.fill.solid()
        s1.fill.fore_color.rgb = rgb(primary)
        set_shape_alpha(s1, 14 if not dark else 30)

        s2 = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(11.3), Inches(5.3), Inches(3.2), Inches(3.2))
        s2.rotation = -5
        s2.line.fill.background()
        s2.fill.solid()
        s2.fill.fore_color.rgb = rgb(secondary)
        set_shape_alpha(s2, 12 if not dark else 22)

    elif identity_id in ("porterie", "alliance-porterie"):
        s1 = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(-1.0), Inches(-0.8), Inches(4.6), Inches(3.0))
        s1.rotation = -32
        s1.line.fill.background()
        s1.fill.solid()
        s1.fill.fore_color.rgb = rgb(primary)
        set_shape_alpha(s1, 14 if not dark else 28)

        s2 = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(-0.5), Inches(-0.4), Inches(3.2), Inches(2.2))
        s2.rotation = -32
        s2.line.fill.background()
        s2.fill.solid()
        s2.fill.fore_color.rgb = rgb(secondary)
        set_shape_alpha(s2, 12 if not dark else 20)

    elif identity_id == "alliance-gesvres":
        s1 = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(10.7), Inches(-0.7), Inches(3.4), Inches(2.5))
        s1.rotation = 28
        s1.line.fill.background()
        s1.fill.solid()
        s1.fill.fore_color.rgb = rgb("#7C3AED")
        set_shape_alpha(s1, 14 if not dark else 30)

        s2 = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(11.2), Inches(5.4), Inches(3.0), Inches(2.8))
        s2.rotation = -24
        s2.line.fill.background()
        s2.fill.solid()
        s2.fill.fore_color.rgb = rgb("#E5247A")
        set_shape_alpha(s2, 12 if not dark else 24)

    else:
        s_tl = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(-1.0), Inches(-0.8), Inches(4.2), Inches(2.6))
        s_tl.rotation = -32
        s_tl.line.fill.background()
        s_tl.fill.solid()
        s_tl.fill.fore_color.rgb = rgb("#F69200")
        set_shape_alpha(s_tl, 13 if not dark else 26)

        s_br = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(10.7), Inches(5.1), Inches(3.6), Inches(3.4))
        s_br.rotation = -26
        s_br.line.fill.background()
        s_br.fill.solid()
        s_br.fill.fore_color.rgb = rgb("#36A611")
        set_shape_alpha(s_br, 13 if not dark else 26)

    wm_cfg = profile["watermarks"]
    if wm_cfg["position"] == "left":
        wm_path = resolve_file(wm_cfg["dark"] if dark else wm_cfg["light"])
        if wm_path and wm_path.suffix == ".png":
            add_picture_fit(slide, wm_path, -0.35, 3.6, max_h=4.1)
    elif wm_cfg["position"] == "right":
        wm_path = resolve_file(wm_cfg["dark"] if dark else wm_cfg["light"])
        if wm_path and wm_path.suffix == ".png":
            add_picture_fit(slide, wm_path, 11.15, 3.3, max_h=4.3)
    elif wm_cfg["position"] == "dual":
        wm_l = resolve_file(wm_cfg["dark"] if dark else wm_cfg["light"])
        wm_r = resolve_file(wm_cfg["dark_right"] if dark else wm_cfg["light_right"])
        if wm_l and wm_l.suffix == ".png":
            add_picture_fit(slide, wm_l, -0.35, 3.7, max_h=3.9)
        if wm_r and wm_r.suffix == ".png":
            add_picture_fit(slide, wm_r, 11.25, 3.4, max_h=4.1)


def add_brand_chrome(slide, profile: dict[str, Any], identity_id: str, fonts: dict[str, str],
                     slide_num: int, total_slides: int, dark: bool = False) -> None:
    logo_key = "dark_primary" if dark else "light_primary"
    logo_path = resolve_file(profile["logos"][logo_key])
    if logo_path:
        add_picture_fit(slide, logo_path, 0.45, 0.28, max_h=0.68)

    badges = profile["logos"].get("secondary_badges", [])
    if badges:
        cursor_x = 12.85
        cross_path = resolve_file("assets/logos/" + ("cross-x-light.png" if dark else "cross-x-dark.png"))
        for idx, b_rel in enumerate(reversed(badges)):
            b_path = resolve_file(b_rel)
            if b_path:
                with Image.open(b_path) as im:
                    w_px, h_px = im.size
                h_in = 0.54
                w_in = h_in * (w_px / h_px)
                cursor_x -= w_in
                slide.shapes.add_picture(str(b_path), Inches(cursor_x), Inches(0.32), width=Inches(w_in), height=Inches(h_in))
                if idx < len(badges) - 1 and cross_path:
                    cursor_x -= 0.24
                    slide.shapes.add_picture(str(cross_path), Inches(cursor_x + 0.03), Inches(0.50), width=Inches(0.18), height=Inches(0.18))
                    cursor_x -= 0.08
                else:
                    cursor_x -= 0.08

    fg_muted = "#D1D5DB" if dark else "#5E5E5E"
    line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.45), Inches(7.02), Inches(12.43), Inches(0.015))
    line.line.fill.background()
    line.fill.solid()
    line.fill.fore_color.rgb = rgb(profile["primary"])

    add_textbox(slide, 0.45, 7.08, 10.5, 0.30, profile["footer_line"],
                font_name=fonts["body"], size_pt=9.5, color_hex=fg_muted)
    add_textbox(slide, 11.4, 7.08, 1.48, 0.30, f"{slide_num} / {total_slides}",
                font_name=fonts["display"], size_pt=10.5, bold=True, color_hex=profile["primary"],
                align=PP_ALIGN.RIGHT)


def add_slide_header(slide, title: str, kicker: str | None, profile: dict[str, Any], fonts: dict[str, str]) -> None:
    if kicker:
        add_textbox(slide, 0.55, 1.08, 10.5, 0.28, kicker.upper(),
                    font_name=fonts["display"], size_pt=11, bold=True, color_hex=profile["primary"])
        top_t = 1.32
    else:
        top_t = 1.12
    add_textbox(slide, 0.55, top_t, 12.2, 0.62, title,
                font_name=fonts["display"], size_pt=28, bold=True, color_hex="#111827")
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.55), Inches(top_t + 0.64), Inches(1.4), Inches(0.06))
    bar.line.fill.background()
    bar.fill.solid()
    bar.fill.fore_color.rgb = rgb(profile["primary"])


def render_slide(prs: Presentation, spec: dict[str, Any], profile: dict[str, Any],
                 identity_id: str, fonts: dict[str, str], idx: int, total: int,
                 force_dark_cover: bool = False) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    ltype = spec.get("layout", "content")
    is_dark = (ltype == "title_dark") or (ltype == "title" and force_dark_cover)

    set_bg_color(slide, "#000000" if is_dark else "#FFFFFF")
    add_accent_decorations(slide, profile, identity_id, dark=is_dark)

    if ltype in ("title", "title_dark"):
        logo_key = "dark_primary" if is_dark else "light_primary"
        logo_path = resolve_file(profile["logos"][logo_key])
        if logo_path:
            add_picture_fit(slide, logo_path, 0.7, 0.55, max_h=1.15)

        badges = profile["logos"].get("secondary_badges", [])
        if badges:
            cx = 12.6
            cross_path = resolve_file("assets/logos/" + ("cross-x-light.png" if is_dark else "cross-x-dark.png"))
            for b_idx, b_rel in enumerate(reversed(badges)):
                b_path = resolve_file(b_rel)
                if b_path:
                    with Image.open(b_path) as im:
                        bw, bh = im.size
                    h_in = 0.95
                    w_in = h_in * (bw / bh)
                    cx -= w_in
                    slide.shapes.add_picture(str(b_path), Inches(cx), Inches(0.62), width=Inches(w_in), height=Inches(h_in))
                    if b_idx < len(badges) - 1 and cross_path:
                        cx -= 0.34
                        slide.shapes.add_picture(str(cross_path), Inches(cx + 0.05), Inches(0.95), width=Inches(0.24), height=Inches(0.24))
                        cx -= 0.12
                    else:
                        cx -= 0.12

        if spec.get("kicker"):
            add_textbox(slide, 0.85, 2.35, 11.6, 0.4, spec["kicker"].upper(),
                        font_name=fonts["display"], size_pt=14, bold=True, color_hex=profile["primary"])

        title_color = "#FFFFFF" if is_dark else "#111827"
        sub_color = profile["secondary"] if is_dark else profile["primary"]
        add_textbox(slide, 0.85, 2.8, 11.6, 1.8, spec.get("title", "Présentation"),
                    font_name=fonts["display"], size_pt=42, bold=True, color_hex=title_color)

        bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.85), Inches(4.75), Inches(2.6), Inches(0.08))
        bar.line.fill.background()
        bar.fill.solid()
        bar.fill.fore_color.rgb = rgb(profile["primary"])

        if spec.get("subtitle"):
            add_textbox(slide, 0.85, 5.05, 11.6, 0.8, spec["subtitle"],
                        font_name=fonts["display"], size_pt=20, bold=False, color_hex=sub_color)

        meta_color = "#D1D5DB" if is_dark else "#5E5E5E"
        add_textbox(slide, 0.85, 6.45, 8.0, 0.4, spec.get("date", profile["city"]),
                    font_name=fonts["body"], size_pt=12, color_hex=meta_color)
        add_textbox(slide, 11.2, 6.45, 1.3, 0.4, f"{idx} / {total}",
                    font_name=fonts["display"], size_pt=11, bold=True, color_hex=profile["primary"],
                    align=PP_ALIGN.RIGHT)
        return

    add_brand_chrome(slide, profile, identity_id, fonts, idx, total, dark=False)

    if ltype == "section":
        add_textbox(slide, 0.85, 2.1, 2.5, 1.3, spec.get("number", "01"),
                    font_name=fonts["display"], size_pt=74, bold=True, color_hex=profile["primary"])
        add_textbox(slide, 0.85, 3.45, 11.5, 1.2, spec.get("title", "Section"),
                    font_name=fonts["display"], size_pt=36, bold=True, color_hex="#111827")
        bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.85), Inches(4.65), Inches(3.2), Inches(0.07))
        bar.line.fill.background()
        bar.fill.solid()
        bar.fill.fore_color.rgb = rgb(profile["primary"])
        if spec.get("subtitle"):
            add_textbox(slide, 0.85, 4.95, 10.5, 0.8, spec["subtitle"],
                        font_name=fonts["body"], size_pt=17, color_hex="#4B5563")

    elif ltype == "content":
        add_slide_header(slide, spec.get("title", ""), spec.get("kicker"), profile, fonts)
        tb = add_textbox(slide, 0.65, 2.25, 11.8, 4.45)
        tf = tb.text_frame
        for b_idx, item in enumerate(spec.get("bullets", [])):
            p = tf.paragraphs[0] if b_idx == 0 else tf.add_paragraph()
            p.space_after = Pt(12)
            r_dot = p.add_run()
            r_dot.text = "▸  "
            r_dot.font.name = fonts["body"]
            r_dot.font.size = Pt(18)
            r_dot.font.bold = True
            r_dot.font.color.rgb = rgb(profile["primary"])
            r_txt = p.add_run()
            r_txt.text = item
            r_txt.font.name = fonts["body"]
            r_txt.font.size = Pt(17)
            r_txt.font.color.rgb = rgb("#1F2937")

    elif ltype == "two_columns":
        add_slide_header(slide, spec.get("title", ""), spec.get("kicker"), profile, fonts)
        cols = spec.get("columns", [{}, {}])[:2]
        for c_idx, col in enumerate(cols):
            x = [0.60, 6.80][c_idx]
            card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(2.25), Inches(5.9), Inches(4.4))
            card.adjustments[0] = 0.03
            card.fill.solid()
            card.fill.fore_color.rgb = rgb(profile["light_tint"] if c_idx == 0 else "#F8FAFC")
            card.line.color.rgb = rgb("#E5E7EB")
            card.line.width = Pt(1)

            top_band = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(2.25), Inches(5.9), Inches(0.10))
            top_band.line.fill.background()
            top_band.fill.solid()
            top_band.fill.fore_color.rgb = rgb(profile["primary"] if c_idx == 0 else profile["secondary"])

            add_textbox(slide, x + 0.25, 2.48, 5.4, 0.5, col.get("title", ""),
                        font_name=fonts["display"], size_pt=20, bold=True, color_hex="#111827")

            tb = add_textbox(slide, x + 0.25, 3.05, 5.4, 3.4)
            tf = tb.text_frame
            for i_idx, item in enumerate(col.get("items", [])):
                p = tf.paragraphs[0] if i_idx == 0 else tf.add_paragraph()
                p.space_after = Pt(9)
                r1 = p.add_run()
                r1.text = "• "
                r1.font.name = fonts["body"]
                r1.font.size = Pt(14.5)
                r1.font.bold = True
                r1.font.color.rgb = rgb(profile["primary"] if c_idx == 0 else profile["secondary"])
                r2 = p.add_run()
                r2.text = item
                r2.font.name = fonts["body"]
                r2.font.size = Pt(14.5)
                r2.font.color.rgb = rgb("#1F2937")

    elif ltype == "table_kpis":
        add_slide_header(slide, spec.get("title", ""), spec.get("kicker"), profile, fonts)
        kpis = spec.get("kpis", [])[:4]
        if kpis:
            gap = 0.25
            card_w = (12.23 - gap * (len(kpis) - 1)) / len(kpis)
            for k_idx, kpi in enumerate(kpis):
                kx = 0.55 + k_idx * (card_w + gap)
                kc = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(kx), Inches(2.15), Inches(card_w), Inches(1.25))
                kc.adjustments[0] = 0.06
                kc.fill.solid()
                kc.fill.fore_color.rgb = rgb(profile["light_tint"])
                kc.line.color.rgb = rgb(profile["primary"])
                kc.line.width = Pt(1.25)
                add_textbox(slide, kx + 0.15, 2.25, card_w - 0.3, 0.6, str(kpi.get("value", "")),
                            font_name=fonts["display"], size_pt=28, bold=True, color_hex=profile["primary"],
                            align=PP_ALIGN.CENTER)
                add_textbox(slide, kx + 0.15, 2.88, card_w - 0.3, 0.4, str(kpi.get("label", "")),
                            font_name=fonts["body"], size_pt=11.5, bold=True, color_hex="#374151",
                            align=PP_ALIGN.CENTER)

        tbl_spec = spec.get("table", {})
        headers = tbl_spec.get("headers", [])
        rows = tbl_spec.get("rows", [])
        if headers:
            tbl_top = 3.65 if kpis else 2.25
            tbl_h = 3.15 if kpis else 4.45
            table = slide.shapes.add_table(len(rows) + 1, len(headers),
                                           Inches(0.55), Inches(tbl_top), Inches(12.23), Inches(tbl_h)).table
            for c_idx, h_txt in enumerate(headers):
                cell = table.cell(0, c_idx)
                cell.fill.solid()
                cell.fill.fore_color.rgb = rgb(profile["table_header_bg"])
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                r = cell.text_frame.paragraphs[0].add_run()
                r.text = str(h_txt)
                r.font.name = fonts["body"]
                r.font.size = Pt(12)
                r.font.bold = True
                r.font.color.rgb = rgb(profile["table_header_fg"])
            for r_idx, r_data in enumerate(rows):
                bg_row = "#F9FAFB" if r_idx % 2 == 1 else "#FFFFFF"
                for c_idx, val in enumerate(r_data):
                    cell = table.cell(r_idx + 1, c_idx)
                    cell.fill.solid()
                    cell.fill.fore_color.rgb = rgb(bg_row)
                    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                    r = cell.text_frame.paragraphs[0].add_run()
                    r.text = str(val)
                    r.font.name = fonts["body"]
                    r.font.size = Pt(11.5)
                    r.font.bold = (c_idx == 0)
                    r.font.color.rgb = rgb("#1F2937")

    elif ltype == "media_split":
        add_slide_header(slide, spec.get("title", ""), spec.get("kicker"), profile, fonts)
        frame = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.60), Inches(2.25), Inches(5.3), Inches(4.4))
        frame.adjustments[0] = 0.03
        frame.fill.solid()
        frame.fill.fore_color.rgb = rgb(profile["light_tint"])
        frame.line.color.rgb = rgb(profile["primary"])
        frame.line.width = Pt(1.5)

        img_p = resolve_file(spec["image"]) if spec.get("image") else None
        if img_p:
            add_picture_fit(slide, img_p, 0.90, 2.55, max_w=4.7, max_h=3.8)
        else:
            logo_p = resolve_file(profile["logos"]["light_primary"])
            if logo_p:
                add_picture_fit(slide, logo_p, 1.35, 3.25, max_w=3.8, max_h=2.4)

        add_textbox(slide, 6.25, 2.30, 6.4, 0.5, spec.get("media_title", "À retenir"),
                    font_name=fonts["display"], size_pt=21, bold=True, color_hex="#111827")
        tb = add_textbox(slide, 6.25, 2.90, 6.4, 3.7)
        tf = tb.text_frame
        for b_idx, item in enumerate(spec.get("bullets", [])):
            p = tf.paragraphs[0] if b_idx == 0 else tf.add_paragraph()
            p.space_after = Pt(11)
            r1 = p.add_run()
            r1.text = "▸  "
            r1.font.name = fonts["body"]
            r1.font.size = Pt(15.5)
            r1.font.bold = True
            r1.font.color.rgb = rgb(profile["primary"])
            r2 = p.add_run()
            r2.text = item
            r2.font.name = fonts["body"]
            r2.font.size = Pt(15.5)
            r2.font.color.rgb = rgb("#1F2937")

    elif ltype == "closing":
        add_textbox(slide, 0.85, 2.15, 11.6, 0.4, (spec.get("kicker") or "MERCI & CONTACTS").upper(),
                    font_name=fonts["display"], size_pt=14, bold=True, color_hex=profile["primary"])
        add_textbox(slide, 0.85, 2.65, 11.6, 1.2, spec.get("title", "Ensemble sur les terrains"),
                    font_name=fonts["display"], size_pt=38, bold=True, color_hex="#111827")

        box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.85), Inches(4.10), Inches(11.6), Inches(2.2))
        box.adjustments[0] = 0.04
        box.fill.solid()
        box.fill.fore_color.rgb = rgb(profile["light_tint"])
        box.line.color.rgb = rgb(profile["primary"])
        box.line.width = Pt(1.5)

        c = profile["contact"]
        lines = [
            f"Site web : {c['website']}",
            f"Email : {c['email']}",
            f"Instagram : {c['instagram']}",
            f"Salles : {' · '.join(profile['venues'])}",
        ]
        tb = add_textbox(slide, 1.15, 4.30, 11.0, 1.8)
        tf = tb.text_frame
        for l_idx, line_txt in enumerate(lines):
            p = tf.paragraphs[0] if l_idx == 0 else tf.add_paragraph()
            p.space_after = Pt(7)
            r = p.add_run()
            r.text = line_txt
            r.font.name = fonts["body"]
            r.font.size = Pt(15)
            r.font.bold = (l_idx == 0)
            r.font.color.rgb = rgb("#111827")


def render_pptx(spec: dict[str, Any], output_path: Path, dark_cover: bool = False) -> Path:
    tokens = load_tokens()
    identity_id = spec.get("identity", "alliance")
    if identity_id not in tokens["identities"]:
        raise ValueError(f"Identité inconnue: {identity_id}")

    profile = tokens["identities"][identity_id]
    fonts = tokens["typography"]["office"]

    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H

    slides = spec.get("slides", [])
    total = len(slides)
    for idx, s_spec in enumerate(slides, start=1):
        render_slide(prs, s_spec, profile, identity_id, fonts, idx, total, force_dark_cover=dark_cover)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(output_path))
    return output_path


def main():
    parser = argparse.ArgumentParser(description="Générateur PowerPoint (.pptx) universel Portes de l'Erdre Handball")
    parser.add_argument("--identity", default="alliance",
                        choices=["chapelaine", "porterie", "alliance", "alliance-chapelaine", "alliance-porterie", "alliance-gesvres"])
    parser.add_argument("--input", type=Path, help="Fichier JSON de spécification du deck")
    parser.add_argument("--output", type=Path, help="Chemin du fichier .pptx de sortie")
    parser.add_argument("--dark-cover", action="store_true", help="Utilise la couverture noire pour la slide 1")
    args = parser.parse_args()

    if args.input:
        spec = json.loads(args.input.read_text(encoding="utf-8"))
        if args.identity and "identity" not in spec:
            spec["identity"] = args.identity
    else:
        tokens = load_tokens()
        p = tokens["identities"][args.identity]
        spec = {
            "identity": args.identity,
            "slides": [
                {"layout": "title", "kicker": "PRÉSENTATION OFFICIELLE", "title": p["name"], "subtitle": p["parent_brand"], "date": p["city"]},
                {"layout": "closing", "kicker": "CONTACTS", "title": p["short_name"]},
            ],
        }

    out = args.output or (Path.cwd() / "output" / f"presentation-{spec['identity']}.pptx")
    render_pptx(spec, out, dark_cover=args.dark_cover)
    print("Generated:", out)


if __name__ == "__main__":
    main()
