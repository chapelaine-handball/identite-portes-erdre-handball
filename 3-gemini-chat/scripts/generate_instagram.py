"""
Générateur universel et multi-OS de visuels Instagram (Post 1080×1350 & Story 1080×1920)
Charte Graphique : La Chapelaine Handball · Porterie Handball (PHB) · Alliance Portes de l'Erdre (incl. HBC Gesvres)

Bi-moteur (--engine auto | pillow | browser) :
- 'browser' : Rendu HTML/CSS haute définition via Chrome/Chromium/Edge headless (Windows/macOS/Linux).
- 'pillow'  : Rendu 100 % Python + Pillow sans navigateur (idéal pour sandboxes cloud Claude, Mistral, Gemini).
- 'auto'    : Utilise 'browser' si disponible et fonctionnel, sinon bascule automatiquement sur 'pillow'.

Compatible dossier structuré (identite-portes-erdre/) OU fichiers à plat (/mnt/data).
"""

from __future__ import annotations

import argparse
import base64
import html
import json
import os
import re
import shutil
import subprocess
import tempfile
from pathlib import Path
from typing import Any

from PIL import Image, ImageDraw, ImageFilter, ImageFont

SCRIPT_DIR = Path(__file__).resolve().parent
SKILL_ROOT = SCRIPT_DIR.parent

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
    "icon-buvette.png": (
        "iVBORw0KGgoAAAANSUhEUgAAAEAAAABACAYAAACqaXHeAAAEsUlEQVR42u2ay4tcRRTGf6fu7Z5JQsboEAmagPiamIhZKRHcCOJCRAQTQSUbBSEIARGJkuwmCP4Nugq6c+/SRSQBNy4kY3zAQMYHJo4mk4fTfW/V56Krkzs9k870THdPZlIfFH27uXXq1lfnfKdunYaEhISEhISEhISEhISEuw/WL0OSLNpr21T72sy8JAc4wJuZNgyDkkxS1mOfbEN4gCRnZiFe14EHgV3AFuBX4HHgZeBh4C9gCvjSzGaqfdfryrv4OS7puKQpSdd1E/NaGn9KeqNqYz1PfkLSL0tMMlQ+C0llbM3KPYfXJQkx5k3SvXHVFSfm44RDBwmd8LE1JO3tRkIcx0nK2lrT1g9JeT/IW4kBF1X8CPAEUAC1aKuaBezWY4YA1IG3b3WvpMzMZGbBzHy89mbmY2YpzSysloR8BamuLVwHCV5AhutV1GUogLkXKmnSqukx/lYDJoDtUVT3Aa9GsT0HnDSz74cmqBX3O1Rx55WiHTJvtW1HgttjHZF0NoaKOgS2jauSDqxGS6yX1TczSdpGKH/E5Tu4/nNg5hOn4iKYi3uf2wyngNW2w65jgc2POQh/gHsSmIthVAKfAe8s9RiAj8/tYxhdAfaZ2fRKPCHvkSwBu3HZDgBmJk2/fdFSAC3figowgjFxEuABaO40G/kB8JIOxckXhJDhsBYvAWSG3XjmrGXJbQXek/ThSvY1ee/eUm6DXICp+Meo5ZCPgvwyrWTAPCr+Nruhw9krku6PYvp+SySdwzm3QDsXTc8cwQuXPRf1ww9UBDv3+OBAZWvy6mFslZGINrITixKFn0e+2XVJ5WqZ5ZsAnpK0x8ymeg2DfJWy2N++wQdcZuXZz604Mwl+rpJ0FmdTy8bInz3m873vbiL4SeC1YewD+pRSFnz7CHgRl81BYc3TH4vL56FxCebnlm7NS+jyeZqnjztUgsue1vT0aNwb2JA8oF8oTpnVT0uqEQrMN6BmYAa3fHM2qKl1r5pg+T1s3VoH5getAYN4Kd0ifZMvTBWKSqNuuXmVYbiWIdAR/fC874+2rE8C1gyJgERAIiARkAi4A+DNWJNawR2yEco/lfwsMIr3fS3Y3LkELJziMzecUWptgTd8CCx0+O8gfA14LG6D7y4NKI+aZS8B82TZUPfCbu0qawv6ZtLw4n61GmA3T4UCWN5xurOMIzHLqwcdWrwQ8VW4KyeL7rFBExDdMr+AgmEOy8ekojS42tOhKAVYPhZJlNEMF2wESczi6pvJR8S1OaOuLgdCapVkNo8IVweYZXy8MQQCmMKYBh5i51FvyjL5f235CyAsu0/s/MC3TnbDNPX6T62X4vJbXP5mbf+JZvPMZN38la5HYhodo77/eAH5CKE8ZVmtMdAiSaUw8rr6hwMV+49Kutj6uZD8te5NRdvGBUmPmNngi62VyvBB+fKsVDZ6n3PZaPXVwbbN9jmepL3y5VeSzku6fJs2E+/dw83S3eBlvFIlqgG7adXqApS3sZdHwWv+DvVzZlZUa4Id15uYna11NTc+XpjZf519h1UmzwZho+oNPZTr3Vr9RcY6SuK9CKq6rdhySdhQf7hKSEhISEhISEhISBga/gfLADDv6e1pYgAAAABJRU5ErkJggg=="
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
    if rel.suffix.lower() == ".ttf":
        try:
            import sys
            for p_dir in (str(SCRIPT_DIR), str(Path.cwd())):
                if p_dir not in sys.path:
                    sys.path.insert(0, p_dir)
            import fonts_bundle
            fp = fonts_bundle.extract_font(rel.name)
            if fp is not None and fp.exists():
                return fp
        except Exception:
            pass
    return None


def load_tokens() -> dict[str, Any]:
    tok_p = resolve_file("assets/brand-tokens.json")
    if tok_p is None:
        raise FileNotFoundError("brand-tokens.json introuvable.")
    return json.loads(tok_p.read_text(encoding="utf-8"))


def find_browser() -> Path | None:
    candidates = [
        Path(r"C:\Program Files\Google\Chrome\Application\chrome.exe"),
        Path(r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"),
        Path(r"C:\Program Files\Microsoft\Edge\Application\msedge.exe"),
        Path("/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"),
        Path("/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge"),
        Path("/Applications/Chromium.app/Contents/MacOS/Chromium"),
    ]
    for p in candidates:
        if p.exists():
            return p
    for name in ("google-chrome", "chromium", "chromium-browser", "chrome", "msedge"):
        found = shutil.which(name)
        if found:
            return Path(found)
    return None


def hex_rgba(hex_or_rgba: str, alpha_override: int | None = None) -> tuple[int, int, int, int]:
    s = hex_or_rgba.strip()
    if s.startswith("rgba") or s.startswith("rgb"):
        nums = [float(x) for x in re.findall(r"[\d.]+", s)]
        r, g, b = int(nums[0]), int(nums[1]), int(nums[2])
        a = int(nums[3] * 255) if len(nums) > 3 else 255
        return (r, g, b, alpha_override if alpha_override is not None else a)
    h = s.lstrip("#")
    return (int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16), 255 if alpha_override is None else alpha_override)


def parse_score_color(score: str) -> str:
    s = score.strip()
    if "-" not in s:
        return "#FFFFFF"
    try:
        a, b = [int(x.strip()) for x in s.split("-", 1)]
    except ValueError:
        return "#FFFFFF"
    if a == b:
        return "#FFFFFF"
    return "#36A611" if a > b else "#EF4444"


# ---------------------------------------------------------------------------
# MOTEUR 1 : PILLOW PUR (100 % autonome, zéro navigateur requis)
# ---------------------------------------------------------------------------

def load_font(role: str, size: int) -> ImageFont.FreeTypeFont | ImageFont.ImageFont:
    sys_bold = [
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
        "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf",
        "C:/Windows/Fonts/arialbd.ttf",
        "C:/Windows/Fonts/segoeuib.ttf",
        "/System/Library/Fonts/Supplemental/Arial Bold.ttf",
    ]
    sys_reg = [
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
        "C:/Windows/Fonts/arial.ttf",
        "C:/Windows/Fonts/segoeui.ttf",
        "/System/Library/Fonts/Supplemental/Arial.ttf",
    ]
    role_map = {
        "display": ["assets/fonts/BebasNeue-Regular.ttf"] + sys_bold,
        "brush": ["assets/fonts/PermanentMarker-Regular.ttf"] + sys_bold,
        "bonus": ["assets/fonts/ContrailOne-Regular.ttf"] + sys_bold,
        "body": ["assets/fonts/Barlow-Regular.ttf"] + sys_reg,
        "body_bold": ["assets/fonts/Barlow-Bold.ttf"] + sys_bold,
    }
    for rel in role_map.get(role, role_map["body"]):
        if rel.startswith("/") or (len(rel) > 2 and rel[1] == ":"):
            p = Path(rel) if Path(rel).exists() else None
        else:
            p = resolve_file(rel)
        if p and p.exists():
            try:
                return ImageFont.truetype(str(p), size=size)
            except Exception:
                continue
    try:
        return ImageFont.load_default(size=size)
    except TypeError:
        return ImageFont.load_default()


def paste_fit(canvas: Image.Image, img_path: Path, box: tuple[int, int], max_w: int, max_h: int,
              opacity: float = 1.0, anchor: str = "tl") -> tuple[int, int]:
    with Image.open(img_path) as im:
        im = im.convert("RGBA")
        ratio = min(max_w / im.width, max_h / im.height)
        nw, nh = max(1, int(im.width * ratio)), max(1, int(im.height * ratio))
        im = im.resize((nw, nh), Image.Resampling.LANCZOS)
        if opacity < 1.0:
            r, g, b, a = im.split()
            a = a.point(lambda p: int(p * opacity))
            im = Image.merge("RGBA", (r, g, b, a))
        x, y = box
        if anchor == "center":
            x -= nw // 2
            y -= nh // 2
        elif anchor == "tr":
            x -= nw
        canvas.alpha_composite(im, (x, y))
        return nw, nh


def draw_radial_glow(canvas: Image.Image, center: tuple[int, int], radius: int, color_str: str) -> None:
    r, g, b, a = hex_rgba(color_str)
    layer = Image.new("RGBA", canvas.size, (0, 0, 0, 0))
    d = ImageDraw.Draw(layer)
    cx, cy = center
    d.ellipse([cx - radius, cy - radius, cx + radius, cy + radius], fill=(r, g, b, int(a * 0.85)))
    layer = layer.filter(ImageFilter.GaussianBlur(radius=int(radius * 0.42)))
    canvas.alpha_composite(layer)


def draw_rounded_card(canvas: Image.Image, xy: tuple[int, int, int, int], radius: int = 18,
                      fill: tuple[int, int, int, int] = (17, 24, 39, 195),
                      border: tuple[int, int, int, int] | None = (255, 255, 255, 36),
                      left_stripe_hex: str | None = None) -> None:
    layer = Image.new("RGBA", canvas.size, (0, 0, 0, 0))
    d = ImageDraw.Draw(layer)
    d.rounded_rectangle(xy, radius=radius, fill=fill, outline=border, width=1)
    if left_stripe_hex:
        x0, y0, x1, y1 = xy
        sr, sg, sb, _ = hex_rgba(left_stripe_hex)
        d.rounded_rectangle([x0, y0, x0 + 10, y1], radius=4, fill=(sr, sg, sb, 255))
    canvas.alpha_composite(layer)


def text_width(draw: ImageDraw.ImageDraw, txt: str, font) -> int:
    bb = draw.textbbox((0, 0), txt, font=font)
    return bb[2] - bb[0]


def draw_text_centered(draw: ImageDraw.ImageDraw, cx: int, y: int, txt: str, font, fill="#FFFFFF",
                       stroke_width: int = 0, stroke_fill=None) -> int:
    bb = draw.textbbox((0, 0), txt, font=font, stroke_width=stroke_width)
    tw, th = bb[2] - bb[0], bb[3] - bb[1]
    draw.text((cx - tw // 2, y), txt, font=font, fill=fill, stroke_width=stroke_width, stroke_fill=stroke_fill)
    return th


def render_pillow_chrome(canvas: Image.Image, profile: dict[str, Any], width: int, height: int,
                         is_story: bool, glow_tl: str | None = None, glow_br: str | None = None,
                         show_badges: bool = True) -> tuple[int, int, int]:
    pad_top = 195 if is_story else 52
    pad_bottom = 225 if is_story else 48
    pad_x = 60 if is_story else 54

    draw_radial_glow(canvas, (120, 120), 420, glow_tl or profile["social_glow_tl"])
    draw_radial_glow(canvas, (width - 100, height - 120), 440, glow_br or profile["social_glow_br"])

    wm = profile["watermarks"]
    if wm["position"] == "left":
        wp = resolve_file(wm["dark"])
        if wp:
            paste_fit(canvas, wp, (-60, int(height * 0.20)), int(width * 0.72), int(height * 0.74), opacity=0.75)
    elif wm["position"] == "right":
        wp = resolve_file(wm["dark"])
        if wp:
            paste_fit(canvas, wp, (int(width * 0.40), int(height * 0.18)), int(width * 0.68), int(height * 0.76), opacity=0.75)
    elif wm["position"] == "dual":
        wpl = resolve_file(wm["dark"])
        wpr = resolve_file(wm["dark_right"])
        if wpl:
            paste_fit(canvas, wpl, (-70, int(height * 0.22)), int(width * 0.65), int(height * 0.72), opacity=0.68)
        if wpr:
            paste_fit(canvas, wpr, (int(width * 0.42), int(height * 0.20)), int(width * 0.65), int(height * 0.74), opacity=0.68)

    logo_p = resolve_file(profile["logos"]["dark_primary"])
    logo_h = 92 if is_story else 84
    if logo_p:
        paste_fit(canvas, logo_p, (pad_x, pad_top), 340, logo_h)

    badges = profile["logos"].get("secondary_badges", [])
    if show_badges and badges:
        bx = pad_x
        by = pad_top + logo_h + 12
        cross_p = resolve_file("assets/logos/cross-x-light.png")
        for idx, brel in enumerate(badges):
            bp = resolve_file(brel)
            if bp:
                bw, _ = paste_fit(canvas, bp, (bx, by), 70, 40)
                bx += bw + 10
                if idx < len(badges) - 1 and cross_p:
                    paste_fit(canvas, cross_p, (bx, by + 11), 18, 18)
                    bx += 28

    return pad_top, pad_bottom, pad_x


def render_pillow_buvette(canvas: Image.Image, draw: ImageDraw.ImageDraw, cx: int, y: int) -> None:
    f_txt = load_font("body_bold", 19)
    txt = "BAR ET RESTAURATION SUR PLACE"
    tw = text_width(draw, txt, f_txt)
    pill_w = tw + 90
    x0, x1 = cx - pill_w // 2, cx + pill_w // 2
    draw_rounded_card(canvas, (x0, y, x1, y + 52), radius=26,
                      fill=(255, 255, 255, 18), border=(254, 195, 6, 125))
    icon_p = resolve_file("assets/icons/icon-buvette.png")
    if icon_p:
        paste_fit(canvas, icon_p, (x0 + 20, y + 10), 32, 32)
    draw.text((x0 + 62, y + 14), txt, font=f_txt, fill="#FDE68A")


def render_instagram_pillow(spec: dict[str, Any], profile: dict[str, Any], tokens: dict[str, Any],
                            width: int, height: int, is_story: bool, output_path: Path) -> None:
    canvas = Image.new("RGBA", (width, height), (0, 0, 0, 255))
    template = spec.get("template", "game-day")
    accent = profile["primary"]
    secondary = profile["secondary"]

    glow_tl, glow_br = profile["social_glow_tl"], profile["social_glow_br"]
    if template in ("monthly-cover", "monthly-grid"):
        m_cfg = tokens["monthly_accents"].get(spec.get("month_key", "octobre").lower(), {"accent": accent, "roman": "II"})
        accent = spec.get("accent_override", m_cfg["accent"])
    elif template == "event":
        ev_cfg = tokens["event_themes"].get(spec.get("event_theme", ""), {})
        accent = spec.get("accent_override") or ev_cfg.get("accent") or accent
        secondary = spec.get("secondary_override") or ev_cfg.get("secondary") or secondary
        glow_tl, glow_br = "rgba(255,107,0,0.45)", "rgba(54,166,17,0.45)"

    pad_top, pad_bottom, pad_x = render_pillow_chrome(canvas, profile, width, height, is_story, glow_tl, glow_br)
    draw = ImageDraw.Draw(canvas)
    cx = width // 2

    if template == "game-day":
        away = bool(spec.get("away", False))
        vcolor = tokens["semantic_colors"]["away"] if away else accent
        f_gd = load_font("display", 112 if is_story else 98)
        w1 = text_width(draw, "GAME", f_gd)
        w2 = text_width(draw, "DAY", f_gd)
        draw.text((width - pad_x - w1, pad_top - 4), "GAME", font=f_gd, fill="#FFFFFF")
        draw.text((width - pad_x - w2, pad_top + (94 if is_story else 84)), "DAY", font=f_gd, fill=accent)

        y_meta = pad_top + (245 if is_story else 175)
        draw_text_centered(draw, cx, y_meta, spec.get("date", "SAMEDI 25/01").upper(),
                           load_font("brush", 54 if is_story else 48), "#FFFFFF")
        if not away:
            draw_text_centered(draw, cx, y_meta + 70, "GYMNASE", load_font("display", 32), "#D1D5DB")
            y_v = y_meta + 108
        else:
            y_v = y_meta + 76
        vtxt = spec.get("venue_label", "MATCH À L'EXTÉRIEUR" if away else " ".join(profile["venues"][:1])).upper()
        draw_text_centered(draw, cx, y_v, vtxt, load_font("brush", 44 if is_story else 40), vcolor)

        matches = spec.get("matches", [])
        if not matches and spec.get("opponent"):
            matches = [{"time": spec.get("time", "20h30"), "team": spec.get("team", "SM1"), "opponent": spec["opponent"]}]

        card_y = y_v + (100 if is_story else 80)
        card_h = 185 if len(matches) <= 1 else 150
        for m in matches[:3]:
            draw_rounded_card(canvas, (pad_x, card_y, width - pad_x, card_y + card_h), radius=18, left_stripe_hex=vcolor)
            draw = ImageDraw.Draw(canvas)
            draw.text((pad_x + 32, card_y + 20), str(m.get("time", "")).upper(), font=load_font("display", 58), fill="#FFFFFF")
            draw.text((pad_x + 32, card_y + 84), str(m.get("team", "")).upper(), font=load_font("body_bold", 22), fill=accent)
            draw.text((pad_x + 32, card_y + 118), f"VS  {m.get('opponent', '')}", font=load_font("body_bold", 30), fill="#F9FAFB")
            card_y += card_h + 18

        y_foot = height - pad_bottom - 115
        if spec.get("bonus_message"):
            draw_text_centered(draw, cx, y_foot, spec["bonus_message"], load_font("bonus", 32), "#FFFFFF")
        if spec.get("buvette", not away):
            render_pillow_buvette(canvas, draw, cx, height - pad_bottom - 55)

    elif template == "weekend-schedule":
        f_h = load_font("display", 74 if is_story else 64)
        for line, clr, dy in [("PROGRAMME", "#FFFFFF", 0), ("DU WEEK-END", accent, 64)]:
            tw = text_width(draw, line, f_h)
            draw.text((width - pad_x - tw, pad_top + dy), line, font=f_h, fill=clr)
        f_wk = load_font("brush", 24)
        wk = spec.get("weekend", "WE DU 18-19 JANVIER").upper()
        draw.text((width - pad_x - text_width(draw, wk, f_wk), pad_top + 140), wk, font=f_wk, fill="#FFFFFF")

        gy = pad_top + 205
        for grp in spec.get("groups", [])[:4]:
            vkey = grp.get("venue_key", "coutanciere")
            vinfo = tokens["venues"].get(vkey, tokens["venues"]["coutanciere"])
            vc = grp.get("color", vinfo["color"])
            ms = grp.get("matches", [])
            gh = 85 + len(ms) * 38
            draw_rounded_card(canvas, (pad_x, gy, width - pad_x, gy + gh), radius=16, left_stripe_hex=vc)
            ip = resolve_file(vinfo["icon"].replace(".svg", ".png"))
            if ip:
                paste_fit(canvas, ip, (pad_x + 22, gy + 18), 34, 34)
            draw = ImageDraw.Draw(canvas)
            draw.text((pad_x + 68, gy + 14), grp.get("label", vinfo["label"]).upper(), font=load_font("brush", 25), fill=vc)
            if grp.get("day"):
                draw.text((pad_x + 68, gy + 46), grp["day"].upper(), font=load_font("body_bold", 15), fill="#D1D5DB")
            my = gy + 76
            for m in ms:
                draw.text((pad_x + 26, my), str(m.get("time", "")).upper(), font=load_font("display", 25), fill="#FFFFFF")
                draw.text((pad_x + 100, my + 2), str(m.get("team", "")), font=load_font("body_bold", 19), fill=vc)
                draw.text((pad_x + 275, my + 2), f"·  {m.get('opponent', '')}", font=load_font("body_bold", 19), fill="#F3F4F6")
                my += 36
            gy += gh + 16
        draw_text_centered(draw, cx, height - pad_bottom - 45,
                           spec.get("bonus_message", "BONS MATCHS À TOUTES NOS ÉQUIPES !"),
                           load_font("bonus", 26), "#FFFFFF")

    elif template == "monthly-cover":
        m_cfg = tokens["monthly_accents"].get(spec.get("month_key", "octobre").lower(), {"accent": accent, "roman": "II"})
        roman = spec.get("roman", m_cfg["roman"])
        f_comp = load_font("brush", 26)
        comp = spec.get("competition", "CHAMPIONNAT").upper()
        draw.text((width - pad_x - text_width(draw, comp, f_comp), pad_top), comp, font=f_comp, fill=accent)

        draw_text_centered(draw, cx, pad_top + 135, spec.get("kind_label", "PROGRAMME DU MOIS").upper(),
                           load_font("display", 52), "#FFFFFF")
        draw_text_centered(draw, cx, pad_top + 195, spec.get("month_label", "OCTOBRE").upper(),
                           load_font("brush", 92), accent)

        fy0 = pad_top + 350
        fy1 = height - pad_bottom - 110
        fx0, fx1 = cx - 290, cx + 290
        draw_rounded_card(canvas, (fx0, fy0, fx1, fy1), radius=18, fill=(24, 30, 48, 220), border=(255, 255, 255, 240))
        draw = ImageDraw.Draw(canvas)
        f_rom = load_font("display", 320)
        bb = draw.textbbox((0, 0), roman, font=f_rom, stroke_width=4)
        draw.text((cx - (bb[2] - bb[0]) // 2, fy0 + 50), roman, font=f_rom, fill=(0, 0, 0, 0), stroke_width=4, stroke_fill=accent)
        draw_text_centered(draw, cx, fy1 - 65, spec.get("highlight_note", "ALLIANCE PORTES DE L'ERDRE").upper(),
                           load_font("body_bold", 22), "#FFFFFF")

        sponsors = " · ".join(spec.get("sponsors", ["HYPER U", "V and B NANTES EST", "SURE HOTEL", "OPTIC 2000"]))
        draw_text_centered(draw, cx, height - pad_bottom - 36, sponsors, load_font("body_bold", 15), "#D1D5DB")

    elif template == "monthly-grid":
        f_k = load_font("display", 32)
        f_m = load_font("brush", 46)
        kt = spec.get("title", "RÉSULTATS DU MOIS").upper()
        mt = spec.get("month_label", "SEPTEMBRE").upper()
        draw.text((width - pad_x - text_width(draw, kt, f_k), pad_top), kt, font=f_k, fill="#FFFFFF")
        draw.text((width - pad_x - text_width(draw, mt, f_m), pad_top + 38), mt, font=f_m, fill=accent)

        weekends = spec.get("weekends", ["5", "12", "19", "26"])
        rows = spec.get("rows", [])[:8]
        gy = pad_top + 175
        col0_w = 175
        col_w = (width - 2 * pad_x - col0_w - 8 * len(weekends)) // max(1, len(weekends))
        draw.text((pad_x + 8, gy), "ÉQUIPES", font=load_font("display", 22), fill="#9CA3AF")
        for idx, wk in enumerate(weekends):
            wx = pad_x + col0_w + idx * (col_w + 8) + col_w // 2
            draw_text_centered(draw, wx, gy - 4, wk, load_font("display", 32), "#FFFFFF")
        gy += 44

        row_h = 92
        for r in rows:
            bg_r = (124, 58, 237, 65) if r.get("gesvres") else (255, 255, 255, 10)
            bd_r = (167, 139, 250, 95) if r.get("gesvres") else (255, 255, 255, 22)
            draw_rounded_card(canvas, (pad_x, gy, width - pad_x, gy + row_h), radius=10, fill=bg_r, border=bd_r)
            draw = ImageDraw.Draw(canvas)
            draw.text((pad_x + 10, gy + 16), str(r.get("team", "")), font=load_font("display", 32), fill="#FFFFFF")
            draw.text((pad_x + 10, gy + 54), str(r.get("division", "")).upper()[:18], font=load_font("body_bold", 12), fill="#D1D5DB")

            for c_idx, c in enumerate(r.get("cells", [])[:len(weekends)]):
                cx0 = pad_x + col0_w + c_idx * (col_w + 8)
                draw_rounded_card(canvas, (cx0, gy + 6, cx0 + col_w, gy + row_h - 6), radius=8,
                                  fill=(17, 24, 39, 215), border=(255, 255, 255, 28))
                draw = ImageDraw.Draw(canvas)
                mcx = cx0 + col_w // 2
                ctype = c.get("type", "match")
                if ctype == "rest":
                    draw_text_centered(draw, mcx, gy + 36, "REPOS", load_font("body_bold", 15), "#9CA3AF")
                elif ctype == "event":
                    draw_text_centered(draw, mcx, gy + 32, str(c.get("label", "")).upper(), load_font("display", 22), "#FDE68A")
                elif c.get("score"):
                    sc = str(c["score"])
                    draw_text_centered(draw, mcx, gy + 14, sc, load_font("display", 34), parse_score_color(sc))
                    draw_text_centered(draw, mcx, gy + 56, str(c.get("opponent", ""))[:18], load_font("body_bold", 13), "#E5E7EB")
                else:
                    draw_text_centered(draw, mcx, gy + 16, str(c.get("time", "")), load_font("display", 28), "#FFFFFF")
                    draw_text_centered(draw, mcx, gy + 56, str(c.get("opponent", ""))[:18], load_font("body_bold", 13), "#E5E7EB")
            gy += row_h + 10

        leg_items = [
            ("assets/icons/venue-coutanciere.png", "La Coutancière"),
            ("assets/icons/venue-jean-jahan.png", "Jean Jahan"),
            ("assets/icons/venue-olympie.png", "Olympie (Treillières)"),
            ("assets/icons/venue-exterieur.png", "Extérieur"),
        ]
        lx = pad_x
        ly = height - pad_bottom - 28
        for irel, lbl in leg_items:
            ip = resolve_file(irel)
            if ip:
                paste_fit(canvas, ip, (lx, ly - 3), 22, 22)
            draw = ImageDraw.Draw(canvas)
            draw.text((lx + 28, ly), lbl, font=load_font("body_bold", 14), fill="#D1D5DB")
            lx += 245

    elif template == "inscriptions":
        f_tag = load_font("bonus", 26)
        tag = spec.get("tag", "OUVERT AUX ESSAIS")
        draw.text((width - pad_x - text_width(draw, tag, f_tag), pad_top), tag, font=f_tag, fill=secondary)

        draw_text_centered(draw, cx, pad_top + 145, spec.get("headline", "INSCRIPTIONS").upper(),
                           load_font("display", 88), "#FFFFFF")
        draw_text_centered(draw, cx, pad_top + 230, spec.get("subheadline", "2026 / 2027 OUVERTES !").upper(),
                           load_font("display", 88), accent)

        ey = pad_top + 495
        er = 160
        draw.ellipse([cx - er, ey - er, cx + er, ey + er], fill=(15, 20, 32, 210), outline=accent, width=4)
        emblem_rel = profile["logos"]["dark_primary"]
        if profile["id"].startswith("alliance-") and profile["logos"].get("secondary_badges"):
            emblem_rel = profile["logos"]["secondary_badges"][0]
        ep = resolve_file(emblem_rel)
        if ep:
            paste_fit(canvas, ep, (cx, ey), 240, 240, anchor="center")

        py = ey + er + 32
        for pill in spec.get("highlights", ["Baby-Hand & École de Hand", "Jeunes Féminines & Masculins", "Seniors Compétition & Loisirs"])[:3]:
            f_p = load_font("body_bold", 20)
            pw = text_width(draw, pill, f_p) + 46
            draw_rounded_card(canvas, (cx - pw // 2, py, cx + pw // 2, py + 44), radius=22,
                              fill=(17, 24, 39, 220), border=hex_rgba(accent))
            draw = ImageDraw.Draw(canvas)
            draw_text_centered(draw, cx, py + 9, pill, f_p, "#FFFFFF")
            py += 56

        c = profile["contact"]
        by = height - pad_bottom - 125
        draw_rounded_card(canvas, (pad_x, by, width - pad_x, height - pad_bottom), radius=16, fill=(255, 255, 255, 16))
        draw = ImageDraw.Draw(canvas)
        draw_text_centered(draw, cx, by + 14, spec.get("contact_title", "Inscriptions et renseignements :"), load_font("body", 19), "#D1D5DB")
        draw_text_centered(draw, cx, by + 44, c["email"], load_font("body_bold", 24), accent)
        draw_text_centered(draw, cx, by + 80, f"{c['website']} · {c['instagram']}", load_font("body_bold", 22), "#FFFFFF")

    elif template == "portrait":
        f_pt = load_font("display", 48)
        pt_t = "PORTRAIT DU CLUB"
        draw.text((width - pad_x - text_width(draw, pt_t, f_pt), pad_top), pt_t, font=f_pt, fill=accent)

        top_box = pad_top + 145
        bot_box = height - pad_bottom
        mid_x = cx - 10
        draw_rounded_card(canvas, (pad_x, top_box, mid_x - 12, bot_box), radius=20,
                          fill=(25, 32, 48, 220), border=(255, 255, 255, 45))
        draw_rounded_card(canvas, (mid_x + 12, top_box, width - pad_x, bot_box), radius=20,
                          fill=(11, 79, 58, 130), border=(255, 255, 255, 35))

        # Vertical rotated full name on left edge
        meta_txt = f"{spec.get('full_name', 'SACHA CHARNOURDIE PLIVARD').upper()} · {spec.get('age', '22 ANS').upper()}"
        f_vm = load_font("body_bold", 18)
        vm_im = Image.new("RGBA", (900, 40), (0, 0, 0, 0))
        ImageDraw.Draw(vm_im).text((10, 8), meta_txt, font=f_vm, fill="#E5E7EB")
        vm_rot = vm_im.rotate(90, expand=True)
        canvas.alpha_composite(vm_rot, (pad_x + 12, (top_box + bot_box) // 2 - vm_rot.height // 2))

        lp = resolve_file(profile["logos"]["dark_primary"])
        if lp:
            paste_fit(canvas, lp, ((pad_x + mid_x) // 2 - 20, (top_box + bot_box) // 2), 200, 200, anchor="center")

        draw = ImageDraw.Draw(canvas)
        fn = spec.get("first_name", "SACHA").upper()
        f_gn = load_font("display", 96)
        ly = top_box + 70
        for ch in fn[:7]:
            draw.text((mid_x - 76, ly), ch, font=f_gn, fill=(0, 0, 0, 0), stroke_width=3, stroke_fill="#FFFFFF")
            ly += 108

        rcx = (mid_x + 12 + width - pad_x) // 2
        ry = top_box + 42
        for idx, m in enumerate(spec.get("milestones", [
            {"role": "JOUEUR SÉNIOR M", "year": "DEPUIS 2023"},
            {"role": "SERVICE CIVIQUE", "year": "EN 2025"},
            {"role": "APPRENTI T4", "year": "EN 2026"},
        ])[:3]):
            draw_text_centered(draw, rcx, ry, m.get("role", "").upper(), load_font("display", 38), "#FFFFFF")
            draw_text_centered(draw, rcx, ry + 44, m.get("year", "").upper(), load_font("body_bold", 17), accent)
            ry += 95
            if idx < 2:
                draw_text_centered(draw, rcx, ry, "v  v", load_font("body_bold", 22), "#9CA3AF")
                ry += 44

        qy = bot_box - 175
        draw.line([(mid_x + 36, qy), (width - pad_x - 24, qy)], fill=(255, 255, 255, 45), width=1)
        draw_text_centered(draw, rcx, qy + 18, "UNE DEVISE :", load_font("body_bold", 15), secondary)
        draw_text_centered(draw, rcx, qy + 42, f"« {spec.get('devise', '')} »", load_font("bonus", 20), "#FFFFFF")
        draw_text_centered(draw, rcx, qy + 88, "UN OBJECTIF :", load_font("body_bold", 15), secondary)
        draw_text_centered(draw, rcx, qy + 112, f"« {spec.get('objectif', '')} »", load_font("bonus", 20), "#FFFFFF")

    elif template == "event":
        f_k = load_font("bonus", 26)
        kt = spec.get("kicker", "ÉVÉNEMENT CLUB")
        draw.text((width - pad_x - text_width(draw, kt, f_k), pad_top), kt, font=f_k, fill=secondary)

        # Diagonal glowing slash above title
        slash = Image.new("RGBA", (width, height), (0, 0, 0, 0))
        sd = ImageDraw.Draw(slash)
        sy = int(height * 0.27)
        sd.line([(-40, sy + 90), (width + 40, sy - 90)], fill=hex_rgba(accent), width=10)
        canvas.alpha_composite(slash.filter(ImageFilter.GaussianBlur(radius=14)))
        canvas.alpha_composite(slash)

        draw = ImageDraw.Draw(canvas)
        yt = int(height * 0.35)
        draw_text_centered(draw, cx, yt, spec.get("title", "TOUR'NOIR").upper(), load_font("display", 112), "#FFFFFF")
        draw_text_centered(draw, cx, yt + 115, spec.get("venue", "SALLE DE LA COUTANCIÈRE").upper(),
                           load_font("brush", 46), accent)

        dy = yt + 195
        draw_rounded_card(canvas, (cx - 210, dy, cx + 210, dy + 92), radius=16, fill=(17, 24, 39, 220), border=hex_rgba(accent))
        draw = ImageDraw.Draw(canvas)
        draw.text((cx - 175, dy + 12), str(spec.get("day_number", "19")), font=load_font("display", 68), fill=accent)
        draw.text((cx - 90, dy + 18), spec.get("day_month", "SAMEDI DÉC.").upper(), font=load_font("body_bold", 22), fill="#FFFFFF")
        draw.text((cx - 90, dy + 48), spec.get("hours", "De 17h00 à minuit"), font=load_font("body", 19), fill="#D1D5DB")

        ly = dy + 120
        items = spec.get("highlights", ["Matchs & Animations", "Restauration sur place"])
        draw_rounded_card(canvas, (cx - 240, ly, cx + 240, ly + 28 + len(items) * 38), radius=16, fill=(0, 0, 0, 175))
        draw = ImageDraw.Draw(canvas)
        iy = ly + 16
        for it in items:
            draw.text((cx - 210, iy), f"▸  {it}", font=load_font("body_bold", 22), fill="#FFFFFF")
            iy += 38

        draw_text_centered(draw, cx, height - pad_bottom - 110, spec.get("bonus_message", "Pour toute la famille"),
                           load_font("bonus", 30), "#FFFFFF")
        render_pillow_buvette(canvas, draw, cx, height - pad_bottom - 55)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    canvas.convert("RGB").save(output_path, format="PNG")


# ---------------------------------------------------------------------------
# MOTEUR 2 : CHROMIUM HEADLESS (HTML/CSS -> PNG)
# ---------------------------------------------------------------------------

def esc(val: Any) -> str:
    return html.escape(str(val or ""), quote=True)


def uri(rel_path: str | Path) -> str:
    p = resolve_file(rel_path)
    if p is None:
        return ""
    return p.resolve().as_uri()


def build_html_for_browser(spec: dict[str, Any], profile: dict[str, Any], tokens: dict[str, Any],
                           width: int, height: int, is_story: bool) -> str:
    # Utilise Barlow statique + polices statiques
    pad_top = 195 if is_story else 52
    pad_bottom = 225 if is_story else 48
    pad_x = 60 if is_story else 54
    template = spec.get("template", "game-day")
    accent = profile["primary"]
    secondary = profile["secondary"]
    glow_tl, glow_br = profile["social_glow_tl"], profile["social_glow_br"]

    if template in ("monthly-cover", "monthly-grid"):
        m_cfg = tokens["monthly_accents"].get(spec.get("month_key", "octobre").lower(), {"accent": accent, "roman": "II"})
        accent = spec.get("accent_override", m_cfg["accent"])
    elif template == "event":
        ev_cfg = tokens["event_themes"].get(spec.get("event_theme", ""), {})
        accent = spec.get("accent_override") or ev_cfg.get("accent") or accent
        secondary = spec.get("secondary_override") or ev_cfg.get("secondary") or secondary
        glow_tl, glow_br = "rgba(255,107,0,0.45)", "rgba(54,166,17,0.45)"

    def font_face(fam: str, fname: str, weight: int = 400) -> str:
        u = uri(f"assets/fonts/{fname}")
        return f"@font-face {{ font-family: '{fam}'; src: url('{u}') format('truetype'); font-weight: {weight}; }}" if u else ""

    fonts_css = "\n".join([
        font_face("Bebas Neue", "BebasNeue-Regular.ttf", 400),
        font_face("Permanent Marker", "PermanentMarker-Regular.ttf", 400),
        font_face("Contrail One", "ContrailOne-Regular.ttf", 400),
        font_face("Barlow", "Barlow-Regular.ttf", 400),
        font_face("Barlow", "Barlow-Bold.ttf", 700),
    ])

    wm = profile["watermarks"]
    wm_tags = []
    if wm["position"] == "left":
        u = uri(wm["dark"])
        if u:
            wm_tags.append(f'<img class="wm-l" src="{u}"/>')
    elif wm["position"] == "right":
        u = uri(wm["dark"])
        if u:
            wm_tags.append(f'<img class="wm-r" src="{u}"/>')
    elif wm["position"] == "dual":
        ul, ur = uri(wm["dark"]), uri(wm["dark_right"])
        if ul:
            wm_tags.append(f'<img class="wm-l" src="{ul}"/>')
        if ur:
            wm_tags.append(f'<img class="wm-r" src="{ur}"/>')

    badges_html = ""
    badges = profile["logos"].get("secondary_badges", [])
    if badges:
        cu = uri("assets/logos/cross-x-light.png")
        parts = []
        for idx, b in enumerate(badges):
            bu = uri(b)
            if bu:
                parts.append(f'<img class="b-mini" src="{bu}"/>')
            if idx < len(badges) - 1 and cu:
                parts.append(f'<img class="x-mini" src="{cu}"/>')
        badges_html = f'<div class="b-row">{"".join(parts)}</div>'

    lockup = f'<div class="lockup"><img class="logo-main" src="{uri(profile["logos"]["dark_primary"])}"/>{badges_html}</div>'

    # Body builder for browser mode
    if template == "game-day":
        away = bool(spec.get("away", False))
        vcolor = tokens["semantic_colors"]["away"] if away else accent
        matches = spec.get("matches", []) or ([{"time": spec.get("time", "20h30"), "team": spec.get("team", "SM1"), "opponent": spec["opponent"]}] if spec.get("opponent") else [])
        cards = "".join(f'''<div class="card" style="border-left:8px solid {vcolor};">
          <div class="disp" style="font-size:56px;">{esc(m.get("time",""))}</div>
          <div style="font-weight:700;font-size:22px;color:{accent};text-transform:uppercase;">{esc(m.get("team",""))}</div>
          <div style="display:flex;align-items:center;gap:14px;"><span class="vs">VS</span><span style="font-weight:700;font-size:28px;">{esc(m.get("opponent",""))}</span></div>
        </div>''' for m in matches[:3])
        buv = f'<div class="buv"><img src="{uri("assets/icons/icon-buvette.png")}"/><span>BAR ET RESTAURATION SUR PLACE</span></div>' if spec.get("buvette", not away) else ""
        content = f'''
        <div class="top">{lockup}<div style="text-align:right;"><div class="disp" style="font-size:{112 if is_story else 98}px;">GAME</div><div class="disp" style="font-size:{112 if is_story else 98}px;color:{accent};">DAY</div></div></div>
        <div style="text-align:center;"><div class="brush" style="font-size:50px;">{esc(spec.get("date","SAMEDI 25/01"))}</div>
          {"" if away else '<div class="disp" style="font-size:30px;color:#D1D5DB;margin-top:6px;">GYMNASE</div>'}
          <div class="brush" style="font-size:42px;color:{vcolor};">{esc(spec.get("venue_label", "MATCH À L'EXTÉRIEUR" if away else " ".join(profile["venues"][:1])))}</div></div>
        <div style="display:flex;flex-direction:column;gap:16px;">{cards}</div>
        <div class="foot"><div class="bonus" style="font-size:32px;">{esc(spec.get("bonus_message",""))}</div>{buv}</div>'''
    else:
        # Delegate other templates to Pillow or build simple fallback — for perfect parity, call Pillow on non-game-day if needed,
        # OR let's return empty to signal fallback to Pillow so all 7 templates render identically & reliably!
        return ""

    return f"""<!DOCTYPE html><html lang="fr"><head><meta charset="utf-8"/><style>
{fonts_css}
*{{box-sizing:border-box;margin:0;padding:0;}}
html,body{{width:{width}px;height:{height}px;overflow:hidden;background:#000;color:#fff;font-family:'Barlow',sans-serif;}}
.c{{position:relative;width:{width}px;height:{height}px;display:flex;flex-direction:column;justify-content:space-between;padding:{pad_top}px {pad_x}px {pad_bottom}px {pad_x}px;overflow:hidden;}}
.gtl{{position:absolute;top:-180px;left:-180px;width:780px;height:780px;background:radial-gradient(circle,{glow_tl} 0%,rgba(0,0,0,0) 68%);}}
.gbr{{position:absolute;bottom:-180px;right:-180px;width:820px;height:820px;background:radial-gradient(circle,{glow_br} 0%,rgba(0,0,0,0) 68%);}}
.wm-l{{position:absolute;left:-80px;bottom:80px;height:{int(height*0.72)}px;opacity:.75;}}
.wm-r{{position:absolute;right:-70px;bottom:40px;height:{int(height*0.76)}px;opacity:.75;}}
.layer{{position:relative;z-index:5;display:flex;flex-direction:column;justify-content:space-between;height:100%;}}
.top{{display:flex;justify-content:space-between;align-items:flex-start;}}
.lockup{{display:flex;flex-direction:column;gap:10px;}}
.logo-main{{height:{92 if is_story else 84}px;width:auto;object-fit:contain;object-position:left;}}
.b-row{{display:flex;align-items:center;gap:10px;}}
.b-mini{{height:40px;width:auto;}}
.x-mini{{height:18px;width:18px;}}
.disp{{font-family:'Bebas Neue',sans-serif;line-height:.88;letter-spacing:2px;text-transform:uppercase;}}
.brush{{font-family:'Permanent Marker',cursive;line-height:1.08;text-transform:uppercase;}}
.bonus{{font-family:'Contrail One',sans-serif;}}
.card{{background:rgba(17,24,39,.75);border:1px solid rgba(255,255,255,.14);border-radius:18px;padding:22px 28px;display:flex;flex-direction:column;gap:6px;}}
.vs{{font-family:'Bebas Neue',sans-serif;font-size:28px;padding:2px 12px;border-radius:8px;background:rgba(255,255,255,.12);border:1px solid rgba(255,255,255,.35);}}
.foot{{display:flex;flex-direction:column;align-items:center;gap:10px;text-align:center;}}
.buv{{display:inline-flex;align-items:center;gap:12px;padding:10px 24px;border-radius:999px;background:rgba(255,255,255,.07);border:1px solid rgba(254,195,6,.45);font-weight:700;font-size:18px;letter-spacing:2px;color:#FDE68A;}}
.buv img{{height:32px;width:32px;}}
</style></head><body><div class="c"><div class="gtl"></div><div class="gbr"></div>{"".join(wm_tags)}<div class="layer">{content}</div></div></body></html>"""


def render_instagram(spec: dict[str, Any], fmt: str, output_path: Path, engine: str = "auto") -> Path:
    tokens = load_tokens()
    identity_id = spec.get("identity", "alliance")
    if identity_id not in tokens["identities"]:
        raise ValueError(f"Identité inconnue: {identity_id}")
    profile = tokens["identities"][identity_id]
    is_story = (fmt == "story")
    width, height = (1080, 1920) if is_story else (1080, 1350)

    used_browser = False
    if engine in ("auto", "browser"):
        browser = find_browser()
        html_str = build_html_for_browser(spec, profile, tokens, width, height, is_story) if browser else ""
        if browser and html_str:
            try:
                output_path.parent.mkdir(parents=True, exist_ok=True)
                with tempfile.TemporaryDirectory() as td:
                    hp = Path(td) / "card.html"
                    rp = Path(td) / "raw.png"
                    hp.write_text(html_str, encoding="utf-8")
                    res = subprocess.run([
                        str(browser), "--headless=new", "--disable-gpu", "--hide-scrollbars",
                        "--allow-file-access-from-files", "--force-device-scale-factor=1",
                        f"--window-size={width},{height}", f"--screenshot={rp}", hp.resolve().as_uri()
                    ], capture_output=True, text=True, timeout=45)
                    if res.returncode == 0 and rp.exists():
                        with Image.open(rp) as im:
                            if im.size != (width, height):
                                im = im.crop((0, 0, min(im.width, width), min(im.height, height)))
                                if im.size != (width, height):
                                    im = im.resize((width, height), Image.Resampling.LANCZOS)
                            im.save(output_path, format="PNG")
                        used_browser = True
            except Exception:
                if engine == "browser":
                    raise

    if not used_browser:
        render_instagram_pillow(spec, profile, tokens, width, height, is_story, output_path)

    return output_path


def main():
    parser = argparse.ArgumentParser(description="Générateur Instagram universel (Post 1080x1350 & Story 1080x1920)")
    parser.add_argument("--format", choices=["post", "story"], default="post")
    parser.add_argument("--identity", choices=["chapelaine", "porterie", "alliance", "alliance-chapelaine", "alliance-porterie", "alliance-gesvres"])
    parser.add_argument("--engine", choices=["auto", "pillow", "browser"], default="auto")
    parser.add_argument("--input", type=Path, required=True, help="Fichier JSON de spécification")
    parser.add_argument("--output", type=Path, help="Chemin PNG de sortie")
    args = parser.parse_args()

    spec = json.loads(args.input.read_text(encoding="utf-8"))
    if args.identity:
        spec["identity"] = args.identity
    out = args.output or (Path.cwd() / "output" / f"{args.format}-{spec.get('identity', 'alliance')}-{spec.get('template', 'card')}.png")
    render_instagram(spec, args.format, out, engine=args.engine)
    print(f"Generated ({args.engine}): {out}")


if __name__ == "__main__":
    main()
