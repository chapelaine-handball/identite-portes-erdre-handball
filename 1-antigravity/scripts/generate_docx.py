"""
Générateur universel et multi-OS de documents Word (.docx)
Charte Graphique : La Chapelaine Handball · Porterie Handball (PHB) · Alliance Portes de l'Erdre (incl. HBC Gesvres)

Compatible :
- Dossier structuré (identite-portes-erdre/) OU fichiers à plat (/mnt/data sous Claude, Mistral, Gemini).
- Windows, macOS et Linux.
- Mode clair prioritaire (#FFFFFF) + polices 100% natives Office (Aptos Display & Aptos).
"""

from __future__ import annotations

import argparse
import base64
import json
import tempfile
from pathlib import Path
from typing import Any

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor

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


def hex_to_rgb(hex_color: str) -> RGBColor:
    h = hex_color.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def set_run_font(run, font_name: str, size_pt: float | None = None, bold: bool | None = None,
                 italic: bool | None = None, color_hex: str | None = None) -> None:
    run.font.name = font_name
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rFonts.set(qn(attr), font_name)
    if size_pt is not None:
        run.font.size = Pt(size_pt)
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic
    if color_hex is not None:
        run.font.color.rgb = hex_to_rgb(color_hex)


def set_style_font(style, font_name: str, size_pt: float, bold: bool = False,
                   color_hex: str = "#1F2937") -> None:
    style.font.name = font_name
    style.font.size = Pt(size_pt)
    style.font.bold = bold
    style.font.color.rgb = hex_to_rgb(color_hex)
    rPr = style._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rFonts.set(qn(attr), font_name)


def set_paragraph_bottom_border(paragraph, color_hex: str, size_eighths: int = 12) -> None:
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'  <w:bottom w:val="single" w:sz="{size_eighths}" w:space="4" w:color="{color_hex.lstrip("#")}"/>'
        f'</w:pBdr>'
    )
    pPr.append(pBdr)


def set_cell_shading(cell, fill_hex: str) -> None:
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex.lstrip("#")}"/>')
    cell._tc.get_or_add_tcPr().append(shd)


def set_cell_margins(cell, top=100, bottom=100, left=140, right=140) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = parse_xml(
        f'<w:tcMar {nsdecls("w")}>'
        f'  <w:top w:w="{top}" w:type="dxa"/>'
        f'  <w:bottom w:w="{bottom}" w:type="dxa"/>'
        f'  <w:left w:w="{left}" w:type="dxa"/>'
        f'  <w:right w:w="{right}" w:type="dxa"/>'
        f'</w:tcMar>'
    )
    tcPr.append(tcMar)


def set_table_borders(table, border_hex: str = "E5E7EB", outer: bool = False) -> None:
    tblPr = table._tbl.tblPr
    top_bottom = f'<w:top w:val="single" w:sz="4" w:space="0" w:color="{border_hex}"/>' if outer else '<w:top w:val="none"/>'
    sides = f'<w:left w:val="single" w:sz="4" w:space="0" w:color="{border_hex}"/><w:right w:val="single" w:sz="4" w:space="0" w:color="{border_hex}"/>' if outer else '<w:left w:val="none"/><w:right w:val="none"/>'
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  {top_bottom}'
        f'  <w:bottom w:val="single" w:sz="6" w:space="0" w:color="{border_hex}"/>'
        f'  {sides}'
        f'  <w:insideH w:val="single" w:sz="4" w:space="0" w:color="{border_hex}"/>'
        f'  <w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def remove_table_borders(table) -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  <w:top w:val="none"/><w:bottom w:val="none"/>'
        f'  <w:left w:val="none"/><w:right w:val="none"/>'
        f'  <w:insideH w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def add_field(paragraph, field_name: str, font_name: str = "Aptos", size_pt: float = 8.5, color_hex: str = "#5E5E5E") -> None:
    run_begin = paragraph.add_run()
    set_run_font(run_begin, font_name, size_pt=size_pt, color_hex=color_hex)
    run_begin._r.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="begin"/>'))

    run_instr = paragraph.add_run()
    set_run_font(run_instr, font_name, size_pt=size_pt, color_hex=color_hex)
    run_instr._r.append(parse_xml(f'<w:instrText {nsdecls("w")} xml:space="preserve"> {field_name} </w:instrText>'))

    run_sep = paragraph.add_run()
    set_run_font(run_sep, font_name, size_pt=size_pt, color_hex=color_hex)
    run_sep._r.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="separate"/>'))

    run_val = paragraph.add_run("1")
    set_run_font(run_val, font_name, size_pt=size_pt, color_hex=color_hex)

    run_end = paragraph.add_run()
    set_run_font(run_end, font_name, size_pt=size_pt, color_hex=color_hex)
    run_end._r.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="end"/>'))


def configure_styles(doc: Document, profile: dict[str, Any], fonts: dict[str, str]) -> None:
    display_font = fonts["display"]
    body_font = fonts["body"]
    primary = profile["primary"]

    set_style_font(doc.styles["Normal"], body_font, 10.5, bold=False, color_hex="#1F2937")
    doc.styles["Normal"].paragraph_format.line_spacing = 1.15
    doc.styles["Normal"].paragraph_format.space_after = Pt(6)

    set_style_font(doc.styles["Title"], display_font, 26, bold=True, color_hex="#111827")
    doc.styles["Title"].paragraph_format.space_before = Pt(4)
    doc.styles["Title"].paragraph_format.space_after = Pt(4)

    set_style_font(doc.styles["Subtitle"], display_font, 13, bold=False, color_hex=primary)
    doc.styles["Subtitle"].paragraph_format.space_after = Pt(14)

    set_style_font(doc.styles["Heading 1"], display_font, 17, bold=True, color_hex=primary)
    doc.styles["Heading 1"].paragraph_format.space_before = Pt(14)
    doc.styles["Heading 1"].paragraph_format.space_after = Pt(6)
    doc.styles["Heading 1"].paragraph_format.keep_with_next = True

    set_style_font(doc.styles["Heading 2"], display_font, 13, bold=True, color_hex="#111827")
    doc.styles["Heading 2"].paragraph_format.space_before = Pt(10)
    doc.styles["Heading 2"].paragraph_format.space_after = Pt(4)
    doc.styles["Heading 2"].paragraph_format.keep_with_next = True

    set_style_font(doc.styles["Heading 3"], body_font, 11, bold=True, color_hex="#374151")
    doc.styles["Heading 3"].paragraph_format.space_before = Pt(8)
    doc.styles["Heading 3"].paragraph_format.space_after = Pt(3)
    doc.styles["Heading 3"].paragraph_format.keep_with_next = True


def build_header_footer(doc: Document, profile: dict[str, Any], fonts: dict[str, str],
                        doc_category: str = "DOCUMENT OFFICIEL") -> None:
    section = doc.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(2.0)
    section.bottom_margin = Cm(2.0)
    section.left_margin = Cm(2.0)
    section.right_margin = Cm(2.0)
    section.header_distance = Cm(0.9)
    section.footer_distance = Cm(0.9)

    display_font = fonts["display"]
    body_font = fonts["body"]

    header = section.header
    hp0 = header.paragraphs[0]
    hp0.paragraph_format.space_after = Pt(0)

    htbl = header.add_table(rows=1, cols=2, width=Cm(17.0))
    htbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(htbl)

    c_left, c_right = htbl.rows[0].cells[0], htbl.rows[0].cells[1]
    c_left.width = Cm(10.5)
    c_right.width = Cm(6.5)
    c_left.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    c_right.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    p_logo = c_left.paragraphs[0]
    p_logo.paragraph_format.space_after = Pt(2)
    primary_logo = resolve_file(profile["logos"]["light_primary"])
    if primary_logo:
        p_logo.add_run().add_picture(str(primary_logo), height=Cm(1.05))
    for badge_rel in profile["logos"].get("secondary_badges", []):
        badge_path = resolve_file(badge_rel)
        if badge_path:
            sep = p_logo.add_run("   ")
            set_run_font(sep, body_font, size_pt=9)
            p_logo.add_run().add_picture(str(badge_path), height=Cm(0.75))

    p_meta = c_right.paragraphs[0]
    p_meta.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_meta.paragraph_format.space_after = Pt(2)
    r_cat = p_meta.add_run(doc_category.upper() + "\n")
    set_run_font(r_cat, display_font, size_pt=9.5, bold=True, color_hex=profile["primary"])
    r_ent = p_meta.add_run(profile["name"])
    set_run_font(r_ent, body_font, size_pt=8.5, color_hex="#5E5E5E")

    border_hex = profile["primary"]
    htbl._tbl.tblPr.append(parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  <w:bottom w:val="single" w:sz="16" w:space="0" w:color="{border_hex.lstrip("#")}"/>'
        f'</w:tblBorders>'
    ))

    footer = section.footer
    fp = footer.paragraphs[0]
    fp.paragraph_format.space_before = Pt(4)
    fp._p.get_or_add_pPr().append(parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'  <w:top w:val="single" w:sz="6" w:space="4" w:color="{border_hex.lstrip("#")}"/>'
        f'</w:pBdr>'
    ))
    r_foot = fp.add_run(profile["footer_line"] + "    |    Page ")
    set_run_font(r_foot, body_font, size_pt=8.5, color_hex="#5E5E5E")
    add_field(fp, "PAGE", font_name=body_font, size_pt=8.5, color_hex="#5E5E5E")
    r_of = fp.add_run(" / ")
    set_run_font(r_of, body_font, size_pt=8.5, color_hex="#5E5E5E")
    add_field(fp, "NUMPAGES", font_name=body_font, size_pt=8.5, color_hex="#5E5E5E")


def add_callout_box(doc: Document, title: str, text: str, profile: dict[str, Any], fonts: dict[str, str]) -> None:
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = tbl.rows[0].cells[0]
    cell.width = Cm(17.0)
    set_cell_shading(cell, profile["light_tint"])
    set_cell_margins(cell, top=140, bottom=140, left=200, right=180)
    accent = profile["primary"].lstrip("#")
    tbl._tbl.tblPr.append(parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  <w:top w:val="none"/><w:bottom w:val="none"/><w:right w:val="none"/>'
        f'  <w:left w:val="single" w:sz="24" w:space="0" w:color="{accent}"/>'
        f'</w:tblBorders>'
    ))
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(2)
    r_t = p.add_run(title + "\n")
    set_run_font(r_t, fonts["display"], size_pt=11.5, bold=True, color_hex=profile["primary"])
    r_b = p.add_run(text)
    set_run_font(r_b, fonts["body"], size_pt=10, color_hex="#1F2937")
    doc.add_paragraph().paragraph_format.space_after = Pt(4)


def add_branded_table(doc: Document, headers: list[str], rows: list[list[str]],
                      profile: dict[str, Any], fonts: dict[str, str]) -> None:
    tbl = doc.add_table(rows=len(rows) + 1, cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl, border_hex="D1D5DB", outer=False)

    for idx, text in enumerate(headers):
        cell = tbl.rows[0].cells[idx]
        set_cell_shading(cell, profile["table_header_bg"])
        set_cell_margins(cell, top=110, bottom=110, left=130, right=130)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(text)
        set_run_font(r, fonts["body"], size_pt=10, bold=True, color_hex=profile["table_header_fg"])

    for r_idx, row_data in enumerate(rows):
        bg = "F9FAFB" if r_idx % 2 == 1 else "FFFFFF"
        for c_idx, val in enumerate(row_data):
            cell = tbl.rows[r_idx + 1].cells[c_idx]
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=90, bottom=90, left=130, right=130)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val))
            set_run_font(r, fonts["body"], size_pt=9.5, bold=(c_idx == 0), color_hex="#1F2937")
    doc.add_paragraph().paragraph_format.space_after = Pt(4)


def add_bullet(doc: Document, text: str, profile: dict[str, Any], fonts: dict[str, str]) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Cm(0.6)
    p.paragraph_format.first_line_indent = Cm(-0.35)
    p.paragraph_format.space_after = Pt(3)
    r_dot = p.add_run("▸  ")
    set_run_font(r_dot, fonts["body"], size_pt=10, bold=True, color_hex=profile["primary"])
    r_txt = p.add_run(text)
    set_run_font(r_txt, fonts["body"], size_pt=10.5, color_hex="#1F2937")


def render_docx(spec: dict[str, Any], output_path: Path) -> Path:
    tokens = load_tokens()
    identity_id = spec.get("identity", "alliance")
    if identity_id not in tokens["identities"]:
        raise ValueError(f"Identité inconnue: {identity_id}")

    profile = tokens["identities"][identity_id]
    fonts = tokens["typography"]["office"]

    doc = Document()
    configure_styles(doc, profile, fonts)
    build_header_footer(doc, profile, fonts, doc_category=spec.get("category", "DOCUMENT OFFICIEL"))

    p_title = doc.add_paragraph(style="Title")
    set_run_font(p_title.add_run(spec.get("title", "Document Officiel")),
                 fonts["display"], size_pt=25, bold=True, color_hex="#111827")

    if spec.get("subtitle"):
        p_sub = doc.add_paragraph(style="Subtitle")
        set_run_font(p_sub.add_run(spec["subtitle"]),
                     fonts["display"], size_pt=13, bold=False, color_hex=profile["primary"])
        set_paragraph_bottom_border(p_sub, profile["primary"], size_eighths=8)

    for block in spec.get("blocks", []):
        btype = block.get("type")
        if btype == "heading1":
            p = doc.add_paragraph(style="Heading 1")
            set_run_font(p.add_run(block["text"]), fonts["display"], size_pt=16.5, bold=True, color_hex=profile["primary"])
            set_paragraph_bottom_border(p, profile["primary"], size_eighths=6)
        elif btype == "heading2":
            p = doc.add_paragraph(style="Heading 2")
            set_run_font(p.add_run("▌ "), fonts["display"], size_pt=12.5, bold=True, color_hex=profile["primary"])
            set_run_font(p.add_run(block["text"]), fonts["display"], size_pt=13, bold=True, color_hex="#111827")
        elif btype == "heading3":
            p = doc.add_paragraph(style="Heading 3")
            set_run_font(p.add_run(block["text"]), fonts["body"], size_pt=11, bold=True, color_hex="#374151")
        elif btype == "paragraph":
            p = doc.add_paragraph(style="Normal")
            set_run_font(p.add_run(block["text"]), fonts["body"], size_pt=10.5, color_hex="#1F2937")
        elif btype == "bullets":
            for item in block.get("items", []):
                add_bullet(doc, item, profile, fonts)
        elif btype == "callout":
            add_callout_box(doc, block.get("title", "Information"), block.get("text", ""), profile, fonts)
        elif btype == "table":
            add_branded_table(doc, block.get("headers", []), block.get("rows", []), profile, fonts)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_path))
    return output_path


def main():
    parser = argparse.ArgumentParser(description="Générateur Word (.docx) universel Portes de l'Erdre Handball")
    parser.add_argument("--identity", default="alliance",
                        choices=["chapelaine", "porterie", "alliance", "alliance-chapelaine", "alliance-porterie", "alliance-gesvres"])
    parser.add_argument("--input", type=Path, help="Fichier JSON de spécification du document")
    parser.add_argument("--output", type=Path, help="Chemin du fichier .docx de sortie")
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
            "category": "DOCUMENT OFFICIEL",
            "title": f"Document Officiel — {p['short_name']}",
            "subtitle": p["name"],
            "blocks": [
                {"type": "heading1", "text": "1. Présentation"},
                {"type": "paragraph", "text": f"Document généré selon la charte graphique de {p['name']}."},
            ],
        }

    out = args.output or (Path.cwd() / "output" / f"document-{spec['identity']}.docx")
    render_docx(spec, out)
    print("Generated:", out)


if __name__ == "__main__":
    main()
