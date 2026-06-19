#!/usr/bin/env python3
"""
create_template.py — Run once to generate templates/corporate_template.pptx.

Injects the Claude clay/cream brand colors into the slide master theme XML and
saves a baseline template that deck_builder.py loads for every deck.
"""

import os
from lxml import etree
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor

# ── Brand Palette (Claude clay/cream) ────────────────────────────────────────────
CLAY  = "D97757"   # primary accent
INK   = "1F1B16"   # dark warm ink — title/section backgrounds, table headers
SAGE  = "5E8C61"   # muted green — positive accents
SAND  = "DDB892"   # warm sand — subtitles, tertiary accent
WHITE = "FFFFFF"
CREAM = "F0E9DC"   # warm cream — secondary light backgrounds
TAUPE = "8C8175"   # warm gray — neutral
BODY  = "2A2520"   # near-black warm — body text

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"


def _set_srgb(parent_el, hex_val: str):
    """Replace child color nodes with a single srgbClr element."""
    for child in list(parent_el):
        parent_el.remove(child)
    srgb = etree.SubElement(parent_el, f"{{{A_NS}}}srgbClr")
    srgb.set("val", hex_val)


def patch_theme_colors(prs: Presentation):
    """
    Inject the Claude clay/cream brand colors into the theme part's <a:clrScheme>.

    In python-pptx 1.0.x the theme lives in a separate Part, accessed via
    the slide master's relationship. We parse the raw XML blob, patch the
    color nodes, and write the bytes back via theme_part._blob.
    """
    # Locate the theme part via slide master relationships
    theme_part = None
    for rel in prs.slide_master.part.rels.values():
        if "theme" in rel.reltype.lower():
            theme_part = rel.target_part
            break

    if theme_part is None:
        print("Warning: theme part not found — colors not patched")
        return

    tree = etree.fromstring(theme_part.blob)
    clr_scheme = tree.find(f".//{{{A_NS}}}clrScheme")
    if clr_scheme is None:
        print("Warning: no clrScheme element found in theme part")
        return

    color_map = {
        "dk1":     INK,      # Dark text / title backgrounds
        "lt1":     WHITE,    # Light backgrounds
        "dk2":     BODY,     # Secondary dark text
        "lt2":     CREAM,    # Secondary light backgrounds
        "accent1": CLAY,     # Primary accent (charts series 1)
        "accent2": SAGE,     # Secondary accent (charts series 2)
        "accent3": SAND,     # Tertiary accent (charts series 3)
        "accent4": TAUPE,    # Neutral
        "accent5": CLAY,     # Repeat clay
        "accent6": SAGE,     # Repeat sage
        "hlink":   CLAY,     # Hyperlinks
        "folHlink": SAND,    # Followed hyperlinks
    }

    for tag, hex_val in color_map.items():
        el = clr_scheme.find(f"{{{A_NS}}}{tag}")
        if el is not None:
            _set_srgb(el, hex_val)

    # Write patched XML back to the part
    theme_part._blob = etree.tostring(
        tree, xml_declaration=True, encoding="UTF-8", standalone=True
    )


def patch_theme_fonts(prs: Presentation):
    """Set default heading and body fonts to Segoe UI in the theme part."""
    theme_part = None
    for rel in prs.slide_master.part.rels.values():
        if "theme" in rel.reltype.lower():
            theme_part = rel.target_part
            break

    if theme_part is None:
        return

    tree = etree.fromstring(theme_part.blob)
    font_scheme = tree.find(f".//{{{A_NS}}}fontScheme")
    if font_scheme is None:
        return

    for font_el in font_scheme.iter(f"{{{A_NS}}}latin"):
        font_el.set("typeface", "Segoe UI")

    theme_part._blob = etree.tostring(
        tree, xml_declaration=True, encoding="UTF-8", standalone=True
    )


def create_template(output_path: str):
    prs = Presentation()
    prs.slide_width  = Inches(13.33)
    prs.slide_height = Inches(7.5)

    patch_theme_colors(prs)
    patch_theme_fonts(prs)

    # Remove the default blank slide that comes with new Presentation()
    # (python-pptx starts with 0 slides by default — nothing to remove)

    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    prs.save(output_path)
    print(f"Template created: {output_path}")


if __name__ == "__main__":
    script_dir = os.path.dirname(os.path.abspath(__file__))
    out = os.path.join(script_dir, "templates", "corporate_template.pptx")
    create_template(out)
