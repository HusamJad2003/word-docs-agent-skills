"""Extract Brand DNA & WCAG AA-verified Microsoft Word style tokens from a logo image.

Uses Pillow (required for extraction) and NumPy when available, with a pure-Pillow
fallback if NumPy is not installed. Outputs both ``brand_dna.json`` (full forensic
profile + WCAG checks + geometry heuristics) and ``style_tokens.json`` (flat token
map consumed directly by ``templates/word_rtl_report.py --brand-json``).

Usage:
    python scripts/docx_toolkit/brand_dna.py logo.png [--name "Brand"]
        [--out-dna brand_dna.json] [--out-styles style_tokens.json]
"""

from __future__ import annotations

import argparse
import colorsys
import json
import math
from pathlib import Path
from typing import Sequence

from PIL import Image, ImageFilter

try:
    import numpy as np  # type: ignore

    HAS_NUMPY = True
except ImportError:  # pragma: no cover - exercised when numpy is absent
    HAS_NUMPY = False


RGB = tuple[int, int, int]


def _rgb_to_hex(rgb: RGB) -> str:
    r, g, b = (max(0, min(255, int(round(c)))) for c in rgb)
    return f"{r:02X}{g:02X}{b:02X}"


def _hex_to_rgb(hex_color: str) -> RGB:
    cleaned = hex_color.strip().lstrip("#")
    if len(cleaned) != 6:
        raise ValueError(f"Expected 6-digit hex color, got {hex_color!r}")
    return (int(cleaned[0:2], 16), int(cleaned[2:4], 16), int(cleaned[4:6], 16))


def _srgb_channel_linear(c: int) -> float:
    x = c / 255.0
    return x / 12.92 if x <= 0.04045 else ((x + 0.055) / 1.055) ** 2.4


def relative_luminance(rgb: RGB) -> float:
    r, g, b = rgb
    return (
        0.2126 * _srgb_channel_linear(r)
        + 0.7152 * _srgb_channel_linear(g)
        + 0.0722 * _srgb_channel_linear(b)
    )


def contrast_ratio(fg: RGB | str, bg: RGB | str) -> float:
    fg_rgb = _hex_to_rgb(fg) if isinstance(fg, str) else fg
    bg_rgb = _hex_to_rgb(bg) if isinstance(bg, str) else bg
    l1 = relative_luminance(fg_rgb)
    l2 = relative_luminance(bg_rgb)
    bright, dark = (l1, l2) if l1 >= l2 else (l2, l1)
    return round((bright + 0.05) / (dark + 0.05), 2)


def _blend(base: RGB, overlay: RGB, alpha: float) -> RGB:
    return (
        int(round(base[0] * (1.0 - alpha) + overlay[0] * alpha)),
        int(round(base[1] * (1.0 - alpha) + overlay[1] * alpha)),
        int(round(base[2] * (1.0 - alpha) + overlay[2] * alpha)),
    )


def _color_distance(c1: RGB, c2: RGB) -> float:
    return math.sqrt((c1[0] - c2[0]) ** 2 + (c1[1] - c2[1]) ** 2 + (c1[2] - c2[2]) ** 2)


def _ensure_contrast_on_light(color: RGB, bg: RGB, min_ratio: float = 4.5) -> RGB:
    """Darken a foreground color along its hue until contrast >= min_ratio on bg."""
    cur = color
    for _ in range(40):
        if contrast_ratio(cur, bg) >= min_ratio:
            return cur
        h, l, s = colorsys.rgb_to_hls(cur[0] / 255.0, cur[1] / 255.0, cur[2] / 255.0)
        l = max(0.05, l - 0.03)
        r, g, b = colorsys.hls_to_rgb(h, l, s)
        cur = (int(round(r * 255)), int(round(g * 255)), int(round(b * 255)))
    return cur


def _pick_header_text_and_bg(primary: RGB) -> tuple[RGB, RGB]:
    """Ensure table/banner header background and text achieve WCAG AA >= 4.5:1."""
    white = (255, 255, 255)
    dark_ink = (15, 23, 42)
    c_white = contrast_ratio(white, primary)
    c_dark = contrast_ratio(dark_ink, primary)
    if c_white >= 4.5:
        return primary, white
    if c_dark >= 4.5:
        return primary, dark_ink
    # Mid-luminance primary: darken slightly so crisp white text passes >= 4.5:1
    darkened = _ensure_contrast_on_light(primary, white, min_ratio=4.8)
    return darkened, white


def _shift_hue(rgb: RGB, degrees: float, sat_scale: float = 0.85, light_override: float | None = None) -> RGB:
    h, l, s = colorsys.rgb_to_hls(rgb[0] / 255.0, rgb[1] / 255.0, rgb[2] / 255.0)
    h = (h + degrees / 360.0) % 1.0
    s = max(0.12, min(0.85, s * sat_scale))
    l = l if light_override is None else max(0.12, min(0.85, light_override))
    r, g, b = colorsys.hls_to_rgb(h, l, s)
    return (int(round(r * 255)), int(round(g * 255)), int(round(b * 255)))


def _cluster_colors_numpy(pixels: list[RGB], k: int = 6) -> list[tuple[RGB, int]]:
    arr = np.asarray(pixels, dtype=np.float32)
    if len(arr) == 0:
        return []
    # Quantize into 16-step RGB buckets for deterministic fast extraction
    buckets = (arr // 16).astype(np.int32)
    codes = buckets[:, 0] * 256 + buckets[:, 1] * 16 + buckets[:, 2]
    uniq, counts = np.unique(codes, return_counts=True)
    order = np.argsort(-counts)
    results: list[tuple[RGB, int]] = []
    for idx in order[: k * 8]:
        code = int(uniq[idx])
        mask = codes == code
        mean_rgb = arr[mask].mean(axis=0)
        rgb: RGB = (int(round(mean_rgb[0])), int(round(mean_rgb[1])), int(round(mean_rgb[2])))
        if all(_color_distance(rgb, existing[0]) >= 34.0 for existing in results):
            results.append((rgb, int(counts[idx])))
        if len(results) >= k:
            break
    return results


def _cluster_colors_pillow(pixels: list[RGB], k: int = 6) -> list[tuple[RGB, int]]:
    bucket_sums: dict[tuple[int, int, int], list[int]] = {}
    for r, g, b in pixels:
        key = (r // 16, g // 16, b // 16)
        entry = bucket_sums.get(key)
        if entry is None:
            bucket_sums[key] = [r, g, b, 1]
        else:
            entry[0] += r
            entry[1] += g
            entry[2] += b
            entry[3] += 1
    ranked = sorted(bucket_sums.values(), key=lambda e: -e[3])
    results: list[tuple[RGB, int]] = []
    for sr, sg, sb, count in ranked[: k * 8]:
        rgb: RGB = (int(round(sr / count)), int(round(sg / count)), int(round(sb / count)))
        if all(_color_distance(rgb, existing[0]) >= 34.0 for existing in results):
            results.append((rgb, count))
        if len(results) >= k:
            break
    return results


def _estimate_geometry(img_rgba: Image.Image) -> dict:
    """Heuristic logo geometry classifier (always recommends vision verification)."""
    alpha = img_rgba.split()[-1]
    gray = img_rgba.convert("L")
    edges = gray.filter(ImageFilter.FIND_EDGES)
    w, h = edges.size
    edge_px = list(edges.getdata())
    alpha_px = list(alpha.getdata())
    threshold = 35
    total_edge = sum(1 for e, a in zip(edge_px, alpha_px) if a >= 128 and e > threshold)

    if total_edge == 0:
        style = "balanced_corporate"
        radius_pt = 4
        border_pt = 0.75
    else:
        # Compare gradient energy in corners vs bounding box
        bbox = alpha.getbbox() or (0, 0, w, h)
        bx0, by0, bx1, by1 = bbox
        bw = max(1, bx1 - bx0)
        bh = max(1, by1 - by0)
        crop_a = alpha.crop(bbox)
        corner_size = max(2, int(min(bw, bh) * 0.14))
        corners = [
            crop_a.crop((0, 0, corner_size, corner_size)),
            crop_a.crop((bw - corner_size, 0, bw, corner_size)),
            crop_a.crop((0, bh - corner_size, corner_size, bh)),
            crop_a.crop((bw - corner_size, bh - corner_size, bw, bh)),
        ]
        filled = 0
        possible = 0
        for c_img in corners:
            data = list(c_img.getdata())
            possible += len(data)
            filled += sum(1 for v in data if v >= 128)
        corner_fill = (filled / possible) if possible else 0.5
        if corner_fill >= 0.72:
            style = "sharp_architectural"
            radius_pt = 0
            border_pt = 1.0
        elif corner_fill <= 0.28:
            style = "organic_rounded"
            radius_pt = 8
            border_pt = 0.75
        else:
            style = "balanced_corporate"
            radius_pt = 4
            border_pt = 0.75

    return {
        "geometry_style": style,
        "recommended_corner_radius_pt": radius_pt,
        "recommended_rule_pt": border_pt,
        "vision_inspection_required": True,
    }


def extract_brand_dna(logo_path: Path, brand_name: str = "") -> tuple[dict, dict]:
    if not logo_path.is_file():
        raise FileNotFoundError(f"Logo file not found: {logo_path}")

    with Image.open(logo_path) as raw_img:
        orig_w, orig_h = raw_img.size
        rgba_orig = raw_img.convert("RGBA")
        alpha_orig = rgba_orig.split()[-1]
        has_transparency = min(alpha_orig.getdata()) < 250

        thumb = rgba_orig.copy()
        thumb.thumbnail((256, 256))
        px_data = list(thumb.getdata())

    opaque_pixels: list[RGB] = []
    chroma_pixels: list[RGB] = []
    for r, g, b, a in px_data:
        if a < 128:
            continue
        rgb = (r, g, b)
        opaque_pixels.append(rgb)
        lum = relative_luminance(rgb)
        _, s, v = colorsys.rgb_to_hsv(r / 255.0, g / 255.0, b / 255.0)
        if s >= 0.14 and 0.025 <= lum <= 0.90 and v >= 0.12:
            chroma_pixels.append(rgb)

    mean_lum = (
        sum(relative_luminance(p) for p in opaque_pixels) / len(opaque_pixels)
        if opaque_pixels
        else 0.5
    )
    is_dark_logo = mean_lum < 0.45

    cluster_fn = _cluster_colors_numpy if HAS_NUMPY else _cluster_colors_pillow
    clustered = cluster_fn(chroma_pixels, k=6)
    is_monochrome = len(clustered) == 0

    if is_monochrome:
        # Neutral executive monochrome logo fallback (never stock Office blue!)
        non_white = [p for p in opaque_pixels if relative_luminance(p) < 0.85]
        mono_clusters = cluster_fn(non_white, k=4)
        base_rgb = mono_clusters[0][0] if mono_clusters else (30, 41, 59)
        primary_raw = _ensure_contrast_on_light(base_rgb, (255, 255, 255), min_ratio=7.0)
        secondary_raw = _blend(primary_raw, (100, 116, 139), 0.45)
        accent_raw = (15, 118, 110)  # calm teal accent if logo has zero chroma
    else:
        primary_raw = clustered[0][0]
        if len(clustered) >= 2:
            secondary_raw = clustered[1][0]
        else:
            secondary_raw = _shift_hue(primary_raw, 28.0, sat_scale=0.65, light_override=0.35)
        if len(clustered) >= 3:
            accent_raw = clustered[2][0]
        else:
            accent_raw = secondary_raw if _color_distance(secondary_raw, primary_raw) >= 48 else _shift_hue(primary_raw, -35.0, sat_scale=0.90, light_override=0.38)

    white: RGB = (255, 255, 255)
    primary_heading = _ensure_contrast_on_light(primary_raw, white, min_ratio=4.5)
    accent_heading = _ensure_contrast_on_light(accent_raw, white, min_ratio=4.5)
    table_header_bg, table_header_text = _pick_header_text_and_bg(primary_raw)
    table_zebra_bg = _blend(white, primary_raw, 0.05)
    callout_bg = _blend(white, accent_raw, 0.06)
    callout_border = _ensure_contrast_on_light(accent_raw, callout_bg, min_ratio=3.0)
    rule_hex = _rgb_to_hex(_blend((203, 213, 225), primary_raw, 0.14))
    body_ink = _blend((15, 23, 42), primary_raw, 0.08)
    muted_ink = _ensure_contrast_on_light(_blend((71, 85, 105), primary_raw, 0.10), white, min_ratio=4.5)
    muted_ink = _ensure_contrast_on_light(muted_ink, table_zebra_bg, min_ratio=4.5)

    # Guarantee body_ink >= 4.5:1 across all surfaces
    body_ink = _ensure_contrast_on_light(body_ink, white, min_ratio=7.0)
    body_ink = _ensure_contrast_on_light(body_ink, callout_bg, min_ratio=7.0)

    aspect_ratio = round(orig_w / orig_h, 3) if orig_h else 1.0
    orientation = (
        "landscape" if aspect_ratio > 1.2 else ("portrait" if aspect_ratio < 0.85 else "square")
    )
    logo_metrics = {
        "width": orig_w,
        "height": orig_h,
        "aspect_ratio": aspect_ratio,
        "orientation": orientation,
        "has_transparency": has_transparency,
        "is_dark_logo": is_dark_logo,
        "is_monochrome": is_monochrome,
        "placement_ltr": "left",
        "placement_rtl": "right",
        "recommended_cover_bg": "FFFFFF" if is_dark_logo else _rgb_to_hex(table_header_bg),
    }

    geometry = _estimate_geometry(thumb)

    style_tokens = {
        "brand_name": brand_name or logo_path.stem,
        "primary_hex": _rgb_to_hex(primary_heading),
        "secondary_hex": _rgb_to_hex(secondary_raw),
        "accent_hex": _rgb_to_hex(accent_heading),
        "table_header_bg": _rgb_to_hex(table_header_bg),
        "table_header_text": _rgb_to_hex(table_header_text),
        "table_zebra_bg": _rgb_to_hex(table_zebra_bg),
        "callout_bg": _rgb_to_hex(callout_bg),
        "callout_border": _rgb_to_hex(callout_border),
        "rule_hex": rule_hex,
        "body_ink": _rgb_to_hex(body_ink),
        "muted_ink": _rgb_to_hex(muted_ink),
        "geometry_style": geometry["geometry_style"],
    }

    wcag_checks = {
        "table_header_text_on_bg": contrast_ratio(table_header_text, table_header_bg),
        "primary_heading_on_white": contrast_ratio(primary_heading, white),
        "accent_heading_on_white": contrast_ratio(accent_heading, white),
        "body_ink_on_white": contrast_ratio(body_ink, white),
        "body_ink_on_zebra": contrast_ratio(body_ink, table_zebra_bg),
        "body_ink_on_callout": contrast_ratio(body_ink, callout_bg),
        "muted_ink_on_white": contrast_ratio(muted_ink, white),
        "muted_ink_on_zebra": contrast_ratio(muted_ink, table_zebra_bg),
    }
    all_aa = all(ratio >= 4.5 for ratio in wcag_checks.values())

    brand_dna = {
        "brand_name": style_tokens["brand_name"],
        "source_logo": str(logo_path),
        "extractor_backend": "pillow+numpy" if HAS_NUMPY else "pillow-only",
        "extracted_raw_palette": [_rgb_to_hex(rgb) for rgb, _ in clustered] or [style_tokens["primary_hex"]],
        "style_tokens": style_tokens,
        "wcag_aa_passed": all_aa,
        "wcag_checks": wcag_checks,
        "geometry_hints": geometry,
        "logo_metrics": logo_metrics,
    }
    return brand_dna, style_tokens


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Extract Brand DNA & WCAG AA Word style tokens from a logo image."
    )
    parser.add_argument("logo_image", type=Path, help="Input logo image (PNG/JPG/WEBP)")
    parser.add_argument("--name", default="", help="Optional brand display name")
    parser.add_argument("--out-dna", type=Path, default=Path("brand_dna.json"))
    parser.add_argument("--out-styles", type=Path, default=Path("style_tokens.json"))
    args = parser.parse_args()

    dna, tokens = extract_brand_dna(args.logo_image, brand_name=args.name)
    args.out_dna.parent.mkdir(parents=True, exist_ok=True)
    args.out_styles.parent.mkdir(parents=True, exist_ok=True)
    args.out_dna.write_text(json.dumps(dna, indent=2), encoding="utf-8")
    args.out_styles.write_text(json.dumps(tokens, indent=2), encoding="utf-8")

    print(f"Backend      : {dna['extractor_backend']}")
    print(f"Primary      : #{tokens['primary_hex']} | Accent: #{tokens['accent_hex']} | Geometry: {tokens['geometry_style']}")
    print(f"Header Pair  : #{tokens['table_header_text']} on #{tokens['table_header_bg']} ({dna['wcag_checks']['table_header_text_on_bg']}:1)")
    print(f"WCAG AA Pass : {dna['wcag_aa_passed']}")
    print(f"Wrote DNA    : {args.out_dna.resolve()}")
    print(f"Wrote Styles : {args.out_styles.resolve()}")


if __name__ == "__main__":
    main()
