from __future__ import annotations

import math
import os
import re
from pathlib import Path
from typing import Any

import numpy as np
from PIL import Image, ImageDraw, ImageFilter, ImageFont

# =============================================================================
# FARBPALETTEN & KATEGORIEN
# =============================================================================

USER_PALETTE = [
    "#38BDF8",  # Cyan / Himmelblau (User 1)
    "#F97316",  # Warmes Orange (User 2)
    "#10B981",  # Smaragdgrün (User 3)
    "#A855F7",  # Violett (User 4)
]

USER_PALETTE_LIGHT_BG = [
    "#004488",  # App Primary Blau (User 1)
    "#E63900",  # App Accent Orange-Rot (User 2)
    "#0D9488",  # Petrol / Teal (User 3)
    "#7C3AED",  # Violett (User 4)
]

CATEGORY_COLORS = {
    "Fernverkehr": "#E6194B",
    "Regionalzug": "#0055A4",
    "S-Bahn": "#10B981",
    "U-Bahn": "#3B82F6",
    "Tram": "#F59E0B",
    "Bus": "#8B5CF6",
    "Fähre": "#06B6D4",
    "Taxi": "#94A3B8",
    "Igitt ein Flugzeug": "#64748B",
}


# =============================================================================
# SCHRIFTARTEN & TEXT-HELFER
# =============================================================================

class FontManager:
    """Lädt bevorzugt Projekt-Schriften aus static/fonts/ und nutzt ansonsten konsistente System-Fallbacks."""

    def __init__(self) -> None:
        base_fonts = Path(__file__).resolve().parent / "static" / "fonts"
        candidates = {
            "regular": [
                str(base_fonts / "NotoSans-Regular.ttf"),
                str(base_fonts / "Inter-Regular.otf"),
                str(base_fonts / "Inter-Regular.ttf"),
                str(base_fonts / "DejaVuSans.ttf"),
                "/usr/share/fonts/truetype/noto/NotoSans-Regular.ttf",
                "/usr/share/fonts/opentype/inter/Inter-Regular.otf",
                "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
                "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
                "/usr/share/fonts/truetype/ubuntu/Ubuntu-R.ttf",
                "C:/Windows/Fonts/segoeui.ttf",
                "C:/Windows/Fonts/arial.ttf",
                "/System/Library/Fonts/Supplemental/Arial.ttf",
            ],
            "medium": [
                str(base_fonts / "NotoSans-Medium.ttf"),
                str(base_fonts / "Inter-Medium.otf"),
                str(base_fonts / "Inter-SemiBold.otf"),
                str(base_fonts / "NotoSans-Regular.ttf"),
                "/usr/share/fonts/truetype/noto/NotoSans-Medium.ttf",
                "/usr/share/fonts/opentype/inter/Inter-Medium.otf",
                "/usr/share/fonts/truetype/ubuntu/Ubuntu-M.ttf",
                "/usr/share/fonts/truetype/noto/NotoSans-Regular.ttf",
                "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
                "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
                "C:/Windows/Fonts/seguisb.ttf",
            ],
            "bold": [
                str(base_fonts / "NotoSans-Bold.ttf"),
                str(base_fonts / "Inter-Bold.otf"),
                str(base_fonts / "DejaVuSans-Bold.ttf"),
                "/usr/share/fonts/truetype/noto/NotoSans-Bold.ttf",
                "/usr/share/fonts/opentype/inter/Inter-Bold.otf",
                "/usr/share/fonts/truetype/ubuntu/Ubuntu-B.ttf",
                "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
                "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf",
                "C:/Windows/Fonts/segoeuib.ttf",
                "C:/Windows/Fonts/arialbd.ttf",
                "/System/Library/Fonts/Supplemental/Arial Bold.ttf",
            ],
            "black": [
                str(base_fonts / "NotoSans-Black.ttf"),
                str(base_fonts / "Inter-Black.otf"),
                str(base_fonts / "NotoSans-Bold.ttf"),
                "/usr/share/fonts/truetype/noto/NotoSans-Black.ttf",
                "/usr/share/fonts/opentype/inter/Inter-Black.otf",
                "/usr/share/fonts/truetype/noto/NotoSans-Bold.ttf",
                "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
                "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf",
                "C:/Windows/Fonts/ariblk.ttf",
            ],
            "mono": [
                str(base_fonts / "DejaVuSansMono.ttf"),
                str(base_fonts / "NotoSansMono-Regular.ttf"),
                "/usr/share/fonts/truetype/dejavu/DejaVuSansMono.ttf",
                "/usr/share/fonts/truetype/noto/NotoSansMono-Regular.ttf",
                "/usr/share/fonts/truetype/liberation/LiberationMono-Regular.ttf",
                "/usr/share/fonts/truetype/ubuntu/UbuntuMono-R.ttf",
                "C:/Windows/Fonts/consola.ttf",
            ],
            "mono_bold": [
                str(base_fonts / "DejaVuSansMono-Bold.ttf"),
                str(base_fonts / "NotoSansMono-Bold.ttf"),
                "/usr/share/fonts/truetype/dejavu/DejaVuSansMono-Bold.ttf",
                "/usr/share/fonts/truetype/liberation/LiberationMono-Bold.ttf",
                "/usr/share/fonts/truetype/ubuntu/UbuntuMono-B.ttf",
                "C:/Windows/Fonts/consolab.ttf",
            ],
        }
        self._resolved: dict[str, str | None] = {}
        for style, paths in candidates.items():
            self._resolved[style] = next((p for p in paths if os.path.exists(p)), None)
        self._cache: dict[tuple[str, int], ImageFont.FreeTypeFont | ImageFont.ImageFont] = {}

    def get(self, style: str, size: int) -> ImageFont.FreeTypeFont | ImageFont.ImageFont:
        key = (style, size)
        if key not in self._cache:
            path = self._resolved.get(style) or self._resolved.get("regular")
            if path:
                self._cache[key] = ImageFont.truetype(path, size)
            else:
                self._cache[key] = ImageFont.load_default()
        return self._cache[key]

    def scaled(
        self,
        style: str,
        base_size: int,
        canvas_height: int,
        ref_height: int = 1350,
        min_size: int = 18,
    ) -> ImageFont.FreeTypeFont | ImageFont.ImageFont:
        ratio = (float(canvas_height) / float(ref_height)) if ref_height > 0 else 1.0
        px = max(min_size, int(round(base_size * ratio)))
        return self.get(style, px)


_FONTS_SINGLETON: FontManager | None = None


def get_fonts() -> FontManager:
    global _FONTS_SINGLETON
    if _FONTS_SINGLETON is None:
        _FONTS_SINGLETON = FontManager()
    return _FONTS_SINGLETON


def clean_text(text: Any) -> str:
    """Entfernt Emojis/Sonderzeichen jenseits der Standard-Schriftabdeckung, um Tofu-Boxen zu vermeiden."""
    if text is None:
        return ""
    cleaned = re.sub(r"[\U00010000-\U0010FFFF]", "", str(text))
    cleaned = cleaned.replace("\u200d", "").replace("\ufe0f", "")
    return re.sub(r"\s+", " ", cleaned).strip()


def fmt_int(val: int | float) -> str:
    return f"{int(round(val)):,}".replace(",", ".")


def fmt_dec(val: float, digits: int = 1) -> str:
    s = f"{float(val):,.{digits}f}"
    return s.replace(",", "_").replace(".", ",").replace("_", ".")


def fmt_duration_hm(minutes: int | float) -> str:
    hours, mins = divmod(max(0, int(round(minutes))), 60)
    return f"{fmt_int(hours)} Std. {mins:02d} Min."


def fmt_duration_short(minutes: int | float) -> str:
    hours, mins = divmod(max(0, int(round(minutes))), 60)
    return f"{fmt_int(hours)}h {mins:02d}m"


def truncate_text(draw: ImageDraw.ImageDraw, text: str, font, max_width: int) -> str:
    text = clean_text(text)
    if max_width <= 8:
        return ""
    if draw.textlength(text, font=font) <= max_width:
        return text
    ellipsis = "…"
    while len(text) > 1 and draw.textlength(text + ellipsis, font=font) > max_width:
        text = text[:-1]
    return (text.rstrip() + ellipsis) if text else ""


def normalize_hex(color: str | None, fallback: str = "#004488") -> str:
    if not color:
        return fallback
    c = str(color).strip()
    if not c or c.lower() == "none":
        return fallback
    if not c.startswith("#"):
        c = "#" + c
    if len(c) in (4, 7):
        return c
    return fallback


def hex_to_rgb(hex_color: str) -> tuple[int, int, int]:
    h = normalize_hex(hex_color, "#004488").lstrip("#")
    if len(h) == 3:
        h = "".join(ch * 2 for ch in h)
    try:
        return int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
    except ValueError:
        return (0, 68, 136)


def distance_fun_comparison(km: float) -> str:
    earth_circ = 40075.0
    if km <= 0:
        return "Bereit für neue Fahrten"
    if km >= 40000:
        return f"Entspricht {fmt_dec(km / earth_circ, 2)}x um die Erde"
    if km >= 8000:
        return f"Entspricht {fmt_dec((km / earth_circ) * 100, 1)} % des Erdumfangs"
    if km >= 1000:
        return f"Etwa {fmt_dec(km / 880.0, 1)}x Flensburg <-> Garmisch"
    return f"Etwa {fmt_dec(km / 42.195, 1)} Marathon-Distanzen"


# =============================================================================
# ZEICHEN-PRIMITIVE & HOTSPOT-SAMMLER
# =============================================================================

def make_vertical_gradient(width: int, height: int, stops: list[tuple[float, tuple[int, int, int]]]) -> Image.Image:
    y = np.linspace(0.0, 1.0, height, dtype=np.float32)
    arr = np.zeros((height, width, 3), dtype=np.uint8)
    for idx in range(len(stops) - 1):
        p0, c0 = stops[idx]
        p1, c1 = stops[idx + 1]
        mask = (y >= p0) & (y <= p1)
        if not np.any(mask):
            continue
        t = ((y[mask] - p0) / max(1e-6, (p1 - p0)))[:, None]
        col = (np.array(c0, dtype=np.float32) * (1.0 - t) + np.array(c1, dtype=np.float32) * t).astype(np.uint8)
        arr[mask] = col[:, None, :]
    return Image.fromarray(arr, mode="RGB")


def add_radial_glow(base: Image.Image, center: tuple[int, int], radius: int, color: tuple[int, int, int], max_alpha: int = 85) -> None:
    overlay = Image.new("RGBA", base.size, (0, 0, 0, 0))
    cx, cy = center
    y0, y1 = max(0, cy - radius), min(base.height, cy + radius)
    x0, x1 = max(0, cx - radius), min(base.width, cx + radius)
    if x1 <= x0 or y1 <= y0:
        return
    yy, xx = np.mgrid[y0:y1, x0:x1]
    dist = np.sqrt((xx - cx) ** 2 + (yy - cy) ** 2)
    factor = np.clip(1.0 - dist / float(radius), 0.0, 1.0) ** 2.2
    alpha = (factor * max_alpha).astype(np.uint8)
    patch = np.zeros((y1 - y0, x1 - x0, 4), dtype=np.uint8)
    patch[..., 0], patch[..., 1], patch[..., 2], patch[..., 3] = color[0], color[1], color[2], alpha
    overlay.paste(Image.fromarray(patch, mode="RGBA"), (x0, y0))
    base.alpha_composite(overlay)


def draw_rounded_panel(
    canvas: Image.Image,
    bbox: tuple[int, int, int, int],
    radius: int,
    fill: tuple[int, int, int, int],
    outline: tuple[int, int, int, int] | None = None,
    outline_width: int = 1,
    shadow: bool = False,
) -> None:
    if shadow:
        sh = Image.new("RGBA", canvas.size, (0, 0, 0, 0))
        sd = ImageDraw.Draw(sh)
        x0, y0, x1, y1 = bbox
        sd.rounded_rectangle((x0, y0 + 8, x1, y1 + 8), radius=radius, fill=(15, 23, 42, 28))
        sh = sh.filter(ImageFilter.GaussianBlur(14))
        canvas.alpha_composite(sh)

    layer = Image.new("RGBA", canvas.size, (0, 0, 0, 0))
    ld = ImageDraw.Draw(layer)
    ld.rounded_rectangle(bbox, radius=radius, fill=fill, outline=outline, width=outline_width)
    canvas.alpha_composite(layer)


def draw_station_clock(canvas: Image.Image, center: tuple[int, int], radius: int, hour: int = 10, minute: int = 10) -> None:
    ss = 2
    size = (radius * 2 + 12) * ss
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    cx = cy = size // 2
    r = radius * ss
    d.ellipse((cx - r, cy - r, cx + r, cy + r), fill=(255, 255, 255, 255), outline=(210, 222, 238, 255), width=4 * ss)
    for i in range(60):
        ang = math.radians(i * 6 - 90)
        is_h = (i % 5 == 0)
        r_in, r_out = r * (0.72 if is_h else 0.86), r * 0.93
        d.line(
            (cx + math.cos(ang) * r_in, cy + math.sin(ang) * r_in, cx + math.cos(ang) * r_out, cy + math.sin(ang) * r_out),
            fill=(20, 30, 48, 255),
            width=(5 if is_h else 2) * ss,
        )
    ang_h = math.radians(((hour % 12) + minute / 60.0) * 30 - 90)
    d.line((cx - math.cos(ang_h) * r * 0.14, cy - math.sin(ang_h) * r * 0.14, cx + math.cos(ang_h) * r * 0.56, cy + math.sin(ang_h) * r * 0.56), fill=(20, 30, 48, 255), width=6 * ss)
    ang_m = math.radians(minute * 6 - 90)
    d.line((cx - math.cos(ang_m) * r * 0.16, cy - math.sin(ang_m) * r * 0.16, cx + math.cos(ang_m) * r * 0.80, cy + math.sin(ang_m) * r * 0.80), fill=(20, 30, 48, 255), width=4 * ss)
    ang_s = math.radians(38 * 6 - 90)
    sx, sy = cx + math.cos(ang_s) * r * 0.68, cy + math.sin(ang_s) * r * 0.68
    d.line((cx - math.cos(ang_s) * r * 0.22, cy - math.sin(ang_s) * r * 0.22, sx, sy), fill=(220, 38, 38, 255), width=2 * ss)
    d.ellipse((sx - 5 * ss, sy - 5 * ss, sx + 5 * ss, sy + 5 * ss), fill=(220, 38, 38, 255))
    d.ellipse((cx - 4 * ss, cy - 4 * ss, cx + 4 * ss, cy + 4 * ss), fill=(220, 38, 38, 255))
    resized = img.resize((size // ss, size // ss), Image.Resampling.LANCZOS)
    canvas.alpha_composite(resized, (center[0] - resized.width // 2, center[1] - resized.height // 2))


def draw_donut_gauge(
    canvas: Image.Image,
    center: tuple[int, int],
    radius: int,
    thickness: int,
    pct: float,
    fg_color: tuple[int, int, int],
    bg_color: tuple[int, int, int, int],
) -> None:
    ss = 2
    size = (radius * 2 + 10) * ss
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    pad = 5 * ss
    bbox = (pad, pad, size - pad, size - pad)
    d.arc(bbox, start=0, end=360, fill=bg_color, width=thickness * ss)
    sweep = max(0.0, min(360.0, (float(pct) / 100.0) * 360.0))
    if sweep > 0:
        d.arc(bbox, start=-90, end=-90 + sweep, fill=(*fg_color, 255), width=thickness * ss)
    resized = img.resize((size // ss, size // ss), Image.Resampling.LANCZOS)
    canvas.alpha_composite(resized, (center[0] - resized.width // 2, center[1] - resized.height // 2))


def draw_multi_donut_gauge(
    canvas: Image.Image,
    center: tuple[int, int],
    radius: int,
    thickness: int,
    segments: list[dict[str, Any]],
    bg_color: tuple[int, int, int, int],
    sep_color: tuple[int, int, int, int] = (255, 255, 255, 255),
) -> None:
    ss = 4
    size = (radius * 2 + 12) * ss
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    pad = 6 * ss
    outer_bbox = (pad, pad, size - pad, size - pad)
    inner_pad = pad + thickness * ss
    inner_bbox = (inner_pad, inner_pad, size - inner_pad, size - inner_pad)

    d.ellipse(outer_bbox, fill=bg_color)

    active = [s for s in segments if float(s.get("pct") or 0.0) > 0.0]
    total_pct = sum(float(s.get("pct") or 0.0) for s in active)
    if total_pct > 0.0:
        cur_deg = -90.0
        sweeps: list[float] = []
        starts: list[float] = []
        for idx, seg in enumerate(active):
            val = float(seg.get("pct") or 0.0)
            sweep = (val / total_pct) * 360.0
            end_deg = 270.0 if idx == len(active) - 1 else (cur_deg + sweep)
            rgb = hex_to_rgb(str(seg.get("color") or "#64748B"))
            d.pieslice(outer_bbox, start=cur_deg, end=end_deg, fill=(*rgb, 255))
            starts.append(cur_deg)
            sweeps.append(sweep)
            cur_deg = end_deg
        if len(active) > 1:
            cx_i = cy_i = size // 2
            r_out = (size - 2 * pad) / 2.0 + 1
            for idx, deg in enumerate(starts):
                prev_sw = sweeps[idx - 1]
                curr_sw = sweeps[idx]
                if prev_sw >= 4.0 and curr_sw >= 4.0:
                    rad = math.radians(deg)
                    x2 = cx_i + math.cos(rad) * r_out
                    y2 = cy_i + math.sin(rad) * r_out
                    d.line((cx_i, cy_i, x2, y2), fill=sep_color, width=1 * ss)

    d.ellipse(inner_bbox, fill=(0, 0, 0, 0))
    resized = img.resize((size // ss, size // ss), Image.Resampling.LANCZOS)
    canvas.alpha_composite(resized, (center[0] - resized.width // 2, center[1] - resized.height // 2))


def draw_dual_ring_node(
    canvas: Image.Image,
    center: tuple[float, float],
    radius: int,
    colors_rgb: list[tuple[int, int, int]],
) -> None:
    ss = 2
    r = radius * ss
    size = (radius * 2 + 8) * ss
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    cx = cy = size // 2
    bbox = (cx - r, cy - r, cx + r, cy + r)
    n = max(1, len(colors_rgb))
    step = 360.0 / n
    for i, rgb in enumerate(colors_rgb):
        d.pieslice(bbox, start=-90 + i * step, end=-90 + (i + 1) * step, fill=(*rgb, 255))
    inner = int(r * 0.56)
    d.ellipse((cx - inner, cy - inner, cx + inner, cy + inner), fill=(15, 23, 42, 255))
    core = int(r * 0.28)
    d.ellipse((cx - core, cy - core, cx + core, cy + core), fill=(255, 255, 255, 255))
    resized = img.resize((size // ss, size // ss), Image.Resampling.LANCZOS)
    canvas.alpha_composite(resized, (int(center[0]) - resized.width // 2, int(center[1]) - resized.height // 2))


class HotspotCollector:
    def __init__(self, width: int, height: int) -> None:
        self.w = float(width)
        self.h = float(height)
        self.items: list[dict[str, Any]] = []

    def add(
        self,
        slot_id: str,
        title: str,
        slot_kind: str,
        bbox: tuple[float, float, float, float],
        current: dict[str, Any],
    ) -> None:
        x0, y0, x1, y1 = bbox
        x_pct = round(max(0.0, min(100.0, (x0 / self.w) * 100.0)), 2)
        y_pct = round(max(0.0, min(100.0, (y0 / self.h) * 100.0)), 2)
        w_pct = round(max(0.5, min(100.0 - x_pct, ((x1 - x0) / self.w) * 100.0)), 2)
        h_pct = round(max(0.5, min(100.0 - y_pct, ((y1 - y0) / self.h) * 100.0)), 2)
        self.items.append({
            "slot_id": slot_id,
            "title": title,
            "slot_kind": slot_kind,
            "x_pct": x_pct,
            "y_pct": y_pct,
            "w_pct": w_pct,
            "h_pct": h_pct,
            "current": dict(current),
        })


# =============================================================================
# PRIVACY & SLOT-DATEN-RESOLVER
# =============================================================================

def _format_user_handle(user_dict: dict[str, Any], idx: int, privacy: dict[str, Any]) -> str:
    if privacy.get("hide_username"):
        custom = clean_text(privacy.get("custom_display_name"))
        if custom:
            return custom if idx == 0 else f"{custom} #{idx + 1}"
        return "Reisende:r" if idx == 0 else f"Reisende:r {idx + 1}"
    return f"@{user_dict['username']}"


def _format_team_header(users: list[dict[str, Any]], privacy: dict[str, Any], max_show: int = 3) -> str:
    if privacy.get("hide_username"):
        custom = clean_text(privacy.get("custom_display_name"))
        if custom:
            return f"{custom} ({len(users)} User)"
        return f"Team ({len(users)} Reisende)"
    shown = " & ".join(f"@{u['username']}" for u in users[:max_show])
    if len(users) > max_show:
        shown += f" +{len(users) - max_show}"
    return shown


def _mask_stop_label(label: str, hide_home: bool, fallback: str = "Halt anonymisiert") -> str:
    if not hide_home:
        return clean_text(label) or "-"
    return fallback


def _get_punctuality_pct(stats: dict[str, Any], threshold: int) -> float:
    pmap = stats.get("punctuality_by_threshold") or {}
    return float(pmap.get(str(threshold), pmap.get(threshold, stats.get("punctual_under_6_pct", 0.0))))


def _resolve_kpi_for_stats(
    stats: dict[str, Any],
    multi: dict[str, Any],
    slot_cfg: dict[str, Any],
    is_multi: bool,
    privacy: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Löst einen KPI-/Hero-Slot in konkrete Anzeige-Texte und Rohwert auf."""
    privacy = privacy or {}
    metric = slot_cfg.get("metric", "distance_km")
    basis = slot_cfg.get("basis", "total")
    threshold = int(slot_cfg.get("threshold", 6) or 6)
    include_via = bool(slot_cfg.get("include_via", False))

    trips = int(stats.get("total_trips", 0))
    active_days = max(1, int(stats.get("active_days", 0))) if stats.get("active_days", 0) else 0
    denom = 1.0
    basis_suffix = ""
    if basis == "per_active_day":
        denom = float(max(1, active_days))
        basis_suffix = " / Tag"
    elif basis == "per_trip":
        denom = float(max(1, trips))
        basis_suffix = " / Fahrt"

    dist_km = float(stats.get("total_distance_km", 0.0))
    straight_km = float(stats.get("straight_line_km", 0.0))
    dur_min = float(stats.get("total_duration_min", 0))
    pts = int(stats.get("total_points", 0))
    likes = int(stats.get("total_likes", 0))

    if metric == "distance_km":
        val = dist_km / denom if basis != "total" else dist_km
        val_str = f"{fmt_dec(val, 1)} km" if val < 100 and basis != "total" else f"{fmt_int(val)} km"
        sub = distance_fun_comparison(dist_km) if basis == "total" else f"Gesamt: {fmt_int(dist_km)} km"
        pill = f"Ø {fmt_dec(stats.get('avg_speed_kmh', 0.0), 1)} km/h"
        return {"badge": "DISTANZ", "title": f"ZURÜCKGELEGTE DISTANZ{basis_suffix.upper()}", "value": val_str, "sub": sub, "pill": pill, "raw": val}

    if metric == "straight_line_km":
        val = straight_km / denom if basis != "total" else straight_km
        val_str = f"{fmt_int(val)} km"
        sub = f"Umwegfaktor: {fmt_dec(stats.get('detour_factor', 1.0), 2)}"
        return {"badge": "LUFTLINIE", "title": f"LUFTLINIEN-DISTANZ{basis_suffix.upper()}", "value": val_str, "sub": sub, "pill": f"x{fmt_dec(stats.get('detour_factor', 1.0), 2)}", "raw": val}

    if metric == "duration":
        val = dur_min / denom if basis != "total" else dur_min
        days_eq = dur_min / (60.0 * 24.0)
        val_str = fmt_duration_short(val)
        sub = f"ca. {fmt_dec(days_eq, 1)} Tage am Stück" if basis == "total" else f"Gesamt: {fmt_duration_short(dur_min)}"
        return {"badge": "FAHRZEIT", "title": f"REINE FAHRZEIT{basis_suffix.upper()}", "value": val_str, "sub": sub, "pill": f"{fmt_int(active_days)} Tage", "raw": val}

    if metric == "trips":
        val = (trips / max(1, active_days)) if basis == "per_active_day" else float(trips)
        val_str = fmt_dec(val, 1) if basis == "per_active_day" else fmt_int(trips)
        sub = f"an {fmt_int(active_days)} aktiven Tagen"
        return {"badge": "FAHRTEN", "title": f"CHECK-INS / FAHRTEN{basis_suffix.upper()}", "value": val_str, "sub": sub, "pill": f"{fmt_int(active_days)} Tage", "raw": val}

    if metric == "avg_speed":
        spd = float(stats.get("avg_speed_kmh", 0.0))
        return {"badge": "TEMPO", "title": "DURCHSCHNITTSGESCHW.", "value": f"{fmt_dec(spd, 1)} km/h", "sub": f"{fmt_int(dist_km)} km in {fmt_duration_short(dur_min)}", "pill": f"{fmt_dec(spd, 1)} km/h", "raw": spd}

    if metric == "unique_stops":
        ustops = int(stats.get("unique_stops_via" if include_via else "unique_stops", 0))
        ucountries = int(stats.get("unique_countries", 0))
        tag = "inkl. Via" if include_via else "Start & Ziel"
        return {"badge": "HALTE", "title": "BESUCHTE HALTESTELLEN", "value": fmt_int(ustops), "sub": f"{tag} • {ucountries} Länder", "pill": f"{ucountries} Länder", "raw": float(ustops)}

    if metric == "unique_lines":
        ulines = int(stats.get("unique_lines", 0))
        uops = int(stats.get("unique_operators", 0))
        return {"badge": "LINIEN", "title": "BEFAHRENE LINIEN", "value": f"{fmt_int(ulines)} Linien", "sub": f"{fmt_int(uops)} Betreiber im Netz", "pill": f"{uops} Betr.", "raw": float(ulines)}

    if metric == "unique_operators":
        uops = int(stats.get("unique_operators", 0))
        ulines = int(stats.get("unique_lines", 0))
        return {"badge": "BETREIBER", "title": "VERKEHRSUNTERNEHMEN", "value": f"{fmt_int(uops)}", "sub": f"auf {fmt_int(ulines)} Linien", "pill": f"{ulines} Lin.", "raw": float(uops)}

    if metric == "unique_countries":
        uc = int(stats.get("unique_countries", 0))
        ucities = int(stats.get("unique_cities", 0))
        return {"badge": "LÄNDER", "title": "BESUCHTE LÄNDER", "value": f"{fmt_int(uc)} Länder", "sub": f"in {fmt_int(ucities)} Städten", "pill": f"{ucities} Städte", "raw": float(uc)}

    if metric == "punctuality":
        pct = _get_punctuality_pct(stats, threshold)
        t_lbl = "<= 0" if threshold == 0 else f"< {threshold}"
        avg_d = float(stats.get("avg_arrival_delay", 0.0))
        return {"badge": "PÜNKTLICH", "title": f"PÜNKTLICHKEIT ({t_lbl} MIN.)", "value": f"{fmt_dec(pct, 1)} %", "sub": f"Ø {fmt_dec(avg_d, 1)} Min. Ankunftsverspätung", "pill": f"+{fmt_dec(avg_d, 1)}m", "raw": pct}

    if metric == "avg_arrival_delay":
        avg_d = float(stats.get("avg_arrival_delay", 0.0))
        pct6 = _get_punctuality_pct(stats, 6)
        return {"badge": "VERSPÄTUNG", "title": "Ø ANKUNFTSVERSPÄTUNG", "value": f"+{fmt_dec(avg_d, 1)} Min.", "sub": f"{fmt_dec(pct6, 1)} % unter 6 Min.", "pill": f"{fmt_dec(pct6, 0)}%", "raw": avg_d}

    if metric == "total_delay_account":
        tot_del = int(stats.get("total_positive_delay_min", 0))
        return {"badge": "DELAY-KONTO", "title": "VERSPÄTUNGS-KONTO", "value": fmt_duration_short(tot_del), "sub": "Summe positiver Ankunftsverspätungen", "pill": fmt_duration_short(tot_del), "raw": float(tot_del)}

    if metric == "action_radius":
        ar = float(stats.get("action_radius_km", 0.0))
        return {"badge": "RADIUS", "title": "AKTIONSRADIUS", "value": f"{fmt_dec(ar, 1)} km", "sub": "Gewichtete Entfernung vom Haupthalt", "pill": f"{fmt_int(ar)} km", "raw": ar}

    if metric == "detour_factor":
        df = float(stats.get("detour_factor", 1.0))
        return {"badge": "UMWEG", "title": "UMWEGFAKTOR", "value": f"x {fmt_dec(df, 2)}", "sub": f"Schiene {fmt_int(dist_km)} vs. Luft {fmt_int(straight_km)} km", "pill": f"x{fmt_dec(df, 2)}", "raw": df}

    if metric == "tracking_gap":
        gap = float(stats.get("tracking_gap_pct", 0.0))
        gap_km = float(stats.get("tracking_gap_km", 0.0))
        return {"badge": "LÜCKE", "title": "TRACKING-LÜCKE", "value": f"{fmt_dec(gap, 1)} %", "sub": f"{fmt_int(gap_km)} km zwischen Check-ins", "pill": f"{fmt_int(gap_km)} km", "raw": gap}

    if metric == "points":
        val = pts / denom if basis != "total" else pts
        val_str = fmt_dec(val, 1) if basis != "total" else fmt_int(pts)
        return {"badge": "PUNKTE", "title": f"TRÄWELLING-PUNKTE{basis_suffix.upper()}", "value": f"{val_str} Pkt.", "sub": f"{fmt_int(likes)} Likes erhalten", "pill": f"{fmt_int(likes)} Likes", "raw": float(val)}

    if metric == "co2_saved":
        co2_kg = float(stats.get("co2_saved_kg", 0.0))
        val = co2_kg / denom if basis != "total" else co2_kg
        val_str = f"~{fmt_int(val)} kg" if val < 1500 else f"~{fmt_dec(val / 1000.0, 2)} t"
        return {"badge": "CO2-ERSPARNIS", "title": f"GESCHÄTZTE CO2-ERSPARNIS{basis_suffix.upper()}", "value": val_str, "sub": "Schätzwert (~120 g/km ggü. PKW)", "pill": "Schätzwert", "raw": float(val)}

    if metric == "avg_inter_stops":
        avg_i = float(stats.get("avg_inter_stops", 0.0))
        return {"badge": "ZWISCHENHALTE", "title": "Ø ZWISCHENHALTE / FAHRT", "value": fmt_dec(avg_i, 1), "sub": "Durchfahrene Stationen je Check-in", "pill": fmt_dec(avg_i, 1), "raw": avg_i}

    if metric == "night_owl_share":
        nw = float(stats.get("night_owl_pct", 0.0))
        nw_cnt = int(stats.get("night_owl_count", 0))
        return {"badge": "NACHTEULE", "title": "NACHTEULEN-ANTEIL", "value": f"{fmt_dec(nw, 1)} %", "sub": f"{fmt_int(nw_cnt)} Fahrten zw. 22–05 Uhr", "pill": f"{nw_cnt} Trips", "raw": nw}

    if metric == "realtime_share":
        rt = float(stats.get("realtime_pct", 0.0))
        return {"badge": "ECHTZEIT", "title": "ECHTZEITDATEN-QUOTE", "value": f"{fmt_dec(rt, 1)} %", "sub": "Check-ins mit Live-Fahrplanabgleich", "pill": f"{fmt_dec(rt, 0)} %", "raw": rt}

    # Multi-User Exklusiv-KPIs
    if metric == "shared_distance_km":
        skm = float(multi.get("shared_distance_km", 0.0))
        scnt = int(multi.get("shared_trips_count", 0))
        return {"badge": "KOPPLUNG", "title": "GEMEINSAM IM ZUG", "value": f"{fmt_int(skm)} km", "sub": f"in {fmt_int(scnt)} gemeinsamen Fahrten", "pill": f"{scnt} Trips", "raw": skm}

    if metric == "shared_trips_count":
        scnt = int(multi.get("shared_trips_count", 0))
        sdur = int(multi.get("shared_duration_min", 0))
        return {"badge": "GETEILT", "title": "GEMEINSAME FAHRTEN", "value": fmt_int(scnt), "sub": f"{fmt_duration_short(sdur)} zusammen unterwegs", "pill": fmt_duration_short(sdur), "raw": float(scnt)}

    if metric == "shared_duration":
        sdur = int(multi.get("shared_duration_min", 0))
        clines = int(multi.get("common_lines_count", 0))
        return {"badge": "TEAM-ZEIT", "title": "GEMEINSAME FAHRZEIT", "value": fmt_duration_short(sdur), "sub": f"{fmt_int(clines)} gemeinsame Linien", "pill": f"{clines} Lin.", "raw": float(sdur)}

    if metric == "common_stops_count":
        cstops = int(multi.get("common_stops_count", 0))
        comb = int(multi.get("combined_unique_stops", 0))
        return {"badge": "TREFFPUNKTE", "title": "GEMEINSAME HALTESTELLEN", "value": f"{fmt_int(cstops)} Hst.", "sub": f"von {fmt_int(comb)} im Team gesamt", "pill": f"{cstops} Hst.", "raw": float(cstops)}

    if metric == "common_lines_count":
        clines = int(multi.get("common_lines_count", 0))
        return {"badge": "SCHNITTMENGE", "title": "GEMEINSAME LINIEN", "value": f"{fmt_int(clines)} Linien", "sub": "von mind. 2 Usern genutzt", "pill": f"{clines} Lin.", "raw": float(clines)}

    if metric == "team_overlap_pct":
        ov = float(multi.get("team_overlap_pct", 0.0))
        skm = float(multi.get("shared_distance_km", 0.0))
        return {"badge": "ÜBERLAPPUNG", "title": "TEAM-ÜBERLAPPUNG", "value": f"{fmt_dec(ov, 1)} %", "sub": f"{fmt_int(skm)} km gemeinsam gefahren", "pill": f"{fmt_dec(ov, 0)} %", "raw": ov}

    # Fallback auf Distanz
    return _resolve_kpi_for_stats(stats, multi, {"metric": "distance_km", "basis": "total"}, is_multi, privacy)


def _sort_list_entries(entries: list[dict[str, Any]], basis: str) -> list[dict[str, Any]]:
    key_map = {"distance_km": "km", "duration": "duration_min", "trips": "trips", "visits": "trips"}
    k = key_map.get(basis, "km")
    return sorted(entries, key=lambda x: (float(x.get(k, x.get("km", 0.0))), float(x.get("trips", 0))), reverse=True)


def _fmt_list_val(entry: dict[str, Any], basis: str) -> tuple[str, float]:
    if basis == "duration":
        m = float(entry.get("duration_min", 0))
        return fmt_duration_short(m), m
    if basis in ("trips", "visits"):
        t = int(entry.get("trips", entry.get("visits", 0)))
        return f"{fmt_int(t)}x", float(t)
    km = float(entry.get("km", 0.0))
    return f"{fmt_int(km)} km", km


def _resolve_list(
    dataset: dict[str, Any],
    slot_cfg: dict[str, Any],
    privacy: dict[str, Any],
    is_multi: bool,
) -> dict[str, Any]:
    ltype = slot_cfg.get("list_type", "top_lines")
    basis = slot_cfg.get("basis", "distance_km")
    include_via = bool(slot_cfg.get("include_via", False))
    hide_home = bool(privacy.get("hide_home_stops", False))

    lists_map = dataset.get("lists") or {}
    multi_info = dataset.get("multi") or {}

    if hide_home:
        if ltype in ("top_stops", "top_cities"):
            ltype = "top_operators"
        elif ltype == "top_connections":
            ltype = "top_countries"
        elif ltype == "common_stops":
            ltype = "shared_lines"

    title_map = {
        "top_lines": "TOP LINIEN",
        "top_stops": "TOP HALTESTELLEN (INKL. VIA)" if include_via else "TOP HALTESTELLEN",
        "top_operators": "TOP BETREIBER",
        "top_locos": "TOP BAUREIHEN",
        "top_vehicles": "TOP FAHRZEUGE",
        "top_countries": "TOP LÄNDER",
        "top_cities": "TOP STÄDTE",
        "top_states": "TOP REGIONEN",
        "top_connections": "TOP VERBINDUNGEN",
        "top_business": "FAHRTGRÜNDE",
        "top_tickets": "TOP TICKETS",
        "top_clients": "CHECK-IN CLIENTS",
        "common_stops": "GEMEINSAME HALTESTELLEN",
        "shared_lines": "GEMEINSAME TOP-LINIEN",
        "user_leaderboard": "TEAM-RANKING",
    }

    if ltype == "user_leaderboard" and is_multi:
        users = dataset.get("users") or []
        entries = []
        for idx, u in enumerate(users):
            s = u.get("stats") or {}
            entries.append({
                "name": _format_user_handle(u, idx, privacy),
                "km": float(s.get("total_distance_km", 0.0)),
                "duration_min": int(s.get("total_duration_min", 0)),
                "trips": int(s.get("total_trips", 0)),
                "color": u.get("color_dark", USER_PALETTE[idx % len(USER_PALETTE)]),
                "sub": f"{fmt_int(s.get('unique_stops', 0))} Haltestellen",
            })
        entries = _sort_list_entries(entries, basis)
        out_items = []
        for e in entries:
            vstr, raw = _fmt_list_val(e, basis)
            out_items.append({"label": e["name"], "val_str": vstr, "raw": raw, "color": e["color"], "sub": e["sub"]})
        return {"title": title_map["user_leaderboard"], "items": out_items, "list_type": ltype}

    if ltype == "common_stops" and is_multi:
        raw_cs = multi_info.get("top_common_stops") or []
        out_items = []
        for entry in raw_cs:
            umap = entry.get("user_counts") or {}
            tot = int(entry.get("total", sum(umap.values())))
            bd_parts = []
            for idx, u in enumerate(dataset.get("users") or []):
                un = u["username"]
                if un in umap:
                    lbl_u = _format_user_handle(u, idx, privacy)
                    bd_parts.append(f"{lbl_u}: {umap[un]}x")
            out_items.append({
                "label": clean_text(entry.get("name")),
                "val_str": f"{fmt_int(tot)}x",
                "raw": float(tot),
                "color": "#10B981",
                "sub": " • ".join(bd_parts[:3]),
            })
        return {"title": title_map["common_stops"], "items": out_items, "list_type": ltype}

    if ltype == "shared_lines" and is_multi:
        raw_sl = list(multi_info.get("top_shared_lines") or [])
        raw_sl = _sort_list_entries(raw_sl, basis)
        out_items = []
        for entry in raw_sl:
            vstr, raw = _fmt_list_val(entry, basis)
            out_items.append({
                "label": clean_text(entry.get("name")),
                "val_str": vstr,
                "raw": raw,
                "color": entry.get("color") or "#0055A4",
                "sub": f"{int(entry.get('trips', 0))} gemeinsame Fahrten",
            })
        return {"title": title_map["shared_lines"], "items": out_items, "list_type": ltype}

    if ltype == "top_stops":
        src = list(lists_map.get("top_stops_via" if include_via else "top_stops") or [])
        eff_basis = basis if basis in ("trips", "visits") else "trips"
    else:
        src = list(lists_map.get(ltype) or [])
        eff_basis = basis

    src = _sort_list_entries(src, eff_basis)
    out_items = []
    for entry in src:
        vstr, raw = _fmt_list_val(entry, eff_basis)
        lbl = clean_text(entry.get("name"))
        if ltype == "top_countries" and entry.get("code"):
            lbl = f"{entry['code']} · {lbl}"
        out_items.append({
            "label": lbl or "-",
            "val_str": vstr,
            "raw": raw,
            "color": entry.get("color") or "#0055A4",
            "sub": clean_text(entry.get("sub")) or f"{int(entry.get('trips', 0))} Fahrten",
        })
    return {"title": title_map.get(ltype, "TOP-LISTE"), "items": out_items, "list_type": ltype}


def _resolve_highlight(
    dataset: dict[str, Any],
    slot_cfg: dict[str, Any],
    privacy: dict[str, Any],
    is_multi: bool,
) -> dict[str, str]:
    htype = slot_cfg.get("highlight_type", "longest_shared_trip" if is_multi else "longest_trip_km")
    basis = slot_cfg.get("basis", "distance_km")
    hide_home = bool(privacy.get("hide_home_stops", False))
    hl = dataset.get("highlights") or {}
    multi = dataset.get("multi") or {}
    comb = dataset.get("combined") or {}

    if htype == "longest_shared_trip" and is_multi:
        ls = multi.get("longest_shared_trip") or {}
        if not ls:
            return {
                "title": "LÄNGSTE GEMEINSAME FAHRT",
                "main": f"Team-Gesamtdistanz: {fmt_int(comb.get('total_distance_km', 0))} km",
                "sub": "Noch keine gemeinsame Fahrt im Zeitraum",
            }
        route = "Route verborgen" if hide_home else f"{ls.get('origin', '')} -> {ls.get('dest', '')}"
        return {
            "title": "LÄNGSTE GEMEINSAME FAHRT",
            "main": f"{ls.get('line', '-')}: {route} ({fmt_dec(ls.get('km', 0.0), 1)} km)",
            "sub": f"Am {ls.get('date', '-')} • {fmt_duration_short(ls.get('duration_min', 0))}",
        }

    if htype == "most_common_hub" and is_multi:
        raw_cs = multi.get("top_common_stops") or []
        if not raw_cs or hide_home:
            clines = int(multi.get("common_lines_count", 0))
            return {
                "title": "TEAM-TREFFPUNKT",
                "main": f"{fmt_int(multi.get('common_stops_count', 0))} gemeinsame Haltestellen",
                "sub": f"{fmt_int(clines)} gemeinsame Linien im Team",
            }
        top_cs = raw_cs[0]
        return {
            "title": "HÄUFIGSTER TREFFPUNKT",
            "main": f"{clean_text(top_cs.get('name'))} ({fmt_int(top_cs.get('total', 0))} Besuche)",
            "sub": f"Insgesamt {fmt_int(multi.get('common_stops_count', 0))} gemeinsame Haltestellen",
        }

    if htype == "longest_trip_duration":
        lt = hl.get("longest_trip_duration") or {}
        if not lt:
            return {"title": "ZEITLICH LÄNGSTE FAHRT", "main": "Keine Fahrten vorhanden", "sub": ""}
        route = "Route verborgen" if hide_home else f"{lt.get('origin', '')} -> {lt.get('dest', '')}"
        return {
            "title": "ZEITLICH LÄNGSTE FAHRT",
            "main": f"{lt.get('line', '-')}: {route} ({fmt_duration_short(lt.get('duration_min', 0))})",
            "sub": f"Am {lt.get('date', '-')} • {fmt_dec(lt.get('km', 0.0), 1)} km",
        }

    if htype == "fastest_trip":
        ft = hl.get("fastest_trip") or {}
        if not ft:
            return {"title": "SCHNELLSTE EINZELFAHRT", "main": "Keine plausible Fahrt gefunden", "sub": ""}
        route = "Route verborgen" if hide_home else f"{ft.get('origin', '')} -> {ft.get('dest', '')}"
        return {
            "title": "SCHNELLSTE EINZELFAHRT",
            "main": f"{ft.get('line', '-')}: Ø {fmt_dec(ft.get('speed_kmh', 0.0), 1)} km/h ({route})",
            "sub": f"{fmt_dec(ft.get('km', 0.0), 1)} km in {fmt_duration_short(ft.get('duration_min', 0))} • {ft.get('date', '-')}",
        }

    if htype == "busiest_day":
        bd_map = hl.get("busiest_day") or {}
        bd = bd_map.get(basis) or bd_map.get("distance_km") or {}
        if not bd:
            return {"title": "AKTIVSTER TAG", "main": "Keine Fahrten vorhanden", "sub": ""}
        return {
            "title": "AKTIVSTER REISETAG",
            "main": f"{bd.get('date', '-')}: {fmt_dec(bd.get('km', 0.0), 1)} km • {fmt_int(bd.get('trips', 0))} Fahrten",
            "sub": f"Reine Fahrzeit: {fmt_duration_short(bd.get('duration_min', 0))}",
        }

    if htype == "max_delay_trip":
        dt = hl.get("max_delay_trip") or {}
        if not dt:
            return {"title": "VERSPÄTUNGS-REKORD", "main": "Keine Echtzeit-Verspätung erfasst", "sub": ""}
        route = "Route verborgen" if hide_home else f"{dt.get('origin', '')} -> {dt.get('dest', '')}"
        return {
            "title": "VERSPÄTUNGS-REKORD",
            "main": f"{dt.get('line', '-')}: +{int(round(dt.get('delay_min', 0)))} Min. ({route})",
            "sub": f"Am {dt.get('date', '-')} • {fmt_dec(dt.get('km', 0.0), 1)} km",
        }

    if htype == "geo_extrema":
        ge = hl.get("geo_extrema") or {}
        if not ge or hide_home:
            return {
                "title": "GEOGRAFISCHE REICHWEITE",
                "main": f"{fmt_int(comb.get('unique_countries', 0))} Länder • Aktionsradius {fmt_dec(comb.get('action_radius_km', 0.0), 1)} km",
                "sub": f"{fmt_int(comb.get('unique_stops', 0))} verschiedene Haltestellen",
            }
        north = ge.get("north") or {}
        south = ge.get("south") or {}
        return {
            "title": "GEOGRAFISCHE EXTREMA",
            "main": f"Nord: {clean_text(north.get('name', '-'))}  |  Süd: {clean_text(south.get('name', '-'))}",
            "sub": f"N-S-Spanne: {fmt_int(ge.get('ns_span_km', 0))} km • West-Ost: {fmt_int(ge.get('ew_span_km', 0))} km",
        }

    # Default: longest_trip_km
    lt = hl.get("longest_trip_km") or {}
    if not lt:
        return {"title": "REKORDFAHRT DES ZEITRAUMS", "main": "Keine Fahrten im Zeitraum", "sub": ""}
    route = "Route verborgen" if hide_home else f"{lt.get('origin', '')} -> {lt.get('dest', '')}"
    return {
        "title": "LÄNGSTE EINZELFAHRT",
        "main": f"{lt.get('line', '-')}: {route} ({fmt_dec(lt.get('km', 0.0), 1)} km)",
        "sub": f"Am {lt.get('date', '-')} • Dauer: {fmt_duration_short(lt.get('duration_min', 0))}",
    }


def _resolve_chart(
    dataset: dict[str, Any],
    slot_cfg: dict[str, Any],
    is_multi: bool,
    privacy: dict[str, Any],
) -> dict[str, Any]:
    req_type = slot_cfg.get("chart_type", "auto")
    basis = slot_cfg.get("basis", "distance_km")
    resolved_auto = dataset.get("resolved_chart_type", "monthly")
    eff_type = resolved_auto if req_type == "auto" else req_type
    if eff_type not in ("weekday", "monthly", "time_of_day", "category_bars"):
        eff_type = resolved_auto

    charts = dataset.get("charts") or {}
    c_block = charts.get(eff_type) or charts.get("monthly") or {"labels": ["Gesamt"], "series": []}
    labels = list(c_block.get("labels") or ["Gesamt"])
    raw_series = list(c_block.get("series") or [])

    basis_labels = {
        "distance_km": "KILOMETER",
        "duration_h": "FAHRZEIT (STD.)",
        "trips": "FAHRTEN",
        "avg_delay": "Ø VERSPÄTUNG (MIN.)",
        "points": "PUNKTE",
    }
    type_labels = {
        "weekday": "WOCHENTAG",
        "monthly": "MONAT",
        "time_of_day": "TAGESZEIT",
        "category_bars": "VERKEHRSMITTEL",
    }
    title = f"{basis_labels.get(basis, 'KILOMETER')} PRO {type_labels.get(eff_type, 'MONAT')}"

    users = dataset.get("users") or []
    series_out = []
    if is_multi:
        for idx, u in enumerate(users):
            uname = u["username"]
            found = next((s for s in raw_series if s.get("username") == uname), None)
            vals = [float(v) for v in ((found or {}).get(basis) or [0.0] * len(labels))]
            series_out.append({
                "label": _format_user_handle(u, idx, privacy),
                "color_dark": u.get("color_dark", USER_PALETTE[idx % len(USER_PALETTE)]),
                "color_light": u.get("color_light", USER_PALETTE_LIGHT_BG[idx % len(USER_PALETTE_LIGHT_BG)]),
                "values": vals,
            })
    else:
        combined_vals = [0.0] * len(labels)
        if basis == "avg_delay":
            # Durchschnitt über Einträge statt Summe falls nur 1 User
            if raw_series:
                combined_vals = [float(v) for v in (raw_series[0].get(basis) or combined_vals)]
        else:
            for s in raw_series:
                vals = s.get(basis) or []
                for i in range(min(len(labels), len(vals))):
                    combined_vals[i] += float(vals[i])
        series_out.append({
            "label": "Gesamt",
            "color_dark": "#38BDF8",
            "color_light": "#004488",
            "values": combined_vals,
        })

    return {
        "title": title,
        "resolved_chart_type": eff_type,
        "basis": basis,
        "labels": labels,
        "series": series_out,
    }


def _resolve_gauge_or_bars(
    dataset: dict[str, Any],
    slot_cfg: dict[str, Any],
    is_multi: bool,
) -> dict[str, Any]:
    stats = (dataset.get("combined") if is_multi else (dataset.get("users") or [{}])[0].get("stats")) or {}
    metric = slot_cfg.get("metric", "punctuality_donut")
    basis = slot_cfg.get("basis", "distance_km")
    threshold = int(slot_cfg.get("threshold", 6) or 6)

    if metric in ("punctuality", "punctuality_donut"):
        pct = _get_punctuality_pct(stats, threshold)
        t_lbl = "<= 0 min" if threshold == 0 else f"< {threshold} min"
        avg_d = float(stats.get("avg_arrival_delay", 0.0) or 0.0)
        sign = "+" if avg_d > 0 else ""
        buckets = list(stats.get("punctuality_buckets") or [])
        return {
            "mode": "donut",
            "title": "PÜNKTLICHKEIT",
            "pct": pct,
            "center_sub": t_lbl,
            "sub": f"Ø {sign}{fmt_dec(avg_d, 1)} min",
            "realtime_count": int(stats.get("realtime_count", 0) or 0),
            "fg": (16, 163, 102),
            "segments": buckets,
        }

    if metric in ("realtime", "realtime_donut"):
        pct = float(stats.get("realtime_pct", 0.0))
        return {
            "mode": "donut",
            "title": "ECHTZEITDATEN-QUOTE",
            "pct": pct,
            "sub": f"{fmt_int(stats.get('realtime_count', 0))} mit Live-Daten",
            "fg": (37, 99, 235),
        }

    if metric == "business_mix":
        items = list(stats.get("business_mix") or [])
        title_sfx = {"distance_km": "KM", "duration": "ZEIT", "trips": "FAHRTEN"}.get(basis, "KM")
        key = {"distance_km": "km", "duration": "duration_min", "trips": "trips"}.get(basis, "km")
        bars = [(e["name"], float(e.get(key, 0.0)), e.get("color") or "#004488") for e in items]
        bars.sort(key=lambda x: x[1], reverse=True)
        return {"mode": "bars", "title": f"FAHRTGRÜNDE ({title_sfx})", "bars": bars}

    # category_mix
    items = list(stats.get("categories") or [])
    title_sfx = {"distance_km": "KM", "duration": "ZEIT", "trips": "FAHRTEN"}.get(basis, "KM")
    key = {"distance_km": "km", "duration": "duration_min", "trips": "trips"}.get(basis, "km")
    bars = [(e["name"], float(e.get(key, 0.0)), CATEGORY_COLORS.get(e["name"], "#64748B")) for e in items]
    bars.sort(key=lambda x: x[1], reverse=True)
    return {"mode": "bars", "title": f"VERKEHRSMITTEL ({title_sfx})", "bars": bars}


# =============================================================================
# EINZEL-USER DESIGNS (5 LAYOUTS + HOTSPOTS)
# =============================================================================

def _draw_empty_notice(bg: Image.Image, fonts: FontManager, title: str, dark: bool = True) -> None:
    W, H = bg.size
    draw_rounded_panel(
        bg,
        (int(W * 0.1), int(H * 0.42), int(W * 0.9), int(H * 0.58)),
        radius=24,
        fill=(15, 23, 42, 220) if dark else (255, 255, 255, 245),
        outline=(56, 189, 248, 160) if dark else (0, 68, 136, 160),
        outline_width=2,
    )
    draw = ImageDraw.Draw(bg, "RGBA")
    fg = (255, 255, 255, 255) if dark else (22, 34, 52, 255)
    sub_c = (186, 212, 245, 255) if dark else (96, 112, 132, 255)
    t1 = truncate_text(draw, title, fonts.get("black", 28), int(W * 0.72))
    t2 = "Bitte Zeitraum oder User-Auswahl anpassen."
    tw1 = draw.textlength(t1, font=fonts.get("black", 28))
    tw2 = draw.textlength(t2, font=fonts.get("regular", 22))
    draw.text(((W - tw1) / 2, int(H * 0.46)), t1, font=fonts.get("black", 28), fill=fg)
    draw.text(((W - tw2) / 2, int(H * 0.52)), t2, font=fonts.get("regular", 22), fill=sub_c)


def render_midnight_story(
    dataset: dict[str, Any],
    slots: dict[str, dict[str, Any]],
    privacy: dict[str, Any],
    fonts: FontManager,
) -> tuple[Image.Image, list[dict[str, Any]]]:
    W, H = 1080, 1920
    hc = HotspotCollector(W, H)
    bg = make_vertical_gradient(W, H, [(0.0, (9, 14, 30)), (0.45, (15, 24, 52)), (1.0, (8, 12, 24))]).convert("RGBA")
    add_radial_glow(bg, (180, 260), 420, (0, 212, 255), max_alpha=68)
    add_radial_glow(bg, (940, 740), 440, (230, 25, 75), max_alpha=58)
    add_radial_glow(bg, (240, 1580), 460, (16, 185, 129), max_alpha=46)

    user = (dataset.get("users") or [{}])[0]
    stats = user.get("stats") or {}
    handle = _format_user_handle(user, 0, privacy)
    subtitle = clean_text(privacy.get("custom_subtitle")) or "Unterwegs auf Schiene & Straße"

    draw = ImageDraw.Draw(bg, "RGBA")
    pad = 64

    f_pill = fonts.get("bold", 26)
    pill_txt = f"{dataset['period_label']}   •   {dataset['date_range_str']}"
    pw = int(draw.textlength(pill_txt, font=f_pill)) + 56
    draw_rounded_panel(bg, (pad, 78, min(W - pad, pad + pw), 134), radius=28, fill=(255, 255, 255, 24), outline=(0, 212, 255, 130), outline_width=2)
    draw = ImageDraw.Draw(bg, "RGBA")
    draw.text((pad + 28, 90), truncate_text(draw, pill_txt, f_pill, W - 2 * pad - 56), font=f_pill, fill=(140, 236, 255, 255))

    draw.text((pad, 158), truncate_text(draw, handle, fonts.get("black", 68), W - 2 * pad), font=fonts.get("black", 68), fill=(255, 255, 255, 255))
    draw.text((pad, 242), truncate_text(draw, subtitle, fonts.get("medium", 30), W - 2 * pad), font=fonts.get("medium", 30), fill=(165, 184, 212, 255))

    if int(stats.get("total_trips", 0)) == 0:
        _draw_empty_notice(bg, fonts, f"Keine sichtbaren Fahrten für {handle} im gewählten Zeitraum", dark=True)
        return bg.convert("RGB"), hc.items

    # Hero Card
    hero_cfg = slots.get("hero") or {"metric": "distance_km", "basis": "total"}
    hero = _resolve_kpi_for_stats(stats, {}, hero_cfg, False, privacy)
    hero_box = (pad, 310, W - pad, 565)
    draw_rounded_panel(bg, hero_box, radius=34, fill=(255, 255, 255, 18), outline=(255, 255, 255, 42), outline_width=2)
    draw = ImageDraw.Draw(bg, "RGBA")
    draw.text((pad + 40, 342), truncate_text(draw, hero["title"], fonts.get("bold", 24), W - 2 * pad - 80), font=fonts.get("bold", 24), fill=(125, 211, 252, 255))
    draw.text((pad + 38, 378), truncate_text(draw, hero["value"], fonts.get("black", 104), W - 2 * pad - 76), font=fonts.get("black", 104), fill=(255, 255, 255, 255))
    draw.text((pad + 40, 502), truncate_text(draw, f"{hero['sub']}   |   {hero['pill']}", fonts.get("medium", 27), W - 2 * pad - 80), font=fonts.get("medium", 27), fill=(203, 213, 225, 255))
    hc.add("hero", "Hero-Kennzahl", "kpi", hero_box, hero_cfg)

    # 2x2 KPI Grid
    grid_y, gap = 595, 24
    cw = (W - 2 * pad - gap) // 2
    ch = 186
    acc_colors = [(56, 189, 248), (244, 114, 182), (52, 211, 153), (251, 191, 36)]
    default_kpis = [
        {"metric": "trips", "basis": "total"},
        {"metric": "duration", "basis": "total"},
        {"metric": "unique_stops", "basis": "total"},
        {"metric": "unique_lines", "basis": "total"},
    ]
    for idx in range(4):
        slot_id = f"kpi_{idx + 1}"
        k_cfg = slots.get(slot_id) or default_kpis[idx]
        k_res = _resolve_kpi_for_stats(stats, {}, k_cfg, False, privacy)
        col_i, row_i = idx % 2, idx // 2
        x0 = pad + col_i * (cw + gap)
        y0 = grid_y + row_i * (ch + gap)
        box = (x0, y0, x0 + cw, y0 + ch)
        acc = acc_colors[idx]
        draw_rounded_panel(bg, box, radius=28, fill=(255, 255, 255, 16), outline=(*acc, 90), outline_width=2)
        draw = ImageDraw.Draw(bg, "RGBA")
        draw.rounded_rectangle((x0 + 24, y0 + 28, x0 + 32, y0 + 62), radius=4, fill=(*acc, 255))
        draw.text((x0 + 46, y0 + 30), truncate_text(draw, k_res["title"], fonts.get("bold", 21), cw - 68), font=fonts.get("bold", 21), fill=(180, 196, 220, 255))
        draw.text((x0 + 28, y0 + 70), truncate_text(draw, k_res["value"], fonts.get("black", 50), cw - 56), font=fonts.get("black", 50), fill=(255, 255, 255, 255))
        draw.text((x0 + 28, y0 + 136), truncate_text(draw, k_res["sub"], fonts.get("regular", 22), cw - 56), font=fonts.get("regular", 22), fill=(156, 174, 200, 255))
        hc.add(slot_id, f"KPI-Kachel {idx + 1}", "kpi", box, k_cfg)

    # Verkehrsmittel-Mix / Gauge Bar
    y_cat = 1018
    cat_box = (pad, y_cat, W - pad, y_cat + 225)
    cat_cfg = slots.get("cat_mix") or {"metric": "category_mix", "basis": "distance_km"}
    cat_res = _resolve_gauge_or_bars(dataset, cat_cfg, False)
    draw_rounded_panel(bg, cat_box, radius=28, fill=(255, 255, 255, 15), outline=(255, 255, 255, 35), outline_width=1)
    draw = ImageDraw.Draw(bg, "RGBA")
    draw.text((pad + 34, y_cat + 28), truncate_text(draw, cat_res["title"], fonts.get("bold", 23), W - 2 * pad - 68), font=fonts.get("bold", 23), fill=(180, 196, 220, 255))
    bar_x0, bar_x1 = pad + 34, W - pad - 34
    bar_y0, bar_y1 = y_cat + 76, y_cat + 114
    bar_w = bar_x1 - bar_x0
    if cat_res["mode"] == "donut":
        segs = cat_res.get("segments") or []
        if segs:
            draw.rounded_rectangle((bar_x0, bar_y0, bar_x1, bar_y1), radius=12, fill=(255, 255, 255, 26))
            active_segs = [s for s in segs if float(s.get("pct") or 0.0) > 0.0]
            seg_tot = sum(float(s.get("pct") or 0.0) for s in active_segs) or 1.0
            cur_x = bar_x0
            for i, s in enumerate(active_segs):
                seg_w = int(round(bar_w * (float(s["pct"]) / seg_tot))) if i < len(active_segs) - 1 else (bar_x1 - cur_x)
                if seg_w <= 2:
                    continue
                rgb = hex_to_rgb(str(s.get("color") or "#64748B"))
                draw.rounded_rectangle((cur_x, bar_y0, min(bar_x1, cur_x + seg_w - 3), bar_y1), radius=10, fill=(*rgb, 255))
                cur_x += seg_w
            lx, ly = bar_x0, y_cat + 132
            for s in segs:
                cnt_s = int(s.get("count") or 0)
                pct_s = float(s.get("pct") or 0.0)
                pstr = "0%" if cnt_s <= 0 else ("<0,1%" if pct_s < 0.1 else f"{fmt_dec(pct_s, 1)}%")
                txt = f"{s['label']} {pstr}"
                tw = int(draw.textlength(txt, font=fonts.get("medium", 21))) + 34
                if lx + tw > bar_x1:
                    lx, ly = bar_x0, ly + 36
                    if ly > y_cat + 188:
                        break
                rgb = hex_to_rgb(str(s.get("color") or "#64748B"))
                draw.ellipse((lx, ly + 5, lx + 15, ly + 20), fill=(*rgb, 255))
                draw.text((lx + 22, ly), txt, font=fonts.get("medium", 21), fill=(226, 232, 240, 255))
                lx += tw + 10
        else:
            pct = cat_res["pct"]
            draw.rounded_rectangle((bar_x0, bar_y0, bar_x1, bar_y1), radius=12, fill=(255, 255, 255, 26))
            draw.rounded_rectangle((bar_x0, bar_y0, bar_x0 + max(18, int(bar_w * pct / 100.0)), bar_y1), radius=12, fill=(*cat_res["fg"], 240))
            draw.text((bar_x0, y_cat + 136), f"{fmt_dec(pct, 1)} %   •   {cat_res['sub']}", font=fonts.get("bold", 28), fill=(255, 255, 255, 255))
    else:
        shown_cats = (cat_res.get("bars") or [])[:5]
        cat_total = sum(v for _, v, _ in shown_cats) or 1.0
        cur_x = bar_x0
        for i, (cname, cval, chex) in enumerate(shown_cats):
            seg_w = int(round(bar_w * (cval / cat_total))) if i < len(shown_cats) - 1 else (bar_x1 - cur_x)
            if seg_w <= 2:
                continue
            rgb = hex_to_rgb(chex)
            draw.rounded_rectangle((cur_x, bar_y0, min(bar_x1, cur_x + seg_w - 4), bar_y1), radius=10, fill=(*rgb, 255))
            cur_x += seg_w
        lx, ly = bar_x0, y_cat + 134
        for cname, cval, chex in shown_cats:
            pct = 100.0 * cval / cat_total
            txt = f"{cname} {fmt_dec(pct, 0)}%"
            tw = int(draw.textlength(txt, font=fonts.get("medium", 23))) + 38
            if lx + tw > bar_x1:
                lx, ly = bar_x0, ly + 38
                if ly > y_cat + 185:
                    break
            rgb = hex_to_rgb(chex)
            draw.ellipse((lx, ly + 6, lx + 16, ly + 22), fill=(*rgb, 255))
            draw.text((lx + 24, ly), txt, font=fonts.get("medium", 23), fill=(226, 232, 240, 255))
            lx += tw + 12
    hc.add("cat_mix", "Verteilungs-Balken", "gauge", cat_box, cat_cfg)

    # Top-Listen Links & Rechts
    y_top, box_h = 1272, 335
    left_box = (pad, y_top, pad + cw, y_top + box_h)
    right_box = (pad + cw + gap, y_top, W - pad, y_top + box_h)
    draw_rounded_panel(bg, left_box, radius=28, fill=(255, 255, 255, 15), outline=(255, 255, 255, 35), outline_width=1)
    draw_rounded_panel(bg, right_box, radius=28, fill=(255, 255, 255, 15), outline=(255, 255, 255, 35), outline_width=1)
    draw = ImageDraw.Draw(bg, "RGBA")

    l_cfg = slots.get("list_left") or {"list_type": "top_lines", "basis": "distance_km"}
    l_res = _resolve_list(dataset, l_cfg, privacy, False)
    draw.text((pad + 30, y_top + 26), truncate_text(draw, l_res["title"], fonts.get("bold", 22), cw - 60), font=fonts.get("bold", 22), fill=(125, 211, 252, 255))
    l_items = l_res["items"][:4]
    max_l = max((it["raw"] for it in l_items), default=1.0) or 1.0
    for i, it in enumerate(l_items):
        ry = y_top + 74 + i * 62
        rgb = hex_to_rgb(it.get("color") or "#38BDF8")
        lbl_fit = truncate_text(draw, it["label"], fonts.get("medium", 22), cw - 175)
        draw.text((pad + 30, ry + 2), lbl_fit, font=fonts.get("medium", 22), fill=(241, 245, 249, 255))
        vw = draw.textlength(it["val_str"], font=fonts.get("bold", 22))
        draw.text((pad + cw - 30 - vw, ry + 2), it["val_str"], font=fonts.get("bold", 22), fill=(255, 255, 255, 255))
        bw = int((cw - 60) * (it["raw"] / max_l))
        draw.rounded_rectangle((pad + 30, ry + 38, pad + cw - 30, ry + 46), radius=4, fill=(255, 255, 255, 26))
        draw.rounded_rectangle((pad + 30, ry + 38, pad + 30 + max(10, bw), ry + 46), radius=4, fill=(*rgb, 230))
    hc.add("list_left", "Linke Rangliste", "list", left_box, l_cfg)

    r_cfg = slots.get("list_right") or {"list_type": "top_stops", "basis": "trips"}
    r_res = _resolve_list(dataset, r_cfg, privacy, False)
    sx0 = pad + cw + gap
    draw.text((sx0 + 30, y_top + 26), truncate_text(draw, r_res["title"], fonts.get("bold", 22), cw - 60), font=fonts.get("bold", 22), fill=(110, 231, 183, 255))
    r_items = r_res["items"][:4]
    max_r = max((it["raw"] for it in r_items), default=1.0) or 1.0
    for i, it in enumerate(r_items):
        ry = y_top + 74 + i * 62
        lbl_fit = truncate_text(draw, it["label"], fonts.get("medium", 22), cw - 165)
        draw.text((sx0 + 30, ry + 2), lbl_fit, font=fonts.get("medium", 22), fill=(241, 245, 249, 255))
        vw = draw.textlength(it["val_str"], font=fonts.get("bold", 22))
        draw.text((sx0 + cw - 30 - vw, ry + 2), it["val_str"], font=fonts.get("bold", 22), fill=(110, 231, 183, 255))
        bw = int((cw - 60) * (it["raw"] / max_r))
        draw.rounded_rectangle((sx0 + 30, ry + 38, sx0 + cw - 30, ry + 46), radius=4, fill=(255, 255, 255, 26))
        draw.rounded_rectangle((sx0 + 30, ry + 38, sx0 + 30 + max(10, bw), ry + 46), radius=4, fill=(52, 211, 153, 230))
    hc.add("list_right", "Rechte Rangliste", "list", right_box, r_cfg)

    # Bottom Highlight Banner
    y_bot = 1636
    bot_box = (pad, y_bot, W - pad, y_bot + 165)
    hl_cfg = slots.get("highlight_bottom") or {"highlight_type": "longest_trip_km"}
    hl_res = _resolve_highlight(dataset, hl_cfg, privacy, False)
    draw_rounded_panel(bg, bot_box, radius=28, fill=(255, 255, 255, 18), outline=(56, 189, 248, 95), outline_width=2)
    draw = ImageDraw.Draw(bg, "RGBA")
    draw.text((pad + 34, y_bot + 24), truncate_text(draw, hl_res["title"], fonts.get("bold", 22), W - 2 * pad - 68), font=fonts.get("bold", 22), fill=(148, 163, 184, 255))
    draw.text((pad + 34, y_bot + 62), truncate_text(draw, hl_res["main"], fonts.get("bold", 27), W - 2 * pad - 68), font=fonts.get("bold", 27), fill=(255, 255, 255, 255))
    sub_hl = hl_res["sub"] or f"{fmt_dec(_get_punctuality_pct(stats, 6), 1)} % pünktlich (< 6 Min.)"
    draw.text((pad + 34, y_bot + 108), truncate_text(draw, sub_hl, fonts.get("medium", 24), W - 2 * pad - 68), font=fonts.get("medium", 24), fill=(186, 230, 253, 255))
    hc.add("highlight_bottom", "Rekord-Banner", "highlight", bot_box, hl_cfg)

    footer = f"traewelling.de   •   {handle}   •   Träwelling Analysis"
    fw = draw.textlength(footer, font=fonts.get("regular", 22))
    draw.text(((W - fw) / 2, H - 72), footer, font=fonts.get("regular", 22), fill=(148, 163, 184, 190))

    return bg.convert("RGB"), hc.items


def render_bahnhofstafel(
    dataset: dict[str, Any],
    slots: dict[str, dict[str, Any]],
    privacy: dict[str, Any],
    fonts: FontManager,
) -> tuple[Image.Image, list[dict[str, Any]]]:
    W, H = 1080, 1350
    hc = HotspotCollector(W, H)
    bg = make_vertical_gradient(W, H, [(0.0, (0, 34, 78)), (0.5, (0, 48, 108)), (1.0, (0, 29, 68))]).convert("RGBA")
    draw = ImageDraw.Draw(bg, "RGBA")

    user = (dataset.get("users") or [{}])[0]
    stats = user.get("stats") or {}
    handle = _format_user_handle(user, 0, privacy)
    subtitle = clean_text(privacy.get("custom_subtitle")) or f"Reisender: {handle}"

    draw.rectangle((0, 0, W, 220), fill=(0, 25, 58, 255))
    draw.rectangle((0, 220, W, 228), fill=(255, 255, 255, 220))
    pl = str(dataset.get("period_label") or "")
    if pl.startswith("Recap "):
        tafel_title = f"Abfahrt  /  {pl}"
    elif pl.startswith("RECAP ") and len(pl) == 10:
        tafel_title = "Abfahrt  /  Jahresrecap"
    else:
        tafel_title = "Abfahrt  /  Reise-Recap"
    f_tafel_hdr = fonts.scaled("black", 46 if pl.startswith("Recap ") else 50, H, 1350)
    draw.text((54, 34), truncate_text(draw, tafel_title, f_tafel_hdr, 800), font=f_tafel_hdr, fill=(255, 255, 255, 255))
    draw.text((54, 104), truncate_text(draw, subtitle, fonts.scaled("bold", 34, H, 1350), 760), font=fonts.scaled("bold", 34, H, 1350), fill=(255, 214, 0, 255))
    draw.text((54, 158), truncate_text(draw, f"Zeitraum: {dataset['date_range_str']}   •   {dataset['period_label']}", fonts.scaled("mono", 22, H, 1350), 760), font=fonts.scaled("mono", 22, H, 1350), fill=(186, 212, 245, 255))
    draw_station_clock(bg, (W - 115, 110), radius=68, hour=10, minute=10)
    draw = ImageDraw.Draw(bg, "RGBA")

    if int(stats.get("total_trips", 0)) == 0:
        _draw_empty_notice(bg, fonts, f"Keine sichtbaren Fahrten für {handle} im gewählten Zeitraum", dark=True)
        return bg.convert("RGB"), hc.items

    y_hdr = 248
    f_hdr = fonts.scaled("bold", 22, H, 1350)
    draw.text((54, y_hdr), "KATEGORIE", font=f_hdr, fill=(147, 197, 253, 255))
    draw.text((258, y_hdr), "KENNZAHL / REISEDATEN", font=f_hdr, fill=(147, 197, 253, 255))
    draw.text((W - 274, y_hdr), "GLEIS / WERT", font=f_hdr, fill=(147, 197, 253, 255))
    draw.line((44, y_hdr + 36, W - 44, y_hdr + 36), fill=(255, 255, 255, 110), width=2)

    default_rows = [
        ("kpi", {"metric": "distance_km", "basis": "total"}, (230, 25, 75), False),
        ("kpi", {"metric": "trips", "basis": "total"}, (0, 102, 179), False),
        ("list", {"list_type": "top_lines", "basis": "distance_km"}, (230, 25, 75), False),
        ("list", {"list_type": "top_stops", "basis": "trips"}, (16, 145, 96), False),
        ("list", {"list_type": "top_operators", "basis": "distance_km"}, (124, 58, 237), False),
        ("list", {"list_type": "top_locos", "basis": "distance_km"}, (217, 119, 6), False),
        ("kpi", {"metric": "punctuality", "threshold": 6}, (22, 163, 74), True),
    ]

    f_badge = fonts.scaled("black", 22, H, 1350)
    f_main = fonts.scaled("black", 41, H, 1350)
    f_sub = fonts.scaled("regular", 23, H, 1350)
    f_right = fonts.scaled("mono_bold", 27, H, 1350)

    row_y, row_h = 300, 114
    for idx in range(7):
        slot_id = f"row_{idx + 1}"
        def_kind, def_cfg, def_col, is_hl = default_rows[idx]
        cfg = slots.get(slot_id) or def_cfg
        kind = "list" if cfg.get("list_type") else "kpi"

        if kind == "list":
            l_res = _resolve_list(dataset, cfg, privacy, False)
            top = l_res["items"][0] if l_res["items"] else {"label": "-", "val_str": "-", "sub": "Keine Einträge", "color": None}
            badge = truncate_text(draw, l_res["title"].replace("TOP ", "").split("(")[0].strip()[:10], f_badge, 164)
            b_rgb = hex_to_rgb(top.get("color")) if top.get("color") else def_col
            main_txt = top["label"]
            sub_txt = top["sub"]
            right_txt = top["val_str"]
        else:
            k_res = _resolve_kpi_for_stats(stats, {}, cfg, False, privacy)
            badge = truncate_text(draw, k_res["badge"], f_badge, 164)
            b_rgb = def_col
            if cfg.get("metric") == "punctuality" and float(stats.get("avg_arrival_delay", 0)) > 5:
                b_rgb = (220, 38, 38)
            main_txt = k_res["value"]
            sub_txt = k_res["sub"]
            right_txt = k_res["pill"]

        rbox = (36, row_y, W - 36, row_y + row_h - 8)
        fill_r = (14, 62, 128, 215) if idx % 2 == 0 else (4, 38, 86, 225)
        draw.rounded_rectangle(rbox, radius=10, fill=fill_r)
        draw.rounded_rectangle((54, row_y + 18, 236, row_y + 86), radius=10, fill=(*b_rgb, 255))
        bw_t = draw.textlength(badge, font=f_badge)
        draw.text((54 + (182 - bw_t) / 2, row_y + 39), badge, font=f_badge, fill=(255, 255, 255, 255))

        draw.text((258, row_y + 10), truncate_text(draw, main_txt, f_main, 530), font=f_main, fill=(255, 255, 255, 255))
        draw.text((258, row_y + 62), truncate_text(draw, sub_txt, f_sub, 530), font=f_sub, fill=(191, 219, 254, 255))

        if is_hl:
            draw.rounded_rectangle((W - 274, row_y + 18, W - 54, row_y + 86), radius=8, fill=(255, 255, 255, 250))
            rt_col = (0, 34, 78, 255)
        else:
            draw.rounded_rectangle((W - 274, row_y + 18, W - 54, row_y + 86), radius=8, fill=(0, 20, 52, 190), outline=(96, 165, 250, 95), width=2)
            rt_col = (255, 214, 0, 255)
        r_fit = truncate_text(draw, right_txt, f_right, 200)
        rw_t = draw.textlength(r_fit, font=f_right)
        draw.text((W - 274 + (220 - rw_t) / 2, row_y + 37), r_fit, font=f_right, fill=rt_col)

        hc.add(slot_id, f"Tafel-Zeile {idx + 1}", kind, rbox, cfg)
        row_y += row_h

    # Gelbes Laufband
    ticker_y = 1120
    tbox = (44, ticker_y, W - 44, ticker_y + 124)
    hl_cfg = slots.get("highlight_ticker") or {"highlight_type": "longest_trip_km"}
    hl_res = _resolve_highlight(dataset, hl_cfg, privacy, False)
    bd_res = _resolve_highlight(dataset, {"highlight_type": "busiest_day", "basis": "distance_km"}, privacy, False)
    draw.rounded_rectangle(tbox, radius=12, fill=(255, 214, 0, 255))
    f_tick_hdr = fonts.scaled("black", 24, H, 1350)
    f_tick_main = fonts.scaled("bold", 24, H, 1350)
    f_tick_sub = fonts.scaled("medium", 22, H, 1350)
    draw.text((70, ticker_y + 13), f"+++  {truncate_text(draw, hl_res['title'], f_tick_hdr, W - 180)}  +++", font=f_tick_hdr, fill=(0, 30, 70, 255))
    draw.text((70, ticker_y + 49), truncate_text(draw, hl_res["main"], f_tick_main, W - 140), font=f_tick_main, fill=(15, 23, 42, 255))
    info2 = f"{hl_res['sub']}   •   {bd_res['main']}"
    draw.text((70, ticker_y + 84), truncate_text(draw, info2, f_tick_sub, W - 140), font=f_tick_sub, fill=(30, 41, 59, 255))
    hc.add("highlight_ticker", "Gelbes Rekord-Laufband", "highlight", tbox, hl_cfg)

    footer = f"FIA-ANZEIGE  •  {handle}  •  ALLE ANGABEN OHNE GEWÄHR"
    f_ft = fonts.scaled("mono", 20, H, 1350)
    fw = draw.textlength(footer, font=f_ft)
    draw.text(((W - fw) / 2, H - 56), footer, font=f_ft, fill=(147, 197, 253, 180))

    return bg.convert("RGB"), hc.items


def render_fahrkarte(
    dataset: dict[str, Any],
    slots: dict[str, dict[str, Any]],
    privacy: dict[str, Any],
    fonts: FontManager,
) -> tuple[Image.Image, list[dict[str, Any]]]:
    W, H = 1080, 1350
    hc = HotspotCollector(W, H)
    bg_rgb = (24, 43, 52)
    bg = Image.new("RGBA", (W, H), (*bg_rgb, 255))
    m = 56
    t_x0, t_y0, t_x1, t_y1 = m, 64, W - m, H - 64
    paper, ink, muted, crimson = (247, 243, 233, 255), (18, 24, 38, 255), (92, 102, 118, 255), (196, 22, 42, 255)

    draw_rounded_panel(bg, (t_x0, t_y0, t_x1, t_y1), radius=28, fill=paper, shadow=True)
    draw = ImageDraw.Draw(bg, "RGBA")

    user = (dataset.get("users") or [{}])[0]
    stats = user.get("stats") or {}
    handle = _format_user_handle(user, 0, privacy)
    hide_home = bool(privacy.get("hide_home_stops", False))

    draw.rounded_rectangle((t_x0, t_y0, t_x1, t_y0 + 132), radius=28, fill=crimson)
    draw.rectangle((t_x0, t_y0 + 92, t_x1, t_y0 + 132), fill=crimson)
    pl_fk = str(dataset.get("period_label") or "")
    fk_title = f"FAHRKARTE  //  {pl_fk.upper()}" if pl_fk.startswith("Recap ") else "FAHRKARTE  //  REISE-RECAP"
    draw.text((t_x0 + 44, t_y0 + 26), truncate_text(draw, fk_title, fonts.get("black", 38), t_x1 - t_x0 - 88), font=fonts.get("black", 38), fill=(255, 255, 255, 255))
    draw.text((t_x0 + 44, t_y0 + 80), truncate_text(draw, f"INHABER: {handle.upper()}   •   GÜLTIG: {dataset['date_range_str']}", fonts.get("mono_bold", 21), t_x1 - t_x0 - 88), font=fonts.get("mono_bold", 21), fill=(255, 232, 235, 255))

    if int(stats.get("total_trips", 0)) == 0:
        _draw_empty_notice(bg, fonts, f"Keine sichtbaren Fahrten für {handle} im gewählten Zeitraum", dark=False)
        return bg.convert("RGB"), hc.items

    # Hero-Zeile
    y_hero = t_y0 + 168
    hero_box = (t_x0 + 24, y_hero - 8, t_x1 - 24, y_hero + 92)
    hero_cfg = slots.get("hero") or {"metric": "distance_km", "basis": "total"}
    hero_res = _resolve_kpi_for_stats(stats, {}, hero_cfg, False, privacy)

    top_stops = (dataset.get("lists") or {}).get("top_stops") or []
    top_ops = (dataset.get("lists") or {}).get("top_operators") or []
    hub_lbl = "HAUPTBETREIBER" if hide_home else "HAUPTHALTESTELLE"
    hub_val = (top_ops[0]["name"] if top_ops else "ANONYMISIERT") if hide_home else (top_stops[0]["name"] if top_stops else "HEIMATBAHNHOF")

    draw.text((t_x0 + 44, y_hero), hub_lbl, font=fonts.get("mono_bold", 20), fill=muted)
    draw.text((t_x0 + 44, y_hero + 28), truncate_text(draw, hub_val.upper(), fonts.get("black", 38), 530), font=fonts.get("black", 38), fill=ink)
    draw.text((t_x1 - 330, y_hero), truncate_text(draw, hero_res["badge"], fonts.get("mono_bold", 20), 290), font=fonts.get("mono_bold", 20), fill=crimson)
    draw.text((t_x1 - 330, y_hero + 24), truncate_text(draw, hero_res["value"], fonts.get("black", 48), 290), font=fonts.get("black", 48), fill=crimson)
    draw.line((t_x0 + 44, y_hero + 96, t_x1 - 44, y_hero + 96), fill=(205, 198, 184, 255), width=2)
    hc.add("hero", "Fahrkarten-Hauptwert", "kpi", hero_box, hero_cfg)

    # 3x2 Metadaten-Grid
    gy = y_hero + 120
    col_w = (t_x1 - t_x0 - 88) // 3
    default_fields = [
        {"metric": "trips", "basis": "total"},
        {"metric": "duration", "basis": "total"},
        {"metric": "unique_stops", "basis": "total"},
        {"metric": "points", "basis": "total"},
        {"metric": "punctuality", "threshold": 6},
        {"metric": "detour_factor", "basis": "total"},
    ]
    for i in range(6):
        slot_id = f"meta_{i + 1}"
        f_cfg = slots.get(slot_id) or default_fields[i]
        f_res = _resolve_kpi_for_stats(stats, {}, f_cfg, False, privacy)
        cx = t_x0 + 44 + (i % 3) * col_w
        cy = gy + (i // 3) * 128
        fbox = (cx - 6, cy - 6, cx + col_w - 6, cy + 114)
        draw.text((cx, cy), truncate_text(draw, f_res["badge"], fonts.get("mono_bold", 19), col_w - 16), font=fonts.get("mono_bold", 19), fill=muted)
        draw.text((cx, cy + 28), truncate_text(draw, f_res["value"], fonts.get("black", 36), col_w - 16), font=fonts.get("black", 36), fill=ink)
        draw.text((cx, cy + 78), truncate_text(draw, f_res["sub"], fonts.get("regular", 20), col_w - 16), font=fonts.get("regular", 20), fill=muted)
        hc.add(slot_id, f"Ticket-Feld {i + 1}", "kpi", fbox, f_cfg)

    # Länder-Stempel-Pills (oder alternative Top-Liste)
    y_stamps = gy + 270
    stamps_box = (t_x0 + 34, y_stamps - 6, t_x1 - 34, y_stamps + 80)
    stamps_cfg = slots.get("stamps") or {"list_type": "top_countries", "basis": "trips"}
    stamps_res = _resolve_list(dataset, stamps_cfg, privacy, False)
    draw.text((t_x0 + 44, y_stamps), truncate_text(draw, stamps_res["title"], fonts.get("mono_bold", 19), 700), font=fonts.get("mono_bold", 19), fill=muted)
    sx, sy = t_x0 + 44, y_stamps + 32
    for it in stamps_res["items"][:6]:
        chip = truncate_text(draw, f"{it['label']} ({it['val_str']})", fonts.get("bold", 20), 260)
        cw_chip = int(draw.textlength(chip, font=fonts.get("bold", 20))) + 28
        if sx + cw_chip > t_x1 - 44:
            break
        draw.rounded_rectangle((sx, sy, sx + cw_chip, sy + 40), radius=8, fill=(235, 229, 215, 255), outline=(180, 172, 156, 255), width=2)
        draw.text((sx + 14, sy + 7), chip, font=fonts.get("bold", 20), fill=ink)
        sx += cw_chip + 12
    hc.add("stamps", "Stempel-Leiste", "list", stamps_box, stamps_cfg)

    # Perforationslinie + Ausstanzungen
    perf_y = t_y0 + 685
    for dx in range(t_x0 + 34, t_x1 - 34, 24):
        draw.line((dx, perf_y, min(t_x1 - 34, dx + 12), perf_y), fill=(170, 162, 146, 255), width=3)
    notch_r = 26
    draw.ellipse((t_x0 - notch_r, perf_y - notch_r, t_x0 + notch_r, perf_y + notch_r), fill=(*bg_rgb, 255))
    draw.ellipse((t_x1 - notch_r, perf_y - notch_r, t_x1 + notch_r, perf_y + notch_r), fill=(*bg_rgb, 255))

    # Zeit-Chart unten
    cy_title = perf_y + 34
    chart_cfg = slots.get("chart_main") or {"chart_type": "auto", "basis": "distance_km"}
    chart_res = _resolve_chart(dataset, chart_cfg, False, privacy)
    chart_box = (t_x0 + 30, cy_title - 6, t_x1 - 30, cy_title + 285)
    draw.text((t_x0 + 44, cy_title), truncate_text(draw, chart_res["title"], fonts.get("mono_bold", 21), 750), font=fonts.get("mono_bold", 21), fill=muted)

    chart_x0, chart_x1 = t_x0 + 44, t_x1 - 44
    chart_y0, chart_y1 = cy_title + 44, cy_title + 248
    labels = chart_res["labels"]
    vals = chart_res["series"][0]["values"] if chart_res["series"] else [0.0] * len(labels)
    max_v = max(vals, default=1.0) or 1.0
    n_m = max(1, len(labels))
    slot_w = (chart_x1 - chart_x0) / n_m
    bar_w = max(8, int(slot_w * 0.62))
    draw.line((chart_x0, chart_y1, chart_x1, chart_y1), fill=(180, 172, 156, 255), width=2)
    peak_idx = max(range(n_m), key=lambda k: vals[k])
    for i, (mlbl, mval) in enumerate(zip(labels, vals)):
        bx0 = int(chart_x0 + i * slot_w + (slot_w - bar_w) / 2)
        bh = int(((chart_y1 - chart_y0 - 28) * (mval / max_v)))
        by0 = chart_y1 - max(4, bh)
        bcol = crimson if i == peak_idx else (30, 58, 95, 255)
        draw.rounded_rectangle((bx0, by0, bx0 + bar_w, chart_y1 - 2), radius=6, fill=bcol)
        if i == peak_idx and mval > 0:
            ptxt = fmt_dec(mval, 1) if chart_res["basis"] in ("duration_h", "avg_delay") else fmt_int(mval)
            pw_t = draw.textlength(ptxt, font=fonts.get("bold", 18))
            draw.text((bx0 + (bar_w - pw_t) / 2, by0 - 24), ptxt, font=fonts.get("bold", 18), fill=crimson)
        lbl_fit = truncate_text(draw, mlbl, fonts.scaled("mono_bold", 18, H, 1350), int(slot_w) + 6)
        lw_t = draw.textlength(lbl_fit, font=fonts.scaled("mono_bold", 18, H, 1350))
        draw.text((bx0 + (bar_w - lw_t) / 2, chart_y1 + 8), lbl_fit, font=fonts.scaled("mono_bold", 18, H, 1350), fill=muted)
    hc.add("chart_main", "Aktivitäts-Diagramm", "chart", chart_box, chart_cfg)

    # Barcode + Rekord-Box
    bc_y = t_y1 - 154
    draw.line((t_x0 + 44, bc_y - 18, t_x1 - 44, bc_y - 18), fill=(215, 208, 194, 255), width=2)
    seed_str = f"{user.get('username', '')}-{int(stats.get('total_distance_km', 0))}-{stats.get('total_trips', 0)}"
    rng = np.random.default_rng(abs(hash(seed_str)) % (2**32))
    bx, bc_end = t_x0 + 44, t_x0 + 470
    while bx < bc_end:
        w_bar = int(rng.choice([2, 3, 5, 7]))
        gap_b = int(rng.choice([2, 3, 5]))
        draw.rectangle((bx, bc_y, min(bc_end, bx + w_bar), bc_y + 78), fill=ink)
        bx += w_bar + gap_b
    code_lbl = "ANONYM" if privacy.get("hide_username") else user.get("username", "USER").upper()[:10]
    draw.text((t_x0 + 44, bc_y + 86), f"TKT-{code_lbl}-{int(stats.get('total_distance_km', 0)):06d}KM", font=fonts.get("mono", 18), fill=muted)

    rx = t_x0 + 506
    hl_box = (rx - 10, bc_y - 8, t_x1 - 30, bc_y + 114)
    hl_cfg = slots.get("highlight_bottom") or {"highlight_type": "longest_trip_km"}
    hl_res = _resolve_highlight(dataset, hl_cfg, privacy, False)
    draw.text((rx, bc_y), truncate_text(draw, hl_res["title"], fonts.get("mono_bold", 18), t_x1 - rx - 44), font=fonts.get("mono_bold", 18), fill=crimson)
    draw.text((rx, bc_y + 26), truncate_text(draw, hl_res["main"], fonts.get("bold", 21), t_x1 - rx - 44), font=fonts.get("bold", 21), fill=ink)
    draw.text((rx, bc_y + 56), truncate_text(draw, hl_res["sub"], fonts.get("regular", 19), t_x1 - rx - 44), font=fonts.get("regular", 19), fill=muted)
    draw.text((rx, bc_y + 86), f"traewelling.de/{handle}", font=fonts.get("mono_bold", 18), fill=(30, 58, 95, 255))
    hc.add("highlight_bottom", "Rekord-Feld", "highlight", hl_box, hl_cfg)

    return bg.convert("RGB"), hc.items


def render_map_poster(
    dataset: dict[str, Any],
    slots: dict[str, dict[str, Any]],
    privacy: dict[str, Any],
    fonts: FontManager,
) -> tuple[Image.Image, list[dict[str, Any]]]:
    W, H = 1200, 1200
    hc = HotspotCollector(W, H)
    bg = make_vertical_gradient(W, H, [(0.0, (10, 15, 28)), (0.65, (15, 23, 42)), (1.0, (7, 11, 20))]).convert("RGBA")

    grid_layer = Image.new("RGBA", (W, H), (0, 0, 0, 0))
    gd = ImageDraw.Draw(grid_layer)
    for gx in range(0, W, 80):
        gd.line((gx, 0, gx, H), fill=(148, 163, 184, 14), width=1)
    for gy in range(0, H, 80):
        gd.line((0, gy, W, gy), fill=(148, 163, 184, 14), width=1)
    bg.alpha_composite(grid_layer)

    user = (dataset.get("users") or [{}])[0]
    stats = user.get("stats") or {}
    handle = _format_user_handle(user, 0, privacy)
    hide_home = bool(privacy.get("hide_home_stops", False))

    map_cfg = slots.get("map_canvas") or {"color_mode": "category", "show_labels": True}
    color_mode = map_cfg.get("color_mode", "category")
    show_labels = bool(map_cfg.get("show_labels", True)) and not hide_home

    map_x0, map_y0, map_x1, map_y1 = 70, 155, W - 70, 835
    polylines = dataset.get("polylines") or []
    hub_points = dataset.get("hub_points") or []

    all_lats, all_lons = [], []
    for p in polylines:
        for lat, lon in p.get("pts") or []:
            all_lats.append(lat)
            all_lons.append(lon)
    for h in hub_points:
        all_lats.append(h["lat"])
        all_lons.append(h["lon"])

    if all_lats and all_lons:
        min_lat, max_lat = float(np.percentile(all_lats, 1)), float(np.percentile(all_lats, 99))
        min_lon, max_lon = float(np.percentile(all_lons, 1)), float(np.percentile(all_lons, 99))
        if abs(max_lat - min_lat) < 0.05:
            min_lat, max_lat = min_lat - 0.1, max_lat + 0.1
        if abs(max_lon - min_lon) < 0.05:
            min_lon, max_lon = min_lon - 0.1, max_lon + 0.1

        mid_lat = (min_lat + max_lat) / 2.0
        cos_lat = max(0.25, math.cos(math.radians(mid_lat)))
        span_x = (max_lon - min_lon) * cos_lat
        span_y = (max_lat - min_lat)
        scale = min((map_x1 - map_x0) / span_x, (map_y1 - map_y0) / span_y) * 0.92
        off_x = map_x0 + ((map_x1 - map_x0) - span_x * scale) / 2.0
        off_y = map_y0 + ((map_y1 - map_y0) - span_y * scale) / 2.0

        def proj(lat: float, lon: float) -> tuple[float, float]:
            return (off_x + (lon - min_lon) * cos_lat * scale, off_y + (max_lat - lat) * scale)

        glow_layer = Image.new("RGBA", (W, H), (0, 0, 0, 0))
        glow_draw = ImageDraw.Draw(glow_layer)
        sharp_layer = Image.new("RGBA", (W, H), (0, 0, 0, 0))
        sharp_draw = ImageDraw.Draw(sharp_layer)

        for p in polylines:
            pts = p.get("pts") or []
            if len(pts) < 2:
                continue
            spts = [proj(lat, lon) for lat, lon in pts]
            if color_mode == "line_color":
                col_hex = p.get("line_color") or p.get("cat_color") or "#38BDF8"
            else:
                col_hex = p.get("cat_color") or p.get("line_color") or "#38BDF8"
            rgb = hex_to_rgb(col_hex)
            glow_draw.line(spts, fill=(*rgb, 130), width=11, joint="curve")
            sharp_draw.line(spts, fill=(*rgb, 240), width=4, joint="curve")

        glow_layer = glow_layer.filter(ImageFilter.GaussianBlur(7))
        bg.alpha_composite(glow_layer)
        bg.alpha_composite(sharp_layer)

        hub_layer = Image.new("RGBA", (W, H), (0, 0, 0, 0))
        hd = ImageDraw.Draw(hub_layer)
        placed_labels: list[tuple[int, int, int, int]] = []
        max_v = max((h["visits"] for h in hub_points), default=1)
        for idx, h in enumerate(hub_points[:12]):
            px, py = proj(h["lat"], h["lon"])
            if not (map_x0 - 20 <= px <= map_x1 + 20 and map_y0 - 20 <= py <= map_y1 + 20):
                continue
            rad = 6 + int(8 * (h["visits"] / max(1, max_v)))
            hd.ellipse((px - rad - 4, py - rad - 4, px + rad + 4, py + rad + 4), fill=(56, 189, 248, 70))
            hd.ellipse((px - rad, py - rad, px + rad, py + rad), fill=(255, 255, 255, 255), outline=(15, 23, 42, 255), width=2)

            if show_labels and idx < 6:
                short_name = clean_text(h["name"]).replace(" Hbf", "").replace(" (Main)", "")
                f_lbl = fonts.get("bold", 20)
                tw = int(hd.textlength(short_name, font=f_lbl))
                lx, ly = int(px + rad + 8), int(py - 12)
                if lx + tw > map_x1:
                    lx = int(px - rad - 8 - tw)
                cand = (lx - 4, ly - 2, lx + tw + 4, ly + 24)
                if not any(not (cand[2] < b[0] or cand[0] > b[2] or cand[3] < b[1] or cand[1] > b[3]) for b in placed_labels):
                    hd.rounded_rectangle(cand, radius=6, fill=(15, 23, 42, 185))
                    hd.text((lx, ly), short_name, font=f_lbl, fill=(226, 232, 240, 255))
                    placed_labels.append(cand)
        bg.alpha_composite(hub_layer)

    draw = ImageDraw.Draw(bg, "RGBA")
    draw.text((64, 52), truncate_text(draw, handle, fonts.get("black", 52), 680), font=fonts.get("black", 52), fill=(255, 255, 255, 255))
    draw.text((64, 114), f"{dataset['period_label']}   •   {dataset['date_range_str']}", font=fonts.get("medium", 24), fill=(148, 163, 184, 255))

    leg_x = W - 64
    for cname in ("Fernverkehr", "Regionalzug", "S-Bahn"):
        rgb = hex_to_rgb(CATEGORY_COLORS[cname])
        tw = int(draw.textlength(cname, font=fonts.get("medium", 20)))
        leg_x -= (tw + 38)
        draw.line((leg_x, 76, leg_x + 20, 76), fill=(*rgb, 255), width=5)
        draw.text((leg_x + 26, 63), cname, font=fonts.get("medium", 20), fill=(203, 213, 225, 255))

    if int(stats.get("total_trips", 0)) == 0:
        _draw_empty_notice(bg, fonts, f"Keine sichtbaren Fahrten für {handle} im gewählten Zeitraum", dark=True)
        return bg.convert("RGB"), hc.items

    hc.add("map_canvas", "Karten-Stil & Labels", "map_style", (54, 150, W - 54, 860), map_cfg)

    draw_rounded_panel(bg, (54, 890, W - 54, H - 54), radius=30, fill=(15, 23, 42, 225), outline=(148, 163, 184, 65), outline_width=2)
    draw = ImageDraw.Draw(bg, "RGBA")

    default_cols = [
        {"metric": "distance_km", "basis": "total"},
        {"metric": "duration", "basis": "total"},
        {"metric": "trips", "basis": "total"},
        {"metric": "unique_stops", "basis": "total"},
    ]
    col_accents = [(56, 189, 248), (244, 114, 182), (255, 255, 255), (52, 211, 153)]
    sw = (W - 168) // 4
    for i in range(4):
        sid = f"kpi_{i + 1}"
        k_cfg = slots.get(sid) or default_cols[i]
        k_res = _resolve_kpi_for_stats(stats, {}, k_cfg, False, privacy)
        sx = 84 + i * sw
        draw.text((sx, 922), truncate_text(draw, k_res["badge"], fonts.get("bold", 20), sw - 16), font=fonts.get("bold", 20), fill=(148, 163, 184, 255))
        draw.text((sx, 954), truncate_text(draw, k_res["value"], fonts.get("black", 40), sw - 16), font=fonts.get("black", 40), fill=(*col_accents[i], 255))
        hc.add(sid, f"Karten-KPI {i + 1}", "kpi", (sx - 8, 912, sx + sw - 8, 1018), k_cfg)

    draw.line((84, 1028, W - 84, 1028), fill=(148, 163, 184, 48), width=2)

    hl_cfg = slots.get("highlight_footer") or {"highlight_type": "longest_trip_km"}
    hl_res = _resolve_highlight(dataset, hl_cfg, privacy, False)
    draw.text((84, 1054), truncate_text(draw, f"{hl_res['title']}: {hl_res['main']}", fonts.get("medium", 23), 780), font=fonts.get("medium", 23), fill=(226, 232, 240, 255))
    wm = "traewelling.de"
    wmw = draw.textlength(wm, font=fonts.get("bold", 24))
    draw.text((W - 84 - wmw, 1054), wm, font=fonts.get("bold", 24), fill=(56, 189, 248, 255))
    sub_note = f"Pünktlichkeit (< 6 Min.): {fmt_dec(_get_punctuality_pct(stats, 6), 1)} %   •   Aktionsradius: {fmt_dec(stats.get('action_radius_km', 0.0), 1)} km   •   Ø {fmt_dec(stats.get('avg_speed_kmh', 0.0), 1)} km/h"
    draw.text((84, 1094), truncate_text(draw, sub_note, fonts.get("regular", 21), W - 168), font=fonts.get("regular", 21), fill=(148, 163, 184, 255))
    hc.add("highlight_footer", "Fußzeilen-Highlight", "highlight", (74, 1044, W - 74, 1134), hl_cfg)

    return bg.convert("RGB"), hc.items


def render_bento_light(
    dataset: dict[str, Any],
    slots: dict[str, dict[str, Any]],
    privacy: dict[str, Any],
    fonts: FontManager,
) -> tuple[Image.Image, list[dict[str, Any]]]:
    W, H = 1080, 1920
    hc = HotspotCollector(W, H)
    bg = Image.new("RGBA", (W, H), (240, 244, 248, 255))
    primary, accent = (0, 68, 136), (230, 57, 0)
    ink, muted = (22, 34, 52, 255), (96, 112, 132, 255)
    card_fill, card_border = (255, 255, 255, 255), (218, 227, 236, 255)

    user = (dataset.get("users") or [{}])[0]
    stats = user.get("stats") or {}
    handle = _format_user_handle(user, 0, privacy)
    pad, gap = 54, 24
    half_w = (W - 2 * pad - gap) // 2

    # 1. Header
    draw_rounded_panel(bg, (pad, 56, W - pad, 206), radius=28, fill=card_fill, outline=card_border, outline_width=2, shadow=True)
    draw = ImageDraw.Draw(bg, "RGBA")
    draw.text((pad + 34, 82), truncate_text(draw, handle, fonts.get("black", 50), W - 2 * pad - 240), font=fonts.get("black", 50), fill=(*primary, 255))
    draw.text((pad + 34, 148), truncate_text(draw, f"{dataset['period_label']}   •   {dataset['date_range_str']}", fonts.get("medium", 25), W - 2 * pad - 68), font=fonts.get("medium", 25), fill=muted)
    b_txt = f"{fmt_int(stats.get('total_points', 0))} Pkt."
    bw = int(draw.textlength(b_txt, font=fonts.get("bold", 24))) + 40
    draw.rounded_rectangle((W - pad - 34 - bw, 98, W - pad - 34, 152), radius=14, fill=(238, 245, 250, 255))
    draw.text((W - pad - 34 - bw + 20, 111), b_txt, font=fonts.get("bold", 24), fill=(*primary, 255))

    if int(stats.get("total_trips", 0)) == 0:
        _draw_empty_notice(bg, fonts, f"Keine sichtbaren Fahrten für {handle} im gewählten Zeitraum", dark=False)
        return bg.convert("RGB"), hc.items

    # 2. Hero Card
    y2 = 234
    hero_box = (pad, y2, W - pad, y2 + 250)
    hero_cfg = slots.get("hero") or {"metric": "distance_km", "basis": "total"}
    hero_res = _resolve_kpi_for_stats(stats, {}, hero_cfg, False, privacy)
    draw_rounded_panel(bg, hero_box, radius=30, fill=(*primary, 255), shadow=True)
    draw = ImageDraw.Draw(bg, "RGBA")
    draw.text((pad + 38, y2 + 30), truncate_text(draw, hero_res["title"], fonts.get("bold", 23), W - 2 * pad - 76), font=fonts.get("bold", 23), fill=(186, 218, 248, 255))
    draw.text((pad + 36, y2 + 68), truncate_text(draw, hero_res["value"], fonts.get("black", 96), W - 2 * pad - 72), font=fonts.get("black", 96), fill=(255, 255, 255, 255))
    draw.text((pad + 38, y2 + 190), truncate_text(draw, f"{hero_res['sub']}   •   {hero_res['pill']}", fonts.get("medium", 25), W - 2 * pad - 76), font=fonts.get("medium", 25), fill=(219, 234, 254, 255))
    hc.add("hero", "Hero-Kennzahl", "kpi", hero_box, hero_cfg)

    # 3. Zwei mittlere KPI-Karten
    y3 = y2 + 274
    k1_box = (pad, y3, pad + half_w, y3 + 195)
    k2_box = (pad + half_w + gap, y3, W - pad, y3 + 195)
    k1_cfg = slots.get("kpi_1") or {"metric": "trips", "basis": "total"}
    k2_cfg = slots.get("kpi_2") or {"metric": "duration", "basis": "total"}
    k1_res = _resolve_kpi_for_stats(stats, {}, k1_cfg, False, privacy)
    k2_res = _resolve_kpi_for_stats(stats, {}, k2_cfg, False, privacy)

    draw_rounded_panel(bg, k1_box, radius=26, fill=card_fill, outline=card_border, outline_width=2, shadow=True)
    draw_rounded_panel(bg, k2_box, radius=26, fill=card_fill, outline=card_border, outline_width=2, shadow=True)
    draw = ImageDraw.Draw(bg, "RGBA")
    draw.text((pad + 32, y3 + 26), truncate_text(draw, k1_res["title"], fonts.get("bold", 21), half_w - 64), font=fonts.get("bold", 21), fill=muted)
    draw.text((pad + 32, y3 + 64), truncate_text(draw, k1_res["value"], fonts.get("black", 58), half_w - 64), font=fonts.get("black", 58), fill=ink)
    draw.text((pad + 32, y3 + 142), truncate_text(draw, k1_res["sub"], fonts.get("regular", 22), half_w - 64), font=fonts.get("regular", 22), fill=muted)
    hc.add("kpi_1", "KPI Links", "kpi", k1_box, k1_cfg)

    rx = pad + half_w + gap
    draw.text((rx + 32, y3 + 26), truncate_text(draw, k2_res["title"], fonts.get("bold", 21), half_w - 64), font=fonts.get("bold", 21), fill=muted)
    draw.text((rx + 32, y3 + 64), truncate_text(draw, k2_res["value"], fonts.get("black", 56), half_w - 64), font=fonts.get("black", 56), fill=(*accent, 255))
    draw.text((rx + 32, y3 + 142), truncate_text(draw, k2_res["sub"], fonts.get("regular", 21), half_w - 64), font=fonts.get("regular", 21), fill=muted)
    hc.add("kpi_2", "KPI Rechts", "kpi", k2_box, k2_cfg)

    # 4. Zeit-Chart Bento Card
    y4 = y3 + 219
    c_box = (pad, y4, W - pad, y4 + 315)
    c_cfg = slots.get("chart_main") or {"chart_type": "auto", "basis": "distance_km"}
    c_res = _resolve_chart(dataset, c_cfg, False, privacy)
    draw_rounded_panel(bg, c_box, radius=26, fill=card_fill, outline=card_border, outline_width=2, shadow=True)
    draw = ImageDraw.Draw(bg, "RGBA")
    draw.text((pad + 34, y4 + 26), truncate_text(draw, c_res["title"], fonts.get("bold", 23), W - 2 * pad - 68), font=fonts.get("bold", 23), fill=(*primary, 255))

    labels = c_res["labels"]
    vals = c_res["series"][0]["values"] if c_res["series"] else [0.0] * len(labels)
    max_m = max(vals, default=1.0) or 1.0
    cx0, cx1 = pad + 38, W - pad - 38
    cy0, cy1 = y4 + 80, y4 + 258
    n_l = max(1, len(labels))
    slot_w = (cx1 - cx0) / n_l
    bw_m = max(10, int(slot_w * 0.58))
    peak_i = max(range(n_l), key=lambda k: vals[k])

    for i, (mlbl, mval) in enumerate(zip(labels, vals)):
        bx0 = int(cx0 + i * slot_w + (slot_w - bw_m) / 2)
        bh = int((cy1 - cy0 - 20) * (mval / max_m))
        by0 = cy1 - max(6, bh)
        col_b = (*accent, 255) if i == peak_i else (*primary, 220)
        draw.rounded_rectangle((bx0, by0, bx0 + bw_m, cy1), radius=8, fill=col_b)
        if i == peak_i and mval > 0:
            pt = fmt_dec(mval, 1) if c_res["basis"] in ("duration_h", "avg_delay") else fmt_int(mval)
            ptw = draw.textlength(pt, font=fonts.get("bold", 19))
            draw.text((bx0 + (bw_m - ptw) / 2, by0 - 26), pt, font=fonts.get("bold", 19), fill=(*accent, 255))
        lbl_fit = truncate_text(draw, mlbl, fonts.get("medium", 18), int(slot_w) + 6)
        ltw = draw.textlength(lbl_fit, font=fonts.get("medium", 18))
        draw.text((bx0 + (bw_m - ltw) / 2, cy1 + 10), lbl_fit, font=fonts.get("medium", 18), fill=muted)
    hc.add("chart_main", "Aktivitäts-Diagramm", "chart", c_box, c_cfg)

    # 5. Gauge & Verkehrsmittel
    y5, h5 = y4 + 339, 325
    g_box = (pad, y5, pad + half_w, y5 + h5)
    b_box = (rx, y5, W - pad, y5 + h5)
    g_cfg = slots.get("gauge_left") or {"metric": "punctuality_donut", "threshold": 6}
    b_cfg = slots.get("bars_right") or {"metric": "category_mix", "basis": "distance_km"}
    g_res = _resolve_gauge_or_bars(dataset, g_cfg, False)
    b_res = _resolve_gauge_or_bars(dataset, b_cfg, False)

    draw_rounded_panel(bg, g_box, radius=26, fill=card_fill, outline=card_border, outline_width=2, shadow=True)
    draw_rounded_panel(bg, b_box, radius=26, fill=card_fill, outline=card_border, outline_width=2, shadow=True)

    def _render_bento_gauge_or_bars(box_x0: int, res: dict[str, Any]) -> None:
        d_local = ImageDraw.Draw(bg, "RGBA")
        segs = res.get("segments") or []
        if res["mode"] == "donut" and segs:
            d_local.text((box_x0 + 26, y5 + 24), truncate_text(d_local, res["title"], fonts.get("bold", 21), half_w - 140), font=fonts.get("bold", 21), fill=(*primary, 255))
            rt_lbl = f"{fmt_int(res.get('realtime_count', 0))} Live"
            f_rt = fonts.get("medium", 18)
            rtw = d_local.textlength(rt_lbl, font=f_rt)
            d_local.text((box_x0 + half_w - 24 - rtw, y5 + 26), rt_lbl, font=f_rt, fill=muted)

            gc = (box_x0 + 104, y5 + 166)
            draw_multi_donut_gauge(bg, gc, radius=78, thickness=21, segments=segs, bg_color=(226, 232, 240, 255), sep_color=card_fill)
            d_local = ImageDraw.Draw(bg, "RGBA")
            ptxt = f"{fmt_dec(res['pct'], 1)}%"
            f_ctr = fonts.get("black", 27)
            pw_g = d_local.textlength(ptxt, font=f_ctr)
            d_local.text((gc[0] - pw_g / 2, gc[1] - 24), ptxt, font=f_ctr, fill=ink)
            c_sub = str(res.get("center_sub") or "")
            if c_sub:
                f_csub = fonts.get("medium", 18)
                csw = d_local.textlength(c_sub, font=f_csub)
                d_local.text((gc[0] - csw / 2, gc[1] + 8), c_sub, font=f_csub, fill=muted)

            sub_str = str(res.get("sub") or "")
            f_sub = fonts.get("medium", 18)
            dw_g = d_local.textlength(sub_str, font=f_sub)
            d_local.text((gc[0] - dw_g / 2, y5 + 268), sub_str, font=f_sub, fill=muted)

            leg_x = box_x0 + 202
            leg_right = box_x0 + half_w - 24
            f_lbl = fonts.get("medium", 18)
            f_pct = fonts.get("bold", 18)
            for idx_s, seg in enumerate(segs[:7]):
                ry = y5 + 64 + idx_s * 34
                rgb = hex_to_rgb(str(seg.get("color") or "#64748B"))
                d_local.rounded_rectangle((leg_x, ry + 5, leg_x + 12, ry + 17), radius=3, fill=(*rgb, 255))
                cnt_s = int(seg.get("count") or 0)
                pct_s = float(seg.get("pct") or 0.0)
                pstr = "0%" if cnt_s <= 0 else ("<0,1%" if pct_s < 0.1 else f"{fmt_dec(pct_s, 1)}%")
                pw_s = d_local.textlength(pstr, font=f_pct)
                d_local.text((leg_right - pw_s, ry), pstr, font=f_pct, fill=ink)
                lbl_max_w = max(40, int(leg_right - pw_s - (leg_x + 20) - 8))
                d_local.text((leg_x + 20, ry), truncate_text(d_local, str(seg.get("label") or ""), f_lbl, lbl_max_w), font=f_lbl, fill=muted)
        elif res["mode"] == "donut":
            d_local.text((box_x0 + 32, y5 + 26), truncate_text(d_local, res["title"], fonts.get("bold", 21), half_w - 64), font=fonts.get("bold", 21), fill=(*primary, 255))
            gc = (box_x0 + half_w // 2, y5 + 178)
            draw_donut_gauge(bg, gc, radius=86, thickness=22, pct=res["pct"], fg_color=res["fg"], bg_color=(226, 232, 240, 255))
            d_local = ImageDraw.Draw(bg, "RGBA")
            ptxt = f"{fmt_dec(res['pct'], 1)}%"
            pw_g = d_local.textlength(ptxt, font=fonts.get("black", 36))
            d_local.text((gc[0] - pw_g / 2, gc[1] - 24), ptxt, font=fonts.get("black", 36), fill=ink)
            dw_g = d_local.textlength(res["sub"], font=fonts.get("medium", 21))
            d_local.text((gc[0] - dw_g / 2, y5 + 278), res["sub"], font=fonts.get("medium", 21), fill=muted)
        else:
            d_local.text((box_x0 + 32, y5 + 26), truncate_text(d_local, res["title"], fonts.get("bold", 21), half_w - 64), font=fonts.get("bold", 21), fill=(*primary, 255))
            bars = (res.get("bars") or [])[:4]
            tot = sum(v for _, v, _ in bars) or 1.0
            for i, (cname, val, chex) in enumerate(bars):
                cy = y5 + 74 + i * 58
                pct = 100.0 * val / tot
                d_local.text((box_x0 + 32, cy), truncate_text(d_local, cname, fonts.get("bold", 21), half_w - 135), font=fonts.get("bold", 21), fill=ink)
                pstr = f"{fmt_dec(pct, 0)}%"
                pw_c = d_local.textlength(pstr, font=fonts.get("bold", 21))
                d_local.text((box_x0 + half_w - 32 - pw_c, cy), pstr, font=fonts.get("bold", 21), fill=muted)
                rgb = hex_to_rgb(chex)
                d_local.rounded_rectangle((box_x0 + 32, cy + 32, box_x0 + half_w - 32, cy + 44), radius=6, fill=(226, 232, 240, 255))
                bw_c = int((half_w - 64) * (val / tot))
                d_local.rounded_rectangle((box_x0 + 32, cy + 32, box_x0 + 32 + max(10, bw_c), cy + 44), radius=6, fill=(*rgb, 255))

    _render_bento_gauge_or_bars(pad, g_res)
    _render_bento_gauge_or_bars(rx, b_res)
    hc.add("gauge_left", "Gauge / Verteilung Links", "gauge", g_box, g_cfg)
    hc.add("bars_right", "Verteilung Rechts", "gauge", b_box, b_cfg)

    # 6. Top-Listen Split Card
    y6, h6 = y5 + h5 + 24, 290
    split_box = (pad, y6, W - pad, y6 + h6)
    draw_rounded_panel(bg, split_box, radius=26, fill=card_fill, outline=card_border, outline_width=2, shadow=True)
    draw = ImageDraw.Draw(bg, "RGBA")
    mid_x = W // 2
    draw.line((mid_x, y6 + 28, mid_x, y6 + h6 - 28), fill=card_border, width=2)

    ll_cfg = slots.get("list_left") or {"list_type": "top_stops", "basis": "trips", "include_via": False}
    lr_cfg = slots.get("list_right") or {"list_type": "top_locos", "basis": "distance_km"}
    ll_res = _resolve_list(dataset, ll_cfg, privacy, False)
    lr_res = _resolve_list(dataset, lr_cfg, privacy, False)

    draw.text((pad + 32, y6 + 26), truncate_text(draw, ll_res["title"], fonts.get("bold", 21), half_w - 64), font=fonts.get("bold", 21), fill=(*primary, 255))
    for i, it in enumerate(ll_res["items"][:4]):
        ry = y6 + 72 + i * 50
        draw.text((pad + 32, ry), f"{i + 1}. {truncate_text(draw, it['label'], fonts.get('medium', 22), half_w - 130)}", font=fonts.get("medium", 22), fill=ink)
        csw = draw.textlength(it["val_str"], font=fonts.get("bold", 22))
        draw.text((mid_x - 28 - csw, ry), it["val_str"], font=fonts.get("bold", 22), fill=(*primary, 255))
    hc.add("list_left", "Linke Rangliste", "list", (pad, y6, mid_x, y6 + h6), ll_cfg)

    draw.text((mid_x + 32, y6 + 26), truncate_text(draw, lr_res["title"], fonts.get("bold", 21), half_w - 64), font=fonts.get("bold", 21), fill=(*primary, 255))
    for i, it in enumerate(lr_res["items"][:4]):
        ry = y6 + 72 + i * 50
        draw.text((mid_x + 32, ry), f"{i + 1}. {truncate_text(draw, it['label'], fonts.get('medium', 22), half_w - 150)}", font=fonts.get("medium", 22), fill=ink)
        ksw = draw.textlength(it["val_str"], font=fonts.get("bold", 21))
        draw.text((W - pad - 32 - ksw, ry), it["val_str"], font=fonts.get("bold", 21), fill=(*accent, 255))
    hc.add("list_right", "Rechte Rangliste", "list", (mid_x, y6, W - pad, y6 + h6), lr_cfg)

    # 7. Highlight Footer
    y7 = y6 + h6 + 24
    hl_box = (pad, y7, W - pad, y7 + 136)
    hl_cfg = slots.get("highlight_bottom") or {"highlight_type": "longest_trip_km"}
    hl_res = _resolve_highlight(dataset, hl_cfg, privacy, False)
    draw_rounded_panel(bg, hl_box, radius=24, fill=(238, 245, 250, 255), outline=(184, 212, 236, 255), outline_width=2)
    draw = ImageDraw.Draw(bg, "RGBA")
    draw.text((pad + 32, y7 + 22), truncate_text(draw, hl_res["title"], fonts.get("bold", 21), W - 2 * pad - 64), font=fonts.get("bold", 21), fill=(*primary, 255))
    draw.text((pad + 32, y7 + 56), truncate_text(draw, hl_res["main"], fonts.get("black", 26), W - 2 * pad - 64), font=fonts.get("black", 26), fill=ink)
    draw.text((pad + 32, y7 + 94), truncate_text(draw, hl_res["sub"], fonts.get("regular", 21), W - 2 * pad - 64), font=fonts.get("regular", 21), fill=muted)
    hc.add("highlight_bottom", "Rekord-Karte", "highlight", hl_box, hl_cfg)

    ft = f"traewelling.de   •   {handle}   •   Träwelling Recap"
    ftw = draw.textlength(ft, font=fonts.get("medium", 22))
    draw.text(((W - ftw) / 2, H - 56), ft, font=fonts.get("medium", 22), fill=muted)

    return bg.convert("RGB"), hc.items


# =============================================================================
# MULTI-USER DESIGNS (5 LAYOUTS + HOTSPOTS, MAX 4 USER)
# =============================================================================

def render_versus_battle(
    dataset: dict[str, Any],
    slots: dict[str, dict[str, Any]],
    privacy: dict[str, Any],
    fonts: FontManager,
) -> tuple[Image.Image, list[dict[str, Any]]]:
    W, H = 1080, 1920
    hc = HotspotCollector(W, H)
    users = dataset.get("users") or []
    u1 = users[0] if len(users) >= 1 else {"username": "user1", "stats": {}, "color_dark": USER_PALETTE[0]}
    u2 = users[1] if len(users) >= 2 else {"username": "user2", "stats": {}, "color_dark": USER_PALETTE[1]}
    s1 = u1.get("stats") or {}
    s2 = u2.get("stats") or {}
    c1 = hex_to_rgb(u1.get("color_dark", USER_PALETTE[0]))
    c2 = hex_to_rgb(u2.get("color_dark", USER_PALETTE[1]))
    h1 = _format_user_handle(u1, 0, privacy)
    h2 = _format_user_handle(u2, 1, privacy)

    bg = make_vertical_gradient(W, H, [(0.0, (9, 13, 28)), (0.5, (14, 21, 44)), (1.0, (8, 11, 22))]).convert("RGBA")
    add_radial_glow(bg, (160, 340), 460, c1, max_alpha=72)
    add_radial_glow(bg, (W - 160, 340), 460, c2, max_alpha=72)
    add_radial_glow(bg, (W // 2, 1440), 420, (253, 224, 71), max_alpha=36)

    draw = ImageDraw.Draw(bg, "RGBA")
    pad = 56
    pill_txt = f"{dataset['period_label']}   •   {dataset['date_range_str']}"
    f_pill = fonts.get("bold", 25)
    pw = min(W - 2 * pad, int(draw.textlength(pill_txt, font=f_pill)) + 56)
    px0 = (W - pw) // 2
    draw_rounded_panel(bg, (px0, 68, px0 + pw, 122), radius=27, fill=(255, 255, 255, 22), outline=(255, 255, 255, 65), outline_width=2)
    draw = ImageDraw.Draw(bg, "RGBA")
    draw.text((px0 + 28, 79), truncate_text(draw, pill_txt, f_pill, pw - 56), font=f_pill, fill=(226, 232, 240, 255))

    y_duel, card_h = 152, 240
    card_w = (W - 2 * pad - 28) // 2
    rx0 = W - pad - card_w
    draw_rounded_panel(bg, (pad, y_duel, pad + card_w, y_duel + card_h), radius=30, fill=(255, 255, 255, 16), outline=(*c1, 150), outline_width=3)
    draw_rounded_panel(bg, (rx0, y_duel, W - pad, y_duel + card_h), radius=30, fill=(255, 255, 255, 16), outline=(*c2, 150), outline_width=3)
    draw = ImageDraw.Draw(bg, "RGBA")

    init1 = clean_text(h1.lstrip("@"))[:1].upper() or "1"
    draw.ellipse((pad + 28, y_duel + 26, pad + 84, y_duel + 82), fill=(*c1, 255))
    iw1 = draw.textlength(init1, font=fonts.get("black", 32))
    draw.text((pad + 56 - iw1 / 2, y_duel + 35), init1, font=fonts.get("black", 32), fill=(9, 13, 28, 255))
    draw.text((pad + 100, y_duel + 34), truncate_text(draw, h1, fonts.get("black", 33), card_w - 124), font=fonts.get("black", 33), fill=(255, 255, 255, 255))
    draw.text((pad + 28, y_duel + 108), f"{fmt_int(s1.get('total_distance_km', 0))} km", font=fonts.get("black", 50), fill=(*c1, 255))
    draw.text((pad + 28, y_duel + 178), f"{fmt_int(s1.get('total_trips', 0))} Fahrten  •  {fmt_duration_short(s1.get('total_duration_min', 0))}", font=fonts.get("medium", 22), fill=(203, 213, 225, 255))

    init2 = clean_text(h2.lstrip("@"))[:1].upper() or "2"
    draw.ellipse((rx0 + 46, y_duel + 26, rx0 + 102, y_duel + 82), fill=(*c2, 255))
    iw2 = draw.textlength(init2, font=fonts.get("black", 32))
    draw.text((rx0 + 74 - iw2 / 2, y_duel + 35), init2, font=fonts.get("black", 32), fill=(9, 13, 28, 255))
    draw.text((rx0 + 116, y_duel + 34), truncate_text(draw, h2, fonts.get("black", 33), card_w - 138), font=fonts.get("black", 33), fill=(255, 255, 255, 255))
    draw.text((rx0 + 46, y_duel + 108), f"{fmt_int(s2.get('total_distance_km', 0))} km", font=fonts.get("black", 50), fill=(*c2, 255))
    draw.text((rx0 + 46, y_duel + 178), f"{fmt_int(s2.get('total_trips', 0))} Fahrten  •  {fmt_duration_short(s2.get('total_duration_min', 0))}", font=fonts.get("medium", 22), fill=(203, 213, 225, 255))

    vs_cx, vs_cy, vs_r = W // 2, y_duel + card_h // 2, 42
    draw.ellipse((vs_cx - vs_r, vs_cy - vs_r, vs_cx + vs_r, vs_cy + vs_r), fill=(15, 23, 42, 255), outline=(255, 255, 255, 190), width=3)
    vsw = draw.textlength("VS", font=fonts.get("black", 32))
    draw.text((vs_cx - vsw / 2, vs_cy - 20), "VS", font=fonts.get("black", 32), fill=(255, 255, 255, 255))

    if (dataset.get("combined") or {}).get("total_trips", 0) == 0:
        _draw_empty_notice(bg, fonts, "Keine sichtbaren Fahrten im gewählten Zeitraum", dark=True)
        return bg.convert("RGB"), hc.items

    # Direktvergleich (6 einzeln anklickbare Zeilen)
    y_cmp = 424
    draw_rounded_panel(bg, (pad, y_cmp, W - pad, y_cmp + 740), radius=30, fill=(255, 255, 255, 14), outline=(255, 255, 255, 38), outline_width=2)
    draw = ImageDraw.Draw(bg, "RGBA")
    draw.text((pad + 34, y_cmp + 26), "DIREKTVERGLEICH", font=fonts.get("bold", 24), fill=(148, 163, 184, 255))

    default_vs = [
        {"metric": "distance_km", "basis": "total"},
        {"metric": "trips", "basis": "total"},
        {"metric": "duration", "basis": "total"},
        {"metric": "unique_stops", "basis": "total"},
        {"metric": "avg_speed", "basis": "total"},
        {"metric": "punctuality", "threshold": 6},
    ]
    bx0, bx1 = pad + 34, W - pad - 34
    bar_total_w = bx1 - bx0
    row_y = y_cmp + 78
    multi_info = dataset.get("multi") or {}
    for i in range(6):
        sid = f"vs_row_{i + 1}"
        rcfg = slots.get(sid) or default_vs[i]
        r1 = _resolve_kpi_for_stats(s1, multi_info, rcfg, True, privacy)
        r2 = _resolve_kpi_for_stats(s2, multi_info, rcfg, True, privacy)
        v1, v2 = max(0.0, float(r1["raw"])), max(0.0, float(r2["raw"]))
        lbl = truncate_text(draw, r1["title"], fonts.get("bold", 19), 340)
        lw = draw.textlength(lbl, font=fonts.get("bold", 19))
        draw.text((W // 2 - lw / 2, row_y + 4), lbl, font=fonts.get("bold", 19), fill=(148, 163, 184, 255))

        col_s1 = (255, 255, 255, 255) if v1 >= v2 else (148, 163, 184, 255)
        col_s2 = (255, 255, 255, 255) if v2 >= v1 else (148, 163, 184, 255)
        draw.text((bx0, row_y), truncate_text(draw, r1["value"], fonts.get("black", 28), 260), font=fonts.get("black", 28), fill=col_s1)
        s2_fit = truncate_text(draw, r2["value"], fonts.get("black", 28), 260)
        s2w = draw.textlength(s2_fit, font=fonts.get("black", 28))
        draw.text((bx1 - s2w, row_y), s2_fit, font=fonts.get("black", 28), fill=col_s2)

        tot = (v1 + v2) if (v1 + v2) > 0 else 1.0
        w1 = max(24, min(bar_total_w - 28, int(bar_total_w * (v1 / tot))))
        by, bh = row_y + 44, 22
        draw.rounded_rectangle((bx0, by, bx0 + w1 - 4, by + bh), radius=11, fill=(*c1, 240 if v1 >= v2 else 145))
        draw.rounded_rectangle((bx0 + w1 + 4, by, bx1, by + bh), radius=11, fill=(*c2, 240 if v2 >= v1 else 145))

        hc.add(sid, f"Vergleichszeile {i + 1}", "kpi", (pad + 16, row_y - 8, W - pad - 16, row_y + 78), rcfg)
        row_y += 108

    # Goldene Gemeinsam-Box
    y_syn = 1192
    gold = (253, 224, 71)
    syn_box = (pad, y_syn, W - pad, y_syn + 345)
    draw_rounded_panel(bg, syn_box, radius=30, fill=(253, 224, 71, 22), outline=(*gold, 140), outline_width=2)
    draw = ImageDraw.Draw(bg, "RGBA")
    draw.text((pad + 34, y_syn + 26), "GEMEINSAM UNTERWEGS (GETEILTE FAHRTEN)", font=fonts.get("bold", 23), fill=(*gold, 255))

    syn_cols = [
        ("ZUSAMMEN GEFAHREN", f"{fmt_int(multi_info.get('shared_distance_km', 0))} km", f"in {fmt_int(multi_info.get('shared_trips_count', 0))} Fahrten"),
        ("GEMEINSAME ZEIT", fmt_duration_short(multi_info.get("shared_duration_min", 0)), f"{fmt_int(multi_info.get('common_lines_count', 0))} gemeinsame Linien"),
        ("SCHNITTMENGE", f"{fmt_int(multi_info.get('common_stops_count', 0))} Hst.", f"von {fmt_int(multi_info.get('combined_unique_stops', 0))} gesamt"),
    ]
    sw = (W - 2 * pad - 68) // 3
    for i, (sl, sv, ss) in enumerate(syn_cols):
        sx = pad + 34 + i * sw
        draw.text((sx, y_syn + 74), sl, font=fonts.get("bold", 19), fill=(254, 240, 138, 220))
        draw.text((sx, y_syn + 104), sv, font=fonts.get("black", 40), fill=(255, 255, 255, 255))
        draw.text((sx, y_syn + 160), ss, font=fonts.get("regular", 21), fill=(226, 232, 240, 220))

    draw.line((pad + 34, y_syn + 206, W - pad - 34, y_syn + 206), fill=(253, 224, 71, 80), width=2)
    syn_hl_cfg = slots.get("highlight_shared") or {"highlight_type": "longest_shared_trip"}
    syn_hl_res = _resolve_highlight(dataset, syn_hl_cfg, privacy, True)
    draw.text((pad + 34, y_syn + 224), truncate_text(draw, syn_hl_res["title"], fonts.get("bold", 20), W - 2 * pad - 68), font=fonts.get("bold", 20), fill=(*gold, 255))
    draw.text((pad + 34, y_syn + 256), truncate_text(draw, syn_hl_res["main"], fonts.get("black", 26), W - 2 * pad - 68), font=fonts.get("black", 26), fill=(255, 255, 255, 255))
    draw.text((pad + 34, y_syn + 296), truncate_text(draw, syn_hl_res["sub"], fonts.get("regular", 21), W - 2 * pad - 68), font=fonts.get("regular", 21), fill=(226, 232, 240, 220))
    hc.add("highlight_shared", "Gemeinsam-Highlight", "highlight", syn_box, syn_hl_cfg)

    # Favoriten-Boxen unten (oder benutzerdefinierte Liste)
    y_fav, fav_h = 1564, 240
    fav_cfg = slots.get("favorites_pair")
    if isinstance(fav_cfg, dict) and fav_cfg.get("list_type"):
        full_box = (pad, y_fav, W - pad, y_fav + fav_h)
        draw_rounded_panel(bg, full_box, radius=26, fill=(255, 255, 255, 14), outline=(255, 255, 255, 42), outline_width=2)
        draw = ImageDraw.Draw(bg, "RGBA")
        f_res = _resolve_list(dataset, fav_cfg, privacy, True)
        draw.text((pad + 30, y_fav + 22), truncate_text(draw, f_res["title"], fonts.get("bold", 22), W - 2 * pad - 60), font=fonts.get("bold", 22), fill=(253, 224, 71, 255))
        f_items = f_res["items"][:4]
        col_half = (W - 2 * pad - 80) // 2
        for idx_it, it in enumerate(f_items):
            col_i, row_i = idx_it // 2, idx_it % 2
            ix = pad + 30 + col_i * (col_half + 20)
            iy = y_fav + 66 + row_i * 76
            draw.text((ix, iy), truncate_text(draw, f"{idx_it + 1}. {it['label']}", fonts.get("bold", 22), col_half - 125), font=fonts.get("bold", 22), fill=(255, 255, 255, 255))
            vw = draw.textlength(it["val_str"], font=fonts.get("black", 22))
            draw.text((ix + col_half - vw, iy), it["val_str"], font=fonts.get("black", 22), fill=(56, 189, 248, 255))
            draw.text((ix + 24, iy + 32), truncate_text(draw, it.get("sub") or "", fonts.get("regular", 18), col_half - 24), font=fonts.get("regular", 18), fill=(148, 163, 184, 255))
        hc.add("favorites_pair", "Favoriten / Team-Liste", "list", full_box, fav_cfg)
    else:
        fav_l_box = (pad, y_fav, pad + card_w, y_fav + fav_h)
        fav_r_box = (rx0, y_fav, W - pad, y_fav + fav_h)
        draw_rounded_panel(bg, fav_l_box, radius=26, fill=(255, 255, 255, 14), outline=(*c1, 80), outline_width=2)
        draw_rounded_panel(bg, fav_r_box, radius=26, fill=(255, 255, 255, 14), outline=(*c2, 80), outline_width=2)
        draw = ImageDraw.Draw(bg, "RGBA")

        hide_home = bool(privacy.get("hide_home_stops", False))
        for bx, u, hname, col in ((pad, u1, h1, c1), (rx0, u2, h2, c2)):
            st = u.get("stats") or {}
            tl = st.get("top_line") or ("-", 0.0, 0)
            ts = st.get("top_stop") or ("-", 0)
            to = st.get("top_operator") or ("-", 0.0)
            draw.text((bx + 28, y_fav + 22), truncate_text(draw, f"FAVORITEN {hname.upper()}", fonts.get("bold", 20), card_w - 56), font=fonts.get("bold", 20), fill=(*col, 255))
            draw.text((bx + 28, y_fav + 60), "Top-Linie:", font=fonts.get("regular", 20), fill=(148, 163, 184, 255))
            draw.text((bx + 28, y_fav + 86), truncate_text(draw, f"{clean_text(tl[0])} ({fmt_int(tl[1])} km)", fonts.get("bold", 24), card_w - 56), font=fonts.get("bold", 24), fill=(255, 255, 255, 255))
            second_lbl = "Top-Betreiber:" if hide_home else "Haupthaltestelle:"
            second_val = f"{clean_text(to[0])} ({fmt_int(to[1])} km)" if hide_home else f"{clean_text(ts[0])} ({ts[1]}x)"
            draw.text((bx + 28, y_fav + 138), second_lbl, font=fonts.get("regular", 20), fill=(148, 163, 184, 255))
            draw.text((bx + 28, y_fav + 164), truncate_text(draw, second_val, fonts.get("bold", 23), card_w - 56), font=fonts.get("bold", 23), fill=(255, 255, 255, 255))

        hc.add("favorites_pair", "Favoriten-Übersicht", "list", (pad, y_fav, W - pad, y_fav + fav_h), {"list_type": "shared_lines", "basis": "distance_km"})

    footer = f"Träwelling Team-Recap  •  {h1} & {h2}"
    fw = draw.textlength(footer, font=fonts.get("regular", 22))
    draw.text(((W - fw) / 2, H - 68), footer, font=fonts.get("regular", 22), fill=(148, 163, 184, 190))

    return bg.convert("RGB"), hc.items


def render_team_map_poster(
    dataset: dict[str, Any],
    slots: dict[str, dict[str, Any]],
    privacy: dict[str, Any],
    fonts: FontManager,
) -> tuple[Image.Image, list[dict[str, Any]]]:
    W, H = 1200, 1200
    hc = HotspotCollector(W, H)
    bg = make_vertical_gradient(W, H, [(0.0, (9, 14, 26)), (0.65, (14, 22, 40)), (1.0, (7, 10, 18))]).convert("RGBA")

    grid = Image.new("RGBA", (W, H), (0, 0, 0, 0))
    gd = ImageDraw.Draw(grid)
    for gx in range(0, W, 80):
        gd.line((gx, 0, gx, H), fill=(148, 163, 184, 15), width=1)
    for gy in range(0, H, 80):
        gd.line((0, gy, W, gy), fill=(148, 163, 184, 15), width=1)
    bg.alpha_composite(grid)

    users = (dataset.get("users") or [])[:4]
    comb = dataset.get("combined") or {}
    multi_info = dataset.get("multi") or {}
    hide_home = bool(privacy.get("hide_home_stops", False))
    map_cfg = slots.get("map_canvas") or {"color_mode": "user", "show_labels": True}
    color_mode = map_cfg.get("color_mode", "user")
    show_labels = bool(map_cfg.get("show_labels", True)) and not hide_home

    map_x0, map_y0, map_x1, map_y1 = 68, 165, W - 68, 815
    user_color_rgb = {u["username"]: hex_to_rgb(u.get("color_dark", USER_PALETTE[i % 4])) for i, u in enumerate(users)}
    polylines = dataset.get("polylines") or []
    hub_points = dataset.get("hub_points") or []

    all_lats, all_lons = [], []
    for p in polylines:
        for lat, lon in p.get("pts") or []:
            all_lats.append(lat)
            all_lons.append(lon)
    for h in hub_points:
        all_lats.append(h["lat"])
        all_lons.append(h["lon"])

    if all_lats and all_lons:
        min_lat, max_lat = float(np.percentile(all_lats, 1)), float(np.percentile(all_lats, 99))
        min_lon, max_lon = float(np.percentile(all_lons, 1)), float(np.percentile(all_lons, 99))
        if abs(max_lat - min_lat) < 0.05:
            min_lat, max_lat = min_lat - 0.1, max_lat + 0.1
        if abs(max_lon - min_lon) < 0.05:
            min_lon, max_lon = min_lon - 0.1, max_lon + 0.1
        mid_lat = (min_lat + max_lat) / 2.0
        cos_lat = max(0.25, math.cos(math.radians(mid_lat)))
        span_x = (max_lon - min_lon) * cos_lat
        span_y = (max_lat - min_lat)
        scale = min((map_x1 - map_x0) / span_x, (map_y1 - map_y0) / span_y) * 0.92
        off_x = map_x0 + ((map_x1 - map_x0) - span_x * scale) / 2.0
        off_y = map_y0 + ((map_y1 - map_y0) - span_y * scale) / 2.0

        def proj(lat: float, lon: float) -> tuple[float, float]:
            return (off_x + (lon - min_lon) * cos_lat * scale, off_y + (max_lat - lat) * scale)

        glow_layer = Image.new("RGBA", (W, H), (0, 0, 0, 0))
        glow_draw = ImageDraw.Draw(glow_layer)
        sharp_layer = Image.new("RGBA", (W, H), (0, 0, 0, 0))
        sharp_draw = ImageDraw.Draw(sharp_layer)

        solo_lines = [p for p in polylines if not p.get("is_shared")]
        shared_lines = [p for p in polylines if p.get("is_shared")]

        for p in solo_lines:
            pts = p.get("pts") or []
            if len(pts) < 2:
                continue
            spts = [proj(lat, lon) for lat, lon in pts]
            if color_mode == "category":
                col_hex = p.get("cat_color") or p.get("user_color") or "#38BDF8"
            elif color_mode == "line_color":
                col_hex = p.get("line_color") or p.get("cat_color") or "#38BDF8"
            else:
                col_hex = p.get("user_color") or "#38BDF8"
            rgb = hex_to_rgb(col_hex)
            glow_draw.line(spts, fill=(*rgb, 115), width=10, joint="curve")
            sharp_draw.line(spts, fill=(*rgb, 230), width=4, joint="curve")

        for p in shared_lines:
            pts = p.get("pts") or []
            if len(pts) < 2:
                continue
            spts = [proj(lat, lon) for lat, lon in pts]
            glow_draw.line(spts, fill=(253, 224, 71, 185), width=15, joint="curve")
            sharp_draw.line(spts, fill=(254, 249, 195, 255), width=5, joint="curve")

        glow_layer = glow_layer.filter(ImageFilter.GaussianBlur(7))
        bg.alpha_composite(glow_layer)
        bg.alpha_composite(sharp_layer)

        placed: list[tuple[int, int, int, int]] = []
        label_layer = Image.new("RGBA", (W, H), (0, 0, 0, 0))
        ld = ImageDraw.Draw(label_layer)
        max_v = max((h["visits"] for h in hub_points), default=1)
        for idx, h in enumerate(hub_points[:10]):
            px, py = proj(h["lat"], h["lon"])
            if not (map_x0 - 20 <= px <= map_x1 + 20 and map_y0 - 20 <= py <= map_y1 + 20):
                continue
            rad = 9 + int(8 * (h["visits"] / max(1, max_v)))
            ring_cols = [user_color_rgb.get(u, (56, 189, 248)) for u in (h.get("users") or [])] or [(56, 189, 248)]
            draw_dual_ring_node(bg, (px, py), rad, ring_cols)
            if show_labels and idx < 7:
                sname = clean_text(h["name"]).replace(" Hbf", "").replace(" (Main)", "")
                f_lbl = fonts.get("bold", 20)
                tw = int(ld.textlength(sname, font=f_lbl))
                lx, ly = int(px + rad + 8), int(py - 12)
                if lx + tw > map_x1:
                    lx = int(px - rad - 8 - tw)
                cand = (lx - 5, ly - 2, lx + tw + 5, ly + 25)
                if not any(not (cand[2] < b[0] or cand[0] > b[2] or cand[3] < b[1] or cand[1] > b[3]) for b in placed):
                    ld.rounded_rectangle(cand, radius=6, fill=(15, 23, 42, 200))
                    ld.text((lx, ly), sname, font=f_lbl, fill=(241, 245, 249, 255))
                    placed.append(cand)
        bg.alpha_composite(label_layer)

    draw = ImageDraw.Draw(bg, "RGBA")
    hdr_users = _format_team_header(users, privacy, max_show=4)
    draw.text((58, 46), truncate_text(draw, hdr_users, fonts.get("black", 40), 740), font=fonts.get("black", 40), fill=(255, 255, 255, 255))
    draw.text((58, 102), f"{dataset['period_label']}   •   {dataset['date_range_str']}", font=fonts.get("medium", 23), fill=(148, 163, 184, 255))

    leg_items = [(_format_user_handle(u, i, privacy), hex_to_rgb(u.get("color_dark", USER_PALETTE[i % 4]))) for i, u in enumerate(users)]
    leg_items.append(("Gemeinsam", (253, 224, 71)))
    ly = 38
    for lbl, rgb in leg_items:
        lbl_f = truncate_text(draw, lbl, fonts.get("bold", 18), 220)
        tw = int(draw.textlength(lbl_f, font=fonts.get("bold", 18)))
        lx = W - 58 - tw
        draw.line((lx - 26, ly + 10, lx - 6, ly + 10), fill=(*rgb, 255), width=5)
        draw.text((lx, ly), lbl_f, font=fonts.get("bold", 18), fill=(226, 232, 240, 255))
        ly += 24

    if int(comb.get("total_trips", 0)) == 0:
        _draw_empty_notice(bg, fonts, "Keine sichtbaren Fahrten im gewählten Zeitraum", dark=True)
        return bg.convert("RGB"), hc.items

    hc.add("map_canvas", "Team-Kartenstil & Labels", "map_style", (48, 155, W - 48, 830), map_cfg)

    draw_rounded_panel(bg, (48, 845, W - 48, H - 48), radius=30, fill=(13, 20, 38, 232), outline=(148, 163, 184, 75), outline_width=2)
    draw = ImageDraw.Draw(bg, "RGBA")

    n_cols = len(users) + 1
    col_w = (W - 156) // max(1, n_cols)
    for i, u in enumerate(users):
        ux = 78 + i * col_w
        st = u.get("stats") or {}
        rgb = hex_to_rgb(u.get("color_dark", USER_PALETTE[i % 4]))
        draw.rounded_rectangle((ux, 878, ux + 8, 972), radius=4, fill=(*rgb, 255))
        draw.text((ux + 18, 876), truncate_text(draw, _format_user_handle(u, i, privacy), fonts.get("bold", 21), col_w - 26), font=fonts.get("bold", 21), fill=(*rgb, 255))
        draw.text((ux + 18, 906), truncate_text(draw, f"{fmt_int(st.get('total_distance_km', 0))} km", fonts.get("black", 33 if len(users) <= 3 else 28), col_w - 26), font=fonts.get("black", 33 if len(users) <= 3 else 28), fill=(255, 255, 255, 255))
        draw.text((ux + 18, 950), truncate_text(draw, f"{fmt_int(st.get('total_trips', 0))} Trips • {fmt_int(st.get('unique_stops', 0))} Hst.", fonts.get("regular", 18), col_w - 26), font=fonts.get("regular", 18), fill=(148, 163, 184, 255))

    gx = 78 + len(users) * col_w
    syn_cfg = slots.get("shared_kpi") or {"metric": "shared_distance_km", "basis": "total"}
    syn_res = _resolve_kpi_for_stats(comb, multi_info, syn_cfg, True, privacy)
    draw.rounded_rectangle((gx, 878, gx + 8, 972), radius=4, fill=(253, 224, 71, 255))
    draw.text((gx + 18, 876), truncate_text(draw, syn_res["badge"], fonts.get("bold", 21), col_w - 26), font=fonts.get("bold", 21), fill=(253, 224, 71, 255))
    draw.text((gx + 18, 906), truncate_text(draw, syn_res["value"], fonts.get("black", 33 if len(users) <= 3 else 28), col_w - 26), font=fonts.get("black", 33 if len(users) <= 3 else 28), fill=(254, 249, 195, 255))
    draw.text((gx + 18, 950), truncate_text(draw, syn_res["sub"], fonts.get("regular", 18), col_w - 26), font=fonts.get("regular", 18), fill=(254, 240, 138, 210))
    hc.add("shared_kpi", "Team-Schnittmenge KPI", "kpi", (gx - 6, 868, W - 56, 986), syn_cfg)

    draw.line((78, 1004, W - 78, 1004), fill=(148, 163, 184, 52), width=2)

    comb_cfg = slots.get("team_summary") or {"metric": "distance_km", "basis": "total"}
    comb_res = _resolve_kpi_for_stats(comb, multi_info, comb_cfg, True, privacy)
    comb_txt = f"Team {comb_res['badge']}: {comb_res['value']}  •  {comb_res['sub']}  •  {comb.get('unique_countries', 0)} Länder"
    draw.text((78, 1026), truncate_text(draw, comb_txt, fonts.get("bold", 23), W - 156), font=fonts.get("bold", 23), fill=(226, 232, 240, 255))
    hc.add("team_summary", "Team-Gesamt-Kennzahl", "kpi", (68, 1016, W - 68, 1060), comb_cfg)

    hl_cfg = slots.get("highlight_footer") or {"highlight_type": "longest_shared_trip"}
    hl_res = _resolve_highlight(dataset, hl_cfg, privacy, True)
    draw.text((78, 1068), truncate_text(draw, f"{hl_res['title']}: {hl_res['main']}", fonts.get("medium", 21), 810), font=fonts.get("medium", 21), fill=(253, 224, 71, 235))
    wm = "traewelling.de"
    wmw = draw.textlength(wm, font=fonts.get("bold", 23))
    draw.text((W - 78 - wmw, 1068), wm, font=fonts.get("bold", 23), fill=(56, 189, 248, 255))
    hc.add("highlight_footer", "Team-Rekord", "highlight", (68, 1062, W - 260, 1114), hl_cfg)

    return bg.convert("RGB"), hc.items


def render_zugverband_tafel(
    dataset: dict[str, Any],
    slots: dict[str, dict[str, Any]],
    privacy: dict[str, Any],
    fonts: FontManager,
) -> tuple[Image.Image, list[dict[str, Any]]]:
    W, H = 1080, 1350
    hc = HotspotCollector(W, H)
    bg = make_vertical_gradient(W, H, [(0.0, (0, 34, 78)), (0.5, (0, 48, 108)), (1.0, (0, 28, 66))]).convert("RGBA")
    draw = ImageDraw.Draw(bg, "RGBA")

    users = (dataset.get("users") or [])[:4]
    comb = dataset.get("combined") or {}
    multi_info = dataset.get("multi") or {}

    draw.rectangle((0, 0, W, 218), fill=(0, 24, 56, 255))
    draw.rectangle((0, 218, W, 226), fill=(255, 255, 255, 225))
    pl_zv = str(dataset.get("period_label") or "")
    zv_title = f"Zugverband  /  {pl_zv}" if pl_zv.startswith("Team Recap ") else "Zugverband  /  Team-Recap"
    f_zv_hdr = fonts.scaled("black", 42 if pl_zv.startswith("Team Recap ") else 48, H, 1350)
    draw.text((50, 32), truncate_text(draw, zv_title, f_zv_hdr, 800), font=f_zv_hdr, fill=(255, 255, 255, 255))
    u_line = _format_team_header(users, privacy, max_show=4)
    draw.text((50, 102), truncate_text(draw, u_line, fonts.scaled("bold", 32, H, 1350), 780), font=fonts.scaled("bold", 32, H, 1350), fill=(255, 214, 0, 255))
    draw.text((50, 156), truncate_text(draw, f"Zeitraum: {dataset['date_range_str']}   •   Gesamt: {fmt_int(comb.get('total_distance_km', 0))} km", fonts.scaled("mono", 22, H, 1350), 780), font=fonts.scaled("mono", 22, H, 1350), fill=(186, 212, 245, 255))
    draw_station_clock(bg, (W - 112, 109), radius=66, hour=10, minute=10)
    draw = ImageDraw.Draw(bg, "RGBA")

    if int(comb.get("total_trips", 0)) == 0:
        _draw_empty_notice(bg, fonts, "Keine sichtbaren Fahrten im gewählten Zeitraum", dark=True)
        return bg.convert("RGB"), hc.items

    # Sektion 1: Reisende
    y_s1 = 242
    f_sec_hdr = fonts.scaled("bold", 21, H, 1350)
    draw.text((50, y_s1), "REISENDE (NACH DISTANZ)", font=f_sec_hdr, fill=(147, 197, 253, 255))
    draw.text((495, y_s1), "FAHRTEN / ZEIT", font=f_sec_hdr, fill=(147, 197, 253, 255))
    draw.text((W - 274, y_s1), "DISTANZ", font=f_sec_hdr, fill=(147, 197, 253, 255))
    draw.line((44, y_s1 + 31, W - 44, y_s1 + 31), fill=(255, 255, 255, 115), width=2)

    sorted_users = sorted(enumerate(users), key=lambda pair: float((pair[1].get("stats") or {}).get("total_distance_km", 0.0)), reverse=True)
    row_y = y_s1 + 42
    row_h = 116 if len(sorted_users) <= 2 else (98 if len(sorted_users) == 3 else 82)
    hide_home = bool(privacy.get("hide_home_stops", False))

    f_rk = fonts.scaled("black", 26, H, 1350)
    f_u_name = fonts.scaled("black", 32 if len(sorted_users) <= 3 else 28, H, 1350)
    f_u_sub = fonts.scaled("regular", 21 if len(sorted_users) <= 3 else 19, H, 1350)
    f_u_mid_top = fonts.scaled("bold", 25 if len(sorted_users) <= 3 else 23, H, 1350)
    f_u_mid_sub = fonts.scaled("regular", 20 if len(sorted_users) <= 3 else 19, H, 1350)
    f_right_box = fonts.scaled("mono_bold", 27, H, 1350)

    for rank, (orig_i, u) in enumerate(sorted_users):
        st = u.get("stats") or {}
        fill_r = (14, 62, 128, 220) if rank % 2 == 0 else (4, 38, 86, 230)
        draw.rounded_rectangle((38, row_y, W - 38, row_y + row_h - 8), radius=10, fill=fill_r)
        u_rgb = hex_to_rgb(u.get("color_dark", USER_PALETTE[orig_i % 4]))
        draw.rounded_rectangle((54, row_y + 10, 116, row_y + row_h - 18), radius=10, fill=(*u_rgb, 255))
        rk = f"#{rank + 1}"
        rkw = draw.textlength(rk, font=f_rk)
        draw.text((54 + (62 - rkw) / 2, row_y + (row_h - 38) // 2), rk, font=f_rk, fill=(10, 20, 40, 255))

        hname = _format_user_handle(u, orig_i, privacy)
        draw.text((132, row_y + (10 if len(sorted_users) <= 3 else 8)), truncate_text(draw, hname, f_u_name, 345), font=f_u_name, fill=(255, 255, 255, 255))
        tl = st.get("top_line") or ("-", 0.0, 0)
        ts = st.get("top_stop") or ("-", 0)
        sub_txt = f"Top: {clean_text(tl[0])}" if hide_home else f"Top: {clean_text(tl[0])}  •  Hub: {clean_text(ts[0])}"
        draw.text((132, row_y + (50 if len(sorted_users) <= 3 else 43)), truncate_text(draw, sub_txt, f_u_sub, 345), font=f_u_sub, fill=(191, 219, 254, 255))

        mid_top_txt = f"{fmt_int(st.get('total_trips', 0))} Check-ins"
        mid_sub_txt = f"{fmt_duration_short(st.get('total_duration_min', 0))}  •  {fmt_dec(_get_punctuality_pct(st, 6), 0)}% pünktl."
        draw.text((495, row_y + (12 if len(sorted_users) <= 3 else 10)), truncate_text(draw, mid_top_txt, f_u_mid_top, 295), font=f_u_mid_top, fill=(255, 255, 255, 255))
        draw.text((495, row_y + (49 if len(sorted_users) <= 3 else 43)), truncate_text(draw, mid_sub_txt, f_u_mid_sub, 295), font=f_u_mid_sub, fill=(191, 219, 254, 255))

        draw.rounded_rectangle((W - 274, row_y + 10, W - 54, row_y + row_h - 18), radius=8, fill=(0, 20, 52, 200), outline=(96, 165, 250, 100), width=2)
        dtxt = truncate_text(draw, f"{fmt_int(st.get('total_distance_km', 0))} km", f_right_box, 200)
        dtw = draw.textlength(dtxt, font=f_right_box)
        draw.text((W - 274 + (220 - dtw) / 2, row_y + (row_h - 38) // 2), dtxt, font=f_right_box, fill=(255, 214, 0, 255))
        row_y += row_h

    # Sektion 2: 4 konfigurierbare Team-Zeilen
    y_s2 = max(row_y + 12, 594)
    draw.text((50, y_s2), "GEMEINSAME FAHRTEN & TEAM-KENNZAHLEN", font=f_sec_hdr, fill=(255, 214, 0, 255))
    draw.line((44, y_s2 + 30, W - 44, y_s2 + 30), fill=(255, 214, 0, 140), width=2)

    default_synergy = [
        ({"metric": "shared_distance_km", "basis": "total"}, (230, 25, 75)),
        ({"metric": "distance_km", "basis": "total"}, (0, 102, 179)),
        ({"list_type": "common_stops", "basis": "trips"}, (16, 145, 96)),
        ({"list_type": "shared_lines", "basis": "distance_km"}, (124, 58, 237)),
    ]
    sy = y_s2 + 40
    avail_h = 1114 - sy
    sh_h = min(116, max(106, avail_h // 4))

    f_syn_badge = fonts.scaled("black", 22, H, 1350)
    f_syn_main = fonts.scaled("black", 40, H, 1350)
    f_syn_sub = fonts.scaled("regular", 23, H, 1350)

    for idx in range(4):
        sid = f"syn_row_{idx + 1}"
        def_cfg, def_col = default_synergy[idx]
        cfg = slots.get(sid) or def_cfg
        kind = "list" if cfg.get("list_type") else "kpi"
        if kind == "list":
            l_res = _resolve_list(dataset, cfg, privacy, True)
            top = l_res["items"][0] if l_res["items"] else {"label": "Keine", "val_str": "-", "sub": "-"}
            badge = truncate_text(draw, l_res["title"].split()[0][:10], f_syn_badge, 164)
            main_t, sub_t, right_t = top["label"], top["sub"], top["val_str"]
        else:
            k_res = _resolve_kpi_for_stats(comb, multi_info, cfg, True, privacy)
            badge = truncate_text(draw, k_res["badge"], f_syn_badge, 164)
            main_t, sub_t, right_t = k_res["value"], k_res["sub"], k_res["pill"]

        rbox = (38, sy, W - 38, sy + sh_h - 8)
        fill_r = (14, 62, 128, 215) if idx % 2 == 0 else (4, 38, 86, 225)
        draw.rounded_rectangle(rbox, radius=10, fill=fill_r)
        draw.rounded_rectangle((54, sy + 14, 236, sy + sh_h - 22), radius=10, fill=(*def_col, 255))
        bw_t = draw.textlength(badge, font=f_syn_badge)
        draw.text((54 + (182 - bw_t) / 2, sy + (sh_h - 34) // 2), badge, font=f_syn_badge, fill=(255, 255, 255, 255))

        draw.text((258, sy + 10), truncate_text(draw, main_t, f_syn_main, 530), font=f_syn_main, fill=(255, 255, 255, 255))
        draw.text((258, sy + 60), truncate_text(draw, sub_t, f_syn_sub, 530), font=f_syn_sub, fill=(191, 219, 254, 255))

        draw.rounded_rectangle((W - 274, sy + 14, W - 54, sy + sh_h - 22), radius=8, fill=(255, 255, 255, 248) if idx == 0 else (0, 20, 52, 190), outline=(96, 165, 250, 95) if idx != 0 else None, width=2)
        rt_col = (0, 34, 78, 255) if idx == 0 else (255, 214, 0, 255)
        r_fit = truncate_text(draw, right_t, f_right_box, 200)
        rw_t = draw.textlength(r_fit, font=f_right_box)
        draw.text((W - 274 + (220 - rw_t) / 2, sy + (sh_h - 36) // 2), r_fit, font=f_right_box, fill=rt_col)

        hc.add(sid, f"Team-Zeile {idx + 1}", kind, rbox, cfg)
        sy += sh_h

    # Gelbes Laufband
    ticker_y = max(sy + 8, 1122)
    tbox = (44, ticker_y, W - 44, ticker_y + 122)
    hl_cfg = slots.get("highlight_ticker") or {"highlight_type": "longest_shared_trip"}
    hl_res = _resolve_highlight(dataset, hl_cfg, privacy, True)
    draw.rounded_rectangle(tbox, radius=12, fill=(255, 214, 0, 255))
    f_t_hdr = fonts.scaled("black", 24, H, 1350)
    f_t_main = fonts.scaled("bold", 24, H, 1350)
    f_t_sub = fonts.scaled("medium", 22, H, 1350)
    draw.text((68, ticker_y + 13), f"+++  {truncate_text(draw, hl_res['title'], f_t_hdr, W - 180)}  +++", font=f_t_hdr, fill=(0, 30, 70, 255))
    draw.text((68, ticker_y + 49), truncate_text(draw, hl_res["main"], f_t_main, W - 136), font=f_t_main, fill=(15, 23, 42, 255))
    draw.text((68, ticker_y + 83), truncate_text(draw, hl_res["sub"], f_t_sub, W - 136), font=f_t_sub, fill=(30, 41, 59, 255))
    hc.add("highlight_ticker", "Gelbes Team-Laufband", "highlight", tbox, hl_cfg)

    footer = "FIA-TEAMANZEIGE  •  traewelling.de  •  ZUSAMMEN FÄHRT MAN WENIGER ALLEIN"
    f_ft = fonts.scaled("mono", 20, H, 1350)
    fw = draw.textlength(footer, font=f_ft)
    draw.text(((W - fw) / 2, H - 56), footer, font=f_ft, fill=(147, 197, 253, 185))

    return bg.convert("RGB"), hc.items


def render_gruppenkarte(
    dataset: dict[str, Any],
    slots: dict[str, dict[str, Any]],
    privacy: dict[str, Any],
    fonts: FontManager,
) -> tuple[Image.Image, list[dict[str, Any]]]:
    W, H = 1080, 1350
    hc = HotspotCollector(W, H)
    bg_rgb = (22, 42, 50)
    bg = Image.new("RGBA", (W, H), (*bg_rgb, 255))
    m = 52
    t_x0, t_y0, t_x1, t_y1 = m, 58, W - m, H - 58
    paper, ink, muted, crimson = (247, 243, 233, 255), (18, 24, 38, 255), (92, 102, 118, 255), (196, 22, 42, 255)

    draw_rounded_panel(bg, (t_x0, t_y0, t_x1, t_y1), radius=28, fill=paper, shadow=True)
    draw = ImageDraw.Draw(bg, "RGBA")

    users = (dataset.get("users") or [])[:4]
    comb = dataset.get("combined") or {}
    multi_info = dataset.get("multi") or {}

    draw.rounded_rectangle((t_x0, t_y0, t_x1, t_y0 + 132), radius=28, fill=crimson)
    draw.rectangle((t_x0, t_y0 + 92, t_x1, t_y0 + 132), fill=crimson)
    draw.text((t_x0 + 42, t_y0 + 24), f"GRUPPENKARTE  //  {len(users)} REISENDE", font=fonts.get("black", 38), fill=(255, 255, 255, 255))
    u_hdr = " + ".join(_format_user_handle(u, i, privacy).upper() for i, u in enumerate(users))
    draw.text((t_x0 + 42, t_y0 + 80), truncate_text(draw, f"{u_hdr}   •   {dataset['date_range_str']}", fonts.get("mono_bold", 21), t_x1 - t_x0 - 84), font=fonts.get("mono_bold", 21), fill=(255, 232, 235, 255))

    if int(comb.get("total_trips", 0)) == 0:
        _draw_empty_notice(bg, fonts, "Keine sichtbaren Fahrten im gewählten Zeitraum", dark=False)
        return bg.convert("RGB"), hc.items

    # Hero-Zeile (2 konfigurierbare Team-KPIs)
    y_hero = t_y0 + 160
    h1_cfg = slots.get("hero_left") or {"metric": "distance_km", "basis": "total"}
    h2_cfg = slots.get("hero_right") or {"metric": "shared_distance_km", "basis": "total"}
    h1_res = _resolve_kpi_for_stats(comb, multi_info, h1_cfg, True, privacy)
    h2_res = _resolve_kpi_for_stats(comb, multi_info, h2_cfg, True, privacy)

    draw.text((t_x0 + 42, y_hero), truncate_text(draw, h1_res["title"], fonts.get("mono_bold", 19), 440), font=fonts.get("mono_bold", 19), fill=muted)
    draw.text((t_x0 + 42, y_hero + 24), truncate_text(draw, h1_res["value"], fonts.get("black", 50), 440), font=fonts.get("black", 50), fill=ink)
    draw.text((t_x1 - 365, y_hero), truncate_text(draw, h2_res["title"], fonts.get("mono_bold", 19), 325), font=fonts.get("mono_bold", 19), fill=crimson)
    draw.text((t_x1 - 365, y_hero + 24), truncate_text(draw, h2_res["value"], fonts.get("black", 50), 325), font=fonts.get("black", 50), fill=crimson)
    draw.line((t_x0 + 42, y_hero + 92, t_x1 - 42, y_hero + 92), fill=(205, 198, 184, 255), width=2)
    hc.add("hero_left", "Team-Hauptwert Links", "kpi", (t_x0 + 30, y_hero - 6, t_x0 + 500, y_hero + 86), h1_cfg)
    hc.add("hero_right", "Team-Hauptwert Rechts", "kpi", (t_x1 - 375, y_hero - 6, t_x1 - 30, y_hero + 86), h2_cfg)

    # Personen-Abschnitte: 2-3 User nebeneinander; bei 4 Usern automatisch 2x2-Kompaktgrid!
    y_u = y_hero + 110
    ugap = 16
    if len(users) <= 3:
        uw = (t_x1 - t_x0 - 84 - ugap * max(0, len(users) - 1)) // max(1, len(users))
        uh = 212
        for i, u in enumerate(users):
            st = u.get("stats") or {}
            ux0 = t_x0 + 42 + i * (uw + ugap)
            col = hex_to_rgb(u.get("color_light", USER_PALETTE_LIGHT_BG[i % 4]))
            draw.rounded_rectangle((ux0, y_u, ux0 + uw, y_u + uh), radius=14, fill=(239, 234, 222, 255), outline=(196, 189, 174, 255), width=2)
            draw.rounded_rectangle((ux0, y_u, ux0 + uw, y_u + 10), radius=6, fill=(*col, 255))
            draw.text((ux0 + 18, y_u + 22), truncate_text(draw, _format_user_handle(u, i, privacy), fonts.get("black", 27), uw - 36), font=fonts.get("black", 27), fill=(*col, 255))
            draw.text((ux0 + 18, y_u + 62), f"{fmt_int(st.get('total_distance_km', 0))} km", font=fonts.get("black", 34), fill=ink)
            draw.text((ux0 + 18, y_u + 108), truncate_text(draw, f"{fmt_int(st.get('total_trips', 0))} Fahrten • {fmt_duration_short(st.get('total_duration_min', 0))}", fonts.get("medium", 19), uw - 36), font=fonts.get("medium", 19), fill=muted)
            tl = st.get("top_line") or ("-", 0.0, 0)
            draw.text((ux0 + 18, y_u + 138), truncate_text(draw, f"Top: {clean_text(tl[0])}", fonts.get("bold", 19), uw - 36), font=fonts.get("bold", 19), fill=ink)
            draw.text((ux0 + 18, y_u + 168), f"Pünktlich (<6m): {fmt_dec(_get_punctuality_pct(st, 6), 1)} %", font=fonts.get("regular", 18), fill=muted)
        y_mid = y_u + uh + 22
    else:
        # 2x2 Kompaktgrid für 4 User
        uw = (t_x1 - t_x0 - 84 - ugap) // 2
        uh = 104
        for i, u in enumerate(users):
            st = u.get("stats") or {}
            col_i, row_i = i % 2, i // 2
            ux0 = t_x0 + 42 + col_i * (uw + ugap)
            uy0 = y_u + row_i * (uh + 12)
            col = hex_to_rgb(u.get("color_light", USER_PALETTE_LIGHT_BG[i % 4]))
            draw.rounded_rectangle((ux0, uy0, ux0 + uw, uy0 + uh), radius=12, fill=(239, 234, 222, 255), outline=(196, 189, 174, 255), width=2)
            draw.rounded_rectangle((ux0, uy0, ux0 + 8, uy0 + uh), radius=4, fill=(*col, 255))
            draw.text((ux0 + 20, uy0 + 12), truncate_text(draw, _format_user_handle(u, i, privacy), fonts.get("black", 23), uw - 180), font=fonts.get("black", 23), fill=(*col, 255))
            km_s = f"{fmt_int(st.get('total_distance_km', 0))} km"
            kmw = draw.textlength(km_s, font=fonts.get("black", 25))
            draw.text((ux0 + uw - 16 - kmw, uy0 + 12), km_s, font=fonts.get("black", 25), fill=ink)
            draw.text((ux0 + 20, uy0 + 47), truncate_text(draw, f"{fmt_int(st.get('total_trips', 0))} Fahrten  •  {fmt_duration_short(st.get('total_duration_min', 0))}  •  {fmt_dec(_get_punctuality_pct(st, 6), 0)}% pünktl.", fonts.scaled("regular", 18, H, 1350), uw - 34), font=fonts.scaled("regular", 18, H, 1350), fill=muted)
            tl = st.get("top_line") or ("-", 0.0, 0)
            draw.text((ux0 + 20, uy0 + 73), truncate_text(draw, f"Top-Linie: {clean_text(tl[0])}  •  {fmt_int(st.get('unique_stops', 0))} Hst.", fonts.scaled("bold", 18, H, 1350), uw - 34), font=fonts.scaled("bold", 18, H, 1350), fill=ink)
        y_mid = y_u + 2 * uh + 24

    chips = [
        f"GETEILTE FAHRTEN: {fmt_int(multi_info.get('shared_trips_count', 0))}",
        f"GEMEINSAME HALTE: {fmt_int(multi_info.get('common_stops_count', 0))}",
        f"LÄNDER: {comb.get('unique_countries', 0)}",
    ]
    cx = t_x0 + 42
    for ch in chips:
        cw_c = int(draw.textlength(ch, font=fonts.scaled("mono_bold", 18, H, 1350))) + 28
        if cx + cw_c > t_x1 - 42:
            break
        draw.rounded_rectangle((cx, y_mid, cx + cw_c, y_mid + 38), radius=8, fill=(235, 229, 215, 255), outline=(180, 172, 156, 255), width=2)
        draw.text((cx + 14, y_mid + 8), ch, font=fonts.scaled("mono_bold", 18, H, 1350), fill=ink)
        cx += cw_c + 12

    # Perforationslinie
    perf_y = t_y0 + 668
    for dx in range(t_x0 + 34, t_x1 - 34, 24):
        draw.line((dx, perf_y, min(t_x1 - 34, dx + 12), perf_y), fill=(170, 162, 146, 255), width=3)
    notch_r = 26
    draw.ellipse((t_x0 - notch_r, perf_y - notch_r, t_x0 + notch_r, perf_y + notch_r), fill=(*bg_rgb, 255))
    draw.ellipse((t_x1 - notch_r, perf_y - notch_r, t_x1 + notch_r, perf_y + notch_r), fill=(*bg_rgb, 255))

    # Gruppierter Team-Chart unten
    cy_title = perf_y + 30
    chart_cfg = slots.get("chart_main") or {"chart_type": "auto", "basis": "distance_km"}
    chart_res = _resolve_chart(dataset, chart_cfg, True, privacy)
    chart_box = (t_x0 + 30, cy_title - 6, t_x1 - 30, cy_title + 298)
    draw.text((t_x0 + 42, cy_title), truncate_text(draw, chart_res["title"], fonts.scaled("mono_bold", 20, H, 1350), 460), font=fonts.scaled("mono_bold", 20, H, 1350), fill=muted)

    lx = t_x1 - 42
    f_leg = fonts.scaled("bold", 18, H, 1350)
    for s_item in reversed(chart_res["series"]):
        lbl = truncate_text(draw, s_item["label"], f_leg, 120)
        tw = int(draw.textlength(lbl, font=f_leg))
        lx -= (tw + 28)
        draw.ellipse((lx, cy_title + 3, lx + 13, cy_title + 16), fill=(*hex_to_rgb(s_item["color_light"]), 255))
        draw.text((lx + 18, cy_title - 1), lbl, font=f_leg, fill=ink)
        lx -= 10

    chart_x0, chart_x1 = t_x0 + 42, t_x1 - 42
    chart_y0, chart_y1 = cy_title + 44, cy_title + 264
    labels = chart_res["labels"]
    series = chart_res["series"]
    n_m = max(1, len(labels))
    sub_n = max(1, len(series))
    max_val = max((v for s_item in series for v in s_item["values"]), default=1.0) or 1.0
    slot_w = (chart_x1 - chart_x0) / n_m
    group_w = slot_w * 0.74
    bar_w = max(4, int((group_w - (sub_n - 1) * 3) / sub_n))
    draw.line((chart_x0, chart_y1, chart_x1, chart_y1), fill=(180, 172, 156, 255), width=2)
    f_ax = fonts.scaled("mono_bold", 18, H, 1350)
    for m_idx, mlbl in enumerate(labels):
        gx0 = chart_x0 + m_idx * slot_w + (slot_w - group_w) / 2
        for u_idx, s_item in enumerate(series):
            val = s_item["values"][m_idx] if m_idx < len(s_item["values"]) else 0.0
            bh = int((chart_y1 - chart_y0 - 16) * (val / max_val))
            bx0 = int(gx0 + u_idx * (bar_w + 3))
            by0 = chart_y1 - max(4, bh)
            draw.rounded_rectangle((bx0, by0, bx0 + bar_w, chart_y1 - 2), radius=4, fill=(*hex_to_rgb(s_item["color_light"]), 255))
        lbl_fit = truncate_text(draw, mlbl, f_ax, int(slot_w) + 4)
        lw_t = draw.textlength(lbl_fit, font=f_ax)
        draw.text((chart_x0 + m_idx * slot_w + (slot_w - lw_t) / 2, chart_y1 + 8), lbl_fit, font=f_ax, fill=muted)
    hc.add("chart_main", "Team-Vergleichsdiagramm", "chart", chart_box, chart_cfg)

    # Barcode + Rekord-Feld
    bc_y = t_y1 - 150
    draw.line((t_x0 + 42, bc_y - 18, t_x1 - 42, bc_y - 18), fill=(215, 208, 194, 255), width=2)
    seed_str = "-".join(u["username"] for u in users) + f"-{int(comb.get('total_distance_km', 0))}"
    rng = np.random.default_rng(abs(hash(seed_str)) % (2**32))
    bx, bc_end = t_x0 + 42, t_x0 + 440
    while bx < bc_end:
        wb = int(rng.choice([2, 3, 5, 7]))
        gb = int(rng.choice([2, 3, 5]))
        draw.rectangle((bx, bc_y, min(bc_end, bx + wb), bc_y + 76), fill=ink)
        bx += wb + gb
    draw.text((t_x0 + 42, bc_y + 84), f"GRP-{len(users)}PAX-{int(comb.get('total_distance_km', 0)):06d}KM", font=fonts.scaled("mono", 18, H, 1350), fill=muted)

    rx = t_x0 + 476
    hl_box = (rx - 10, bc_y - 8, t_x1 - 30, bc_y + 110)
    hl_cfg = slots.get("highlight_bottom") or {"highlight_type": "longest_shared_trip"}
    hl_res = _resolve_highlight(dataset, hl_cfg, privacy, True)
    draw.text((rx, bc_y), truncate_text(draw, hl_res["title"], fonts.scaled("mono_bold", 18, H, 1350), t_x1 - rx - 42), font=fonts.scaled("mono_bold", 18, H, 1350), fill=crimson)
    draw.text((rx, bc_y + 26), truncate_text(draw, hl_res["main"], fonts.scaled("bold", 21, H, 1350), t_x1 - rx - 42), font=fonts.scaled("bold", 21, H, 1350), fill=ink)
    draw.text((rx, bc_y + 56), truncate_text(draw, hl_res["sub"], fonts.scaled("regular", 19, H, 1350), t_x1 - rx - 42), font=fonts.scaled("regular", 19, H, 1350), fill=muted)
    draw.text((rx, bc_y + 84), "traewelling.de  •  Gruppen-Recap", font=fonts.scaled("mono_bold", 18, H, 1350), fill=(0, 68, 136, 255))
    hc.add("highlight_bottom", "Gruppen-Rekord", "highlight", hl_box, hl_cfg)

    return bg.convert("RGB"), hc.items


def render_bento_team_light(
    dataset: dict[str, Any],
    slots: dict[str, dict[str, Any]],
    privacy: dict[str, Any],
    fonts: FontManager,
) -> tuple[Image.Image, list[dict[str, Any]]]:
    W, H = 1080, 1920
    hc = HotspotCollector(W, H)
    bg = Image.new("RGBA", (W, H), (240, 244, 248, 255))
    primary, accent = (0, 68, 136), (230, 57, 0)
    ink, muted = (22, 34, 52, 255), (96, 112, 132, 255)
    card_fill, card_border = (255, 255, 255, 255), (218, 227, 236, 255)

    users = (dataset.get("users") or [])[:4]
    comb = dataset.get("combined") or {}
    multi_info = dataset.get("multi") or {}
    pad, gap = 50, 22
    half_w = (W - 2 * pad - gap) // 2

    # 1. Header
    draw_rounded_panel(bg, (pad, 52, W - pad, 196), radius=28, fill=card_fill, outline=card_border, outline_width=2, shadow=True)
    draw = ImageDraw.Draw(bg, "RGBA")
    hdr_users = _format_team_header(users, privacy, max_show=3)
    draw.text((pad + 32, 76), truncate_text(draw, hdr_users, fonts.get("black", 42), W - 2 * pad - 210), font=fonts.get("black", 42), fill=(*primary, 255))
    draw.text((pad + 32, 136), f"{dataset['period_label']}   •   {dataset['date_range_str']}", font=fonts.get("medium", 24), fill=muted)
    badge_t = f"{len(users)} User"
    bw = int(draw.textlength(badge_t, font=fonts.get("bold", 23))) + 38
    draw.rounded_rectangle((W - pad - 32 - bw, 94, W - pad - 32, 146), radius=14, fill=(238, 245, 250, 255))
    draw.text((W - pad - 32 - bw + 19, 106), badge_t, font=fonts.get("bold", 23), fill=(*primary, 255))

    if int(comb.get("total_trips", 0)) == 0:
        _draw_empty_notice(bg, fonts, "Keine sichtbaren Fahrten im gewählten Zeitraum", dark=False)
        return bg.convert("RGB"), hc.items

    # 2. Combined Hero Card
    y2 = 220
    hero_box = (pad, y2, W - pad, y2 + 236)
    hero_cfg = slots.get("hero") or {"metric": "distance_km", "basis": "total"}
    hero_res = _resolve_kpi_for_stats(comb, multi_info, hero_cfg, True, privacy)
    draw_rounded_panel(bg, hero_box, radius=30, fill=(*primary, 255), shadow=True)
    draw = ImageDraw.Draw(bg, "RGBA")
    draw.text((pad + 36, y2 + 28), truncate_text(draw, f"TEAM • {hero_res['title']}", fonts.get("bold", 22), W - 2 * pad - 72), font=fonts.get("bold", 22), fill=(186, 218, 248, 255))
    draw.text((pad + 34, y2 + 64), truncate_text(draw, hero_res["value"], fonts.get("black", 90), W - 2 * pad - 68), font=fonts.get("black", 90), fill=(255, 255, 255, 255))
    draw.text((pad + 36, y2 + 180), truncate_text(draw, f"{fmt_int(comb.get('total_trips', 0))} Fahrten  •  {fmt_duration_short(comb.get('total_duration_min', 0))}  •  {hero_res['sub']}", fonts.get("medium", 23), W - 2 * pad - 72), font=fonts.get("medium", 23), fill=(219, 234, 254, 255))
    hc.add("hero", "Team Hero-Kennzahl", "kpi", hero_box, hero_cfg)

    # 3. User-Karten Grid (2 nebeneinander oder 2x2 bei 3-4 Usern)
    y3 = y2 + 260
    if len(users) <= 2:
        u_card_h = 286
        for i, u in enumerate(users):
            st = u.get("stats") or {}
            ux0 = pad + i * (half_w + gap)
            ucol = hex_to_rgb(u.get("color_light", USER_PALETTE_LIGHT_BG[i % 4]))
            draw_rounded_panel(bg, (ux0, y3, ux0 + half_w, y3 + u_card_h), radius=26, fill=card_fill, outline=(*ucol, 140), outline_width=2, shadow=True)
            draw = ImageDraw.Draw(bg, "RGBA")
            draw.rounded_rectangle((ux0 + 26, y3 + 26, ux0 + 36, y3 + 64), radius=5, fill=(*ucol, 255))
            draw.text((ux0 + 50, y3 + 28), truncate_text(draw, _format_user_handle(u, i, privacy), fonts.get("black", 30), half_w - 76), font=fonts.get("black", 30), fill=(*ucol, 255))
            draw.text((ux0 + 26, y3 + 78), f"{fmt_int(st.get('total_distance_km', 0))} km", font=fonts.get("black", 48), fill=ink)
            draw.text((ux0 + 26, y3 + 142), f"{fmt_int(st.get('total_trips', 0))} Fahrten  •  {fmt_duration_short(st.get('total_duration_min', 0))}", font=fonts.get("medium", 21), fill=muted)
            draw.text((ux0 + 26, y3 + 178), f"{fmt_int(st.get('unique_stops', 0))} Haltestellen  •  {st.get('unique_countries', 0)} Länder", font=fonts.get("regular", 20), fill=muted)
            ptxt = f"Pünktlich (<6m): {fmt_dec(_get_punctuality_pct(st, 6), 1)} %"
            draw.rounded_rectangle((ux0 + 26, y3 + 220, ux0 + half_w - 26, y3 + 262), radius=10, fill=(238, 245, 250, 255))
            draw.text((ux0 + 40, y3 + 229), ptxt, font=fonts.get("bold", 20), fill=(*ucol, 255))
        y4 = y3 + u_card_h + gap
    else:
        u_card_h = 148
        for i, u in enumerate(users):
            st = u.get("stats") or {}
            col_i, row_i = i % 2, i // 2
            ux0 = pad + col_i * (half_w + gap)
            uy0 = y3 + row_i * (u_card_h + gap)
            ucol = hex_to_rgb(u.get("color_light", USER_PALETTE_LIGHT_BG[i % 4]))
            draw_rounded_panel(bg, (ux0, uy0, ux0 + half_w, uy0 + u_card_h), radius=22, fill=card_fill, outline=(*ucol, 130), outline_width=2, shadow=True)
            draw = ImageDraw.Draw(bg, "RGBA")
            draw.text((ux0 + 24, uy0 + 18), truncate_text(draw, _format_user_handle(u, i, privacy), fonts.get("black", 26), half_w - 48), font=fonts.get("black", 26), fill=(*ucol, 255))
            draw.text((ux0 + 24, uy0 + 56), f"{fmt_int(st.get('total_distance_km', 0))} km", font=fonts.get("black", 38), fill=ink)
            draw.text((ux0 + 24, uy0 + 106), f"{fmt_int(st.get('total_trips', 0))} Fahrten • {fmt_int(st.get('unique_stops', 0))} Hst.", font=fonts.get("regular", 19), fill=muted)
        rows_u = math.ceil(len(users) / 2)
        y4 = y3 + rows_u * (u_card_h + gap)

    # 4. Gemeinsame-Momente Card
    h4 = 248
    syn_box = (pad, y4, W - pad, y4 + h4)
    syn_hl_cfg = slots.get("highlight_shared") or {"highlight_type": "longest_shared_trip"}
    syn_hl_res = _resolve_highlight(dataset, syn_hl_cfg, privacy, True)
    draw_rounded_panel(bg, syn_box, radius=26, fill=(255, 248, 235, 255), outline=(245, 158, 11, 155), outline_width=2, shadow=True)
    draw = ImageDraw.Draw(bg, "RGBA")
    draw.text((pad + 34, y4 + 24), "GEMEINSAME FAHRTEN & ÜBERLAPPUNG", font=fonts.get("bold", 22), fill=(180, 83, 9, 255))

    syn_w = (W - 2 * pad - 68) // 3
    syn_items = [
        ("GETEILTE FAHRTEN", fmt_int(multi_info.get("shared_trips_count", 0)), f"{fmt_duration_short(multi_info.get('shared_duration_min', 0))} zusammen"),
        ("GEMEINSAME KM", f"{fmt_int(multi_info.get('shared_distance_km', 0))} km", f"{fmt_int(multi_info.get('common_lines_count', 0))} gemeinsame Linien"),
        ("TREFFPUNKTE", f"{fmt_int(multi_info.get('common_stops_count', 0))} Hst.", f"von {fmt_int(multi_info.get('combined_unique_stops', 0))} im Team"),
    ]
    for i, (sl, sv, ss) in enumerate(syn_items):
        sx = pad + 34 + i * syn_w
        draw.text((sx, y4 + 68), sl, font=fonts.get("bold", 19), fill=(146, 64, 14, 210))
        draw.text((sx, y4 + 98), sv, font=fonts.get("black", 42), fill=ink)
        draw.text((sx, y4 + 156), ss, font=fonts.get("regular", 20), fill=muted)
    draw.text((pad + 34, y4 + 198), truncate_text(draw, f"{syn_hl_res['title']}: {syn_hl_res['main']}", fonts.get("bold", 21), W - 2 * pad - 68), font=fonts.get("bold", 21), fill=(180, 83, 9, 255))
    hc.add("highlight_shared", "Gemeinsam-Highlight", "highlight", syn_box, syn_hl_cfg)

    # 5. Gestapelter Team-Chart
    y5, h5 = y4 + h4 + gap, 310
    chart_box = (pad, y5, W - pad, y5 + h5)
    chart_cfg = slots.get("chart_main") or {"chart_type": "auto", "basis": "distance_km"}
    chart_res = _resolve_chart(dataset, chart_cfg, True, privacy)
    draw_rounded_panel(bg, chart_box, radius=26, fill=card_fill, outline=card_border, outline_width=2, shadow=True)
    draw = ImageDraw.Draw(bg, "RGBA")
    draw.text((pad + 34, y5 + 24), truncate_text(draw, f"TEAM • {chart_res['title']}", fonts.get("bold", 21), 500), font=fonts.get("bold", 21), fill=(*primary, 255))

    lx = W - pad - 34
    for s_item in reversed(chart_res["series"]):
        lbl = truncate_text(draw, s_item["label"], fonts.get("bold", 18), 120)
        tw = int(draw.textlength(lbl, font=fonts.get("bold", 18)))
        lx -= (tw + 26)
        draw.ellipse((lx, y5 + 28, lx + 14, y5 + 42), fill=(*hex_to_rgb(s_item["color_light"]), 255))
        draw.text((lx + 20, y5 + 23), lbl, font=fonts.get("bold", 18), fill=ink)
        lx -= 12

    cx0, cx1 = pad + 36, W - pad - 36
    cy0, cy1 = y5 + 78, y5 + 252
    labels = chart_res["labels"]
    series = chart_res["series"]
    n_m = max(1, len(labels))
    slot = (cx1 - cx0) / n_m
    bw_m = max(10, int(slot * 0.58))
    totals_m = [sum((s_it["values"][i] if i < len(s_it["values"]) else 0.0) for s_it in series) for i in range(n_m)]
    max_tot_m = max(totals_m, default=1.0) or 1.0
    peak_i = max(range(n_m), key=lambda k: totals_m[k])

    for i, mlbl in enumerate(labels):
        bx0 = int(cx0 + i * slot + (slot - bw_m) / 2)
        cur_y = cy1
        for s_it in series:
            val = s_it["values"][i] if i < len(s_it["values"]) else 0.0
            seg_h = int((cy1 - cy0 - 20) * (val / max_tot_m))
            if seg_h <= 1:
                continue
            draw.rounded_rectangle((bx0, cur_y - seg_h, bx0 + bw_m, cur_y - 2), radius=5, fill=(*hex_to_rgb(s_it["color_light"]), 235))
            cur_y -= seg_h
        if i == peak_i and totals_m[i] > 0:
            pt = fmt_dec(totals_m[i], 1) if chart_res["basis"] in ("duration_h", "avg_delay") else fmt_int(totals_m[i])
            ptw = draw.textlength(pt, font=fonts.get("bold", 18))
            draw.text((bx0 + (bw_m - ptw) / 2, cur_y - 25), pt, font=fonts.get("bold", 18), fill=(*accent, 255))
        lbl_fit = truncate_text(draw, mlbl, fonts.get("medium", 18), int(slot) + 6)
        ltw = draw.textlength(lbl_fit, font=fonts.get("medium", 18))
        draw.text((bx0 + (bw_m - ltw) / 2, cy1 + 10), lbl_fit, font=fonts.get("medium", 18), fill=muted)
    hc.add("chart_main", "Team-Diagramm", "chart", chart_box, chart_cfg)

    # 6. Split-Card Listen unten
    y6 = y5 + h5 + gap
    h6 = max(240, H - y6 - 86)
    draw_rounded_panel(bg, (pad, y6, W - pad, y6 + h6), radius=26, fill=card_fill, outline=card_border, outline_width=2, shadow=True)
    draw = ImageDraw.Draw(bg, "RGBA")
    mid_x = W // 2
    draw.line((mid_x, y6 + 26, mid_x, y6 + h6 - 26), fill=card_border, width=2)

    ll_cfg = slots.get("list_left") or {"list_type": "common_stops", "basis": "trips"}
    lr_cfg = slots.get("list_right") or {"list_type": "shared_lines", "basis": "distance_km"}
    ll_res = _resolve_list(dataset, ll_cfg, privacy, True)
    lr_res = _resolve_list(dataset, lr_cfg, privacy, True)

    draw.text((pad + 32, y6 + 24), truncate_text(draw, ll_res["title"], fonts.scaled("bold", 21, H, 1920), half_w - 64), font=fonts.scaled("bold", 21, H, 1920), fill=(*primary, 255))
    max_rows = max(3, min(5, (h6 - 80) // 58))
    for i, it in enumerate(ll_res["items"][:max_rows]):
        ry = y6 + 68 + i * 58
        draw.text((pad + 32, ry), truncate_text(draw, f"{i + 1}. {it['label']}", fonts.scaled("bold", 21, H, 1920), half_w - 125), font=fonts.scaled("bold", 21, H, 1920), fill=ink)
        tsw = draw.textlength(it["val_str"], font=fonts.scaled("black", 21, H, 1920))
        draw.text((mid_x - 26 - tsw, ry), it["val_str"], font=fonts.scaled("black", 21, H, 1920), fill=(*primary, 255))
        draw.text((pad + 52, ry + 27), truncate_text(draw, it.get("sub") or "", fonts.scaled("regular", 18, H, 1920), half_w - 84), font=fonts.scaled("regular", 18, H, 1920), fill=muted)
    hc.add("list_left", "Linke Team-Liste", "list", (pad, y6, mid_x, y6 + h6), ll_cfg)

    draw.text((mid_x + 30, y6 + 24), truncate_text(draw, lr_res["title"], fonts.scaled("bold", 21, H, 1920), half_w - 60), font=fonts.scaled("bold", 21, H, 1920), fill=(*primary, 255))
    for i, it in enumerate(lr_res["items"][:max_rows]):
        ry = y6 + 68 + i * 58
        draw.text((mid_x + 30, ry), truncate_text(draw, f"{i + 1}. {it['label']}", fonts.scaled("bold", 21, H, 1920), half_w - 150), font=fonts.scaled("bold", 21, H, 1920), fill=ink)
        ksw = draw.textlength(it["val_str"], font=fonts.scaled("black", 20, H, 1920))
        draw.text((W - pad - 30 - ksw, ry), it["val_str"], font=fonts.scaled("black", 20, H, 1920), fill=(*accent, 255))
        draw.text((mid_x + 50, ry + 27), truncate_text(draw, it.get("sub") or "", fonts.scaled("regular", 18, H, 1920), half_w - 82), font=fonts.scaled("regular", 18, H, 1920), fill=muted)
    hc.add("list_right", "Rechte Team-Liste", "list", (mid_x, y6, W - pad, y6 + h6), lr_cfg)

    ft = f"traewelling.de  •  Team-Recap ({hdr_users})"
    ftw = draw.textlength(ft, font=fonts.get("medium", 21))
    draw.text(((W - ftw) / 2, H - 56), ft, font=fonts.get("medium", 21), fill=muted)

    return bg.convert("RGB"), hc.items


# =============================================================================
# DISPATCHER
# =============================================================================

RENDERERS = {
    "midnight_story": render_midnight_story,
    "bahnhofstafel": render_bahnhofstafel,
    "fahrkarte": render_fahrkarte,
    "map_poster": render_map_poster,
    "bento_light": render_bento_light,
    "versus_battle": render_versus_battle,
    "team_map_poster": render_team_map_poster,
    "zugverband_tafel": render_zugverband_tafel,
    "gruppenkarte": render_gruppenkarte,
    "bento_team_light": render_bento_team_light,
}


def render_recap_image(
    dataset: dict[str, Any],
    design_id: str,
    slot_configs: dict[str, dict[str, Any]] | None = None,
    privacy_cfg: dict[str, Any] | None = None,
) -> tuple[Image.Image, list[dict[str, Any]]]:
    renderer = RENDERERS.get(design_id)
    if renderer is None:
        is_multi = len(dataset.get("users") or []) >= 2
        renderer = render_bento_team_light if is_multi else render_bento_light
    return renderer(dataset, slot_configs or {}, privacy_cfg or {}, get_fonts())
