"""Pictogram van dit programma in de NVict-huisstijl (zoals NVict Auth en NVict Pass).

Donker vlak #0F0F18, schild met cyaan rand #00D4F8 en paarse vulling #8559A6, wit symbool per programma.
Geometrie in het 108-raster van een Android adaptive icon (zelfde schild als NVict Auth / NVict Pass).

Dit bestand is in elk NVict-project hetzelfde; alleen APP hieronder verschilt. Het schrijft alle
pictogrambestanden van dit project opnieuw (zie FILES). Alleen draaien als het pictogram verandert;
de uitvoer staat in git.

    pip install cairocffi pillow numpy
    python <dit bestand>
"""
import math
import sys
from pathlib import Path

import cairocffi as cairo
import numpy as np
from PIL import Image

APP = "reader"

BG = (15 / 255, 15 / 255, 24 / 255)
CYAN = (0 / 255, 212 / 255, 248 / 255)
PURPLE = (133 / 255, 89 / 255, 166 / 255)
WHITE = (1.0, 1.0, 1.0)
TAU = 2 * math.pi
EMBLEM_SCALE = 6.5 / 512        # schild in een pictogram met achtergrond: 6,5 px per rastereenheid bij 512 px
ICO_ALL = (16, 20, 24, 28, 30, 32, 36, 40, 42, 48, 60, 64, 72, 96, 128, 256)
ICO_BASIC = (16, 24, 32, 48, 64, 128, 256)
DENSITIES = {"mdpi": 108, "hdpi": 162, "xhdpi": 216, "xxhdpi": 324, "xxxhdpi": 432}
STORE_TARGETS = (16, 20, 24, 30, 32, 36, 40, 48, 60, 64, 72, 80, 96, 256)


# ---- vormen ---------------------------------------------------------------------------------------------------

def shield(ctx, outer: bool):
    if outer:
        ctx.move_to(54, 25); ctx.line_to(78, 33); ctx.line_to(78, 53)
        ctx.curve_to(78, 68, 68, 79, 54, 84); ctx.curve_to(40, 79, 30, 68, 30, 53); ctx.line_to(30, 33)
    else:
        ctx.move_to(54, 29.5); ctx.line_to(74, 36.2); ctx.line_to(74, 53)
        ctx.curve_to(74, 65.6, 65.8, 75, 54, 79.6); ctx.curve_to(42.2, 75, 34, 65.6, 34, 53); ctx.line_to(34, 36.2)
    ctx.close_path()


def rounded_polygon(ctx, points, radius):
    """Gesloten veelhoek met afgeronde hoeken."""
    n = len(points)
    for i in range(n):
        p0, p1, p2 = points[i - 1], points[i], points[(i + 1) % n]
        v1 = (p0[0] - p1[0], p0[1] - p1[1]); v2 = (p2[0] - p1[0], p2[1] - p1[1])
        l1 = math.hypot(*v1); l2 = math.hypot(*v2)
        r = min(radius, l1 / 2, l2 / 2)
        a = (p1[0] + v1[0] / l1 * r, p1[1] + v1[1] / l1 * r)
        b = (p1[0] + v2[0] / l2 * r, p1[1] + v2[1] / l2 * r)
        if i == 0:
            ctx.move_to(*a)
        else:
            ctx.line_to(*a)
        ctx.curve_to(p1[0], p1[1], p1[0], p1[1], b[0], b[1])
    ctx.close_path()


def bar(ctx, x0, x1, y, h):
    """Liggende balk met ronde uiteinden."""
    r = h / 2
    ctx.new_sub_path()
    ctx.arc(x1 - r, y, r, -math.pi / 2, math.pi / 2)
    ctx.arc(x0 + r, y, r, math.pi / 2, 3 * math.pi / 2)
    ctx.close_path()


# ---- symbolen (wit; uitsparingen in de kleur van het schild) --------------------------------------------------

def sym_reader(ctx):
    """Document met omgevouwen hoek en tekstregels (NVict Reader)."""
    x0, x1, y0, y1, fold = 43.5, 64.5, 37.5, 68.5, 8.0
    ctx.set_source_rgb(*WHITE)
    rounded_polygon(ctx, [(x0, y0), (x1 - fold, y0), (x1, y0 + fold), (x1, y1), (x0, y1)], 2.2)
    ctx.fill()
    ctx.set_source_rgb(*PURPLE)
    rounded_polygon(ctx, [(x1 - fold + 0.2, y0 + 1.9), (x1 - 1.9, y0 + fold - 0.2), (x1 - fold + 0.2, y0 + fold - 0.2)], 0.8)
    ctx.fill()
    for y, right in ((51.5, 60.5), (56.5, 60.5), (61.5, 55.5)):
        bar(ctx, 47.5, right, y, 2.5); ctx.fill()


def sym_etiketten(ctx):
    """Schuin etiket met gat en twee regels (NVict Etiketten Maker)."""
    ctx.save()
    ctx.translate(54.3, 53.2); ctx.rotate(math.radians(-38)); ctx.scale(0.97, 0.97)
    ctx.set_source_rgb(*WHITE)
    rounded_polygon(ctx, [(-16.5, 0), (-8.5, -9), (15.5, -9), (15.5, 9), (-8.5, 9)], 2.4)
    ctx.fill()
    ctx.set_source_rgb(*PURPLE)
    ctx.arc(-9.2, 0, 2.7, 0, TAU); ctx.fill()
    bar(ctx, -2.5, 11.0, -3.1, 2.5); ctx.fill()
    bar(ctx, -2.5, 6.5, 3.1, 2.5); ctx.fill()
    ctx.restore()


def sym_sync(ctx):
    """Twee pijlen in een kring (NVict Sync)."""
    cx, cy, r, w = 54.0, 52.5, 10.8, 4.3
    ctx.set_source_rgb(*WHITE)
    for start in (198, 18):
        a0, a1 = math.radians(start), math.radians(start + 112)
        ctx.set_line_width(w); ctx.set_line_cap(cairo.LINE_CAP_ROUND)
        ctx.new_sub_path(); ctx.arc(cx, cy, r, a0, a1); ctx.stroke()
        px, py = cx + r * math.cos(a1), cy + r * math.sin(a1)
        rx, ry = math.cos(a1), math.sin(a1)       # naar buiten
        tx, ty = -math.sin(a1), math.cos(a1)      # draairichting
        rounded_polygon(ctx, [(px + tx * 7.6, py + ty * 7.6), (px + rx * 5.6, py + ry * 5.6),
                              (px - rx * 5.6, py - ry * 5.6)], 0.9)
        ctx.fill()


def sym_tool(ctx):
    """Tandwiel (NVict System Tool)."""
    cx, cy, teeth, r_out, r_in, hole = 54.0, 52.5, 8, 14.2, 10.4, 4.8
    ctx.set_source_rgb(*WHITE)
    ctx.set_fill_rule(cairo.FILL_RULE_EVEN_ODD)
    step = TAU / teeth
    pts = []
    for i in range(teeth):
        a = i * step - math.pi / 2
        for part, rr in ((-0.30, r_in), (-0.19, r_out), (0.19, r_out), (0.30, r_in)):
            pts.append((cx + rr * math.cos(a + part * step), cy + rr * math.sin(a + part * step)))
    rounded_polygon(ctx, pts, 1.1)
    ctx.new_sub_path(); ctx.arc_negative(cx, cy, hole, 0, -TAU)
    ctx.fill()
    ctx.set_fill_rule(cairo.FILL_RULE_WINDING)


def sym_note(ctx):
    """Potlood dat een regel schrijft (NVict Note)."""
    ctx.set_source_rgb(*WHITE)
    ctx.save()
    ctx.translate(56.2, 49.2); ctx.rotate(math.radians(-45))
    rounded_polygon(ctx, [(-19, 0), (-11.5, -3.7), (-11.5, 3.7)], 0.9); ctx.fill()                  # punt
    rounded_polygon(ctx, [(-9.9, -3.7), (6.6, -3.7), (6.6, 3.7), (-9.9, 3.7)], 0.5); ctx.fill()     # schacht
    rounded_polygon(ctx, [(8.2, -3.7), (12.6, -3.7), (12.6, 3.7), (8.2, 3.7)], 1.5); ctx.fill()     # gum
    ctx.restore()
    bar(ctx, 48.0, 66.0, 68.2, 2.7); ctx.fill()


def sym_idp(ctx):
    """Agenda met vinkje: afspraken en taken (IDP lite)."""
    ctx.set_source_rgb(*WHITE)
    rounded_polygon(ctx, [(41.5, 40.5), (66.5, 40.5), (66.5, 67.5), (41.5, 67.5)], 3.2); ctx.fill()
    for x in (48.2, 59.8):
        ctx.set_source_rgb(*PURPLE)
        rounded_polygon(ctx, [(x - 2.9, 35.4), (x + 2.9, 35.4), (x + 2.9, 45.0), (x - 2.9, 45.0)], 2.9); ctx.fill()
        ctx.set_source_rgb(*WHITE)
        rounded_polygon(ctx, [(x - 1.6, 36.7), (x + 1.6, 36.7), (x + 1.6, 43.7), (x - 1.6, 43.7)], 1.6); ctx.fill()
    ctx.set_source_rgb(*PURPLE)
    ctx.rectangle(41.5, 47.6, 25, 1.9); ctx.fill()
    ctx.set_line_width(3.3); ctx.set_line_cap(cairo.LINE_CAP_ROUND); ctx.set_line_join(cairo.LINE_JOIN_ROUND)
    ctx.move_to(47.6, 58.3); ctx.line_to(52.2, 62.7); ctx.line_to(60.6, 53.6); ctx.stroke()


def sym_guard(ctx):
    """Telefoonhoorn in het schild: oproepen bewaken (NVict Guard)."""
    ctx.save()
    ctx.translate(53.4, 53.6); ctx.rotate(math.radians(-45)); ctx.scale(1.12, 1.12)
    ctx.set_source_rgb(*WHITE)
    ctx.set_line_width(6.4); ctx.set_line_cap(cairo.LINE_CAP_BUTT)
    ctx.new_sub_path(); ctx.arc(0, 14.5, 17.0, math.radians(224), math.radians(316)); ctx.stroke()
    for sx in (-1, 1):
        rounded_polygon(ctx, [(sx * 6.6, -1.6), (sx * 16.6, -1.6), (sx * 16.6, 8.2), (sx * 6.6, 8.2)], 3.0); ctx.fill()
    ctx.restore()


def emblem(ctx, symbol):
    shield(ctx, True); ctx.set_source_rgb(*CYAN); ctx.fill()
    shield(ctx, False); ctx.set_source_rgb(*PURPLE); ctx.fill()
    symbol(ctx)


# ---- afbeeldingen ---------------------------------------------------------------------------------------------

def _image(surf, size):
    surf.flush()
    arr = np.frombuffer(bytes(surf.get_data()), dtype=np.uint8).reshape(size, size, 4).astype(np.uint16)
    b, g, r, a = arr[..., 0], arr[..., 1], arr[..., 2], arr[..., 3]
    safe = np.where(a == 0, 1, a)  # cairo levert voorvermenigvuldigde alfa; terugrekenen
    out = np.stack([np.minimum(255, r * 255 // safe), np.minimum(255, g * 255 // safe),
                    np.minimum(255, b * 255 // safe), a], axis=-1).astype(np.uint8)
    return Image.fromarray(out, "RGBA")


def render(symbol, size: int, rounded=True) -> Image.Image:
    """Het hele pictogram: donker vlak (met of zonder ronde hoeken) en het schild."""
    surf = cairo.ImageSurface(cairo.FORMAT_ARGB32, size, size)
    ctx = cairo.Context(surf)
    ctx.set_antialias(cairo.ANTIALIAS_BEST)
    r = size * 0.18 if rounded else 0
    ctx.new_sub_path()
    ctx.arc(size - r, r, r, -math.pi / 2, 0); ctx.arc(size - r, size - r, r, 0, math.pi / 2)
    ctx.arc(r, size - r, r, math.pi / 2, math.pi); ctx.arc(r, r, r, math.pi, 3 * math.pi / 2); ctx.close_path()
    ctx.set_source_rgb(*BG); ctx.fill()
    s = size * EMBLEM_SCALE
    ctx.translate(size / 2 - 54 * s, size / 2 - 54 * s)
    ctx.scale(s, s)
    emblem(ctx, symbol)
    return _image(surf, size)


def foreground(symbol, size: int) -> Image.Image:
    """Voorgrond van een Android adaptive icon: alleen het schild, doorzichtig, in het 108-raster."""
    surf = cairo.ImageSurface(cairo.FORMAT_ARGB32, size, size)
    ctx = cairo.Context(surf)
    ctx.set_antialias(cairo.ANTIALIAS_BEST)
    ctx.scale(size / 108, size / 108)
    emblem(ctx, symbol)
    return _image(surf, size)


# ---- vectoren (Android en SVG): dezelfde tekenopdrachten, opgevangen als paden --------------------------------

class Recorder:
    """Geeft alles door aan cairo en onthoudt elke vulling en lijn als pad in rastercoördinaten."""

    def __init__(self):
        self._c = cairo.Context(cairo.ImageSurface(cairo.FORMAT_ARGB32, 108, 108))
        self._rgb = (0.0, 0.0, 0.0)
        self.shapes = []

    def __getattr__(self, name):
        return getattr(self._c, name)

    def set_source_rgb(self, r, g, b):
        self._rgb = (r, g, b)
        self._c.set_source_rgb(r, g, b)

    def _path(self):
        out = []
        for kind, pts in self._c.copy_path():
            xy = [self._c.user_to_device(pts[i], pts[i + 1]) for i in range(0, len(pts), 2)]
            flat = " ".join(f"{_n(x)},{_n(y)}" for x, y in xy)
            if kind == cairo.PATH_MOVE_TO:
                out.append("M" + flat)
            elif kind == cairo.PATH_LINE_TO:
                out.append("L" + flat)
            elif kind == cairo.PATH_CURVE_TO:
                out.append("C" + flat)
            else:
                out.append("Z")
        if len(out) > 1 and out[-1].startswith("M"):   # cairo zet na het sluiten nog een losse startpunt neer
            out.pop()
        return " ".join(out)

    def fill(self):
        even_odd = self._c.get_fill_rule() == cairo.FILL_RULE_EVEN_ODD
        self.shapes.append({"d": self._path(), "color": _hex(self._rgb), "evenodd": even_odd})
        self._c.new_path()

    def stroke(self):
        sx, sy = self._c.user_to_device_distance(1, 0)
        cap = "round" if self._c.get_line_cap() == cairo.LINE_CAP_ROUND else "butt"
        join = "round" if self._c.get_line_join() == cairo.LINE_JOIN_ROUND else "miter"
        self.shapes.append({"d": self._path(), "color": _hex(self._rgb), "cap": cap, "join": join,
                            "width": _n(self._c.get_line_width() * math.hypot(sx, sy))})
        self._c.new_path()


def _n(v):
    return f"{round(v, 2):g}"


def _hex(rgb):
    return "#" + "".join(f"{round(c * 255):02X}" for c in rgb)


def shapes(symbol):
    rec = Recorder()
    emblem(rec, symbol)
    return rec.shapes


def android_vector(symbol, name, monochrome=False) -> str:
    lines = ['<?xml version="1.0" encoding="utf-8"?>',
             f"<!-- {name}: schild in de NVict-huisstijl. Gemaakt door make_icon.py; niet met de hand wijzigen. -->",
             '<vector xmlns:android="http://schemas.android.com/apk/res/android"',
             '    android:width="108dp"', '    android:height="108dp"',
             '    android:viewportWidth="108"', '    android:viewportHeight="108">']
    for s in shapes(symbol):
        lines.append("    <path")
        if "width" in s:
            lines.append(f'        android:strokeColor="{s["color"]}"')
            lines.append(f'        android:strokeWidth="{s["width"]}"')
            lines.append(f'        android:strokeLineCap="{s["cap"]}"')
            lines.append(f'        android:strokeLineJoin="{s["join"]}"')
        else:
            lines.append(f'        android:fillColor="{s["color"]}"')
            if s["evenodd"]:
                lines.append('        android:fillType="evenOdd"')
        lines.append(f'        android:pathData="{s["d"]}" />')
    lines.append("</vector>")
    return "\n".join(lines) + "\n"


def svg(symbol, name) -> str:
    """Het hele pictogram (met donker vlak en ronde hoeken) als SVG van 512 x 512."""
    s = 512 * EMBLEM_SCALE
    off = 256 - 54 * s
    lines = ['<?xml version="1.0" encoding="UTF-8"?>',
             '<svg xmlns="http://www.w3.org/2000/svg" width="512" height="512" viewBox="0 0 512 512">',
             f"  <title>{name}</title>",
             f'  <rect width="512" height="512" rx="{_n(512 * 0.18)}" fill="{_hex(BG)}"/>',
             f'  <g transform="translate({_n(off)} {_n(off)}) scale({_n(s)})">']
    for sh in shapes(symbol):
        if "width" in sh:
            lines.append(f'    <path d="{sh["d"]}" fill="none" stroke="{sh["color"]}" stroke-width="{sh["width"]}" '
                         f'stroke-linecap="{sh["cap"]}" stroke-linejoin="{sh["join"]}"/>')
        else:
            rule = ' fill-rule="evenodd"' if sh["evenodd"] else ""
            lines.append(f'    <path d="{sh["d"]}" fill="{sh["color"]}"{rule}/>')
    lines += ["  </g>", "</svg>"]
    return "\n".join(lines) + "\n"


# ---- bestanden schrijven --------------------------------------------------------------------------------------

def save_ico(symbol, path: Path, sizes):
    frames = [render(symbol, s) for s in sorted(sizes, reverse=True)]
    frames[0].save(path, format="ICO", sizes=[(f.width, f.height) for f in frames], append_images=frames[1:])


def fit(symbol, width: int, height: int) -> Image.Image:
    """Het pictogram gecentreerd op een doorzichtig vlak van een andere verhouding."""
    side = min(width, height)
    canvas = Image.new("RGBA", (width, height), (0, 0, 0, 0))
    canvas.alpha_composite(render(symbol, side), ((width - side) // 2, (height - side) // 2))
    return canvas


def store_assets(symbol, folder: Path):
    """Afbeeldingen voor het Store-pakket (msix/Assets) van NVict Sync en de System Tool."""
    folder.mkdir(parents=True, exist_ok=True)
    for scale in (100, 200, 400):
        f = scale / 100
        render(symbol, round(150 * f)).save(folder / f"Square150x150Logo.scale-{scale}.png")
        render(symbol, round(44 * f)).save(folder / f"Square44x44Logo.scale-{scale}.png")
        render(symbol, round(50 * f)).save(folder / f"StoreLogo.scale-{scale}.png")
    for scale in (100, 200):
        width, height = round(310 * scale / 100), round(150 * scale / 100)
        side = int(height * 0.95)
        canvas = Image.new("RGBA", (width, height), (0, 0, 0, 0))
        canvas.alpha_composite(render(symbol, side), ((width - side) // 2, (height - side) // 2))
        canvas.save(folder / f"Wide310x150Logo.scale-{scale}.png")
    for size in STORE_TARGETS:  # taakbalk en Startmenu, 100% t/m 400%
        small = render(symbol, size)
        small.save(folder / f"Square44x44Logo.targetsize-{size}.png")
        small.save(folder / f"Square44x44Logo.targetsize-{size}_altform-unplated.png")


def android_foregrounds(symbol, res: Path, folder: str):
    for density, size in DENSITIES.items():
        foreground(symbol, size).save(res / f"{folder}-{density}" / "ic_launcher_foreground.png")


def build_reader(root: Path, sym):
    render(sym, 1024).save(root / "logo.png")
    render(sym, 1024).save(root / "reader_logo.png")
    save_ico(sym, root / "favicon.ico", ICO_ALL)
    save_ico(sym, root / "pdf_file_icon.ico", ICO_ALL)   # pictogram van pdf-bestanden in de Verkenner
    (root / "nvict_pdf_icon.svg").write_text(svg(sym, "NVict Reader"), encoding="utf-8")
    for size in (71, 150, 300):
        render(sym, size, rounded=False).save(root / "msix" / "store" / f"AppTileIcon_{size}x{size}.png")
    print("Draai hierna: python msix/make_assets.py (Store-afbeeldingen uit logo.png)")


def build_reader_android(root: Path, sym):
    res = root / "app" / "src" / "main" / "res"
    android_foregrounds(sym, res, "mipmap")
    render(sym, 512).save(res / "drawable-nodpi" / "reader_logo.png")
    render(sym, 512, rounded=False).convert("RGB").save(root / "distribution" / "play-icon-512.png")


def build_etiketten(root: Path, sym):
    render(sym, 1024).save(root / "Logo.png")
    save_ico(sym, root / "favicon.ico", ICO_ALL)
    (root / "nvict_label_icon.svg").write_text(svg(sym, "NVict Etiketten Maker"), encoding="utf-8")


def _build_assets(root: Path, sym, stem: str, title: str, ico_sizes, png_size: int):
    assets = root / "assets"
    (assets / f"{stem}_icon.svg").write_text(svg(sym, title), encoding="utf-8")
    render(sym, 1024).save(assets / f"{stem}_card.png")
    render(sym, png_size).save(assets / f"{stem}.png")
    save_ico(sym, assets / f"{stem}.ico", ico_sizes)
    for height in (32, 40, 48, 56, 64, 80, 96):   # zie LOGO_HEIGHTS in app.py
        render(sym, height).save(assets / f"logo_{height}.png")
    store_assets(sym, root / "msix" / "Assets")


def build_sync(root: Path, sym):
    _build_assets(root, sym, "nvict_sync", "NVict Sync", ICO_BASIC, 256)


def build_tool(root: Path, sym):
    _build_assets(root, sym, "nvict_tool", "NVict System Tool", ICO_ALL, 1024)
    fit(sym, 448, 512).save(root / "assets" / "nvict_tool_website.png")


def build_note(root: Path, sym):
    drawable = root / "app" / "src" / "main" / "res" / "drawable"
    (drawable / "ic_launcher_foreground.xml").write_text(android_vector(sym, "NVict Note"), encoding="utf-8")
    save_ico(sym, root / "desktop" / "icon.ico", ICO_BASIC)
    render(sym, 512).save(root / "desktop" / "icon.png")
    render(sym, 256).save(root / "desktop" / "src" / "main" / "resources" / "icon.png")


def build_idp(root: Path, sym):
    android_foregrounds(sym, root / "app" / "src" / "main" / "res", "drawable")
    save_ico(sym, root / "desktop" / "icon.ico", ICO_BASIC)
    render(sym, 256).save(root / "desktop" / "icon.png")
    render(sym, 256).save(root / "shared" / "src" / "commonMain" / "composeResources" / "drawable" / "app_icon.png")


def build_guard(root: Path, sym):
    drawable = root / "app" / "src" / "main" / "res" / "drawable"
    (drawable / "ic_launcher_foreground.xml").write_text(android_vector(sym, "NVict Guard"), encoding="utf-8")


APPS = {  # APP: (symbool, bestanden schrijven, aantal mappen tussen dit bestand en de hoofdmap van het project)
    "reader": (sym_reader, build_reader, 1),                  # msix/make_icon.py
    "reader-android": (sym_reader, build_reader_android, 1),  # tools/make_icon.py
    "etiketten": (sym_etiketten, build_etiketten, 0),         # make_icon.py
    "sync": (sym_sync, build_sync, 1),                        # assets/make_icon.py
    "tool": (sym_tool, build_tool, 1),                        # assets/make_icon.py
    "note": (sym_note, build_note, 1),                        # tools/make_icon.py
    "idp-lite": (sym_idp, build_idp, 1),                      # tools/make_icon.py
    "guard": (sym_guard, build_guard, 1),                     # tools/make_icon.py
}


def main():
    symbol, build, depth = APPS[APP]
    root = Path(sys.argv[1]) if len(sys.argv) > 1 else Path(__file__).resolve().parents[depth]
    build(root, symbol)
    print("Pictogram geschreven in", root)


if __name__ == "__main__":
    main()
