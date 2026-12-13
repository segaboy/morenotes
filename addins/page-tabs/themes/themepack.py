"""Build or audit a complete MoreTabs format 2 pack. Requires Python 3 and Pillow."""

import argparse
from io import BytesIO
from pathlib import Path
import re
import sys
import tempfile
import unicodedata
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZIP_DEFLATED, ZIP_STORED, ZipFile
from zlib import error as DeflateError

from PIL import Image


FILES = ("theme.xml", "icon.png", "fallback.png", "menu.jpg", "strip.jpg", "pattern.png", "effect.png", "start.jpg", "guides.png")
MIB = 1024 * 1024
BUILTINS = set("notebookcolors fall winter spring summer christmas".split())
PATTERNS = set("PolkaDots PawPrints DiagonalLines Pinstripes Crosshatch Checks Diamonds Waves Chevrons Stars MapleLeaves".split())
EFFECTS = set("Flames Snowfall FallingLeaves LavaLamp RoboCopVisor InkRipple ShootingStars SpeedTrails DriftingPetals".split())
# (minimum width, maximum width, minimum height, maximum height, minimum width/height)
SIZES = {
    "icon.png": (12, 128, 12, 128, 1),
    "fallback.png": (32, 1024, 8, 256, 2),
    "menu.jpg": (1024, 8192, 64, 1024, 5),
    "strip.jpg": (4096, 12288, 96, 256, 40),
    "start.jpg": (480, 2560, 300, 1600, 1.25),
    "guides.png": (96, 96, 32, 32, 3),
    "pattern.png": (16, 16, 16, 16, 1),
    "effect.png": (896, 896, 40, 40, 1),
}


def require(condition, message):
    if not condition:
        raise ValueError(message)


class ThemeXML(ET.TreeBuilder):
    def doctype(self, name, pubid, system):
        raise ValueError("theme.xml: DTDs are unsupported")


def luminance(color):
    channels = [int(color[i:i + 2], 16) / 255 for i in (1, 3, 5)]
    linear = [v / 12.92 if v <= 0.04045 else ((v + 0.055) / 1.055) ** 2.4 for v in channels]
    return sum(v * weight for v, weight in zip(linear, (0.2126, 0.7152, 0.0722)))


def manifest(data, *, new_pack=False):
    root = ET.fromstring(data.decode("utf-8-sig"), parser=ET.XMLParser(target=ThemeXML()))
    require(root.tag == "moreTabsTheme" and root.get("format") == "2", "theme.xml: expected moreTabsTheme format 2")
    require(set(root.attrib) - {"description"} == {"format", "name", "id"},
            "theme.xml: expected format, name, id and an optional description on moreTabsTheme")
    theme_id = root.get("id", "")
    require(re.fullmatch(r"[a-z][a-z0-9-]{0,47}", theme_id) and theme_id not in BUILTINS,
            "theme.xml: missing, invalid or reserved theme ID")
    require(not re.fullmatch(r"con|prn|aux|nul|com[1-9]|lpt[1-9]", theme_id),
            "theme.xml: choose an ID usable as a Windows filename")
    title = root.get("name", "").strip()
    require(0 < len(title.encode("utf-16-le")) <= 128 and not any(unicodedata.category(c) == "Cc" for c in title),
            "theme.xml: provide a printable display name of up to 64 UTF-16 code units")
    if "description" in root.attrib:
        description = root.get("description").strip()
        require(0 < len(description.encode("utf-16-le")) <= 128
                and not any(unicodedata.category(c) in ("Cc", "Zl", "Zp") for c in description),
                "theme.xml: description must be one printable line of up to 64 UTF-16 code units")
    require(sorted(e.tag for e in root) == ["palette", "suite"], "theme.xml: supply one palette and one suite")
    palette = root.find("palette")
    require(set(palette.attrib) == {"light", "dark", "wordmarkOnLight", "wordmarkOnDark"} and len(palette) == 0,
            "theme.xml: expected only light, dark, wordmarkOnLight and wordmarkOnDark on palette")
    for key in ("light", "dark", "wordmarkOnLight", "wordmarkOnDark"):
        inks = palette.get(key, "").split() if key in ("light", "dark") else [palette.get(key, "")]
        count = 6 if key in ("light", "dark") else 1
        require(len(inks) == count and all(re.fullmatch(r"#[a-fA-F0-9]{6}", c) for c in inks),
                f"theme.xml: {key} needs {count} #RRGGBB color(s)")
    if new_pack:
        # TabRenderer.BookmarkInk uses the fourth swatch, then adjusts it to the actual surface.
        on_light, on_dark = (palette.get(key).split()[3] for key in ("light", "dark"))
        require(luminance(on_light) < luminance(on_dark),
                "theme.xml: the fourth bookmark star color in light must be darker than the fourth in dark")
    for key, surface in (("wordmarkOnLight", "#F2F2F2"), ("wordmarkOnDark", "#242424")):
        a, b = sorted((luminance(palette.get(key)), luminance(surface)))
        require((b + 0.05) / (a + 0.05) >= 4.5, f"theme.xml: {key} needs 4.5:1 contrast on {surface}")
    suite = root.find("suite")
    require(set(suite.attrib) == {"pattern", "effect", "imageEffect"} and len(suite) == 0,
            "theme.xml: expected only pattern, effect and imageEffect on suite")
    require(suite.get("pattern") in PATTERNS, "theme.xml: select a named pattern slot for pattern.png")
    require(suite.get("effect") in EFFECTS, "theme.xml: select a named effect slot for effect.png")
    require(suite.get("imageEffect") in EFFECTS | {"None"}, "theme.xml: invalid or missing imageEffect")
    return theme_id, title


def check_new_icon(alpha):
    require(alpha.width >= 56, "icon.png: new themes need at least 56 x 56 px for 200% scaling")
    require(alpha.getextrema()[0] == 0, "icon.png: leave transparent space around the emblem")
    # A tiny dot on a large transparent canvas passes a source-only alpha check.
    for side in (13, 16, 28):
        sample = alpha.resize((side, side), Image.Resampling.LANCZOS)
        ink = sum(sample.histogram()[128:])
        require(0.10 <= ink / (side * side) <= 0.95,
                f"icon.png: emblem must cover 10-95% of the square at {side} px")


def check_art(name, data, *, new_pack=False):
    with Image.open(BytesIO(data)) as image:
        expected = "PNG" if name.endswith(".png") else "JPEG"
        require(image.format == expected and getattr(image, "n_frames", 1) == 1, f"{name}: expected a single-frame {expected}")
        w, h = image.size
        lo_w, hi_w, lo_h, hi_h, ratio = SIZES[name]
        require(lo_w <= w <= hi_w and lo_h <= h <= hi_h and w >= ratio * h
                and (name != "icon.png" or w == h) and (name != "start.jpg" or 5*w <= 12*h), f"{name}: invalid geometry {w} x {h}")
        image.verify()
    with Image.open(BytesIO(data)) as image:
        rgba = image.convert("RGBA")  # Force a full decode after verifying the header and dimensions.
    alpha = rgba.getchannel("A")
    lo, hi = alpha.getextrema()
    require(hi > 0 and rgba.convert("RGBa").getcolors(1) is None, f"{name}: blank or single-color artwork")
    if name in ("icon.png", "pattern.png"):
        require(lo < 128 <= hi, f"{name}: needs both a visible silhouette and background space")
    if name == "icon.png" and new_pack:
        check_new_icon(alpha)
    if name == "guides.png":
        for i, role in enumerate(("arrowhead", "page", "bookmark")):
            cell = alpha.crop((i * 32, 0, (i + 1) * 32, 32))
            low, high = cell.getextrema()
            require(low < 128 <= high, f"guides.png: {role} needs ink and transparent space")
            if i == 0:
                require(cell.crop((13, 0, 19, 3)).getextrema()[1] >= 128, "guides.png: place the arrow tip at the top center")
    if name == "effect.png":
        visible_frames = set()
        for x in range(0, 896, 112):
            cell = rgba.crop((x, 0, x + 112, 40))
            require(cell.getchannel("A").getextrema()[0] < 255, f"{name}: opaque overlay in frame {1 + x // 112}")
            if x == 0:
                require(cell.getchannel("A").getbbox(), f"{name}: the reduced-motion first frame is empty")
            visible_frames.add(cell.convert("RGBa").tobytes())  # Ignore RGB changes in invisible pixels.
        require(len(visible_frames) > 1, f"{name}: the eight frames show no visible change")


def audit(path, *, new_pack=False):
    require(path.suffix == ".moretabstheme", "use the .moretabstheme extension")
    require(path.stat().st_size <= 16 * MIB, "archive exceeds 16 MiB")
    with ZipFile(path) as archive:
        names = archive.namelist()
        missing = sorted(set(FILES) - set(names))
        require(not missing, "missing required file(s): " + ", ".join(missing))
        require(sorted(names) == sorted(FILES), "extra, duplicate or nested ZIP entries")
        total = 0
        for info in archive.infolist():
            total += info.file_size
            require(info.compress_type in (ZIP_STORED, ZIP_DEFLATED) and not info.flag_bits & 1,
                    f"{info.filename}: expected an unencrypted stored or deflated entry")
            limit = 16384 if info.filename == "theme.xml" else 16 * MIB
            require(0 < info.file_size <= limit and total <= 24 * MIB, f"{info.filename}: invalid expanded size")
        identity = manifest(archive.read("theme.xml"), new_pack=new_pack)
        for name in FILES[1:]:
            try:
                check_art(name, archive.read(name), new_pack=new_pack)
            except (OSError, Image.DecompressionBombError) as error:
                raise ValueError(f"{name}: {error}") from error
    return identity


def build(folder):
    folder = folder.resolve()
    for name in FILES:
        source = folder / name
        limit = 16384 if name == "theme.xml" else 16 * MIB
        require(source.is_file() and 0 < source.stat().st_size <= limit, f"missing, empty or oversized source: {name}")
    require(sum((folder / n).stat().st_size for n in FILES) <= 24 * MIB, "sources exceed 24 MiB")
    with tempfile.TemporaryDirectory(dir=folder.parent) as temp:
        candidate = Path(temp) / "candidate.moretabstheme"
        with ZipFile(candidate, "w", ZIP_DEFLATED) as archive:
            for name in FILES:
                archive.write(folder / name, name)
        theme_id, title = audit(candidate, new_pack=True)
        output = folder.parent / (theme_id + ".moretabstheme")
        candidate.replace(output)
    return output, title


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("action", choices=("build", "check"))
    parser.add_argument("path", type=Path, help="asset folder for build, finished .moretabstheme for check")
    parser.add_argument("--new", action="store_true", help="check emblem and bookmark colors for new themes (always on for build)")
    args = parser.parse_args()
    try:
        if args.action == "build":
            path, title = build(args.path)
        else:
            path = args.path
            _, title = audit(path, new_pack=args.new)
        print(f"PASS  {title}  {path}")
    except (OSError, ValueError, BadZipFile, DeflateError, EOFError, SyntaxError) as error:
        sys.exit(f"FAIL  {error}")
