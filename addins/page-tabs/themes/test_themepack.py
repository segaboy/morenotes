from io import BytesIO
from pathlib import Path
import tempfile
import unittest
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from PIL import Image

from themepack import FILES, audit, build, manifest


EXAMPLE = Path(__file__).parent / "examples" / "summer-postcard.moretabstheme"


class ThemePackTests(unittest.TestCase):
    def setUp(self):
        scratch = tempfile.TemporaryDirectory()
        self.addCleanup(scratch.cleanup)
        self.root = Path(scratch.name)
        self.assets = self.root / "sources"
        self.assets.mkdir()
        with ZipFile(EXAMPLE) as archive:
            for name in FILES:
                (self.assets / name).write_bytes(archive.read(name))

    def write_archive(self, entries):
        path = self.root / "review.moretabstheme"
        with ZipFile(path, "w") as archive:
            for name, contents in entries:
                archive.writestr(name, contents)
        return path

    def test_complete_pack_round_trip(self):
        (self.assets / "preview.png").write_bytes(b"work in progress")
        output, title = build(self.assets)
        self.assertEqual(output.name, "summer-postcard.moretabstheme")
        self.assertEqual(audit(output), ("summer-postcard", title))
        self.assertEqual(audit(EXAMPLE), audit(output))

    def test_optional_theme_description(self):
        root = ET.parse(self.assets / "theme.xml").getroot()
        root.attrib.pop("description", None)
        original = ET.tostring(root, encoding="utf-8")

        def xml(extra):
            return original.replace(b"<moreTabsTheme ", b"<moreTabsTheme " + extra.encode("utf-8") + b" ")

        bare = xml("")
        for caption in ("Sails &amp; sunshine", "☀" * 64, "🌊" * 32):
            with self.subTest(caption=caption):
                self.assertEqual(manifest(xml(f'description="{caption}"')), manifest(bare))
        for caption in ("", "  ", "sea&#10;breeze", "sea&#9;breeze", "sea&#x2028;breeze",
                        "sea&#x2029;breeze", "x" * 65, "🌊" * 32 + "x"):
            with self.subTest(caption=caption), self.assertRaisesRegex(ValueError, "description"):
                manifest(xml(f'description="{caption}"'))
        with self.assertRaises(ValueError):
            manifest(xml('unexpected="extra"'))

    def test_new_bookmark_colors_use_fourth_swatch_and_preserve_legacy_packs(self):
        xml = self.assets / "theme.xml"
        tree = ET.parse(xml)
        palette = tree.find("palette")
        for light, dark in (("#FFD700", "#FFD700"), ("#E2F4FF", "#134F77")):
            with self.subTest(light=light, dark=dark):
                for key, color in (("light", light), ("dark", dark)):
                    colors = palette.get(key).split()
                    colors[3] = color
                    palette.set(key, " ".join(colors))
                tree.write(xml, encoding="utf-8")
                archive = self.write_archive((name, (self.assets / name).read_bytes()) for name in FILES)
                self.assertEqual(audit(archive)[0], "summer-postcard")
                with self.assertRaisesRegex(ValueError, "fourth bookmark star"):
                    audit(archive, new_pack=True)
                with self.assertRaisesRegex(ValueError, "fourth bookmark star"):
                    build(self.assets)

    def test_new_icon_size_and_legacy_audit(self):
        icon = self.assets / "icon.png"
        with Image.open(icon) as image:
            original = image.convert("RGBA")
        for size in (12, 55, 56, 128):
            with self.subTest(side=size):
                original.resize((size, size)).save(icon)
                archive = self.write_archive((name, (self.assets / name).read_bytes()) for name in FILES)
                self.assertEqual(audit(archive)[0], "summer-postcard")
                if size < 56:
                    with self.assertRaisesRegex(ValueError, "56"):
                        audit(archive, new_pack=True)
                    with self.assertRaisesRegex(ValueError, "56"):
                        build(self.assets)
                else:
                    self.assertEqual(audit(archive, new_pack=True), audit(build(self.assets)[0]))
        original.resize((64, 56)).save(icon)
        with self.assertRaisesRegex(ValueError, "geometry"):
            build(self.assets)

    def test_new_icons_need_a_readable_silhouette(self):
        for background, emblem in ((0, 255), (255, 0), (100, 255)):
            icon = Image.new("RGBA", (128, 128), (0, 0, 0, background))
            icon.putpixel((64, 64), (255, 255, 255, emblem))
            icon.save(self.assets / "icon.png")
            with self.subTest(alpha=background), self.assertRaisesRegex(ValueError, "icon.png"):
                build(self.assets)

    def test_every_asset_required_before_replacing_output(self):
        output, _ = build(self.assets)
        previous = output.read_bytes()
        for name in FILES:
            with self.subTest(name=name):
                source = self.assets / name
                saved = source.read_bytes()
                source.unlink()
                with self.assertRaisesRegex(ValueError, name):
                    build(self.assets)
                self.assertEqual(output.read_bytes(), previous)
                source.write_bytes(saved)

    def test_final_archive_rejects_unexpected_entries(self):
        entries = [(name, (self.assets / name).read_bytes()) for name in FILES]
        for name in ("logo-dark.png", "folder/pattern.png"):
            with self.subTest(name=name), self.assertRaisesRegex(ValueError, "entries"):
                audit(self.write_archive(entries + [(name, b"preview")]))
        with self.assertRaisesRegex(ValueError, "missing"):
            audit(self.write_archive(entries[:-1]))

    def test_manifest_bindings_and_logo_contrast(self):
        path = self.assets / "theme.xml"
        original = path.read_text(encoding="utf-8")
        for old, new in [('name="Summer Postcard"', 'name=" "'), ("summer-postcard", "notebookcolors"),
                         ('pattern="Waves"', 'pattern="None"'), ('effect="InkRipple"', 'effect="None"'),
                         ('imageEffect="InkRipple"', 'imageEffect="sparkles"'), ("#104A65", "#EEEEEE"),
                         ("#BAF4FA", "#222222"), (" #BF7929", "")]:
            with self.subTest(change=new), self.assertRaises(ValueError):
                path.write_text(original.replace(old, new), encoding="utf-8")
                build(self.assets)
        path.write_text(original.replace('imageEffect="InkRipple"', 'imageEffect="None"'), encoding="utf-8")
        self.assertEqual(build(self.assets)[1], "Summer Postcard")

    def test_motif_cannot_disappear_after_thresholding(self):
        motif = Image.new("RGBA", (16, 16), (255, 255, 255, 0))
        motif.putpixel((8, 8), (255, 255, 255, 127))
        motif.save(self.assets / "pattern.png")
        with self.assertRaisesRegex(ValueError, "pattern.png"):
            build(self.assets)

    def test_hidden_rgb_changes_are_not_animation(self):
        sheet = Image.new("RGBA", (896, 40))
        for frame in range(8):
            sheet.putpixel((frame * 112 + 1, 1), (250, 220, 200, 150))
            sheet.putpixel((frame * 112, 0), (16 * frame, 0, 0, 0))
        sheet.save(self.assets / "effect.png")
        with self.assertRaisesRegex(ValueError, "no visible change"):
            build(self.assets)

    def test_start_page_assets(self):
        xml = self.assets / "theme.xml"
        original = xml.read_bytes()
        xml.write_bytes(original.replace(b'format="2"', b'format="1"'))
        with self.assertRaisesRegex(ValueError, "format 2"):
            build(self.assets)
        xml.write_bytes(original)
        scene = self.assets / "start.jpg"
        original = scene.read_bytes()
        Image.new("RGB", (1024, 320)).save(scene)
        with self.assertRaisesRegex(ValueError, "geometry"):
            build(self.assets)
        scene.write_bytes(original)
        sheet = self.assets / "guides.png"
        with Image.open(sheet) as image:
            valid = image.convert("RGBA")
        for i, role in enumerate(("arrowhead", "page", "bookmark")):
            damaged = valid.copy()
            damaged.paste((0, 0, 0, 0), (32*i, 0, 32*i+32, 32))
            damaged.save(sheet)
            with self.assertRaisesRegex(ValueError, role):
                build(self.assets)

    def test_invalid_images_preserve_previous_pack(self):
        output, _ = build(self.assets)
        previous = output.read_bytes()
        buffer = BytesIO()
        Image.new("RGB", (160, 90)).save(buffer, "JPEG")
        for name, data in (("strip.jpg", buffer.getvalue()), ("menu.jpg", b"broken JPEG")):
            with self.subTest(name=name):
                path = self.assets / name
                saved = path.read_bytes()
                path.write_bytes(data)
                with self.assertRaisesRegex(ValueError, name):
                    build(self.assets)
                self.assertEqual(output.read_bytes(), previous)
                path.write_bytes(saved)


if __name__ == "__main__":
    unittest.main()
