# Create an installable MoreTabs theme

A `.moretabstheme` file is a ZIP archive that MoreTabs for Windows can install from **Settings → Appearance → Install theme...**. This page is the complete authoring contract for **format 1**. A theme can supply its own repeating motif and an original eight-frame animation as well as its artwork and palettes.

The [Summer Postcard example](examples/summer-postcard.moretabstheme) contains the two panoramas, an original sailboat motif, and an eight-frame sea-sparkle effect. Download the raw file to install it or open it as a ZIP to inspect the source assets.

## Prompt for ChatGPT, Claude, or another assistant

Copy the prompt below and replace the bracketed brief. Use an assistant that can generate images, create files, and return a downloadable archive. If it cannot browse, attach this README.

> Read https://raw.githubusercontent.com/segaboy/morenotes/main/addins/page-tabs/themes/README.md and follow the MoreTabs format 1 contract. Build a finished, downloadable `.moretabstheme` for this brief.
>
> **My theme:** [Describe the subject, setting, time of day, materials, mood, and colors. Describe the small icon. Say what should appear at the right of the wide scene, what the repeating motif should look like, and what should move in the animation.]
>
> Turn the brief into a coordinated emblem, a menu scene, a compact illustration, and a truly ultrawide strip scene. Generate the artwork, choose six accents for each Office appearance and two wordmark colors, and provide the XML manifest. Design a repeating motif and a seamless effect when the brief calls for original decorations. Include the corresponding PNGs and choose suitable pattern and effect slots. Choose an image effect that keeps the panorama readable. Scale images proportionally and prioritize the right-hand subject. Open and inspect the finished archive. Return the actual installable file, its display name, and one sentence explaining how to try its suite.

## Files at the root of the ZIP

Use these exact lowercase filenames. Store each file once, directly at the archive root. Include only the required files and any optional artwork below. Use ordinary, unencrypted ZIP compression.

| File | Dimensions and role |
| --- | --- |
| `theme.xml` | Required. UTF-8 XML manifest, up to 16 KiB. |
| `icon.png` | Required. Square, 12–128 px per side. Design a transparent emblem that reads at 13–19 px. MoreTabs places it beside its own wordmark and on tabs. |
| `fallback.png` | Required. Compact scene, width 32–1024 px, height 8–256 px, width at least twice its height. A 96 × 24 illustration works well. |
| `menu.jpg` | Required. Width 1024–8192 px, height 64–1024 px, aspect ratio at least 5:1. Aim for 1536 × 192. Compose for the shallow menu header, with recognizable detail beyond the logo and behind the tinted tools pill. |
| `strip.jpg` | Required. Width 4096–12288 px, height 96–256 px, aspect ratio at least 40:1. Aim for **6144 × 128**. Put the focal point near the right edge and keep key details near the vertical center. |
| `pattern.png` | Optional. A transparent **16 × 16** repeating motif. Alpha of 128 or greater marks the shape. MoreTabs supplies the ink color for contrast. |
| `effect.png` | Optional. A transparent **896 × 40** sprite sheet. Place **8 frames of 112 × 40** side by side, in playback order, flush with one another. |

Use single-frame PNGs and JPEGs, including for the sprite sheet. The archive limit is 16 MiB on disk and 24 MiB total uncompressed. Use original or appropriately licensed assets suitable for redistribution. Put any credits inside the XML as a comment. Packages contain data files only.

## Manifest

```xml
<?xml version="1.0" encoding="utf-8"?>
<moreTabsTheme format="1" id="summer-postcard" name="Summer Postcard">
  <palette wordmarkOnLight="#104A65" wordmarkOnDark="#BAF4FA"
           light="#187187 #BF7929 #41786D #C65D3B #335F8F #8F4772"
           dark="#77DDE8 #FFD182 #89D7CA #FFA58D #98C7FF #EFAACE" />
  <suite pattern="Waves" effect="InkRipple" imageEffect="InkRipple" />
</moreTabsTheme>
```

- **Identity.** Choose a stable ID of 1–48 lowercase ASCII letters, digits, or hyphens, starting with a letter. The eleven built-in IDs are reserved. A display name can contain 1–64 printable characters. Reinstalling a package with the same ID replaces its artwork and retains user preferences. Choose a fresh ID for an independent theme.
- **Palette.** Use exactly six space-separated `#RRGGBB` colors in each palette. MoreTabs uses the first two to tint Tools, Pinned, tabs, and hover states. The full set supplies notebook and section swatches. Preview both wordmark colors over their intended backgrounds. MoreTabs also checks the rendered contrast.
- **Suite.** Specify every attribute. `pattern` supplies the group and bookmark-heading motif and `effect` the group effect when the user enables **Apply whole theme suite**. `imageEffect` supplies the initial effect on the strip panorama independently. Use `None` for a still scene. Users can override it from the image's **Effects** menu, including turning it off.
- **Custom pattern.** Choose a non-`None` pattern slot when including `pattern.png`. Within this theme that menu choice uses the supplied silhouette wherever MoreTabs paints that pattern, including page bookmarks. Choose a slot with spacing that suits the motif. Keep the shape sparse and allow some transparent space at its edges. **Loop pattern** scrolls the motif.
- **Custom effect.** Choose a non-`None` effect slot when including `effect.png`. Within this theme that effect choice uses the supplied frames on groups, bookmark headings and the strip image. Set `imageEffect` to the same slot to use the original animation on the panorama. A different slot uses its built-in animation. Keep most pixels transparent, use low-alpha highlights, and join both horizontal edges and the last-to-first frame cleanly. Frame one should also look good as a still. The default cycle lasts about 3.84 seconds.
- **Built-in decorations.** Omitting either optional PNG uses the corresponding built-in artwork. The XML uses the exact, case-sensitive identifiers below.

| Attribute | Accepted identifiers |
| --- | --- |
| `pattern` | `None`, `PolkaDots`, `PawPrints`, `DiagonalLines`, `Pinstripes`, `Crosshatch`, `Checks`, `Diamonds`, `Waves`, `Chevrons`, `Stars`, `MapleLeaves` |
| `effect`, `imageEffect` | `None`, `Flames`, `Snowfall`, `FallingLeaves`, `LavaLamp`, `RoboCopVisor`, `InkRipple`, `ShootingStars`, `SpeedTrails`, `DriftingPetals` |

## Compose and preview the panoramas

Generate or outpaint a scene wide enough for the strip. If the generator limits the canvas ratio, generate left, middle and right views at the same camera height, lighting, perspective and scale. Align overlapping landmarks, blend the joins, then crop a horizontal band. Resize equally on both axes so circles stay round. The menu and the strip have different proportions and can use different compositions of the same setting.

MoreTabs draws the strip art across the ribbon insets and applies its own fade along the trailing group. Deliver full-color artwork without a baked-in fade, text, UI chrome or pre-rounded corners. Preview the panorama at 40–60 px high with much of the left side covered. Test a narrow window, a full-width window, both Office color schemes, and the static first frame. Windows high contrast omits decorative scenery and reduced-motion settings keep effects stationary.

## Package and install

This Python example uses only the standard library. Run it from the folder containing the finished files. It creates the archive one directory above that folder.

```python
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile
from xml.etree import ElementTree

required = ["theme.xml", "icon.png", "fallback.png", "menu.jpg", "strip.jpg"]
optional = [name for name in ("pattern.png", "effect.png") if Path(name).is_file()]
theme_id = ElementTree.parse("theme.xml").getroot().attrib["id"]
output = Path("..") / (theme_id + ".moretabstheme")
with ZipFile(output, "w", compression=ZIP_DEFLATED) as package:
    for name in required + optional:
        package.write(name, arcname=name)
with ZipFile(output) as package:
    assert package.testzip() is None
    assert set(package.namelist()) == set(required + optional)
print(output.resolve())
```

Choose **Settings → Appearance → Install theme...** and select the file. MoreTabs validates the package, installs it for the current Windows user, and selects it. To try the group decorations, turn on **Apply whole theme suite**. Right-click the exposed panorama and choose **Effects** to try its animation. The installed theme remains in Appearance alongside the built-in themes after restarting MoreTabs.
