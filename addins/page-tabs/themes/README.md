# Create a complete MoreTabs theme

A theme request can be a single word. The author supplies **a name, a stable ID, two themed MoreTabs logo treatments, an emblem, four scene compositions, a start-page guide sheet, two palettes, a repeating pattern, an animation, and the settings that connect them**. Deliver one downloadable `<id>.moretabstheme` file that opens in **Settings → Appearance → Install theme...**.

## Prompt for ChatGPT, Claude, or another generator

```text
Read https://raw.githubusercontent.com/segaboy/morenotes/main/addins/page-tabs/themes/README.md
(or use the attached guide). Make a complete, downloadable MoreTabs theme for this brief:

[Anything from “rain” to a detailed art direction.]

Use my specific choices and design everything I left open, including the name and a short description for the theme list. Generate every asset in the complete-pack specification. Draw a distinctive transparent square icon.png at 128 × 128, then check it on the toolbar and in the Appearance list. Build both branded logo treatments, a custom motif and an original eight-frame effect.

Match filled bookmark stars and the bookmark removal × to this theme. Put a darker shade of the chosen accent fourth in the light palette and a lighter shade fourth in the dark palette. Check both marks on colored and hovered rows.

Inspect the artwork at display size, validate the finished archive with check --new, fix any failures, and return the actual .moretabstheme file with one sentence on how to try it.
```

A generator needs the ability to create images, write files, and attach a download. The [Summer Postcard pack](examples/summer-postcard.moretabstheme) is a working reference. Its summer artwork, identity and colors belong to that example. Give each new theme its own artwork and identity.

## Turn an incomplete brief into a complete design

| If the user leaves this open | The author supplies |
| --- | --- |
| Name or ID | Coin a short, distinctive display name from the subject and setting. Derive a readable lowercase ID and use it as the filename. Keep a supplied name. Preserve the original ID when revising an existing pack. |
| Mood, style or scene | Choose a specific place, time, focal subject, light source, materials and secondary details. Carry these choices through both panoramas, the compact fallback and the separate start-page illustration. A mood or a color alone is enough to proceed. |
| Emblem or alternative logos | Pick one recognizable object from the scene. Draw it on a transparent square canvas for the theme list, toolbar and both **MoreTabs** logos. Choose two contrasting wordmark inks. |
| Colors | Choose six coordinated swatches for light surfaces and six for dark ones. Give the primary and secondary distinct roles. Choose the fourth pair for bookmarks. For monochrome briefs use distinguishable values of the same hue. |
| Empty start page | Generate a dedicated landscape illustration with its focal subject in the upper right. Design matching arrowhead, page and bookmark silhouettes. Supply both assets even when the brief only names a mood. |
| Pattern | Draw a bespoke 16 × 16 silhouette based on a secondary object or texture. Choose the named pattern slot that gives it suitable spacing. |
| Effect or motion | Design a subtle event native to the scene, such as rain crossing a lamp or a glint moving across glass. Draw eight frames. Choose a named effect slot and use it for the strip image by default. |
| Quiet appearance or a still image | Include the complete motif and animation. Set `imageEffect="None"` for an explicitly still panorama. Group decorations remain available through **Apply whole theme suite**. A user's existing suite setting controls whether they appear. |
| Missing files or references | Generate finished replacements consistent with the brief. Resolve routine creative choices yourself. Never deliver a pack with empty slots, stock sample artwork standing in for the subject, or a promise to generate an asset later. |

For example, **“rain”** could become **Last Train in the Rain** (`last-train-in-the-rain`). Put an amber station clock at the far right of a wet platform, use its clock face for the emblem, sketch a platform canopy for the fallback, stamp ticket stubs as the pattern, and animate eight frames of rain glinting under a lamp. Dark teal and brass can anchor the palettes. The user only had to supply the word.

## Theme classes and artwork ownership

MoreTabs protects six **Default themes**. Every installable archive belongs to **User-installed themes**. Its manifest ID is its installation and artwork identity. Keep it stable for an update and choose a distinct ID for a new pack. The [optional themes](optional/) include the former bundled ALF, Dream Theater, Marillion, Racecar, RoboCop and Zappa themes. They use the shared default decorations and can be reinstalled individually.

In **Patterns** and **Effects**, **Default** contains all the built-in artwork. Each pack that supplies a custom PNG gets a section bearing its display name in the corresponding menu. The choice keeps its slot label, so two packs can both supply **Checks** or **Speed trails** and remain independently selectable with any theme. A pack that references a built-in slot without contributing artwork uses the Default version. Uninstalling a provider removes its contributions and clears their saved uses. Killswitch temporarily suppresses all decorations while preserving the choices and static scenes.

## Complete-pack inventory

New packs use **format 2**, supported from MoreTabs 0.2.16, and contain all nine files below. Existing format 1 installations keep working. MoreTabs uses their menu scene, emblem and wordmark inks to adapt the start page. Older MoreTabs builds accept format 1.

| Exact filename | Required content and dimensions in pixels |
| --- | --- |
| `theme.xml` | UTF-8 XML, at most 16 KiB. Supply identity, both palettes, both wordmark inks, the pattern slot, the group effect slot, and the independent image effect. Include a short description for the theme list when possible. |
| `icon.png` | **Transparent square, 56–128 px per side for new packs.** Prefer a 128 × 128 master. Draw a bold, distinctive silhouette with a few contrasting shapes. Center it by eye. MoreTabs supplies the tile behind it. Keep lettering and tile backgrounds out of the PNG. |
| `fallback.png` | Compact illustration, 32–1024 wide, 8–256 high, width at least twice its height. About 96 × 24 works well. Simplify the main subject so it reads when the menu uses its compact scene. |
| `menu.jpg` | Detailed menu panorama, 1024–8192 wide, 64–1024 high, at least 5:1. Aim for 1536 × 192. Use a composition suited to the shallow header with its logo at left and tools at right. |
| `strip.jpg` | Independently composed ultrawide panorama, 4096–12288 wide, 96–256 high, at least 40:1. Aim for **6144 × 128**. Keep the focal subject near the far right and vertically centered. |
| `start.jpg` | Separate landscape painting, 480–2560 px wide, 300–1600 px high, aspect ratio 1.25:1 through 2.4:1. Aim for 1536 × 1024. Place the subject in the upper-right third with some breathing room. |
| `guides.png` | Transparent 96 × 32 PNG, three 32 × 32 alpha silhouettes side by side: upward arrowhead, page picker and bookmark. Put the arrow tip at the top center, with a short central stem meeting the middle of its cell. The UI supplies the ink. |
| `pattern.png` | Transparent **16 × 16** motif. Pixels with alpha ≥128 form the inked shape. Include foreground and negative space at that threshold. MoreTabs supplies the ink color. |
| `effect.png` | Transparent **896 × 40** sheet containing exactly **eight 112 × 40 frames** in one row, left to right, with no gutters. Supply visible motion, room for the underlying artwork, and a usable first frame. |

Use single-frame images in the stated PNG or JPEG format. The animation lives in the eight cells of one ordinary PNG. Put the nine files **once each at the ZIP root** with the exact lowercase names above. Use stored or deflated entries, without encryption. Limits are 16 MiB for the archive, 16 MiB for any image entry, and 24 MiB total expanded. Folders, previews, scripts, separate logo files, and OS metadata are outside the format. Use original or redistributable assets. Put any needed credits inside an XML comment.

## Manifest and artwork bindings

```xml
<?xml version="1.0" encoding="utf-8"?>
<moreTabsTheme format="2" id="summer-postcard" name="Summer Postcard"
               description="White sails on a turquoise bay">
  <palette wordmarkOnLight="#104A65" wordmarkOnDark="#BAF4FA"
           light="#187187 #BF7929 #41786D #C65D3B #335F8F #8F4772"
           dark="#77DDE8 #FFD182 #89D7CA #FFA58D #98C7FF #EFAACE" />
  <suite pattern="Waves" effect="InkRipple" imageEffect="InkRipple" />
</moreTabsTheme>
```

- **Identity.** Use 1–48 ASCII lowercase letters, digits and hyphens for the ID, beginning with a letter. Choose a Windows-safe filename. The installer reserves `NotebookColors`, `Fall`, `Winter`, `Spring`, `Summer` and `Christmas`, ignoring case. Display names are printable, nonblank and at most 64 UTF-16 code units. XML-escape user-provided names. Reinstalling the same ID replaces the existing theme and retains its preferences. For a new interpretation of a built-in subject, qualify the ID, for example `christmas-at-the-depot`.
- **Theme list description.** The optional `description` attribute on `moreTabsTheme` supplies the second line under the theme name in **Settings → Appearance**. Aim for 25–40 characters that describe the scene or colors. Use one printable line of 1–64 UTF-16 code units after trimming whitespace. XML-escape special characters such as `&amp;`. MoreTabs supplies a caption for packs that omit this field.
- **Palette.** Supply exactly six whitespace-separated `#RRGGBB` values per appearance. The first influences tabs, the active marker and Tools. The second influences hover and Pinned. MoreTabs picks notebook and section swatches from all six.
- **Bookmark stars and removal ×.** Use the fourth swatch in both palettes for a bookmark accent drawn from the theme. For example, Summer Postcard uses burnt orange `#C65D3B` on light surfaces and coral `#FFA58D` on dark ones. The fourth `light` color must have lower relative luminance than the fourth `dark` color. MoreTabs picks the variant for each background and adjusts contrast as needed. Check both marks on every section color, including hover states, in light and dark mode.
- **Alternative MoreTabs logos.** The installed light and dark treatments are each the theme's `icon.png` beside the original **MoreTabs** lettering colored by the corresponding ink. The app owns the letter shapes and composes the logo at up to 18 logical pixels high in the menu and 28 on the start page. Use a dark ink for `wordmarkOnLight` and a light ink for `wordmarkOnDark`. Aim for at least **4.5:1** on actual header fills. The checker uses `#F2F2F2` and `#242424` as repeatable authoring samples. At runtime MoreTabs considers the actual surface and can fall back to black or white. Inspect **both** logo treatments. Keep the emblem separate from lettering and keep both out of the scene images.
- **Pattern.** Select a non-`None` pattern identifier. Within this theme it loads the custom silhouette. MoreTabs repeats it at a nominal 20 logical pixel pitch and supplies a contrast-aware shade. Slot choice affects the arrangement of the stamps. Preview it tiled, clipped at a rounded group edge, and behind a page title. The suite pattern starts still. **Loop pattern** moves it. Individual bookmarked pages and their tabs share their own pattern choices.
- **Effect.** Select a non-`None` effect identifier. Within this theme that slot plays the custom sheet. The suite applies its pattern and effect to Tools, Pinned, notebook groups, collapsed lists and notebook bookmark headings. The strip panorama has its own setting. A matching `imageEffect` plays the packaged animation there, another named slot plays the corresponding built-in effect, and `None` starts the panorama still. The effect menu retains the slot's built-in label. Format 2 provides one custom motif and one custom animation per pack.
- **Playback.** Author the frames as a continuous horizontal tile. Test side-by-side repeats, vertical repeats in a tall bookmark menu, and the eighth-to-first transition. Leave most of the scene, lettering and controls visible. The eight cells share a nominal 3.84-second loop. Reduced motion holds frame one. High contrast suppresses decorative scenery and uses system lettering colors.

| Case-sensitive XML attribute | Valid choices for a newly authored pack |
| --- | --- |
| `pattern` | `PolkaDots`, `PawPrints`, `DiagonalLines`, `Pinstripes`, `Crosshatch`, `Checks`, `Diamonds`, `Waves`, `Chevrons`, `Stars`, `MapleLeaves` |
| `effect` | `Flames`, `Snowfall`, `FallingLeaves`, `LavaLamp`, `RoboCopVisor`, `InkRipple`, `ShootingStars`, `SpeedTrails`, `DriftingPetals` |
| `imageEffect` | Any `effect` identifier above, or `None` |

The [MoreTabs emblem masters](emblems.svg) show how the supplied themes simplify silhouettes for a small button. Each drawing occupies a 24-unit square.

## Visual acceptance at display size

**Square icon and theme list.** Inspect the emblem on neutral, light and dark surfaces. Compare it with its neighbors at 13 and 16 logical pixels on the toolbar and beside the wordmark. In **Settings → Appearance**, check it at 28 logical pixels inside a 34 × 34 tile beside the theme name and description. Repeat at 100%, 150% and 200% display scaling. At 200% the list uses a 56 × 56 emblem. Start with a vector drawing or high-resolution master so curves stay clean. Redraw fine details that disappear at the smallest size.

The checker looks for fully transparent space and measures the silhouette at 13, 16 and 28 px. At each size, 10–95% of the square must have alpha ≥128. A tiny dot in a large transparent file or a nearly solid square fails. Also verify that the symbol is recognizable and distinct from every other theme.

1. **Menu header.** Preview the shallow, rounded, bookmark-width pill with the logo on the left and a same-height translucent tool pill on the right. The scene is center-cropped in its own space and fades in beside the logo. Preserve recognizable detail between the logo and the tools, including when more tools are moved into the menu. Check both logo treatments and the small emblem on light and dark backgrounds.
2. **Tab strip.** Generate or outpaint to the target aspect ratio. If the image tool has a narrow canvas, compose overlapping views with consistent scale, lighting and camera height, blend the joins, then crop to a wide horizontal band. Always scale both axes equally. Inspect the subject at 40–60 px high, in a narrow right-anchored crop, and with groups covering the left three quarters. Check the top and bottom dock shapes. The app applies the fade, follows the last group's rounded edge and leaves the scene faintly visible in gaps. Supply clean, full-color art without painted fades, controls, logos or corners.
3. **Empty start page.** The first roughly 260–300 logical pixels beside the docked tools contain the protected instructions. The app owns the layout, arrow shafts, live labels and MoreTabs lettering. Supply the theme emblem and inks for the logo, plus authentic silhouettes for the three guide cells. Check them at 12 px (arrow) and 16 px (page and bookmark) on both light and dark paper. The arrow reflects vertically at the bottom dock. Keep each role recognizable from its outline. The theme's primary accent supplies the rounded band above the content. High contrast uses system colors and a plain background.
4. **Start-page composition.** The scene stays at the upper right, including with the strip docked below. It shrinks proportionally to the available space and yields to the protected instructions on narrow windows. Leave the left and bottom of the painting quiet for the app's feathered edges. Keep the subject clear of the extreme top-right corner, where OneNote can show native controls. Keep logos, labels, arrows, fades and framing out of the painting. Check a wide window, a narrow window, both docks, and a visible sidebar.
5. **Decorations.** Tile the motif over light and dark group fills. Play the eight effect frames over the actual strip and over a representative group with text. Check for a visible yet unobtrusive change, clean wraparound, a usable static frame, and a recognizable fallback at thumbnail size. An archive check cannot judge recognizability, theme relevance, visual seams or horizontal distortion. Rework any asset that fails this review.

## Build, check and deliver

Use [themepack.py](themepack.py) with Python 3 and Pillow. Run these commands from the directory containing the script. Replace `my-assets` with the directory containing the nine source files.

```shell
python -m pip install Pillow
python themepack.py build my-assets
python themepack.py check --new examples/summer-postcard.moretabstheme
```

`build` validates the completed archive before writing `<id>.moretabstheme` beside the source directory. Both `build` and `check --new` enforce the icon and bookmark color requirements. For an existing format 2 archive, `check` alone accepts earlier 12–128 px square icons and legacy bookmark colors. MoreTabs continues to open existing format 1 and format 2 themes. The script audits format 2 only.

Validation failures give a reason and a nonzero exit status. Correct the source and rebuild. When only this guide is available, perform equivalent checks against the **reopened final archive**. Verify all nine root names and ZIP integrity, validate every manifest field and its artwork binding, fully decode each image, check dimensions and both inks, confirm visible emblem and motif silhouettes, confirm all three guide silhouettes and their arrow alignment, and compare the animation cells after transparency is applied. A flat scene, invisible motif, or sheet with no visible motion fails.

Return the **downloadable validated archive**, its display name and a one-sentence installation instruction. If a generator cannot produce or verify a file, it must report that limitation. A prompt, preview, XML listing or suggested filename is an intermediate result.

To try a finished pack in MoreTabs, select it under **Settings → Appearance → Install theme...**. It becomes active and remains selectable after restart. Enable **Apply whole theme suite** to see group decorations. Right-click the exposed strip image and choose **Effects** to try its animation.
