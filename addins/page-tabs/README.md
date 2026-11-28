# MoreTabs

<img src="media/moretabs-logo.png" alt="MoreTabs logo" width="390">

MoreTabs adds persistent page tabs, pins, bookmarks, and read-only Floaties to OneNote on Windows desktop. Pages from different notebooks open in the same editor. The prototype is part of [MoreNotes](../../README.md) and uses the release identifier `page-tabs`.

![Tools with the MoreNotes M, the pinned Run of show page, and a combined group with the active Floor plan and two white Workshop tabs. Each notebook name is centered under its own tabs.](appearance.png)

[Watch MoreTabs in action](../../README.md#switch-notebooks-with-a-click)

[Can MoreTabs work inside OneNote for Mac?](macos-feasibility.md)

## Run the prototype

With OneNote desktop open in normal editing view, run these commands from the repository root in Windows PowerShell. The first builds the prototype and the second starts it.

```powershell
& .\addins\page-tabs\tools\Start-MoreTabsPrototype.ps1 -Mode Build
& .\addins\page-tabs\artifacts\prototype\Run-MoreTabs.cmd
```

The launcher uses the .NET Framework x64 compiler and the installed OneNote 15 interop assembly. It builds a local executable under `artifacts/`. Open OneNote in normal editing view with the Quick Access Toolbar below the ribbon. MoreTabs detects both **Horizontal Tabs** and **Vertical Tabs**.

| Mode | What it tests |
| --- | --- |
| `Build` | Retains a standalone x64 executable and a double-click launcher, `artifacts/prototype/Run-MoreTabs.cmd`. |
| `Measure` | Reports window handles, DPI, control bounds and native hit-test results for each measured window. Samples the left, center and right of the ribbon dock and section row without sending clicks or reading page content. |
| `Placement` | Exercises the down and up arrows in the selected OneNote frame. Checks that the reserved row survives 1.2 seconds in each position, checks hit targets and restores the original document bounds. Supply `-WindowHandle <number>` from Measure to select among several windows. |
| `Com` | Opens the desktop COM interface and checks if the current window has a readable page ID. |
| `Bind` | Matches the measured native editor to a OneNote COM window. Prints handles and bounds without moving controls or navigating. |
| `Verify` | Creates two disposable notebooks, checks native paper export from an inactive page, keeps three pages, and picks an open page from the second notebook through **+**. Checks that its existing tab receives focus and the original tab retains its page. Also checks two **New Quick Note** selections with the destination set to a test section. Attempts to restore the original page and close the test notebooks. The disposable notebook files stay in the temporary directory. |
| `HandsOn` | Sets up the same three disposable tabs and keeps the strip open for mouse and keyboard input. On **Close prototype**, checks for a typing marker in the disposable B page, restores the original page and closes the test notebooks. |
| `Run` | Restores the saved tabs in the matched editor and follows its current page. When that editor closes, the running prototype waits for another compatible OneNote editor. **Close prototype** exits the program. |
| `SelfTest` | Exercises a controlled window and starts fresh prototype processes to verify disk persistence, bookmark reopening, and an intentionally empty session. Tests Floaties at both dock positions and reads synthetic Sticky Notes through the Outlook and Graph fixtures. Uses isolated temporary data. |

`Bind`, `Verify`, `HandsOn` and `Run` enumerate the visible layouts, then compare each COM window's top-level ancestor to the measured frames. They prefer the current COM window when it matches. If it cannot identify an editor, a single matching COM window is sufficient. With several candidates, supply `-WindowHandle` with the decimal frame number from the current measurement. The handle selects the initial attachment. A restarted editor receives a new handle.

### Saved tabs and bookmarks

MoreTabs starts below the Quick Access Toolbar and follows the width of the document. Click the down arrow at the far right to dock the strip at the bottom of the OneNote window. The Tools group and move arrow line up with the ribbon edges. The strip background fills the free space on either side and follows the current theme. A four-pixel gap at 100% scaling separates the strip from the content above. The gap scales with the display. Bottom-docked tabs have rounded upper corners and their section-color stripe runs along the lower edge. Menus open upward. Click the up arrow to return to the top with the same tabs, active page and bookmarks. The arrow stays visible when tabs overflow.

When the window narrows, long tab titles shorten first. If the tabs still need more room, a button such as **5 more ▾** appears at the right of the tab row. The active tab gets first priority, followed by pinned tabs. Open the menu to see the hidden pages by group and select one to bring its tab back onto the strip. Widen the window to reveal the tabs in their original order. In very narrow windows the button shows just the count, and the **…** menu at the right also holds the extra Tools commands and **Close prototype**.

![A narrow window with a pinned tab and the active Floor plan tab on the strip. The 5 more menu lists five Workshop pages.](media/tab-overflow.png)

OneNote on Windows 11 can use **Mica** in its navigation area. Windows combines the desktop wallpaper and theme to produce the tint. The color can vary across a single window and can become neutral when OneNote loses focus or transparency effects are turned off. [OneNote's visual refresh](https://techcommunity.microsoft.com/blog/microsoft_365blog/refreshing-the-onenote-app-on-windows/3401914) · [Windows Mica behavior](https://learn.microsoft.com/en-us/windows/apps/design/style/mica)

MoreTabs follows the background OneNote displays. In horizontal view it samples the clear space above the native section tabs and carries the measured colors across the exposed strip. The notebook icon, when visible, sets the left inset of the Bookmarks button. In vertical view MoreTabs samples the visible notebook header. When the native tabs are hidden, it can also read the wallpaper tint along the top of the ribbon and match its edges to the exposed margins nearest the page. If a solid title bar covers that tint, as it does in Colorful, MoreTabs measures both margins at two heights and blends their colors across the strip. If those areas are covered, it keeps the last measurement for the current Office theme. Changing the Office theme discards that measurement and applies the new theme color until OneNote's tint is visible again. The strip checks for changes about every two seconds, including in File and Options. Windows high-contrast colors take precedence.

![The same expanded group docked at the bottom. Open Studio is centered above its single tab, and Workshop is centered above its two tabs.](appearance-bottom.png)

The first rounded tab is labeled **Tools**. It holds Bookmarks (the MoreNotes **M**), Add Floatie (the life ring), Settings, Back, Forward, Home, and New note. Open **Bookmarks** to find the **+** page picker. Back and Forward use OneNote's own page history in the associated window. **Pinned** appears beside Tools when you pin the first page tab and disappears when you close or unpin the last one. With colored notebook labels on, a small gap separates the groups. Vertical dividers return when you turn off notebook colors, labels, or grouping, or when Windows uses high contrast. With notebook grouping off, unpinned tabs share one group.

### Bookmarks

Click the **M** in **Tools** to open **Bookmarks**. If you’ve hidden that button, choose **Bookmarks** from **More commands** at the right end of the strip. The **New tab (+)** button at the top of Bookmarks browses all open notebooks. The picker icon at the right edge of a notebook heading starts inside that notebook, including its section groups. The matching icon at the right edge of a colored section label opens that section’s pages and subpages. Click a page name to open or activate its tab.

Click the star beside a notebook, section group, section, or page to toggle its bookmark. The Bookmarks menu updates immediately, and the picker stays open so you can keep browsing. With the keyboard, highlight an entry and press **Ctrl+D** or **Space**. A section group with bookmarked descendants shows a filled star. Turning that star off removes the bookmarks beneath the group.

Bookmarking a page saves its section and notebook too. When you remove the last page bookmark in a section, the section stays and a shrug appears beside its colored label. A section you bookmark on its own starts with a blank page area. Remove the last section and the notebook stays as a rounded pill. When the notebook has bookmarks, its first row sits flush against the heading, and the last row completes the rounded outline.

Right-click a notebook heading and choose **Patterns** or **Effects**. The artwork spans the heading and its section labels, with the pattern behind the effect. The heading shares its pattern and **Loop pattern** setting with the notebook's tab group. If you set the pattern before opening a tab from that notebook, its first tab group picks up the saved choice. In a combined group, a change from any member heading or from the strip updates every member's bookmarked heading. Each heading keeps its own **Effects** choice.

To give a single bookmarked page a pattern, right-click the page title area and choose **Patterns**. Select **Loop pattern** in the same submenu to animate it. The page bookmark and its tab share these choices, including when you reopen the tab. The pattern shade follows the active or inactive tab color.

| Control | What it does |
| --- | --- |
| **X** before a notebook name | Removes that notebook and all its section and page bookmarks. |
| **X** inside a colored section label | Removes the section and its page bookmarks. The notebook and its other sections stay. |
| **X** before a page name | Removes that page bookmark. Its section and notebook stay. |
| **Pin** before a page name | Opens the page in **Pinned** and activates it, reusing its tab if it already has one. |

Removing a bookmark leaves the OneNote content and any open tabs in place. Notebook headings appear alphabetically. The section labels share a column and their picker icons line up with the notebook pickers. MoreTabs remembers notebook and section names and colors for offline display. For an older bookmark whose section OneNote still needs to identify, the section X is dimmed. You can still remove the individual page bookmark.

![Snowfall across the Field guide heading and its Route plans and Equipment section labels. Open Studio appears below as a separate rounded notebook.](bookmarks.png)

### Floaties

Click the **life ring** in **Tools** to pick a reference page from any open notebook. The saved Floaties sit at the right edge of the **Tools** label. Each starts with a folded-page icon and a ribbon in its section color. Hover over an icon to see the note title. Click it to read the page while keeping your place in the editor. The viewer opens below its icon when the strip is docked at the top and above its icon when docked at the bottom. A short reference takes only the space it needs. A tall Floatie scrolls and leaves the same gap at the far edge of OneNote as the gap between its icon and the flat edge of the card. That gap is eight pixels at 100% scaling. Wide content scrolls horizontally.

The frame, inset paper and top-right button use the same corner radius as the tabs. The frame follows the Office theme. The inset page and the pointer leading back to the Floatie icon use the page’s own paper color. Automatic paper follows the Office canvas, including OneNote’s **Switch Background** setting. The button shows the notebook, page title and section in one line. Its top stripe matches the section color. Click the outward arrow to edit the page. MoreTabs activates its existing tab or creates one if needed. The Floatie stays in **Tools**.

The first time you open a Floatie, its source page can stay closed in the editor. If the page XML omits the paper color or reports white, MoreTabs can ask OneNote for a temporary native copy of that page and read its paper setting before showing the viewer. Automatic paper follows the Office canvas. MoreTabs saves a confirmed custom color with the Floatie for later opens. If the native copy is unavailable, it can also use OneNote’s web archive or the source page’s visible canvas. Temporary copies are deleted after reading.

![MoreTabs displaying a synthetic Trail plan XPS in a Floatie. The page includes its title and date, blue headings and three indented tasks with hollow circles.](media/native-floatie.png)

When you open a OneNote Floatie, MoreTabs asks OneNote to publish that page to a temporary XPS document. OneNote lays out the title, date, headings, task tags, pictures and ink. The Floatie trims unused sheet margins, keeps the page's paper color and removes the temporary file when you close it. The export uses OneNote's print layout. Long pages can have print breaks, and the editor's current zoom and interactive controls belong to the main window. [OneNote desktop Publish method](https://learn.microsoft.com/en-us/office/client-developer/onenote/application-interface-onenote#publish-method)

Drag across text and press **Ctrl+C**, or right-click the selection and choose **Copy**. **Ctrl+A** selects all selectable page text. To copy an embedded image, right-click it and choose **Copy image**. If OneNote cannot supply a readable XPS export, MoreTabs uses its XML viewer for text, tables, embedded images, supported handwriting and file attachment names. An object OneNote prints as artwork appears that way in the native preview.

Press **Esc** or click outside the viewer to dismiss it. To change its icon, right-click the Floatie and choose **Change icon…**. Click a suggested emoji to apply it immediately. For another emoji, paste it or press **Windows + period** in the entry field, then choose **Use emoji**. The new icon appears in the Tools label. Choose **Use page icon** to restore the original icon, or **Remove Floatie** to remove the reference. When the Tools label fills up, click **+N** to see the remaining Floaties by page name. The strip's overflow menu also includes **Floaties** when space is tight or labels are hidden.

The life-ring picker also supports **Microsoft Sticky Notes**. Choose **Microsoft Sticky Notes (classic Outlook)** to read note text from an account configured in classic Outlook. To use **Synced Microsoft Sticky Notes** directly, install the Graph authentication module once in Windows PowerShell 5.1, then pick that menu item and sign in with the account where your notes sync. MoreTabs requests read access (`ShortNotes.Read`). [Microsoft Sticky Notes sync](https://support.microsoft.com/en-us/windows/apps/stickynotes/see-your-sticky-notes-on-other-devices-and-the-web) · [Microsoft Graph notes permissions](https://learn.microsoft.com/en-us/graph/api/user-list-notes?view=graph-rest-1.0)

```powershell
Install-Module Microsoft.Graph.Authentication -Scope CurrentUser
```

### MoreTabs settings

Click the gear in **Tools**. Each category shows a summary of your current settings. Changes take effect immediately and carry over to your next session.

| Category | What you can change |
| --- | --- |
| **Appearance** | Choose a theme, apply its pattern and effect together, or turn themes off. |
| **Tab layout** | Group MoreTabs tabs by notebook, show or hide group labels, and show or hide OneNote's own section tabs. |
| **Toolbar buttons** | Show or hide Bookmarks, Add Floatie, Back, Forward, Home, and New note individually. The Settings gear stays visible in Tools. |
| **Page destinations** | Choose the page Home opens and the section where New note creates pages. |

![An earlier version of the settings menu with the four categories and Appearance expanded.](media/settings-menu.png)

The gradient control shown in this earlier screenshot now lives in each combined group's right-click menu.

#### Home and new notes

Choose **Page destinations → Home page** to pick a page from any open notebook. Clicking Home before setup opens that picker and takes you to the page you select. Changing Home through Settings saves the destination for your next visit.

![The notebook picker in the dark theme, with colored notebook covers, aligned names, and Quick Note commands below](media/notebook-picker.png)

![The picker shows colored section markers and two indentation levels beneath the Bench build page](media/section-picker.png)

**New note** creates a page and opens it in a new focused tab. It uses the user's OneNote Quick Notes section by default. Choose **Page destinations → New note location** and select a section to change it, or **Use default Quick Notes** to reset it. The **+ → New Quick Note** command always uses Quick Notes.

#### Tab layout and appearance

To give the editor more room, open **Tools gear → Tab layout** and clear **Show OneNote section tabs**. In **Horizontal Tabs**, MoreTabs hides the native section row, including its row buttons, and moves the page list and editor up. A separately pinned notebook pane stays in place. In **Vertical Tabs**, MoreTabs hides the notebook and section column. The separate native page list stays available in either layout.

With native tabs hidden, a small gap separates the top of the page from the controls above it. Below the gap, a line in the active OneNote section’s color spans the editor and the page list. The line has rounded upper corners and a flat lower edge where the content begins.

As you drag a window border, the strip follows the edge and keeps the existing page tabs in place. When you pause or release the border, MoreTabs fits the tabs to the new width, updates overflow, and reserves the final space for the editor. This works in both dock positions.

The setting starts checked and is saved across sessions. Check it again to bring native navigation back. Closing MoreTabs also releases the space to OneNote. You can still switch layouts from OneNote's **View → Tabs Layout** while the tabs are hidden. The toggle applies in either MoreTabs dock position and with notebook grouping turned off.

Use **Close prototype** when switching builds. Closing the prototype's console window or pressing Ctrl+C also gives MoreTabs time to return the native controls to OneNote. If the process is forcibly terminated while the tabs are hidden, reopening OneNote recreates those controls.

Some builds draw vertical navigation in a shared pane. There MoreTabs looks for OneNote's own notebook-list collapse control. If it cannot identify the section area or determine the control's current state, it leaves the pane in place. [Microsoft's guide to Vertical Tabs](https://support.microsoft.com/en-us/onenote/vertical-tabs-in-onenote-for-windows)

Grouping and notebook labels start enabled. When themes and labels are on, each combined group's color band shows its saved blend setting. With labels hidden, the collapsed tab list still offers the group's appearance commands.

| Option | When turned off |
| --- | --- |
| **Tab layout → Group tabs by notebook** | Unpinned tabs return to saved tab order. The label option is grayed out and OneNote gets the caption row back. |
| **Tab layout → Show notebook labels** | Tabs stay grouped. The group buttons and captions disappear, freeing space beside the tabs and returning the caption row to OneNote. |
| **Appearance → Enable themes** | Notebook bands use plain labels. Tabs and menus return to their standard OneNote colors. Enabling themes again restores your last choice. |

Open **Settings → Appearance** to choose a theme. **Notebook Colors** is the default. It carries forward your previous colored-label preference and uses the native OneNote notebook and section colors. **Fall** gives notebooks and sections a seasonal palette of maple red, amber, cranberry, persimmon, oak and sage. A maple leaf marks the active tab when the title has room, and three falling leaves appear in the free space to the right of the tabs. Bookmarks, overflow tabs and all three pickers share the palette. The colors adapt to the host surface, and Windows high contrast uses system colors. Themes also work when notebook labels are hidden.

![Fall in dark and light OneNote appearances](fall-appearance.png)

Choose **Tools gear → Appearance → Apply whole theme suite** to use the selected theme's pattern and animated effect on **Tools**, **Pinned**, notebook groups, their collapsed lists, and notebook headings in **Bookmarks**. Newly opened notebooks pick up the suite too. Switching themes while this option is checked changes both layers together.

| Theme | Group pattern | Animated effect |
| --- | --- | --- |
| Notebook Colors | Pinstripes | Ink Ripple |
| Fall | Maple leaves | Falling Leaves |
| RoboCop | Crosshatch | RoboCop Visor |
| ALF | Paw prints | Shooting Stars |
| Christmas | Stars | Snowfall |
| Racecar | Checks | Speed Trails |

![The six theme suites in motion, with each notebook band showing its own pattern and effect.](media/theme-suites.gif)

The pattern starts still. To move it, right-click a group and choose **Patterns → Loop pattern**. You can also change either layer for an individual group. Each theme remembers those edits. Choose **Restore suite defaults** in Appearance to reapply that theme's original pair everywhere. Clear **Apply whole theme suite** to return to your usual group artwork with the current theme's colors. Individual page bookmark patterns keep their own settings.

**RoboCop** uses titanium, gunmetal, and icy blue accents across tabs, bookmarks, and pickers. A pixel-art visor marks the active tab. A Detroit skyline appears to the right of the tabs when the strip has room. Both images are bundled with MoreTabs and scale with the display. Windows high contrast uses the system palette and omits the artwork.

![RoboCop on dark and light OneNote surfaces, with the visor and Detroit skyline](robocop-appearance.png)

The RoboCop suite adds a moving red optical scan framed by pale blue brackets and fine scan lines. To use the visor on a single group with any theme, right-click the group name and choose **Effects → RoboCop Visor**.

![The RoboCop theme on two groups, with a magnified view of the moving visor effect on Metro Archive.](media/robocop-visor-demo.gif)

**ALF** pairs Gordon Shumway's copper fur with seafoam, dusty rose, and amber. His pixel-art profile marks the active tab. A ringed planet and a tiny saucer appear in the space after the tabs. Bookmarks and pickers use the same palette. Windows high contrast uses system colors and omits both sprites.

![ALF in dark and light appearances, with Gordon on the active tab and a saucer at the end of the strip](alf-appearance.png)

**Christmas** uses evergreen, cranberry, candlelight gold, and ice blue. A star-topped tree marks the active page. A snowy village with lit windows appears to its right when there is room beyond the tabs.

![Christmas in dark and light appearances, with a tree on the active tab and a snowy village at the end of the strip](christmas-appearance.png)

**Racecar** gives Tools a graphite band and Pinned a racing-red band. A checkered flag marks the active tab. When there is space beyond the tabs, a red open-wheel car appears at the finish line.

![Racecar in dark and light appearances, with a checkered flag on the active Grid tab and a red car crossing the finish line](racecar-appearance.png)

On light Office surfaces, including the Colorful and White themes, inactive page tabs have white faces and section-colored stripes. Hovering adds a light tint. The active tab has a stronger fill in its section color. Dark appearances keep their darker tab faces, and Windows high contrast uses system colors.

With **Notebook Colors** and grouping enabled, each notebook band matches the cover color of its icon in OneNote's navigation. The band and notebook picker use the same 16 standard light and dark cover colors, verified against OneNote build `16.0.20719.20000`. For example, a notebook stored as `#AB9CB7` appears as `#5B2D90` in a light theme and `#B973D3` in a dark theme. Custom colors use the notebook's stored RGB.

The notebook color spans the caption and the space behind its visible tabs. The band extends one normal tab gap beyond the last tab. A thin, darker outline separates each page tab from the band. The notebook name is vertically centered in the caption, with black or white text chosen for contrast. The band is rounded along the edge facing the page, below the tabs when docked at the top and above them when docked at the bottom. Each visible group reserves enough room for its full notebook names. When a group cannot fit, its pages are available in the overflow list.

Each notebook group has an **X** above its pushpin. Click the X to close every tab in the group, including tabs hidden in the list or overflow. For a combined group, this closes the tabs from all its member notebooks. Individually pinned tabs stay in **Pinned**, and the pages remain in OneNote. The first pinned tab starts at the left of the **Pinned** band.

The toolbox uses a solid shade of the group color, with a rounded outer corner and a straight right edge. Combined groups use the leftmost notebook's color for the toolbox, even when a page from another notebook is active. In either dock position, a normal tab gap separates the toolbox from the first tab, and the page tabs and list button meet the top edge of the tab row. In an expanded combined group, each notebook's color spans its own visible tabs. Its name aligns left, center, or right within that span. The labels start left-aligned. Left-click any notebook name, **Tools**, or **Pinned** to center all labels. Click again to align them right, then again to return them to the left. MoreTabs remembers the alignment across windows and restarts.

The Tools buttons share the outline of an inactive page tab. With **Notebook Colors**, the default Tools band is neutral gray, and **Pinned** is gold in light themes and amber in dark themes. The Tools band fits the visible buttons. Its outer left edge lines up with the ribbon in the bottom dock, and its first icon lines up with the notebook icon in the top dock. Each pinned tab retains its page's section stripe.

To change the color of **Tools** or **Pinned**, right-click its label or exposed band and choose **Group color**. Pick a named color, choose **Custom color...** for a specific shade, or choose **Default** to follow the theme again. Each group remembers its own choice. Windows high contrast uses system colors.

Click the outlined pushpin at the left of a notebook group to pin the entire group. The pin becomes solid and upright. Individually pinned pages stay under **Pinned**, immediately after **Tools**. Pinned notebooks come next, in the order you pinned them. Click a solid pin to return the notebook to its usual position among the remaining groups, which are ordered by their first open tab. Tabs within each notebook keep their saved order.

Choose a page with **+** in **Bookmarks** and MoreTabs activates its existing tab or opens a new tab under the notebook that owns the page. For example, the first open Workshop page creates a **Workshop** group. Further Workshop pages join it. If you have already combined **Open Studio / Workshop**, a new Workshop page tab goes straight into that combined group. With notebook grouping off, a new tab joins the unpinned tabs.

Right-click the group name or its exposed band to open **Patterns** and **Effects**. This works for individual notebooks, combined groups, **Tools**, and **Pinned**. Each menu marks the current choice. Choose **None** to clear that layer. When labels are hidden, a collapsed group's tab list also offers these commands.

**Patterns** offers Polka dots, Paw prints, Diagonal lines, Pinstripes, Crosshatch, Checks, Diamonds, Waves, Chevrons, Stars, and Maple leaves. The paw prints tilt along staggered diagonal trails. A faint tint of each notebook color carries the pattern behind the labels and effects. On a combined band, the tint follows the same color transition as the background.

After selecting a pattern, turn on **Patterns → Loop pattern** to make it travel continuously toward the upper right. Clear the check to keep the pattern still. Windows' animation setting also controls motion. High contrast hides decorative artwork.

![Angled paw prints cross the green Garden studio and purple Workshop bands. The active Floor plan tab has its own gold check pattern, shown in light and dark appearances.](media/patterned-group.png)

[See the paw prints loop across the two notebook colors while the page tab's checks stay still.](media/patterned-group-motion.gif)

**Snowfall** mixes drifting snow crystals with finer flakes. **Falling Leaves** sends copper, gold, and rust-colored maple leaves tumbling through the group. **Lava Lamp** floats and stretches translucent blobs of turquoise, orchid, and coral. The preview shows the three effects on dark and light tab strips.

![Snowfall, Falling Leaves, and Lava Lamp running on neighboring groups in dark and light appearances](media/group-effects.gif)

**Flames** sends a low band of translucent fire across the group's tabs.

![Translucent flames moving behind the two Open Studio tabs beside a Workshop group with its normal colors](media/group-flames.gif)

Patterns and effects start off. The artwork shows behind the group name and in the gaps around tabs. Page tabs, the collapsed tab-list button, and the group toolbox have opaque faces above it. When you combine groups, the destination keeps each layer it already has and inherits any missing layer from the dragged group. If you separate the notebooks immediately, each returns to its own appearance. If you change the pattern or its loop setting while the notebooks are combined, each member keeps that change after separation.

MoreTabs remembers the notebook pin when you restart or close the notebook's last tab. Opening a tab from that notebook brings its pinned group back. Turning notebook grouping off suspends the group ordering and preserves the pins for when you turn it on again.

When a notebook group, a combined group, or **Pinned** contains two or more tabs, click the **left arrow** before the first visible tab’s title to collapse the group. The **right arrow** on the last preview, immediately beside the list icon, expands the tabs in their saved order. Expanding a combined group keeps its notebooks together. A group with a single tab shows the page directly.

![Atlas expanded with the collapse arrow before the pin and star on Trail plan, then collapsed with the expand arrow beside the list. Packing list keeps its filled bookmark star in both views.](media/tab-group-arrows.png)

Click the list icon to choose a page. Its button uses a darker shade of the group color, taken from the rightmost notebook in a combined group. As in Bookmarks, each notebook heading and its rows form a single pill. Titles line up on the left, and section names share a colored column on the right. The list inherits the tab group's pattern and effect. Both span the notebook headings and section labels across the full list, including when several notebooks share the group.

A checkmark and bold title identify the current page. Picking a page makes it the visible tab and keeps the group collapsed. MoreTabs remembers that selection when you switch groups or restart.

Each row in the tab list starts with **×**, **Pin**, and a **bookmark star**. Click the × to close that tab, the pin to move it into or out of **Pinned**, or the star to add or remove its bookmark. When one page remains, MoreTabs shows its tab directly. With the keyboard, highlight a row and press **Delete** to close it or **Enter** to open it.

![Open Studio collapsed to Floor plan, with two preview stripes that match the other pages in its open list](media/collapsed-notebook.png)

Up to two previews sit between the visible page and the list icon, tucked behind one another. Reading left to right, they represent the first two other tabs in the list. Each preview is as wide as the list icon and has an inactive tab face with a stripe in its page’s section color. The stripes follow the dock edge. Click the caption to cycle through left, center, and right alignment across the space from the toolbox to the group's right edge.

![Two narrow tab previews and the list icon behind the visible page, with the notebook name aligned left, center, and right](media/collapsed-alignment.png)

To combine notebook groups, drag one notebook's **label**. The standard pointer changes to the move cursor when the drag starts. A translucent shape the size of the group follows the pointer from the spot you grabbed. Hold it over another group and watch the destination's frame fade from nearly clear to the incoming notebook color. Release when the frame is solid, after half a second. Moving to another group starts the fade there. With Windows animations off or high contrast on, the frame changes from faint to solid in one step. The destination notebook appears on the left and the dragged notebook follows it.

With **Blend combined group colors** on, the color transition spans 16 pixels at 100% scaling and keeps its width when tabs are added. By default its bottom is to the left of its top. Right-click the group's colored area and clear **Angle gradient** for a vertical seam, or clear **Blend combined group colors** for solid color segments. The pattern follows the same seam. Each combined group remembers both choices.

A newly combined group starts collapsed with one page tab and a list button beside it. Open the list to pick any member tab under its notebook name. Switching to another group leaves the last selected tab on display.

To take one notebook out of a combined group, click the small tab with an outward arrow beside its name on the strip or in the tab list. Its open tabs move together, and the current page stays active. If you separate one of three open notebooks, the other two stay combined. When only one notebook has tabs in the group, the arrow disappears from both its label and its list heading.

![The combined tab group and its open list show Falling Leaves. Open Studio, Workshop, and Field Notes each have a separate-notebook arrow on the strip and in the list.](media/combined-notebooks.png)

Drag another notebook onto a combined group to add it. The pin moves the entire group together. If either group was already pinned, the combination keeps its place among pinned groups. Individually pinned page tabs stay in **Pinned**. Separating a pinned combination keeps its notebooks pinned.

Every open page tab has a full-width stripe in its section's theme color. The stripe is three pixels high at 100% scaling and keeps the same thickness when selected. The selected tab has a muted section-color fill and a contrasting title. Pinned and regular tabs both follow this rule. MoreTabs reads native section colors for restored tabs without opening their pages and refreshes them when sections are recolored. Windows high contrast uses the system palette. Naming or renaming the displayed page updates its tab title.

The stored section RGB and the painted section tab can differ. MoreTabs maps the 16 standard section colors to the Fluent light and dark palettes from desktop OneNote build `16.0.20715.20004`. It checks the selected section's band along the bottom of native navigation to identify the palette when visible. On that build at 96 DPI, a section stored as `#91BAAE` painted a `#006168` band in dark mode.

When you open **File → Options**, MoreTabs keeps the tab strip visible in the OneNote window. It reserves space at the edge of the File view while the page editor is unavailable. Page commands pause while Options has focus. Closing Options and returning to the editor restores the selected tab, dock position, and current OneNote colors. The Windows regression test exercises both docks with a full-frame File pane and an owned modal dialog.

On the 64-bit Windows desktop host with OneNote build `16.0.20719.20000` at 96 DPI, a disabled `DropShadow` window extended six pixels below the ribbon. MoreTabs excludes this decorative window when checking for free space. The resize and Options fixtures reproduce that native window, including a host resize while the Options dialog is open. The resize test also sends native requests to freeze, hide, and zero-size the docked strip during the drag.

Each OneNote page can have one open tab, pinned or unpinned. Following the page list, a link, or Back to a page that already has a tab activates that tab and preserves the page you came from. When the destination has no tab, the active tab follows the navigation. An unpinned tab moves to the destination notebook’s group. A pinned tab stays under **Pinned**. Distinct pages with the same title can each have a tab.

Start `Run-MoreTabs.cmd` from the build output or use `-Mode Run` from desktop PowerShell. On first use, the strip starts with the displayed page. Subsequent runs restore the saved tab order, including an intentionally empty row. If an older session has several tabs for one page, MoreTabs keeps the first saved position and preserves the pin if any copy was pinned. OneNote chooses its opening page. A matching tab highlights automatically.

- Open **Bookmarks** and click **New tab (+)** to choose a page from any open notebook. Click the page name to open or focus its tab. The Home page and New note location pickers also start with the open notebooks.
- Section groups have a folder icon. Each section has a notched marker in the same section color used on its MoreTabs tab. Windows high contrast uses system colors. **New note location** ends at the section you select.
- In **+** and **Home page**, subpages stay directly below their parent in OneNote order, with one indent per level. Click any page, including a parent, or highlight it and press **Enter**. Hover over a subpage to see its parent path when two pages have the same title.
- The **+** menu also offers **New Quick Note** to create a page in your configured Quick Notes section and **Keep current page in a tab** to keep the page on screen.
- Click **×** at the right edge of a page tab to close it, including pinned tabs and tabs in the overflow menu. You can also middle-click a tab or press **Delete** while a page tab has keyboard focus. Closing a tab leaves the page in OneNote and preserves its bookmark.
- In OneNote's page list, right-click a page title and open **MoreTabs** just above **Rename**. Choose **Open in new tab** to create an unpinned tab or activate the page’s existing tab. Choose **Pin tab** to open or select the page under **Pinned**. When you right-click page text or the page-list background, both actions apply to the current page.
- To check which page the menu acts on, start on page A and right-click page B. Choose **MoreTabs → Pin tab**. B should be active under **Pinned**, and clicking the original tab should take you back to A. Choosing **MoreTabs → Open in new tab** for B should return to its pinned tab.
- Click the **pin** at the left of a page tab to move it into **Pinned**. On the first tab in an expanded group, the collapse arrow comes first, followed by the pin and the bookmark star. On a collapsed group's visible tab, the pin comes first. A pinned tab shows a filled pin. Click it again to return the tab to its saved order among regular tabs.
- Click the **star** just to the right of the pin to bookmark the page. A filled star means the page is already bookmarked, including when you reopen its tab. Click the filled star to remove the bookmark. With a page tab or a tab-list row focused, **Ctrl+P** toggles its pin and **Ctrl+D** toggles its bookmark.
- Leave the prototype running when closing OneNote. When OneNote reopens, MoreTabs restores the tabs, checks the tab row's visibility and position, and reconnects the page menu. To switch to an updated prototype, exit the running MoreTabs instance once and start the updated `Run-MoreTabs.cmd`. After a Windows restart, launch MoreTabs again.

Tabs, bookmarks and Floaties share one user-local file at `%LOCALAPPDATA%\MoreNotes\MoreTabs\working-set.xml`. Each edit saves the reference ID, caption and OneNote desktop hyperlink when available. Floatie contents are read into memory when opened. File updates merge under a short write lock and replace the prior version atomically. Separate attached windows use the same saved working set. The saved file contains notebook metadata and belongs outside public diagnostics.

The launcher registers the page-menu helper for the current user. Each build has its own COM class and assembly identity. MoreTabs checks for confirmation from the registered build after OneNote starts. If Office reports a connection while that confirmation is missing, MoreTabs asks it to reload the helper once. The launcher prints **OneNote initialized this build's MoreTabs page menu** when the current helper confirms it loaded. For a manual check use the MoreTabs **gear → Connect OneNote page menu**. If OneNote has disabled the add-in, its status is available under **File → Options → Add-ins**. From the checkout, `& .\addins\page-tabs\tools\Set-MoreTabsPageMenu.ps1 -Mode Status` checks registration and ribbon initialization. Use `-Mode Remove` to unregister the helper.

MoreTabs first navigates using the saved page ID. If OneNote rejects it, MoreTabs tries the saved OneNote link in the same window. An unavailable page stays in the list for retry or removal. Restoring caret position, selection and scroll offset remains unverified.

### Hands-on test

Run the launcher with `-Mode HandsOn` in a desktop PowerShell window. Wait for the three tabs and the console's READY message.

1. From Dashboard in MoreTabs A, click **Schedule** in OneNote's own page list. The same tab should keep its colored bar and become Schedule, alongside the original Schedule tab. Use **Back** and watch the first tab return to Dashboard. Choose **+ → New Quick Note**, name it in its title field, and check that its active tab adopts the title.
2. From **Dashboard / MoreTabs A**, put the caret in the page body and press **Ctrl+Alt+F6** to focus the active page tab. Press **Right** twice and **Enter** to open Dashboard in MoreTabs B. Without clicking, type `MoreTabs focus OK`. Try **Ctrl+Alt+F6** followed by **Escape** to return without navigating. The interactive prototype requests the shortcut while its editor is in the foreground and reports any registration conflict. Left and Right select a strip item, Enter activates it, and Escape exits the strip.
3. In each dock position, drag a side, the bottom edge and a corner of the window. Watch the strip during the drag and while holding the edge still before releasing it. Check that it stays visible in the selected dock and that the adjacent native controls remain usable. Maximize and restore the window, then collapse and expand the ribbon. If available, move the window to a display with a different scale setting.
4. Open **…** at the right end of the strip and choose **Close prototype**. The output reports displayed test pages, highlighting, sampled layout changes, DPI and whether the B page body contains the marker. The operator supplies the observations about input method and focus. A normal exit alone does not establish that each step was exercised.

### Live desktop verification

On November 24, 2026, the live verifier passed in OneNote `16.0.20715.20004` (x64) at 96 DPI. The verifier renamed a Quick Note, navigated its tab to the Dashboard page already open in a different tab, and returned to the renamed note. A subsequent live run also pinned and unpinned a tab while preserving the selection. The notebook icon started 25 pixels into the navigation row on a `#110C08` background. Controlled tests of that build checked the Bookmarks icon's alignment against the notebook icon in dark, light and high-contrast palettes at 96, 120, 144 and 192 DPI.

On November 24, 2026, prototype `bb88678` passed `Verify` in Windows desktop OneNote `16.0.20715.20004` (x64) at 96 DPI. The COM window handle belonged to a child of the measured editor frame. Matching its top-level ancestor selected the correct editor.

| Check | Observed result |
| --- | --- |
| Reserved row | The 1,345-pixel-wide strip occupied Y=216–247 below the ribbon and Quick Access Toolbar. The native section row moved from Y=216 to Y=248. The strip held its space during the 1.2-second idle test and through page switches. Win32 hit tests reached each row at left, center and right. |
| Page switching | The verifier exercised the add and tab click handlers on three disposable pages from two notebooks, including two pages titled Dashboard. All five tab selections reached the expected page ID in the same window. |
| Return and close | Returning to the original untracked page through COM cleared the active tab highlight. The verifier closed the test notebooks, released the row and exited with code 0. A separate measurement confirmed the original document bounds and section row at Y=216. |

The saved-session verification also passed in the live editor on the same x64 build at 96 DPI. With the ribbon dock ending at Y=78, the strip moved the navigation row to Y=110. The verifier saved three disposable tabs across two notebooks, bookmarked one and closed its tab. A fresh strip read the file, restored the two remaining tabs, and reopened the bookmarked page in the other notebook in the same editor. The verifier restored the preceding page, released the row and exited with code 0.

The controlled suite separately verified restoration across fresh processes, an empty saved session, bookmark removal, fallback from an obsolete page ID, and concurrent writes from independent stores. It also closed a controlled editor while the interactive loop was running and restored the saved row in a second editor.

On November 24, 2026, prototype `b7c1fd7` passed the Quick Notes test in Windows desktop OneNote `16.0.20715.20004` (x64) at 96 DPI. Two **+** clicks created two distinct pages in the second test notebook’s Quick Notes destination. Each page opened in its own tab in the original editor, and each new tab received keyboard focus. The verifier also resolved the user's configured Quick Notes section. It wrote the test pages only in the disposable notebook and exited with code 0.

The Windows control test also exercised delayed navigation, an unavailable destination, and retrying a created tab after navigation failed.

The next live checks cover physical mouse and keyboard input, native page-list and Back navigation, resizing, ribbon collapse, and movement between displays with different scale settings. Before-and-after screenshots of test content are still pending.

In the first hands-on run, the native page-list and Back sequence displayed Schedule A and Dashboard A with their matching tabs highlighted. Dashboard B also highlighted. During ribbon changes the strip moved from Y=216 through Y=162 and Y=113 to Y=78. Each sample retained a 32-pixel row and passed all three hit tests at 96 DPI. The operator reported typing and mouse interaction worked and identified one failure: neither F6 nor Tab reached the strip from the page. The log ended at Ctrl+C before the marker and cleanup checks. Window-width and mixed-DPI changes were not recorded. A subsequent measurement still found a 32-pixel gap. Resize the host to let OneNote lay it out again after an interrupted run.

The revised prototype provides Ctrl+Alt+F6 as a direct keyboard entry point. A controlled window test starts in an editor field, focuses the strip, selects an adjacent tab with Right and Enter, then verifies Escape returns without navigating. Live keyboard results require the desktop retest.

### Earlier measurements and controlled tests

The Floatie paper reader was checked against 114 pages in the five English stationery files shipped with OneNote 16.0.20719.20000 x64 on Windows build 26300. Each check isolated one page in memory while retaining its original revision and property data. The reader recovered all 16 custom colors, including the green template’s `#ECF0E5`, and identified the 98 automatic pages. A separate Windows viewer test verified the green content and pointer on the first click with another page active and no previously saved paper color.

The probe initially measured three OneNote frames on the same Office build at 96 DPI. In each, the top ribbon dock ended at client Y=216 and a 48-pixel native navigation window began there. In one frame an open side pane left 985 pixels for the document in a 1,410-pixel client width. The strip therefore follows the document width.

The Work shell could measure the editor. Moving its document returned Win32 error 5, and COM activation returned `0x80070005`. The successful verification above ran under the signed-in Windows desktop account.

The desktop accessibility tree exposed the expanded ribbon, Quick Access Toolbar and Sections tab control. The original verifier required an exact match between the COM handle and the editor frame and could report a missing layout even when these controls were visible.

The controlled-window test passed child attachment, three ribbon/size configurations, preservation of the document's bottom edge, repeated layout passes without cumulative resizing, and restoration on close. Page tests passed with separate IDs for two pages titled Dashboard, repeated add, switching tabs, and navigating to an untracked page. Use `Run` for the remaining manual acceptance checks, including clicks on native controls, Back, keyboard focus, and a move between displays at different scale settings. Capture test content only.

On the 1,345-pixel-wide editor described above, the read-only Windows hit test reached the ribbon dock at Y=215 and the native navigation child at Y=240 at all three sampled positions. A controlled test placed another control over the left third of the navigation row. The original center-only check passed incorrectly. The revised check detected the obstruction and passed once the covering control was removed. The live `Placement` command still stopped at the document move with Win32 error 5, before it could attach a strip.

## First milestone

Prove same-window navigation and the requested placement on Windows desktop. Use three disposable pages across two notebooks. Give two pages the same title to verify that selection uses the page reference. Record the Office build, architecture, display scaling and results for each test.

| Test | Acceptance criteria |
| --- | --- |
| Placement | With the Quick Access Toolbar below the ribbon and horizontal section tabs active, the new strip occupies its own row directly between the toolbar and native notebook/section row. Both native rows and the editor remain fully visible and clickable. Capture before and after views of test content. |
| New tab and navigation | Open **Bookmarks → New tab (+)** and dismiss it. The page and tab count should stay the same. Reopen it, pick a page in another notebook, and check that it opens in a separate focused tab. Return to the original tab to check its page. Choose **+ → New Quick Note** to verify the configured Quick Notes destination. |
| Native navigation | Use the page list, section navigation or Back to visit a page with no open tab. The active tab follows it. Visit a page that already has a tab and verify it becomes active, retains its pin state and leaves the previous tab pointing to its original page. |
| Layout | Resize and maximize/restore the window. Collapse/expand the ribbon. Check at 100% and 150% scaling and across monitors with different scaling when available. Verify alignment, click targets, native controls and page content each time. Record unavailable configurations as untested. |
| Keyboard focus | Navigate and activate tabs with the keyboard, return focus to the page, and type into a test page. Repeat after using native navigation. No stolen keystrokes, unexpected window activation or focus trap. |

Start by identifying whether OneNote can reserve vertical space at the target location. Observe the native layout and accessibility tree while resizing or collapsing the ribbon. An element's visible rectangle identifies a measurement target only. Record how, or whether, the host participates in allocating space for the strip. If a test fails, document the method, reproducible failure and affected configuration. Present alternative layouts and their tradeoffs for a decision before adopting one.

## Technical findings

| Evidence | Implication |
| --- | --- |
| The desktop COM window interface exposes `WindowHandle`, `CurrentPageId`, `CurrentNotebookId` and `NavigateTo`. | Bind a tab collection to the intended window. Read the page ID from that window to verify a navigation. [Microsoft window interfaces](https://learn.microsoft.com/en-us/office/client-developer/onenote/window-interfaces-onenote) |
| The application interface provides hierarchy, linking and navigation methods and describes navigation events. | Evaluate native navigation events against Back and section changes. Check the window identity again when handling an event. [Microsoft application interface](https://learn.microsoft.com/en-us/office/client-developer/onenote/application-interface-onenote) |
| Microsoft's archived desktop sample demonstrates a OneNote COM add-in and setup. The Office.js OneNote overview targets the web. The VSTO application matrix lists the supported hosts. | The COM sample is a starting point. An extension point for this exact row is still unverified. Neither Office.js nor a standard VSTO custom task pane establishes that placement. [COM sample](https://github.com/OneNoteDev/VanillaAddIn) · [Office.js overview](https://learn.microsoft.com/en-us/office/dev/add-ins/onenote/onenote-add-ins-programming-overview) · [VSTO host matrix](https://learn.microsoft.com/en-us/visualstudio/vsto/features-available-by-office-application-and-project-type?view=visualstudio) |

The prototype recognizes a native ribbon dock adjacent to the document. It checks which window actually receives input across the horizontal navigation row or, in vertical view, across the page workspace. It reserves space by shortening the whole document, including its side panes, and checks the new bounds before showing the strip. The native window classes are observations from the tested build. `Measure` and `Placement` work without reading or writing notebook content.

On November 27, 2026, a read-only measurement in OneNote `16.0.20719.20000` (x64, 96 DPI) on Windows 11 build `26300` confirmed the tint under **Shifting Horizons** with dark mode and transparency effects enabled. A 218-pixel pinned notebooks pane occupied the left of the document. The 1,380-pixel horizontal section row started at its right edge. MoreTabs previously looked for a full-width row and fell back to Office gray. The pane measured `#1B1421` near its left edge. The background above the section tabs measured `#1C1521` near the left edge, `#1C151F` at the center, and `#1C131C` near the right edge. At 17 comparison points on each native surface, the rebuilt strip's rendered background differed by at most one level in any RGB channel.

A controlled Windows window changed its navigation tint and delivered `WM_THEMECHANGED` to MoreTabs. The visible strip matched the new native color in 56 ms, before the two-second periodic refresh. Automated rendering checks cover top and bottom docking, flat colors, subtle gradients, and high contrast. A live switch between **Shifting Horizons** and **Glow** in OneNote remains unverified.

On November 24, 2026, live measurement in Vertical Tabs on OneNote `16.0.20715.20004` (x64, 96 DPI) found a 36-pixel navigation row behind the notebook panes and page workspace. The old startup check hit the workspace at the center of that row and retried indefinitely. The updated probe found the workspace at X=432, Y=226 and passed all three hit tests. The development session received Win32 error 5 during live placement. Controlled Windows tests cover startup, both docking positions, expanded and collapsed vertical panes, switching between layouts, and restoring the original document bounds.

On November 28, 2026, a read-only check against OneNote `16.0.20723.20002` (x64, 96 DPI) identified the live horizontal section row as 48 pixels high. The same code used by the toggle calculated a 48-pixel upward expansion of the editor and the 206-pixel-wide page list. That check left the running OneNote window untouched. Controlled Windows tests exercise hiding, native mouse hit targets, changes between layouts, both dock positions, resizing, and restoring the panes. Live hide/show in Vertical Tabs on this build remains unverified.

A later read-only trace on the same installed build at 96 DPI reproduced the flicker with the original toggle. Roughly every ten seconds the horizontal row returned to its native position and the editor and page list dropped by 43 pixels. This happened even after 85 seconds without mouse or keyboard input. The old prototype took 125–244 ms to reapply its layout. MoreTabs now gives each hidden section control an empty window region throughout these moves, and listens for native pane position changes to put the content back promptly. Controlled Windows tests force mouse and idle relayouts in both orientations and check the region before the next MoreTabs layout pass. Separate paint checks cover the four-DIP gap, the active section color, and the eight-DIP top corners. The rebuilt prototype still needs live confirmation in OneNote.

Bottom placement requires the document to reach the bottom of the frame and a free row spanning the visible ribbon. MoreTabs shortens the document below its native footer and reserves room for both the controls and their padding. A separate frame control in the proposed row prevents the move. MoreTabs samples the ribbon's left and right edges where the ribbon or its children receive input. It uses the most recent insets if the ribbon is obscured and the native dock bounds until a measurement is available. On November 25, 2026, the visible ribbon in the 96-DPI editor measured 1,329 pixels across inside a 1,345-pixel dock, with an eight-pixel inset on each side. The top strip continues to use the width of its document.

The controlled Windows host reproduced flicker by restoring the entire document or moving a splitter in stages. The previous prototype released its clipping region while measuring the new layout. MoreTabs now retains the region through those moves. The regression test checks whether a native section control can paint between updates to the page list and editor. For vertical layouts that draw multiple controls on a shared surface, MoreTabs also watches OneNote’s own notebook-collapse command for changes.

In a controlled Windows editor at 96 DPI, a 48-step border drag with 36 page tabs previously triggered 48 additional document resizes and 45 tab layouts. With the revised sizing path, all four combinations of native tab layout and dock position recorded zero of each during the drag and one document resize after release. The user subsequently confirmed that window resizing was fixed in OneNote.

On November 28, 2026, a live trace of the running prototype on OneNote `16.0.20723.20002` (x64, 96 DPI) captured the remaining flicker as the user reported it. In Vertical Tabs, the page list and editor jumped right by the 222-pixel width of the notebook column. The empty regions on the hidden controls stayed in effect, but the shift exposed OneNote’s background. In Horizontal Tabs, the editor and page list dropped 31 pixels. Twenty-five such drops lasted 8–42 ms each. The OneNote document window stayed in place through both kinds of movement. The accent stayed at the correct position even while the page content below it jumped.

For these layouts, MoreTabs now positions the document window and crops its navigation area. OneNote can put the editor and page list at their usual positions inside that window, including during hover and idle redraws. A separate-process Windows fixture replayed the native child layout 240 times across both orientations, dock positions, left and right page lists, and a pinned notebook pane. On the previous build the content moved in all 240 replays. On the rebuilt prototype the editor and page list held their positions through every replay, including when the host cleared the native row’s window region. The checks sampled before MoreTabs could run another layout pass.

On the same installed OneNote build, the revised top-docked prototype held the horizontal editor at the same frame-relative position for 13.7 seconds, including ten pointer movements over OneNote. After the prototype closed, the editor returned to its native position and the horizontal tab row accepted mouse input again. The new vertical layout and bottom docking were exercised in the controlled host.

## Follow-up requirements

- Decide how users can reorder tabs within each group.
- Verify OneNote references after renaming or moving pages, closing and reopening notebooks, and deleting pages. Exercise the resident prototype across a full desktop OneNote restart.
- Test page restoration separately from caret, selected text and scroll offset. Record what OneNote restores itself and what the add-in can reliably restore.
- Evaluate whether users need separate working sets per window and folders for organizing bookmarks.
