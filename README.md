# MoreNotes

*It's OneNote, but More!*

MoreNotes is a collection of add-ins for **OneNote on Windows desktop**. **MoreTabs** keeps related pages open together. **MoreMarkdown** pastes Markdown at the caret, copies OneNote selections as Markdown, and exports pages to Markdown files. It has a separate development installer. [MoreMarkdown setup and commands](addins/moremarkdown/README.md)

## MoreTabs

<img src="addins/page-tabs/media/moretabs-logo.png" alt="MoreTabs logo" width="430">

Keep the pages you use together in one OneNote window, even when they live in different notebooks. Pin the schedule you check all day, leave a floor plan and a set of workshop notes open beside it, and pick up where you left off when you restart MoreTabs.

**Available as a Windows desktop prototype.** [Build and run MoreTabs](addins/page-tabs/README.md#run-the-prototype) · [Browse the source](addins/page-tabs/prototype)

![Light MoreTabs strip with the M button in Tools, Run of show pinned, and an expanded combined group. Open Studio spans the active Floor plan tab and Workshop spans two white tabs.](addins/page-tabs/appearance.png)

The strip sits below the Quick Access Toolbar. The arrow at the far right moves it to the bottom of the window. The previews use actual MoreTabs controls with fictional notebooks.

### Switch notebooks with a click

Click a tab to display its page. In this clip from an earlier build, **Floor plan** belongs to *Open Studio*, while **Bench build** and **Finish samples** belong to *Workshop*. The section color and filled tab show which page is active.

![The active tab and page change from Floor plan to Bench build, then Finish samples, and back to Floor plan.](addins/page-tabs/media/switch-tabs.gif)

### Browse notebooks and create pages

Click the upright notebook beside **MoreTabs**, or use the same icon in the MoreTabs menu. The picker groups bookmarked, OneDrive, local, and closed notebooks. Choose a notebook and section to open a page in a tab. The command at the top of each list creates a notebook, section, or page at that level.

![The picker groups notebooks by location. The bookmarked Studio notebook is selected, with its sections open to the right.](addins/page-tabs/media/notebook-picker-groups.png)

Right-click an open tab to browse other pages in its section. Choose **New page** to create a page there and make it the active tab. [Picker actions](addins/page-tabs/README.md#picker-actions)

### Read and copy from a Floatie

Use the **life ring** in Tools to pin a reference page. Click the pin to read it alongside your current page. Select a passage, then right-click and choose **Copy** or press **Ctrl+C**. To edit the reference, click the arrow beside its title to open it in a tab.

![A Field kit Floatie opens over Photo walk. The pointer selects “Spare battery and memory card,” chooses Copy, and clicks the arrow to open Field kit in a second tab.](addins/page-tabs/media/floaties.gif)

The life-ring Floatie uses OneNote’s own drawing when it can capture the complete text page. For long pages and pins without a current capture, it displays OneNote’s continuous HTML export, including the page color and pictures. You can select and copy text in both views. [Floatie controls](addins/page-tabs/README.md#floaties)

### Find a bookmark by notebook and section

Click the star on a page tab to bookmark it. In the Bookmarks menu, notebooks appear in alphabetical order, and each colored section label shows where a page lives. Bookmarks stay available after you close their tabs.

Right-click a bookmarked page title and choose **Patterns** to give the bookmark and its tab a matching pattern. A notebook heading shares its pattern with its tab group and the bookmarked headings of any notebooks combined with it. Choose **Loop pattern** to set the pattern in motion.

![The Field guide bookmark group contains the Morning route page and the Equipment section. Open Studio is bookmarked on its own.](addins/page-tabs/bookmarks.png)

Open the gear and choose **Appearance** to browse themes by icon and description. Right-click a movable tool to move it into the MoreTabs menu. Right-click it there to bring it back to the strip. [MoreTabs settings](addins/page-tabs/README.md#moretabs-settings)

## About the collection

<img src="assets/brand/morenotes-logo.png" alt="MoreNotes collection logo" width="220">

Each add-in lives under `addins/` and has its own versions. MoreTabs uses tags of the form `page-tabs/vX.Y.Z`. The prototype currently builds from source.

[MoreNotes artwork](assets/brand) · [MoreTabs logo](addins/page-tabs/media/moretabs-logo.png)

## Releases and downloads

The Windows test installer includes MoreTabs and **MoreNotes Tray**. To get development updates from a configured feed, open the tray menu, select **Release channel → Dev**, then **Check for updates…**. Stable is available from the same menu. [Build, install and publish Windows test packages](packaging/README.md)

GitHub Releases will carry release notes and the source for each tagged version. Official prebuilt Windows installers will be sold through the MoreNotes storefront. Once an installer is available, its release notes will link to the storefront, and the storefront download will link back to the exact source used to build it.

## License

MoreNotes, including MoreTabs, is licensed under version 3 only of the GNU General Public License (`GPL-3.0-only`). The same license applies to official builds sold through the storefront. [Read the license](LICENSE).
