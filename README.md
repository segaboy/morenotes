# MoreNotes

*It's OneNote, but More!*

MoreNotes is a collection of add-ins for **OneNote on Windows desktop**. Today the collection features one add-in, **MoreTabs**.

## MoreTabs

<img src="addins/page-tabs/media/moretabs-logo.png" alt="MoreTabs logo" width="430">

Keep the pages you use together in one OneNote window, even when they live in different notebooks. Pin the schedule you check all day, leave a floor plan and a set of workshop notes open beside it, and pick up where you left off when you restart MoreTabs.

**Available as a Windows desktop prototype.** [Build and run MoreTabs](addins/page-tabs/README.md#run-the-prototype) · [Browse the source](addins/page-tabs/prototype)

![Light MoreTabs strip with the M button in Tools, Run of show pinned, and an expanded combined group. Open Studio spans the active Floor plan tab and Workshop spans two white tabs.](addins/page-tabs/appearance.png)

The strip sits below the Quick Access Toolbar. The arrow at the far right moves it to the bottom of the window. The previews use actual MoreTabs controls with fictional notebooks. The animated examples show an earlier build.

### Switch notebooks with a click

Click a tab to display its page. Here, **Floor plan** belongs to *Open Studio*, while **Bench build** and **Finish samples** belong to *Workshop*. The section color and filled tab show which page is active.

![The active tab and page change from Floor plan to Bench build, then Finish samples, and back to Floor plan.](addins/page-tabs/media/switch-tabs.gif)

### Open an existing page in a new tab

Click the **M** in **Tools** to open **Bookmarks**, then choose **New tab (+)** and browse to the page you want. In **Workshop → Furniture**, the **Cut list** subpage is indented beneath **Bench build**. Click it to open a separate tab.

![The plus menu opens, the pointer follows Workshop and Furniture, and Cut list appears in its own active tab.](addins/page-tabs/media/pick-a-page.gif)

### Find a bookmark by notebook and section

Click the star on a page tab to bookmark it. In the Bookmarks menu, notebooks appear in alphabetical order, and each colored section label shows where a page lives. Bookmarks stay available after you close their tabs.

Right-click a bookmarked page title and choose **Patterns** to give the bookmark and its tab a matching pattern. A notebook heading shares its pattern with its tab group and the bookmarked headings of any notebooks combined with it. Choose **Loop pattern** to set the pattern in motion.

![The Field guide bookmark group contains the Morning route page and the Equipment section. Open Studio is bookmarked on its own.](addins/page-tabs/bookmarks.png)

The gear shows your current theme, tab layout, visible buttons, and page destinations. Open a category to change it. [MoreTabs settings](addins/page-tabs/README.md#moretabs-settings)

## About the collection

<img src="assets/brand/morenotes-logo.png" alt="MoreNotes collection logo" width="220">

Each add-in lives under `addins/` and has its own versions. MoreTabs uses tags of the form `page-tabs/vX.Y.Z`. The prototype currently builds from source.

[MoreNotes artwork](assets/brand) · [MoreTabs logo](addins/page-tabs/media/moretabs-logo.png)

## Releases and downloads

GitHub Releases will carry release notes and the source for each tagged version. Official prebuilt Windows installers will be sold through the MoreNotes storefront. Once an installer is available, its release notes will link to the storefront, and the storefront download will link back to the exact source used to build it.

## License

MoreNotes, including MoreTabs, is licensed under version 3 only of the GNU General Public License (`GPL-3.0-only`). The same license applies to official builds sold through the storefront. [Read the license](LICENSE).
