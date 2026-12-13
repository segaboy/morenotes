# Native OneNote rendering in a Floatie

## Current behavior in Dev 0.2.67

The life ring uses a complete OneNote canvas capture when available. Otherwise it shows a continuous, selectable page from desktop OneNote’s web export. Keep the original page color and continuous scrolling for long notes. The life ring does not request XPS or navigate the editor. The earlier green **OneNote page layout** test in Dev 0.2.55 used the print renderer described below.

### Recovering color without a saved observation

On December 13, 2026, desktop OneNote 16.0.20808.20006 x64 at 100% scaling omitted the paper color from a page’s XML. Its native export used an `FE` byte after the three RGB bytes. The export also briefly remained locked after OneNote returned. MoreTabs now accepts both observed RGB markers, `00` and `FE`, and continues to treat `FF` as automatic. A sharing or lock error triggers a short bounded retry. The same sampled color no longer replaces a page revision with a different hierarchy timestamp.

A synthetic single-page file tested all 256 marker values in builds 0.2.29, 0.2.31, 0.2.55, 0.2.62, 0.2.65, 0.2.66 and 0.2.67. The first six could recover color from the editor or a saved observation but rejected the `FE` form in the file. Dev 0.2.67 accepted it and left the other 255 results unchanged. The viewer test also checked a real OneNote export with the saved color and editor sampling excluded. The original paper appeared in both the balloon header and the scrolling document.

### Continuous preview checks in Dev 0.2.66

On December 13, 2026, OneNote 16.0.20808.20006 x64 at 100% scaling exported a synthetic inactive page with 72 numbered rows. Its page XML and native page export both reported `#D8ECCF`. Its web export omitted the paper color and requested Aptos for the title. The active page and window count stayed unchanged.

Two viewer checks used that same web export. One read the original XML color, and the other read the native file after substituting white for the XML color. Both previews showed `#D8ECCF` at the top and bottom. Text selection included all 72 rows. The browser reported Aptos for the title after MoreTabs supplied the locally cached Office font. The Calibri heading kept its 16-point size and blue ink. If the Office cache is unavailable, the viewer can use an installed sans-serif alternative.

Separate tests simulated a canvas extending past the left or right edge of the window with the page list hidden at 100%, 150% and 200% scaling. MoreTabs samples only the visible margins and can retry an incomplete capture after navigation settles.

## Earlier experiments

On December 3, 2026, desktop OneNote for Microsoft 365, build 16.0.20729.20000 x64, supplied the text, fonts, artwork, and positions for a continuous, selectable Floatie proof. MoreTabs used the same fixed-document viewer as the life-ring Floatie. The proof used synthetic local notebooks and the installed desktop renderer. In Dev 0.2.29, the triangle used its HTML export.

## What worked

OneNote published an inactive test page to XPS while the main window displayed a different page. The page included a title, formatted text, a small picture, and an independently positioned Calibri heading far below the first paragraph. OneNote produced two print sheets. The original active page stayed selected, and the OneNote window count stayed at one. [OneNote Publish method](https://learn.microsoft.com/en-us/office/client-developer/onenote/application-interface-onenote#publish-method)

The experiment retained OneNote's drawn text, embedded fonts, and picture. It removed the test document's print footers and placed the content of both sheets onto one scrollable surface. On a second layout, the experiment read the outline positions from OneNote's page XML, matched the start of each outline to its printed text, and calculated the displacement between sheets. It found two reference points on the first sheet and one on the second. The second test did not supply the placement offsets by hand.

The Floatie viewer opened the result as one fixed page, 3,019 device-independent pixels tall after cropping. The heading used embedded Calibri at normal weight and 15.96 points for a 16-point source heading. The embedded picture was present. The viewer's Select All and Copy commands produced text containing the title, the formatted phrase, and the heading from the second sheet. Neither print footer appeared in the selection. The test inspected the Windows copy data before it reached the system clipboard.

## Other routes tested

| Route | Observation on this installation |
| --- | --- |
| Embedded live editor | The earlier hosting test found one native canvas in the OneNote frame. The application and window did not expose the standard interfaces used to embed an independent Office document. [Hosting trial](README.md#native-editor-hosting-trial-for-the-triangle-floatie) |
| Mirror the existing window | Windows accepted a thumbnail of the top-level OneNote frame and rejected the canvas child as a thumbnail source. Windows accessibility exposed text ranges on the current canvas. A mirror follows the source window as it changes pages. A native window capture returned pixels, but the probe did not verify their visual fidelity. [Windows thumbnail API](https://learn.microsoft.com/en-us/windows/win32/api/dwmapi/nf-dwmapi-dwmregisterthumbnail) |
| Use the Windows file preview | Windows reported no registered preview handler for OneNote section or package files. The same query found the installed PDF preview handler as a control. [Windows file-association API](https://learn.microsoft.com/en-us/windows/win32/api/shlwapi/nf-shlwapi-assocquerystringw) |
| Export a single native drawing file (EMF) | OneNote produced one letter-sized drawing for the automatic-paper test. It contained the early text and picture. The distant heading was absent from its text records. XPS contained that heading on its second sheet. |
| Make the paper taller | On the synthetic notebook, OneNote reduced a requested 32-inch page height to 22 inches. The distant heading still required a second XPS sheet. |
| Supply a custom Office exporter | Microsoft documents a callback that can receive the whole document as one drawing before pagination for some applications. OneNote did not activate the temporary out-of-process test class. PDF returned an interface error, and XPS and EMF rejected the argument. Whether a fully implemented exporter receives an unpaginated drawing from this OneNote build remains open. [Office fixed-format exporter](https://learn.microsoft.com/en-us/office/pdf/extendingofficepdfexport#hrsetpageheightforpagination) |

## What a triangle Floatie prototype still needs to prove

- **Fidelity to the editor.** Compare regular and bold headings, bullet indents, line breaks, and spacing against the live canvas at the same zoom. Print and screen colors can differ. The synthetic blue heading had a dark blue fill in XPS, so matching Office dark mode needs a separate visual check.
- **Layout across print breaks.** Exercise a single outline or table that spans several sheets, repeated text, and image-only or ink-only regions. The successful experiment had a unique paragraph available on each sheet. It also used the footer structure of this particular export.
- **Selection and copying.** Test dragging a partial selection across a former sheet boundary and pasting it into another app. The experiment verified the text in the viewer's Copy command. Rich formatting and image-copy fidelity need separate checks on the joined surface.

Dev 0.2.31 moves HTML to the life ring. The triangle tests the actual screen canvas for fully visible text pages, with a selectable plain-text layer from Windows accessibility and a revision-checked, in-memory capture. The balloon identifies the active renderer. The XPS join remains a separate print-rendering experiment.

On the same desktop OneNote build, the screen trial displayed a synthetic local page containing a title and two body paragraphs. All 453 sampled pixels in the text rectangles matched the unobscured editor within a combined RGB tolerance of six, including all 151 samples classified as ink. After switching back to the original page, the trial read the synthetic page again and displayed its saved capture with one OneNote window. OneNote changed the page XML's `isCurrentlyViewed` flag during navigation. The comparison ignores that flag and checks the note content, layout and modification metadata. Changing the supplied note content invalidated the capture.
