# MoreMarkdown

MoreMarkdown is an experimental Windows desktop OneNote add-in. It pastes Markdown at a text caret, copies a selection as Markdown and exports a page to a UTF-8 `.md` file. Its worker runs independently of MoreTabs.

## Install and try it

From this directory, run:

```powershell
.\Build.ps1
.\artifacts\package\Install.ps1 -Mode Install
```

You can leave OneNote open. Version 0.3 installs a small ribbon bridge and a separate command worker. The first install connects the bridge and starts the worker. On the **MoreMarkdown** tab, the bridge's button is labeled **Paste Markdown**. Buttons labeled **Paste Markdown (v0.2)** or **Paste Markdown (v0.2.1)** belong to earlier prototypes.

For a paste test, type `Keep this sentence.` and a space in the body of a test page. In PowerShell, run `Set-Clipboard -Value 'The result is $x^2$.'`. Click after the space and choose **Paste Markdown**. The inserted equation should be editable in OneNote.

To update, install the next built package the same way. Setup can switch to the new worker while OneNote keeps its bridge loaded. To restart the installed worker explicitly, run `.\Reload.ps1` or choose **Reload MoreMarkdown** in a tray build with MoreMarkdown controls. The tray also has **Start MoreMarkdown** and **Exit MoreMarkdown**. The standalone development package can be installed independently of the tray.

For diagnostics, run `.\artifacts\package\MoreMarkdown.Connect.exe --worker-status` and `.\artifacts\package\MoreMarkdown.Connect.exe --last-paste`. The first checks the running worker's build. The second checks whether that engine received a paste and reports its last processing phase. For an inline paste, `paragraph-confirmed` means that a fresh read of the paragraph matched the expected text and equation. If the paragraph still matches its original content, MoreMarkdown displays a notice and records `paragraph-unchanged`. It leaves any retry to you. The phase `readback-inconclusive` means the comparison could not establish the outcome.

The build uses the .NET Framework compiler, desktop Office interop assemblies and PowerShell. Mermaid rendering uses Node.js 20 or newer in the standard Windows installation directory or alongside the engine DLL. The first build obtains the pinned renderer dependencies. Paste, copy and export then operate locally.

To recover from a troublesome build, run `.\Install.ps1 -Mode Disable` and reopen OneNote. This disables MoreMarkdown at startup without calling into the live editor or changing MoreTabs. Running `Install` re-enables MoreMarkdown.

The **MoreMarkdown** ribbon has all four commands. The editor text menu has **Paste Markdown** and **Copy as Markdown**. The page-tab menu has **Export page as Markdown**. The picture menu has **Edit Mermaid source** and **Copy as Markdown**. To remove this development build, run `.\Install.ps1 -Mode Uninstall` and reopen OneNote.

| Command | Behavior in this prototype |
| --- | --- |
| Paste Markdown | Set the caret or select text within one body paragraph. Typing continues immediately after the inserted content, before any original text that followed the selection. After a diagram, typing resumes in the following paragraph. |
| Copy as Markdown | Select an equation, diagram or text, then run the command. The clipboard receives Markdown source. Equation export reads the current native equation, including equations first authored in OneNote. |
| Edit Mermaid source | Select a diagram imported by MoreMarkdown. Edit its definition and choose **Update** to regenerate the picture. The notebook carries the source with the preview. |
| Export page as Markdown | Choose a destination file. Ordinary exported pictures use relative paths under a neighboring assets folder. MoreMarkdown diagrams export as editable fenced Mermaid source. |

Paste accepts Windows plain text and Markdown clipboard formats. If your source is in Obsidian, use Source mode to copy its Markdown.

### Conversion coverage

Inline and display math use the Presentation MathML representation carried in OneNote page XML. The prototype handles the sampler's summation, fractions, roots, scripts, common functions, symbols, and text. Unsupported LaTeX stays visible as source. The exporter can normalize equivalent TeX notation. An unsupported native equation is preserved as raw MathML on export. Reimporting that fallback produces literal text.

The full *Unclaimed Tuesdays* fixture exercises headings, nested lists, code, blockquotes, callouts, stocktake checkboxes, tables, links, two embedded stamp images, note properties, footnotes, math and Mermaid. Open the note in Obsidian's Source mode, copy it, click a body paragraph on a OneNote page and select **MoreMarkdown → Paste Markdown**. Use **Export current page as Markdown** to take the page back to Obsidian.

Callout titles and bodies are editable OneNote paragraphs. The wheelbarrow question uses OneNote's Question tag and a collapsed child outline. Table cells and task checkboxes are editable. MoreMarkdown reads their current contents and checkbox states when copying or exporting. The original fold marker controls how the question opens back in Obsidian.

The Properties outline keeps each YAML line as a separate editable paragraph. Fenced and indented code blocks use 11-point Consolas in a shaded OneNote cell. Each line is editable, including blank lines. A fence such as `~~~python` adds a small language label at the top right. Copying or exporting the block reads the edited lines and restores the fence with its original language information.

Embedded PNGs appear on the page, including the stamp with its clickable link. A remote Markdown image appears as a link in OneNote and exports as an image reference. Local Obsidian links retain their targets for export. Separate OneNote containers export in top-to-bottom, then left-to-right order. Some native objects, including ink and file attachments, export as labeled placeholders.

The editor commands require an identifiable selection. If the same page is open in two OneNote windows, close the second view before copying or pasting. When OneNote exposes a whole equation as one selected run, the command copies the entire equation. Pasting blocks over multiple existing paragraphs, or into a selection that OneNote reports ambiguously, is declined.

## Background self-test

Run `Test-MoreMarkdown.ps1` from a development checkout. Like the MoreTabs self-test, it builds the current source into a private directory, exercises the production code and returns a failing exit status if a required suite fails. It can run while someone is editing in OneNote or Obsidian. It never installs the test build.

The suite covers paste, copy and page export, including the full *Unclaimed Tuesdays* note. It replays a sanitized XML page saved by desktop OneNote and checks edits to the exported Markdown with Obsidian's bundled math and diagram engines when the supported archive is available. Ribbon callbacks, dispatch, worker reload, and installer tests use isolated processes, test channels and simulated registry keys. The native clipboard test uses a private Windows window station. When Windows denies that isolation, the report marks the native check as skipped and the in-memory clipboard cases still run.

Each run prints the path to its own `artifacts/self-test/<run>/report.json`. The report distinguishes passed, failed, blocked, and skipped checks, including suites with a skipped subtest. Each suite has its own output and error logs. `roundTripAssertions` counts successful assertions in the new conversion run. The capture replay and auxiliary suites are reported separately. Supply `-SchemaPath` to validate newly generated page XML against the OneNote schema, or `-ObsidianArchive` to specify the supported Obsidian archive.

## Focused and live round-trip tests

To check a worker update independently of Office, run `.\tests\WorkerUpdate.ps1` after building. It keeps one bridge loaded, sends a synthetic paste, reloads the worker using the tray's controller, and sends another paste. It prints the process and engine build IDs from each worker.

The focused regression fixture contains the **Till arithmetic** and **Claim routing slip** sections. Pass `-Sampler` to the test driver to exercise the complete note and check edits to the stocktake table, a checkbox, and the wheelbarrow answer. Add `-Live` to run that check in a disposable desktop OneNote notebook.

The live sampler records the generated page XML before checking its export. Use `-Sampler -ReplaySamplerXml <capture>` to repeat the checks on that saved desktop representation. Use `-Sampler -Live -InstallOnPass` to install the tested package after a successful desktop run.

```powershell
.\Build.ps1
.\Test-RoundTrip.ps1
```

The test inserts the fixture between existing text runs, changes the stored native sum's upper bound from 4 to 5, and changes the diagram's “Clock drawer” node to “Watchmaker drawer”. It serializes and reloads the XML, checks that the picture changed, and exports via the same writer as the page command. It also copies a OneNote-style equation out of its surrounding text. The exported note is `artifacts\evidence\Roundtrip.md`. Pass `-SchemaPath` with a OneNote 2013 XSD to validate the page before and after the edits.

On a Windows desktop with OneNote COM access, `.\Test-RoundTrip.ps1 -Live` creates a new disposable local notebook under `artifacts\evidence`. It writes the sample, reads and edits the stored objects, closes and reopens the notebook, and verifies the exported note. This test uses the COM API. A hands-on check in OneNote exercises a different boundary: caret placement from the ribbon or context menu, editing the equation using OneNote's own controls, and copying the selected equation back to Obsidian.

To check the export with the engines bundled in Obsidian 1.15.1, run the following after the round-trip test. It reads the installed engine files and the exported note without opening a vault.

```powershell
node .\tests\ObsidianEngines.cjs "$env:APPDATA\obsidian\obsidian-1.15.1.asar" .\artifacts\evidence\Roundtrip.md
```

