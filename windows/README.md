# STILL for Windows

STILL is a local-first desktop reading workspace for Windows. It brings PDFs, Word documents, PowerPoint presentations, Excel workbooks, CSV, text, and Markdown into one window with tabs and project blocks.

## What it does

- Opens PDF, DOCX, PPTX, XLSX, CSV, TXT, MD, and Markdown files from the app, drag and drop, or File Explorer.
- Keeps multiple documents in tabs and groups file lists by named block, such as “Image processing”.
- Shows a page count for PDFs and a slide count for presentations. Use the on-screen arrows or keyboard **Left** and **Right** keys to navigate. The last position is restored the next time that file opens.
- Searches extracted document text with **Ctrl+F**. Use **Enter** and **Shift+Enter**, or the up/down buttons, to move through matches.
- Offers **Open in PowerPoint** for presentations. When Microsoft PowerPoint is installed, STILL launches it directly.
- Keeps block names, open tabs, recent paths, and reading positions on the computer. STILL does not upload documents.

## Installation

### Download the installer

1. Open the [STILL-app Releases page](https://github.com/grewalrehmat/STILL-app/releases). If no release is listed yet, open **Actions → Windows app**, select the latest successful run, and download its **STILL-Windows-Installer** artifact (extract the downloaded zip first).
2. Run the `STILL-Setup-...-x64.exe` installer. If Windows asks for permission to install an app for your account, choose **Yes**.
3. Choose an install folder, then finish setup. The installer adds STILL to the Start menu and can add a desktop shortcut.
4. Start **STILL** from the Start menu. To open a document from File Explorer, right-click it, choose **Open with → Choose another app → STILL**, and optionally select **Always**.

The installer is unsigned at this stage. Windows SmartScreen may show an “unrecognized app” message. Verify that the file came from the GitHub Releases page above, then choose **More info → Run anyway** if you want to proceed. A signed publisher certificate would remove that publisher warning; it is not included in this community build.

### Make STILL the default for a file type

Windows requires the user to choose the default app. Installing STILL registers it as an available reader, but does not override existing defaults.

**Windows 11:** Open **Settings → Apps → Default apps**, search for a file extension such as `.pdf` or `.pptx`, select the current app, and choose **STILL**. Repeat for each extension you want to open in STILL.

**Windows 10:** Open **Settings → Apps → Default apps → Choose default apps by file type**, then select STILL beside each extension.

File Explorer’s **Open with → Always** option also sets the default for that extension. These settings can be changed again in Windows Settings.

## First use

- Click **Open documents** or press **Ctrl+O** to choose one or several files.
- Drop files onto the window to open them in the selected block.
- Use **+** beside **Blocks** to create a project or subject block. Right-click a block to rename or delete it. Deleting a block moves its file list into another block; it never deletes the original files.
- Right-click a listed file to move it to another block or remove it from that block.
- Click a tab to switch documents; click **×** on a tab to close it.
- Use the search field or **Ctrl+F** to find text in the open document.
- In a PowerPoint tab, **Open in PowerPoint** opens the original `.pptx` in the installed Microsoft app when available. STILL never changes the original file.

## Supported formats and limits

| Format | Windows reader | Current limits |
|---|---|---|
| PDF | PDF.js canvas rendering with lazy page drawing and text search | Scanned pages need OCR; PDF form editing and annotations are not provided. |
| DOCX | Reads paragraph text from the OOXML document body | It does not reproduce Word page layout, headers/footers, comments, tracked changes, embedded objects, or all table formatting. Use Word for exact layout and editing. |
| PPTX | Reconstructs common slide text boxes and pictures from OOXML; keeps images proportional and uses basic crop and position data | It is not a full PowerPoint renderer. Custom slide order, groups, SmartArt, charts, animation, transitions, master layouts, effects, advanced typography, and theme inheritance can differ. Use **Open in PowerPoint** for presentation fidelity. |
| XLSX | Reads cell values, shared strings, inline strings, and sparse columns | Formulas are not calculated; styles, merged cells, charts, workbook relationships, and all worksheet metadata are not preserved. Use Excel for workbook fidelity or editing. |
| CSV | Displays rows and columns, including quoted and multiline fields | Delimiter detection targets comma and tab-separated files. |
| TXT | UTF-8 text display | Other encodings may display incorrectly. |
| Markdown | Renders common Markdown headings, lists, code blocks, links, and tables | Advanced extensions and embedded images are not rendered. |

Encrypted or damaged Office archives may not open. OOXML support is intentionally partial. STILL is a reading workspace, not a replacement for Microsoft Office’s layout engines.

## Requirements

- Windows 10 (22H2) or Windows 11, 64-bit.
- The installer includes Electron and the PDF rendering runtime; users do not need Node.js installed.
- Microsoft PowerPoint is optional. Without it, presentations still open in STILL with the partial renderer and the PowerPoint action explains that PowerPoint was not found.

## Where STILL stores its data

STILL stores only reading-workspace metadata (blocks, recent paths, open tabs, and positions) in:

```text
%APPDATA%\still-reader\still-state.json
```

Document contents remain in their original locations and are read locally. Uninstalling STILL does not intentionally remove this settings file; remove it yourself if you want to clear the saved workspace.

## Build from source

For contributors or people who prefer a source build:

1. Install Node.js 22.12 or newer.
2. Clone this repository and open the `windows` directory in PowerShell or Command Prompt.
3. Run:

```powershell
npm ci
npm test
npm start
```

To create the Windows NSIS installer locally:

```powershell
npm run dist
```

The installer is written to `windows\release\`. A GitHub Actions workflow runs the tests and builds the Windows installer for every push to `main`. On a tagged release such as `v1.0.1`, it also attaches the installer to the GitHub Release.

## Troubleshooting

- **Double-click opens another app:** select STILL using the default-app instructions above. Windows can keep per-extension or per-file choices.
- **The app does not appear in “Open with”:** launch STILL once from the Start menu, then reopen the **Open with** list.
- **PowerPoint button says it was not found:** install desktop Microsoft PowerPoint. The Store-only or organization-managed install may not expose its executable; open PowerPoint first or use its own File → Open command.
- **A slide or document looks different:** STILL extracts common Office content but does not reproduce every Office layout feature. Open the original in Word, Excel, or PowerPoint for exact fidelity.
- **A document does not open:** check that it is not encrypted, damaged, or one of the unsupported legacy formats such as `.ppt` or `.doc`.

## Security notes

STILL uses Electron with context isolation and a small preload bridge. It does not enable Node.js in the document-rendering page. Untrusted embedded HTML in Markdown is filtered before display. Office archives are read locally and only expected document parts are rendered.
