# MarkItDown Word & Spreadsheet Processor

MarkItDown Word & Spreadsheet Processor brings a Word-style document editor, an Excel-compatible multi-sheet spreadsheet workspace, a built-in AI assistant sidebar, and offline read-aloud dictation together in one desktop app. Whether you are drafting reports, organizing workbooks, or reviewing edits, everything lives in a single tabbed workspace ([github.com/micahamd/markdown-notepad](https://github.com/micahamd/markdown-notepad)).

---

## Windows x64 preview

Launch `NoteProcessor.exe` from the extracted NoteProcessor folder. Keep the runtime and assets beside it. This is an unsigned personal build. Provider accounts, command-line clients such as Codex, local model servers and the initial Reverb model download remain external. No personal configuration or voices are part of the package.

### Print preview and read aloud

Use **File → Print Preview** or **Ctrl+P** to preview the current document, including unsaved edits. **Save PDF** copies exactly the pages on screen. Preview and PDF export use the built-in renderer and run without Office. Both show final text with insertions included and deletions hidden. DOCX keeps editable comments and revisions.

Page setup, margins, columns and explicit breaks guide all outputs. The editing view estimates automatic page boundaries. Word processors can reflow DOCX files when fonts, complex objects or layout rules differ. Use PDF for fixed page placement.

In **Dictation Properties**, select a Windows voice under **Preset Voice** for immediate playback using the installed speech engine. Reverb presets and cloned voices use the neural model. Cached weights, decoder and voice files can run offline. The first neural reading includes model loading. Read Document on a spreadsheet reads values from the active sheet in row order.

### AI context

Select reference documents or workbooks under **Other Tabs** and refer to them by their displayed names. The tab owning the chat is the edit target. Review proposed changes before applying. **Include Comments** sends threads and inline anchors. **Tracked changes** also sends deleted text and revision metadata. Chat history can contain previously shared content, so disable history when a new request must exclude it.

For large inputs, the app divides a target of 48,000 characters among the selected tabs. It ranks headings, text, named sheets, cell addresses and selections locally for each request. The outline uses editor headings. Headings and block numbers can change after editing. You can ask ordinary questions without adding markers. Hover over **Last input** for estimated text tokens and coverage. **Full text** bypasses local selection and can exceed a provider limit. Images and provider-specific overhead are outside that estimate.

### Save and recovery

Unchanged DOCX files and simple text edits with an unambiguous mapping can retain the original Word package. Other changes use the existing converter, which may lose unsupported Word features. Check important files in Word. The first overwrite of an existing Office file keeps an original copy alongside it. Unsaved tabs are periodically copied to `%USERPROFILE%\.markitdown_recovery` as local, unencrypted files. After an interruption, open a recovered copy under a new name, discard it or defer the decision. Work since the last snapshot can be lost.

### Build and smoke test

Use a clean virtual environment with 64-bit CPython 3.13, Tcl/Tk and the Windows .NET Framework C# compiler. The checked-in editor assets are included. From the project root in PowerShell, run

```powershell
python -m pip install -r requirements.txt zstandard
python tools/pdf_runtime.py
python tools/build_windows.py --zip
```

The builder copies the environment's packages. Use a dedicated environment. The PDF helper downloads MSYS2 UCRT64 dependencies and checks the archives against the repository index. Start with an unused dist/NoteProcessor directory. Use --refresh to retest an existing runtime after source changes only. The test uses isolated temporary files and an offline chat client. Run it separately with

```powershell
.\dist\NoteProcessor\runtime\python.exe -E -s -B .\dist\NoteProcessor\tools\windows_smoke.py
```

## What You Can Do

### Documents

- **Page Views & Ribbon**: Write in a visual page layout with **Print Layout** and **Continuous** views, organized under a collapsible ribbon.
- **Formatting & Layout**: Style fonts, colors, sizes, and paragraphs, and work smoothly with interactive tables.
- **Images & Shapes**: Insert resizable and rotatable images alongside custom lines and shapes right on the page.
- **Reviewing & Proofing**: Check spelling as you write, add and manage document comments, and review edits with **Track Changes**.
- **Import & Export**: Open and export Word (`.docx`), PDF, HTML, and Markdown files, plus import PDF, PowerPoint, EPUB, and many other formats via MarkItDown.

### Spreadsheets

- **Multi-Sheet Workbooks**: Create and edit Excel (`.xlsx`), `.csv`, and `.tsv` workbooks with bottom worksheet tabs.
- **Formulas & Data Tools**: Calculate with Excel formulas (including cross-sheet formulas), format cells, sort data, and keep headers visible with a frozen top row.
- **Smooth Navigation & Zoom**: Jump across data with Excel-style `Ctrl+Arrow`, `Ctrl+Home`, and `Ctrl+End` shortcuts, and zoom cleanly from `50%` to `200%`.

### AI Assistant

- **Choice of Models**: Chat beside your document or spreadsheet using Codex CLI, OpenAI, Google Antigravity CLI, Gemini, Claude, DeepSeek, or local Ollama models.
- **Document Collaboration**: Review AI suggestions using **Track Changes** or manage document comments directly from the sidebar.
- **Spreadsheet Awareness**: Reference selected spreadsheet cells, columns, or rows so the assistant can explain values or help populate your sheet.

### Read Aloud & Voice Cloning

- **Offline Dictation**: Listen to selected text, whole documents, or AI replies in the background without sending audio to the cloud.
- **Custom Voices**: Choose from built-in preset voices or clone a custom voice inside **Dictation Properties**.

### Themes

- **Tailored Workspace**: Switch between Light, Dark, and preset color themes, and customize accent colors to suit your style.

---

## Quick Start

You will need Python 3.10 or newer installed on your computer.

```bash
git clone https://github.com/micahamd/markdown-notepad.git
cd markdown-notepad
pip install -r requirements.txt
python run_word_processor.py
```

---

## OpenAI and Codex

Choose a provider in **AI Settings**. The OpenAI provider uses the Responses API with `store=False`. Enter an API key or set `OPENAI_API_KEY`. API billing applies. The output limit is capped at 16,384 tokens.

For Codex, install a current Codex CLI on PATH and sign in with `codex login`. Use **Test Connection** to check sign-in. The app uses `codex exec` with an ephemeral session in a temporary working folder, read-only sandboxing and user configuration disabled. Leave **CLI default** selected or type a supported model. Each turn returns a final answer for review. Changes are applied through the existing tracked changes or spreadsheet preview controls.

Switching to either provider starts with document, comments, history and extra tabs deselected. Choose the context you want to share. Prompts, explicitly selected text, attachments and enabled context go to the provider. The app keeps its own local chat history.

## Spreadsheet analysis

Under **Data & Formulas**, select one rectangular range with a header row, category labels in column one, and 1–8 numeric columns with 2–500 data rows. Choose **Chart**, pick Column or Line and edit the title. **Add to sheet** saves a chart linked to the range. Reopen it from the Chart dropdown under **Worksheet charts**. Copy the preview, save a PNG or export a separate Excel workbook containing the displayed values and an editable chart.

**Validate** limits new entries to a numeric range or blanks, including pasted and AI-proposed entries. Formulas cannot be entered in these cells. **Highlight** applies an amber fill to numbers above a threshold, including formula results. Select up to 5,000 cells and use **Clear rule** in the corresponding dialog to remove a rule. Save as XLSX or MDSheet to retain charts and rules. Other Excel rule types and custom chart layouts may change during conversion.

## Publishing

Choose **File → Publish Book or Reading Page** for a reflowable EPUB 3 or standalone HTML reading copy. Set title, author and language. Headings create navigation links. Comments and deleted text are excluded, insertions are included, and equations appear as LaTeX. Use embedded JPEG, PNG or GIF images. Use PDF for fixed layouts or drawings.

## Saving and recovery

The desktop app stages document and workbook saves in the destination folder. On the first overwrite of an existing DOCX or XLSX in a tab, it keeps a copy beside the original, named like Report.original-xxxx.docx. These copies contain the original content. Review them before sharing a folder. Keep the original when working with complex Office files because some features may change during conversion.

For workbooks with multiple sheets, CSV and TSV export only the active sheet. Save as XLSX or MDSheet to keep the workbook. Apply edits in the Markdown pane before saving, or choose Refresh to discard them.

## Running the tests

Run `python -m unittest discover` from the project root with the Python dependencies installed. The legacy Tk dialog test needs a desktop session. In `frontend`, run `npm ci`, `npm test`, and `npm run build` to check the editor and regenerate the packaged assets.

## Useful Shortcuts

| Category | Action | Shortcut |
|----------|--------|----------|
| **Files & Tabs** | New Document | `Ctrl+N` |
| | New Spreadsheet | `Ctrl+Shift+N` |
| | Open File | `Ctrl+O` |
| | Save | `Ctrl+S` |
| | Save As | `Ctrl+Shift+S` |
| | Close Tab | `Ctrl+W` |
| **Documents** | Bold / Italic / Underline | `Ctrl+B` / `Ctrl+I` / `Ctrl+U` |
| | Source View | `Ctrl+E` |
| | Find | `Ctrl+F` |
| | Command Palette | `Ctrl+K` |
| **Spreadsheets** | Jump Across Data | `Ctrl+Arrow Keys` |
| | Select Across Data | `Ctrl+Shift+Arrow Keys` |
| | First / Last Cell | `Ctrl+Home` / `Ctrl+End` |
| | Zoom In / Out / Reset | `Ctrl+=` / `Ctrl+-` / `Ctrl+0` |
| | Zoom with Mouse Wheel | `Ctrl+Scroll` |
| **AI & Dictation** | Toggle AI Sidebar | `Ctrl+Shift+A` |
| | Read Aloud / Stop | `Ctrl+Alt+D` |

---

## Privacy & Local Storage

- **Stored in Your Home Folder**: Your preferences, chat histories, cloned voices, and saved API keys stay in your personal home folder—outside the project directory—so personal files never mix with the app folder.
- **Encrypted API Keys**: On Windows, saved API keys are automatically protected using Windows encryption.

---

## License

MIT License. This project uses Microsoft's MIT-licensed [MarkItDown](https://github.com/microsoft/markitdown) package.
