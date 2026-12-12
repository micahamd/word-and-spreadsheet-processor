# MarkItDown Word & Spreadsheet Processor

MarkItDown Word & Spreadsheet Processor brings a Word-style document editor, an Excel-compatible multi-sheet spreadsheet workspace, a built-in AI assistant sidebar, and offline read-aloud dictation together in one desktop app. Whether you are drafting reports, organizing workbooks, or reviewing edits, everything lives in a single tabbed workspace ([github.com/micahamd/markdown-notepad](https://github.com/micahamd/markdown-notepad)).

---

## What You Can Do

### Documents

- **Page Views & Ribbon**: Write in a visual page layout with **Print Layout** and **Continuous** views, organized under a collapsible two-tab ribbon.
- **Formatting & Layout**: Style fonts, colors, sizes, and paragraphs, and work smoothly with interactive tables.
- **Images & Shapes**: Insert resizable and rotatable images alongside custom lines and shapes right on the page.
- **Reviewing & Proofing**: Check spelling as you write, add and manage document comments, and review edits with **Track Changes**.
- **Import & Export**: Open and export Word (`.docx`), PDF, HTML, and Markdown files, plus import PDF, PowerPoint, EPUB, and many other formats via MarkItDown.

### Spreadsheets

- **Multi-Sheet Workbooks**: Create and edit Excel (`.xlsx`), `.csv`, and `.tsv` workbooks with bottom worksheet tabs.
- **Formulas & Data Tools**: Calculate with Excel formulas (including cross-sheet formulas), format cells, sort data, and keep headers visible with a frozen top row.
- **Smooth Navigation & Zoom**: Jump across data with Excel-style `Ctrl+Arrow`, `Ctrl+Home`, and `Ctrl+End` shortcuts, and zoom cleanly from `50%` to `200%`.

### AI Assistant

- **Choice of Models**: Chat beside your document or spreadsheet using Google Antigravity CLI, Gemini, Claude, DeepSeek, or local Ollama models.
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
