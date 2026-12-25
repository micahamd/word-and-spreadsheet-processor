# Word and Spreadsheet Processor

**Word and Spreadsheet Processor** brings a Word-style document editor, a multi-sheet spreadsheet workspace, a built-in AI assistant, offline Speak-to-Text voice typing, and offline read-aloud dictation together in one desktop app. Write reports, review edits with colleagues offline, crunch numbers, and export polished files from a single tabbed window.

Repository: [github.com/micahamd/word-and-spreadsheet-processor](https://github.com/micahamd/word-and-spreadsheet-processor)

---

## Screenshots

### Document Editing, Track Changes & Comments
Write on a real page layout with a heading outline, horizontal ruler, formatted tables, clickable links, inline tracked changes, and threaded comments.

![Document editor showing Navigator outline, page layout, ruler, table, tracked changes, and comments sidebar](docs/screenshots/document-editor.png)

### Built-In AI Assistant
Chat beside your active document or spreadsheet, optionally include comments, tracked changes, or other open tabs, and review every reply before applying changes.

![Document editor with the AI Assistant sidebar open showing a formatted summary response](docs/screenshots/ai-assistant.png)

### Multi-Sheet Spreadsheets
Manage Excel workbooks with bottom worksheet tabs, formulas, formatting, conditional highlighting, and charts.

![Spreadsheet workspace showing multiple worksheet tabs, formulas, totals, and conditional highlighting](docs/screenshots/spreadsheet-workspace.png)

---

## What You Can Do

### Documents
- **Familiar Page Layout**: Draft in **Print Layout** or **Continuous** view with an organized ribbon, document outline, horizontal ruler, headers, footers, page numbers, and columns.
- **Formatting, Tables & Links**: Style text and paragraphs, insert interactive tables, add clickable hyperlinks, footnotes, captions, equations, and a live table of contents.
- **Images & Shapes**: Place, resize, rotate, and label images, lines, and simple shapes directly on the page without fighting your text layout.
- **Smooth Writing & Proofing**: Live spellchecking updates as you edit, with a personal dictionary and a streamlined right-click menu that includes highlighting and review actions.
- **Open, Print & Export**: Open and save Word (`.docx`), Markdown, and HTML files, import PDFs and other common formats, preview pages with **File → Print Preview**, save fixed-layout **PDF** files, or publish reading copies as **EPUB** or standalone **HTML** via **File → Publish Book or Reading Page**.

### Reviewing & Offline Collaboration
- **Author Profile**: Set your name once under **File → Author Profile** so comments and tracked edits stay properly attributed—including when opened in Microsoft Word.
- **Track Changes & Comments**: Keep edits inline as you type, reply to and resolve comment threads, and accept or reject changes from the review sidebar or context menu.
- **Compare & Combine Documents**: Merge or compare edits sent by co-authors completely offline, without needing a cloud account or constant internet connection.

### Spreadsheets
- **Multi-Sheet Workbooks**: Open, create, rename, and save Excel (`.xlsx`), `.csv`, and `.tsv` files with bottom worksheet tabs. *(Saving as `.csv` or `.tsv` exports only the active sheet; use `.xlsx` or `.mdsheet` to keep all sheets.)*
- **Formulas, Charts & Rules**: Use Excel-compatible formulas (including cross-sheet references), create linked column or line charts under **Data & Formulas**, limit entries with numeric validation rules, and automatically highlight values above a threshold.
- **Fast Navigation & Zoom**: Jump or select across data with `Ctrl+Arrow` and `Ctrl+Shift+Arrow`, jump with `Ctrl+Home` / `Ctrl+End`, and zoom from `50%` to `200%`.

### AI Assistant
- **Flexible Provider Choice**: Connect using Antigravity CLI, Codex CLI, OpenAI, Gemini, Claude, DeepSeek, local Ollama models, or a custom CLI tool.
- **Context You Control**: Choose whether to include the active document, comments, tracked changes, chat history, attachments, or other open tabs using the checkboxes and **Other Tabs** menu. The full selected content is sent without hidden truncation—use the token counter at the top to see the size of your request.
- **Safe Review Before Applying**: Ask questions naturally, review suggested document edits as tracked changes, apply comment updates, or preview spreadsheet edits before they change your sheet.

### Voice: Speak-to-Text & Read Aloud
- **Speak-to-Text (Offline Voice Typing)**: Dictate directly into **Word documents** or the **AI Chat** prompt using the lightweight (~17 MB) local Earlybird speech model—no internet connection required after the first download. Spreadsheet cells are intentionally left untouched during dictation.
- **Clean Live Preview**: Words appear in a compact bar above the status line while you speak (with **Pause**, **Discard**, **Stop**, and **Properties** controls). Each finished phrase inserts cleanly when you pause, supports Track Changes, and undoes in a single step.
- **Faster Startup**: Once the speech model is cached locally, it can quietly preload in the background when the app opens so voice typing starts promptly. Toggle this anytime under **Speak-to-Text Properties**.
- **Read Aloud & Voice Cloning**: Read selected text, whole documents, spreadsheet values, or AI replies aloud in the background. Open **Dictation Properties** to choose an instant Windows preset voice, a Reverb neural voice, or a custom cloned voice.

### Themes & Customization
- Switch between Light, Dark, and preset color themes and pick your preferred accent color. Menus, panels, and buttons automatically adapt to stay legible.

---

## Getting Started

### Option 1: Windows Portable Preview
Extract the `NoteProcessor` folder and launch `NoteProcessor.exe`, keeping the supporting folders beside it. Because this is an unsigned personal build, external provider accounts, CLI tools, local Ollama servers, and optional voice-model downloads are configured separately.

### Option 2: Run from Source
You need **Python 3.10 or newer** installed.

```bash
git clone https://github.com/micahamd/word-and-spreadsheet-processor.git
cd word-and-spreadsheet-processor
pip install -r requirements.txt
python run_word_processor.py
```

---

## Saving, Backups & Privacy

- **Original File Backups**: The first time you overwrite an existing `.docx` or `.xlsx` file in a tab, a backup copy (for example, `Report.original-xxxx.docx`) is kept beside it so your original stays safe. Check complex Office files in Word or Excel after editing.
- **Crash Recovery**: Unsaved tabs are periodically backed up to your home folder (`%USERPROFILE%\.markitdown_recovery`). If the app closes unexpectedly, you can reopen recovered copies under a new name, discard them, or decide later.
- **Local & Private**: Settings, chat histories, personal dictionary entries, cloned voices, and saved API keys stay inside your home folder—never in the app folder. On Windows, saved API keys are encrypted using Windows protection.

---

## Useful Shortcuts

| Area | Action | Shortcut |
|------|--------|----------|
| **Files & Tabs** | New Document / New Spreadsheet | `Ctrl+N` / `Ctrl+Shift+N` |
| | Open / Save / Save As | `Ctrl+O` / `Ctrl+S` / `Ctrl+Shift+S` |
| | Print Preview / Close Tab | `Ctrl+P` / `Ctrl+W` |
| **Documents** | Bold / Italic / Underline | `Ctrl+B` / `Ctrl+I` / `Ctrl+U` |
| | Insert / Edit Hyperlink | `Ctrl+Shift+K` |
| | Source View / Find / Command Palette | `Ctrl+E` / `Ctrl+F` / `Ctrl+K` |
| **Spreadsheets** | Jump / Select Across Data | `Ctrl+Arrow` / `Ctrl+Shift+Arrow` |
| | First / Last Cell | `Ctrl+Home` / `Ctrl+End` |
| | Zoom In / Out / Reset | `Ctrl+=` / `Ctrl+-` / `Ctrl+0` (or `Ctrl+Scroll`) |
| **AI & Voice** | Toggle AI Assistant | `Ctrl+Shift+A` |
| | Speak-to-Text (Start / Stop) | `Ctrl+Alt+S` |
| | Read Aloud / Stop | `Ctrl+Alt+D` |

---

<details>
<summary><strong>For Developers: Building & Running Tests</strong></summary>

### Running Tests
From the project root with Python dependencies installed:

```bash
python -m unittest discover
```

In `frontend`:

```bash
npm ci
npm test
npm run build
```

### Windows x64 Preview Build
In a clean 64-bit CPython 3.13 virtual environment (with Tcl/Tk and the Windows .NET Framework C# compiler available):

```powershell
python -m pip install -r requirements.txt zstandard
python tools/pdf_runtime.py
python tools/build_windows.py --zip
```

Start from an unused `dist/NoteProcessor` directory (or pass `--refresh` when only source files changed). Run the packaged smoke test with:

```powershell
.\dist\NoteProcessor\runtime\python.exe -E -s -B .\dist\NoteProcessor\tools\windows_smoke.py
```

</details>

---

## License

MIT License. Built with Microsoft's MIT-licensed [MarkItDown](https://github.com/microsoft/markitdown) package.
