"""Private per-user recovery copies. A live window owns a lock per dirty tab."""
import json
from pathlib import Path
from uuid import uuid4

from PySide6.QtCore import QLockFile, QTimer
from PySide6.QtWidgets import QMessageBox

from core.safe_save import save_atomic
from core.spreadsheet_io import save_workbook_to_spreadsheet
from .spreadsheet_view import QtSpreadsheetTab


class Recovery:
    def __init__(self, window, folder=None):
        self.window = window
        self.folder = folder or Path.home() / ".markitdown_recovery"
        self.entries = {}
        self.timer = QTimer(window)
        self.timer.timeout.connect(self.snapshot)
        self.timer.start(45000)

    def acquire(self, path):
        lock = QLockFile(str(path) + ".lock")
        lock.setStaleLockTime(0)
        return lock if lock.tryLock(0) else None

    def forget(self, tab):
        entry = self.entries.pop(tab, None)
        if entry:
            path, lock = entry
            try:
                path.unlink(missing_ok=True)
            except OSError as exc:
                self.error(exc)
            finally:
                lock.unlock()

    def error(self, exc):
        self.window.statusBar().showMessage(f"Recovery copy unavailable – {exc}", 10000)

    def snapshot(self):
        tabs = self.window.tab_widget
        for i in range(tabs.count()):
            tab = tabs.widget(i)
            if not self.window._tab_is_modified(tab):
                continue
            try:
                self.capture(tab)
            except Exception as exc:
                self.error(exc)

    def capture(self, tab):
        sheet = isinstance(tab, QtSpreadsheetTab)
        if not sheet and not tab.is_ready:
            return
        if tab not in self.entries:
            self.folder.mkdir(exist_ok=True, parents=True)
            path = self.folder / (uuid4().hex + (".mdsheet" if sheet else ".json"))
            lock = self.acquire(path)
            if not lock:
                raise OSError("Unable to lock recovery file")
            self.entries[tab] = path, lock
        path, lock = self.entries[tab]
        if sheet:
            tab._snapshot_current_sheet_state()
            data = [(s.name, s.engine, s.meta) for s in tab._sheets]
            save_atomic(path, lambda dest: save_workbook_to_spreadsheet(
                data, dest, active_index=tab._active_sheet_idx), set())
            return

        def save(raw):
            if self.entries.get(tab) != (path, lock) or not raw:
                return
            try:
                info = {"title": tab.tab_title, "payload": json.loads(raw)}
                if tab.source_editor.document().isModified():
                    info["source"] = tab.source_editor.toPlainText()
                save_atomic(path, lambda dest: Path(dest).write_text(
                    json.dumps(info, ensure_ascii=False), encoding="utf8"), set())
            except Exception as exc:
                self.error(exc)
        tab._run_js("JSON.stringify(window.editorAPI.getPayload())", save)

    def offer(self):
        for path in self.folder.glob("*"):
            if path.suffix not in (".json", ".mdsheet") or len(path.stem) != 32:
                continue
            lock = self.acquire(path)
            if not lock:
                continue
            try:
                if not path.exists():
                    continue
                kind = "workbook" if path.suffix == ".mdsheet" else "document"
                from datetime import datetime
                when = datetime.fromtimestamp(path.stat().st_mtime).strftime("%c")
                opt = QMessageBox.StandardButton
                choice = QMessageBox.question(self.window, "Recover unsaved work",
                    f"Open the unsaved {kind} from {when} as a new copy? Cancel keeps it for later.",
                    opt.Open | opt.Discard | opt.Cancel, opt.Open)
                if choice == opt.Discard:
                    path.unlink()
                elif choice == opt.Open:
                    tab = self.restore(path)
                    self.entries[tab] = path, lock
                    lock = None
            except Exception as exc:
                QMessageBox.warning(self.window, "Recovery failed", str(exc))
            finally:
                if lock is not None:
                    lock.unlock()

    def restore(self, path):
        if path.suffix == ".mdsheet":
            tab = self.window.new_spreadsheet_tab("Recovered workbook")
            if not tab.load_file(str(path)):
                raise ValueError("Cannot load the workbook copy")
            tab.file_path = None
            tab._on_model_modified()
        else:
            info = json.loads(path.read_text(encoding="utf8"))
            tab = self.window.new_document_tab("Recovered " + (info.get("title") or "document"))
            tab.load_payload(info["payload"])
            tab.set_dirty(True)
            if "source" in info:
                tab.source_editor.setPlainText(info["source"])
                tab.source_editor.document().setModified(True)
                tab.source_pane.show()
        return tab

    def close(self):
        self.timer.stop()
        for tab in list(self.entries):
            self.forget(tab)
