"""Private per-user recovery copies. A live window owns a lock per dirty tab."""
from concurrent.futures import ThreadPoolExecutor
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
        self._captured_revisions = {}
        self._pending_futures = {}
        self._closed = False
        self._io_executor = ThreadPoolExecutor(max_workers=1, thread_name_prefix="np_recovery")
        self.timer = QTimer(window)
        self.timer.timeout.connect(self.snapshot)
        self.timer.start(45000)

    def _report_worker_error(self, tab, msg: str) -> None:
        if self._closed:
            return
        self._captured_revisions.pop(tab, None)
        self.error(msg)

    def acquire(self, path):
        lock = QLockFile(str(path) + ".lock")
        lock.setStaleLockTime(0)
        return lock if lock.tryLock(0) else None

    @staticmethod
    def _meta_path(path: Path) -> Path:
        return path.with_suffix(".meta.json")

    def _discard_failed_tab(self, tab) -> None:
        if tab is None:
            return
        try:
            tabs = self.window.tab_widget
            idx = tabs.indexOf(tab)
            if idx >= 0:
                tabs.removeTab(idx)
        except Exception:
            pass
        if hasattr(tab, "_mark_closed"):
            try:
                tab._mark_closed()
            except Exception:
                pass
        try:
            tab.deleteLater()
        except Exception:
            pass

    def forget(self, tab):
        self._captured_revisions.pop(tab, None)
        fut = self._pending_futures.pop(tab, None)
        if fut is not None:
            try:
                fut.result(timeout=5.0)
            except Exception:
                pass
        entry = self.entries.pop(tab, None)
        if entry:
            path, lock = entry
            try:
                path.unlink(missing_ok=True)
                self._meta_path(path).unlink(missing_ok=True)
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
            stamp = getattr(tab, "saved_stamp", None)
            fp = getattr(tab, "file_path", None)
            src_fp = getattr(tab, "source_file_path", None) or fp
            meta = {
                "file_path": fp,
                "source_file_path": src_fp,
                "saved_stamp": list(stamp) if stamp else None,
            }
            save_atomic(self._meta_path(path), lambda dest: Path(dest).write_text(
                json.dumps(meta, ensure_ascii=False), encoding="utf8"), set())
            return

        rev_token = (
            getattr(tab, "_edit_revision", None),
            tab.source_editor.document().revision(),
        )
        if tab in self.entries and self._captured_revisions.get(tab) == rev_token:
            return

        def save(raw):
            if self._closed or self.entries.get(tab) != (path, lock) or not raw:
                return
            try:
                stamp = getattr(tab, "saved_stamp", None)
                fp = getattr(tab, "file_path", None)
                src_fp = getattr(tab, "source_file_path", None)
                docx_baseline_path = None
                if getattr(tab, "docx_baseline", None) is not None:
                    candidate = fp or src_fp
                    if candidate and str(candidate).lower().endswith(".docx"):
                        docx_baseline_path = str(candidate)
                title = tab.tab_title
                default_save_ext = getattr(tab, "default_save_ext", ".docx") or ".docx"
                saved_stamp = list(stamp) if stamp else None
                source_text = (
                    tab.source_editor.toPlainText()
                    if tab.source_editor.document().isModified()
                    else None
                )
            except Exception as exc:
                self.error(exc)
                return

            self._captured_revisions[tab] = rev_token

            def _write_worker():
                try:
                    info = {
                        "title": title,
                        "payload": json.loads(raw),
                        "file_path": fp,
                        "source_file_path": src_fp,
                        "default_save_ext": default_save_ext,
                        "saved_stamp": saved_stamp,
                        "docx_baseline_path": docx_baseline_path,
                    }
                    if source_text is not None:
                        info["source"] = source_text
                    save_atomic(
                        path,
                        lambda dest: Path(dest).write_text(
                            json.dumps(info, ensure_ascii=False), encoding="utf8"
                        ),
                        set(),
                    )
                except Exception as exc:
                    if not self._closed:
                        QTimer.singleShot(
                            0,
                            self.window,
                            lambda t=tab, m=str(exc): self._report_worker_error(t, m),
                        )

            if not self._closed:
                self._pending_futures[tab] = self._io_executor.submit(_write_worker)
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
                    path.unlink(missing_ok=True)
                    self._meta_path(path).unlink(missing_ok=True)
                elif choice == opt.Open:
                    tab = self.restore(path)
                    self.entries[tab] = path, lock
                    lock = None
            except Exception as exc:
                QMessageBox.warning(self.window, "Recovery failed", str(exc))
                try:
                    if path.exists():
                        corrupt_path = path.with_suffix(path.suffix + ".corrupt")
                        if corrupt_path.exists():
                            corrupt_path = path.with_name(f"{path.name}.{uuid4().hex[:6]}.corrupt")
                        path.rename(corrupt_path)
                    meta_path = self._meta_path(path)
                    if meta_path.exists():
                        meta_corrupt = meta_path.with_suffix(meta_path.suffix + ".corrupt")
                        if meta_corrupt.exists():
                            meta_corrupt = meta_path.with_name(f"{meta_path.name}.{uuid4().hex[:6]}.corrupt")
                        meta_path.rename(meta_corrupt)
                except OSError:
                    pass
            finally:
                if lock is not None:
                    lock.unlock()

    def restore(self, path):
        if path.suffix == ".mdsheet":
            meta = {}
            meta_path = self._meta_path(path)
            if meta_path.is_file():
                try:
                    loaded_meta = json.loads(meta_path.read_text(encoding="utf8"))
                    if isinstance(loaded_meta, dict):
                        meta = loaded_meta
                except Exception:
                    meta = {}
            tab = self.window.new_spreadsheet_tab("Recovered workbook")
            try:
                if not tab.load_file(str(path)):
                    raise ValueError("Cannot load the workbook copy")
                tab.file_path = None
                src_fp = meta.get("source_file_path") or meta.get("file_path")
                if src_fp:
                    tab.source_file_path = str(src_fp)
                tab._on_model_modified()
            except Exception:
                self._discard_failed_tab(tab)
                raise
        else:
            info = json.loads(path.read_text(encoding="utf8"))
            if not isinstance(info, dict) or not isinstance(info.get("payload"), dict):
                raise ValueError("Invalid recovery document payload")
            tab = self.window.new_document_tab("Recovered " + (info.get("title") or "document"))
            try:
                tab.load_payload(info["payload"])
                src_fp = info.get("source_file_path") or info.get("file_path")
                if src_fp:
                    tab.source_file_path = str(src_fp)
                default_ext = info.get("default_save_ext")
                if isinstance(default_ext, str) and default_ext.strip():
                    tab.default_save_ext = default_ext.strip()
                baseline_path = info.get("docx_baseline_path")
                if (
                    isinstance(baseline_path, str)
                    and baseline_path.lower().endswith(".docx")
                    and Path(baseline_path).is_file()
                ):
                    try:
                        from core.docx_ast import docx_to_prosemirror
                        tab.docx_baseline = docx_to_prosemirror(baseline_path)
                    except Exception:
                        pass
                tab.file_path = None
                tab.set_dirty(True)
                if "source" in info and isinstance(info["source"], str):
                    tab.source_editor.setPlainText(info["source"])
                    tab.source_editor.document().setModified(True)
                    tab.source_pane.show()
            except Exception:
                self._discard_failed_tab(tab)
                raise
        return tab

    def close(self):
        self._closed = True
        self.timer.stop()
        for tab in list(self.entries):
            self.forget(tab)
        self._io_executor.shutdown(wait=True)
